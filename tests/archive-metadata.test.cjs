'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs'),vm=require('node:vm'),path=require('node:path');
const src=fs.readFileSync(path.join(__dirname,'../src/ArchiveMetadata.js'),'utf8');
test('archive total duration does not wrap at 24 hours',()=>{
 const ctx=vm.createContext({});vm.runInContext(src,ctx);
 assert.equal(ctx.mtsArchiveTotalDuration_(2*86400+3*3600+4*60+59),'2 суток 3 часов 4 минут');
 assert.equal(ctx.mtsArchiveTotalDuration_(0),'0 суток 0 часов 0 минут');
});
test('archive source metadata verifies ID, preserves known values, never sends mutations',()=>{
 const calls=[],v={'ID записи':'123','ID сессии':'456','Длительность записи, с':'60','Размер исходной записи, байт':''};
 let remote={id:123,eventSession:{id:456},duration:99,size:1200};
 const ctx=vm.createContext({mtsRoomsApi_:(method,route)=>{calls.push([method,route]);return remote;},
  mtsRecSourceFields_:r=>({'Длительность записи, с':r.duration,'Размер исходной записи, байт':r.size})});
 vm.runInContext(src,ctx);
 const c={get:n=>String(v[n]??''),set:(n,x)=>{v[n]=x;}};
 assert.equal(ctx.mtsArchiveFillMetadataRow_(c),1);
 assert.equal(v['Длительность записи, с'],'60');
 assert.equal(v['Размер исходной записи, байт'],1200);
 remote={id:124,size:9000};
 assert.throws(()=>ctx.mtsArchiveFillMetadataRow_(c),/идентификатор/);
 assert.equal(v['Размер исходной записи, байт'],1200);
 assert.ok(calls.every(x=>x[0]==='get'&&x[1]==='fileSystem/file/123'));
});

test('archive layout keeps conversion start visible before elapsed duration',()=>{
 const ctx=vm.createContext({});vm.runInContext(fs.readFileSync(path.join(__dirname,'../src/RecordingSheetLayout.js'),'utf8'),ctx);vm.runInContext(src,ctx);
 const visible=ctx.mtsArchiveVisible_();
 assert.equal(visible.indexOf('Конвертация: начало МСК'),visible.indexOf('Время конвертации')-1);
 assert.ok(visible.includes('ID записи'));assert.ok(visible.includes('ID сессии'));
 assert.ok(!visible.includes('Конвертация: начало UTC'));
});

function jobFixture({errors=[],filledRows=[],count=3,advance=0}={}){
 const values=Array.from({length:count},(_,i)=>({'ID записи':String(i+1),'ID сессии':String(i+100),
   'Длительность записи, с':filledRows.includes(i+1)?60:'','Размер исходной записи, байт':filledRows.includes(i+1)?120:''}));
 const props=new Map(),triggers=[],calls=[],alerts=[];
 let seq=0,now=0,held=false,activeCalls=0,layoutIds=values.map(v=>v['ID записи']);
 const cols={'ID записи':1,'ID сессии':2,'Длительность записи, с':3,'Размер исходной записи, байт':4,'Длительность записи':5,'Размер исходной записи, МБ':6};
 const sh={getLastRow:()=>values.length+1,getSheetId:()=>77,getLastColumn:()=>6,getRange:(row,col,n)=>({
   getDisplayValues:()=>Array.from({length:n},(_,i)=>[String(row===1?Object.keys(cols)[col-1]:col===1?layoutIds[row+i-2]:values[row+i-2][Object.keys(cols)[col-1]]??'')]),
   getValues:()=>Array.from({length:n},(_,i)=>[values[row+i-2][Object.keys(cols)[col-1]]??'']),
   setNumberFormat:()=>{}})};
 const book={getId:()=> 'book',setActiveSheet:()=>{},getSheetByName:()=>sh};
 const ctx=vm.createContext({
   Date:class extends Date{static now(){return now;}},
   PropertiesService:{getScriptProperties:()=>({getProperty:k=>props.get(k)||null,setProperty:(k,v)=>props.set(k,v)})},
   LockService:{getScriptLock:()=>({tryLock:()=>{if(held)return false;held=true;return true;},releaseLock:()=>{held=false;}})},
   ScriptApp:{getProjectTriggers:()=>triggers.slice(),deleteTrigger:t=>{triggers.splice(triggers.indexOf(t),1);},
      newTrigger:handler=>({timeBased:()=>({everyMinutes:n=>({create:()=>{
        assert.equal(n,5);const id=String(++seq),t={getUniqueId:()=>id,getHandlerFunction:()=>handler};triggers.push(t);return t;}})})})},
   SpreadsheetApp:{getActiveSpreadsheet:()=>book,openById:id=>{assert.equal(id,'book');return book;},flush:()=>{},getUi:()=>({alert:x=>alerts.push(x)})},
   Utilities:{getUuid:()=> 'job-'+seq,DigestAlgorithm:{SHA_256:'sha'},computeDigest:(alg,s)=>s,base64EncodeWebSafe:s=>s},
   Logger:{log:()=>{}},MTS_REC:{sheetName:'МТС Записи'},mtsArchiveExistingSheet_:()=>({book,sh}),mtsArchiveSheet_:()=>sh,
   mtsRecDurationDisplay_:v=>Number(v)>0?[Math.floor(Number(v)/3600),Math.floor(Number(v)%3600/60),Math.round(Number(v))%60].map(x=>String(x).padStart(2,'0')).join(':'):'',
   mtsRecColumns_:()=>cols,mtsRoomsNormalize_:x=>x,
   mtsRecContext_:(sh,row)=>({get:k=>String(values[row-2][k]??''),set:(k,v)=>{values[row-2][k]=v;if(k==='Длительность записи, с')values[row-2]['Длительность записи']=ctx.mtsRecDurationDisplay_(v);}}),
   mtsRoomsApi_:(method,route)=>{assert.equal(method,'get');assert.ok(held);activeCalls++;now+=advance;
     const id=route.split('/').pop();calls.push(id);
     const err=errors.shift();if(err){const e=Error('API error');e.httpCode=err;throw e;}return {id,duration:60,size:120};},
   mtsRecSourceFields_:r=>({'Длительность записи, с':r.duration,'Размер исходной записи, байт':r.size})
 });
 vm.runInContext(src,ctx);
 // The real source declares mtsArchiveExistingSheet_, so inject only the
 // sheet-opening adapter after evaluation.
 ctx.mtsArchiveExistingSheet_=()=>({book,sh});
 ctx.mtsRecDurationExistingSheet_=()=>({book,sh});
 ctx.mtsRecDurationTarget_=()=>sh;
 return {ctx,props,triggers,calls,values,alerts,setHeld:v=>{held=v;},reorder:()=>{layoutIds=layoutIds.slice().reverse();},state:()=>ctx.mtsArchiveMetaState_()};
}
test('automatic metadata job resumes after time slice, skips filled and removes its own trigger',()=>{
 const f=jobFixture({count:4,filledRows:[1],advance:140000});
 const other={getHandlerFunction:()=> 'ordinary',getUniqueId:()=> 'other'};f.triggers.push(other);
 const s=f.ctx.mtsArchiveMetadataFromMenu();
 assert.equal(s.status,'running');assert.equal(s.next,5);assert.deepEqual(f.calls,['2','3']);
 assert.equal(f.triggers.length,2);
 f.ctx.mtsArchiveMetadataFromMenu();assert.equal(f.triggers.length,2);assert.deepEqual(f.calls,['2','3']);
 const uid=s.triggerUid;
 const done=f.ctx.mtsArchiveMetadataTick({triggerUid:uid});
 assert.equal(done.status,'completed');assert.deepEqual(f.calls,['2','3','4']);
 assert.equal(done.summary.missingDuration,0);assert.equal(done.summary.missingSize,0);
 assert.deepEqual(f.triggers,[other]);
});
test('job skips busy lock, retries 429 on next tick, and stops after bounded errors',()=>{
 const f=jobFixture({errors:[429,429,429]});
 const s=f.ctx.mtsArchiveMetadataFromMenu();assert.equal(s.next,2);assert.equal(s.rateRetries,1);
 f.setHeld(true);assert.equal(f.ctx.mtsArchiveMetadataTick({triggerUid:s.triggerUid}).busy,true);f.setHeld(false);
 f.ctx.mtsArchiveMetadataTick({triggerUid:s.triggerUid});
 const done=f.ctx.mtsArchiveMetadataTick({triggerUid:s.triggerUid});
 assert.equal(done.status,'error');assert.equal(done.next,2);assert.deepEqual(f.calls,['1','1','1']);assert.equal(f.triggers.length,0);
});
test('job stops safely on authentication errors, cancellation and changed row order',()=>{
 const a=jobFixture({errors:[403]});assert.equal(a.ctx.mtsArchiveMetadataFromMenu().status,'error');assert.equal(a.triggers.length,0);
 const b=jobFixture({advance:300000});const s=b.ctx.mtsArchiveMetadataFromMenu();assert.equal(s.status,'running');
 b.setHeld(true);b.ctx.mtsArchiveMetadataStopFromMenu();b.setHeld(false);
 assert.equal(b.ctx.mtsArchiveMetadataTick({triggerUid:s.triggerUid}).status,'stopped');assert.equal(b.calls.length,1);assert.equal(b.triggers.length,0);
 const c=jobFixture({advance:300000});const q=c.ctx.mtsArchiveMetadataFromMenu();c.reorder();
 assert.equal(c.ctx.mtsArchiveMetadataTick({triggerUid:q.triggerUid}).status,'error');assert.equal(c.calls.length,1);assert.equal(c.triggers.length,0);
});

test('main duration repair rereads even populated conflicting values and preserves other fields',()=>{
 const f=jobFixture({count:3,filledRows:[1,2],advance:140000});
 f.values[0]['Длительность записи, с']=5097;
 f.values[0]['Длительность записи']='1:52:54';
 f.values[0]['Размер исходной записи, байт']=4321;
 const s=f.ctx.mtsArchiveMetaStart_('duration');
 assert.equal(s.status,'running');assert.deepEqual(f.calls,['1','2']);
 assert.equal(f.values[0]['Длительность записи, с'],60);
 assert.equal(f.values[0]['Длительность записи'],'00:01:00');
 assert.equal(f.values[0]['Размер исходной записи, байт'],4321);
 assert.throws(()=>f.ctx.mtsArchiveMetadataFromMenu(),/другая сверка/);
 assert.equal(f.ctx.mtsArchiveMetadataStopFromMenu().stopped,false);
 // New rows appended by ordinary discovery do not change the original prefix.
 f.values.push({'ID записи':'4','ID сессии':'104'});
 const done=f.ctx.mtsArchiveMetadataTick({triggerUid:s.triggerUid});
 assert.equal(done.status,'completed');assert.deepEqual(f.calls,['1','2','3']);
 assert.equal(done.filled,3);assert.equal(done.summary.mismatch,0);
 assert.equal(f.triggers.length,0);
});
test('failed or mismatched metadata never overwrites existing duration',()=>{
 const v={'ID записи':'123','ID сессии':'456','Длительность записи, с':'99','Длительность записи':'01:20:30'};
 const c={get:k=>v[k],set:(k,x)=>{v[k]=x;}};
 let result={id:124,duration:20};
 const ctx=vm.createContext({mtsRoomsApi_:()=>result,mtsRecSourceFields_:r=>({'Длительность записи, с':r.duration}),mtsRecDurationDisplay_:()=> '00:00:20'});
 vm.runInContext(src,ctx);
 assert.throws(()=>ctx.mtsRecRepairDurationRow_(c),/идентификатор/);
 result={id:123,eventSession:{id:789},duration:20};
 assert.throws(()=>ctx.mtsRecRepairDurationRow_(c),/идентификатор/);
 result={id:123,duration:0};
 assert.throws(()=>ctx.mtsRecRepairDurationRow_(c),/длительность/);
 assert.equal(v['Длительность записи, с'],'99');
 assert.equal(v['Длительность записи'],'01:20:30');
});

test('invalid and duplicate identities are row warnings; valid ID remains usable',()=>{
 const ctx=vm.createContext({});vm.runInContext(source,ctx);
 const issues=Array.from(ctx.mtsArchiveRowIdentityIssues_(['','100','200','100','abc','300']));
 assert.deepEqual(issues,['Пустой ID записи','Повторяющийся ID записи 100','','Повторяющийся ID записи 100','Некорректный ID записи','']);
 const w=ctx.mtsArchiveRowWarnings_(issues.map((issue,i)=>({row:i+2,issue})));
 assert.equal(w.count,4);
 assert.match(ctx.mtsArchiveWarningText_(w),/Строка 5: Повторяющийся ID записи 100/);
});
