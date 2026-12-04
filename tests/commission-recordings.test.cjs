'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');
const source=fs.readFileSync(path.join(__dirname,'../src/CommissionRecordings.js'),'utf8');
function fixture({sessions=[{id:20}],records=[{id:30,eventSession:{id:20},name:'Record',createAt:'2024-01-03'}]}={}){
 const calls=[];
 const ctx=vm.createContext({
  mtsBulkLinkIds_:()=>null,mtsBulkLegacyEventId_:()=> '10',
  mtsRoomsApi_:(method,p)=>{calls.push([method,p]);if(p==='organization/events/10')return {id:10,eventSessions:sessions,createUserId:5};if(p==='eventsessions/20')return {id:20,eventId:10,status:'STOP',createUserId:5,startsAt:'2024-01-03',endsAt:'2024-01-03',name:'Meeting',description:'Description',files:[{id:30,fileType:'record'}]};const e=Error(p);e.httpCode=404;throw e;},
  mtsArchiveExpOwner_:o=>String(o.createUserId),mtsArchiveOwner_:()=>({id:'5',email:'owner@example.test'}),
  mtsArchiveExpDay_:()=> '2024-01-03',mtsArchiveSearch_:()=>records,
  mtsRecSourceFields_:()=>({'Длительность записи, с':3600,'Размер исходной записи, байт':1000,'МТС: просмотр записи':'https://my.mts-link.ru/5/10/record-new/20/record-file/30'}),
  mtsArchiveText_:v=>String(v),mtsArchiveExpActive_:x=>['waiting','processing'].includes(x.state)
 });
 vm.runInContext(source,ctx);
 const direct=ctx.mtsCommissionAttachmentGet_;
 ctx.mtsCommissionAttachmentGet_=()=>[];
 return {ctx,calls,enableAttachments(){ctx.mtsCommissionAttachmentGet_=direct;}};

}
test('legacy meeting link resolves event, session, exact recording, owner and fields',()=>{
 const f=fixture(),p=f.ctx.mtsCommissionResolve_('https://my.mts-link.ru/j/5/10',[]);
 assert.equal(p.rid,'30');assert.equal(p.sid,'20');assert.equal(p.owner.email,'owner@example.test');
 assert.equal(p.session.description,'Description');
 assert.deepEqual(f.calls,[['get','eventsessions/10'],['get','organization/events/10'],['get','eventsessions/20']]);
 const cells={},c={get:k=>cells[k]||'',set:(k,v)=>{cells[k]=v;}};
 f.ctx.mtsCommissionFill_(c,p);assert.equal(cells['Дисциплина'],'Meeting');assert.equal(cells['Преподаватель'],'Description');
 assert.equal(cells['ID записи'],'30');assert.equal(cells['Статус поиска записи'],'Найдена');
});
test('ambiguous session or recording is not chosen automatically',()=>{
 assert.throws(()=>fixture({sessions:[{id:20},{id:21}]}).ctx.mtsCommissionResolve_('x',[]),/eventsessions\/21/);
 assert.throws(()=>fixture({records:[{id:30,eventSession:{id:20}},{id:31,eventSession:{id:20}}]}).ctx.mtsCommissionResolve_('x',[]),/несколько записей/);
});
test('ambiguous history is blocked, canceled and completed are terminal',()=>{
 const f=fixture();
 assert.throws(()=>f.ctx.mtsCommissionHistory_([{id:1,state:'waiting',recordFile:{id:30,eventSession:{id:99}}}],'30','20'),/неоднозначную/);
 assert.equal(f.ctx.mtsCommissionTerminal_('canceled'),true);
 assert.equal(f.ctx.mtsCommissionTerminal_('waiting'),false);
});

test('submit uses exact recording ID, persists preflight marker and binding; explicit owner limit is deferred',()=>{
 const f=fixture(),calls=[],cells={'Статус конвертации':'Найдена, не конвертирована'},props=new Map();
 const c={get:k=>cells[k]||'',set:(k,v)=>{cells[k]=v;}};
 const book={getId:()=> 'book',getSheetByName:()=>null},p={rid:'30',sid:'20',eid:'10'};
 f.ctx.PropertiesService={getScriptProperties:()=>({getProperty:k=>props.get(k),setProperty:(k,v)=>props.set(k,v)})};
 f.ctx.mtsCommissionCheck_=()=>({kind:'missing',exact:{rows:[]}});
 f.ctx.mtsArchiveExpState_=()=>null;
 f.ctx.mtsRoomsItems_=v=>v;
 f.ctx.SpreadsheetApp={flush(){}};
 f.ctx.mtsRecTimingStart_=()=>{};
 f.ctx.mtsRoomsApi_=(method,path,payload,opts)=>{calls.push([method,path,opts?.retry429]);if(method==='get')return [];assert.equal(cells['Статус конвертации'],'Запрос отправлен — проверить');return {id:77};};
 assert.equal(f.ctx.mtsCommissionSubmit_(book,c,p,[]).kind,'started');
 assert.equal(cells['ID конвертации'],'77');assert.equal(cells['Статус конвертации'],'waiting');
 assert.equal(f.ctx.mtsCommissionBinding_(book,'30'),'20:77');
 assert.deepEqual(calls,[['get','eventsessions/20/converted-records',undefined],['post','records/30/conversions',false]]);
 assert.throws(()=>f.ctx.mtsCommissionSubmit_(book,c,p,[]),/предыдущая/);
 delete cells['ID конвертации'];cells['Статус конвертации']='Найдена, не конвертирована';props.clear();
 f.ctx.mtsRecPostRejection_=()=>({kind:'busy'});f.ctx.mtsRecRejectionNote_=()=> 'Owner limit';
 f.ctx.mtsRoomsApi_=(method)=>{if(method==='get')return [];throw Error('owner limit');};
 assert.equal(f.ctx.mtsCommissionSubmit_(book,c,p,[]).kind,'deferred');
 assert.equal(cells['Статус конвертации'],'Ожидает лимита МТС');
});

test('legacy URL can be confirmed as direct session without querying series',()=>{
 const f=fixture(),calls=[];
 f.ctx.mtsRoomsApi_=(method,path)=>{calls.push([method,path]);assert.equal(path,'eventsessions/10');
  return {id:10,eventId:90,link:'https://my.mts-link.ru/j/5/10',status:'STOP',createUserId:5,startsAt:'2024-01-03',files:[{id:30,fileType:'record'}]};};
 f.ctx.mtsArchiveSearch_=()=>[{id:30,eventSession:{id:10},createAt:'2024-01-03'}];
 const p=f.ctx.mtsCommissionResolve_('https://my.mts-link.ru/j/5/10',[]);
 assert.equal(p.rid,'30');assert.equal(p.sid,'10');assert.equal(p.eid,'90');
 assert.deepEqual(calls,[['get','eventsessions/10']]);
});
test('series with multiple sessions is resolved only when exactly one has a recording',()=>{
 const f=fixture(),calls=[];
 f.ctx.mtsRoomsApi_=(method,path)=>{calls.push(path);
  if(path==='eventsessions/10'){const e=Error('Not Acceptable');e.httpCode=406;throw e;}
  if(path==='organization/events/10')return {id:10,eventSessions:[20,21],createUserId:5};
  const id=Number(path.split('/').pop());return {id,eventId:10,status:'STOP',createUserId:5,startsAt:'2024-01-03',files:[]};
 };
 f.ctx.mtsArchiveSearch_=()=>[{id:30,eventSession:{id:20},createAt:'2024-01-03'}];
 assert.equal(f.ctx.mtsCommissionResolve_('https://my.mts-link.ru/j/5/10',[]).sid,'20');
 f.ctx.mtsArchiveSearch_=()=>[{id:30,eventSession:{id:20}},{id:31,eventSession:{id:21}}];
 assert.throws(()=>f.ctx.mtsCommissionResolve_('https://my.mts-link.ru/j/5/10',[]),/несколько сессий с записями/);
});
test('unconfirmed alias and HTTP 406 do not select a random session',()=>{
 const f=fixture();
 f.ctx.mtsRoomsApi_=(method,path)=>{
  if(path==='eventsessions/10')return {id:10,link:'https://my.mts-link.ru/j/other/10',status:'STOP'};
  const e=Error('Not Acceptable');e.httpCode=406;throw e;
 };
 assert.throws(()=>f.ctx.mtsCommissionResolve_('https://my.mts-link.ru/j/5/10',[]),/HTTP 406/);
});

test('empty archived series uses exact record URL, actual session ID and owner',()=>{
 const f=fixture(),calls=[];
 f.ctx.mtsRoomsItems_=v=>v;
 f.ctx.mtsRoomsApi_=(method,path)=>{
  calls.push(path);
  if(path==='eventsessions/10'){const e=Error('Not Acceptable');e.httpCode=406;throw e;}
  if(path==='organization/events/10')return {id:10,eventSessions:[],createUserId:5,startsAt:'2024-01-03'};
  if(path.startsWith('records?'))return [
    {id:31,link:'https://my.mts-link.ru/other/10/record-new/55',eventSession:{id:99},createAt:'2024-01-03'},
    {id:30,link:'https://my.mts-link.ru/5/10/record-new/999/record-file/30',eventSession:{id:20},createAt:'2024-01-03'}
  ];
  if(path==='eventsessions/20')return {id:20,eventId:10,status:'STOP',createUserId:5,files:[{id:30,fileType:'record'}]};
  throw Error(path);
 };
 const p=f.ctx.mtsCommissionResolve_('https://my.mts-link.ru/j/5/10',[]);
 assert.equal(p.sid,'20');assert.equal(p.rid,'30');assert.ok(calls.some(p=>p.includes('&userId=5')));
 assert.ok(!calls.includes('eventsessions/999'));
});
test('HTTP 406 can recover through complete bounded archive inventory without guessing owner',()=>{
 const f=fixture(),calls=[];
 f.ctx.mtsRoomsItems_=v=>v;
 f.ctx.mtsRoomsApi_=(method,path)=>{
  calls.push(path);
  if(path==='eventsessions/10'||path==='organization/events/10'){const e=Error('Not Acceptable');e.httpCode=406;throw e;}
  if(path.startsWith('records?'))return path.includes('2024-01-01')?
    [{id:30,link:'https://events.webinar.ru/5/10/record-new/999',eventSession:{id:20},createAt:'2024-01-03'}]:[];
  if(path==='eventsessions/20')return {id:20,status:'STOP',createUserId:5};
  throw Error(path);
 };
 const period=f.ctx.mtsCommissionPeriod_('https://cloud.mail.ru/public/example/2023-2024');
 assert.equal(f.ctx.mtsCommissionResolve_('https://my.mts-link.ru/j/5/10',[],{period}).rid,'30');
 assert.equal(calls.filter(p=>p.startsWith('records?')).length,2);
 assert.ok(calls.filter(p=>p.startsWith('records?')).every(p=>!p.includes('userId')));
});
test('archive matching requires both alias and whole event number, and consistent record-file ID',()=>{
 const f=fixture(),link='https://my.mts-link.ru/j/5/10';
 for(const url of ['https://my.mts-link.ru/55/10/record-new/20','https://my.mts-link.ru/5/100/record-new/20','https://my.mts-link.ru/5/10/record-new/20/record-file/31'])
   assert.equal(f.ctx.mtsCommissionRecordLinkMatch_(link,{id:30,link:url}),false);
 assert.equal(f.ctx.mtsCommissionRecordLinkMatch_(link,{id:30,link:'https://my.mts-link.ru/5/10/record-new/20/record-file/30'}),true);
});

test('files-first uses nested file ID, exact ID lookup and never scans archive or series',()=>{
 const f=fixture(),calls=[];f.enableAttachments();
 f.ctx.mtsRoomsItems_=v=>v;
 f.ctx.mtsRoomsApi_=(method,path)=>{
  calls.push(path);
  if(path==='events/10/files')return [
    {id:700,file:{id:30,typeFile:'record',createAt:'2024-01-03',duration:3600,eventSession:{id:20}}},
    {id:701,file:{id:80,typeFile:'video',format:'mp4'}},
    {id:702,file:{id:81,typeFile:'ConvertedRecord'}},
    {id:703,isDeleted:true,file:{id:90,typeFile:'record'}}
  ];
  if(path.startsWith('records?')){
   assert.ok(path.includes('&id=30&'));assert.ok(!path.includes('&id=700&'));
   return [{id:30,link:'https://my.mts-link.ru/5/10/record-new/999',eventSession:{id:20},createAt:'2024-01-03'}];
  }
  if(path==='eventsessions/20')return {id:20,eventId:10,status:'STOP',createUserId:5};
  throw Error(path);
 };
 f.ctx.mtsArchiveSearch_=()=>{throw Error('unexpected archive scan');};
 const p=f.ctx.mtsCommissionResolve_('https://my.mts-link.ru/j/5/10',[]);
 assert.equal(p.rid,'30');assert.equal(p.sid,'20');assert.equal(calls.length,3);assert.equal(calls[0],'events/10/files');
});
test('session attachments are tried if series has no source record; missing session detail uses exact record metadata',()=>{
 const f=fixture(),calls=[];f.enableAttachments();f.ctx.mtsRoomsItems_=v=>v;
 f.ctx.mtsArchiveExpOwner_=o=>String(o.createUserId||o.createUser?.id);
 f.ctx.mtsRoomsApi_=(method,path)=>{
  calls.push(path);
  if(path==='events/10/files')return [];
  if(path==='eventsessions/10/files')return [{id:77,file:{id:30,typeFile:'record',createAt:'2024-01-03'}}];
  if(path.startsWith('records?'))return [{id:30,link:'https://my.mts-link.ru/5/10/record-new/999',eventSession:{id:10,createUser:{id:5}},createAt:'2024-01-03'}];
  const e=Error('Not Acceptable');e.httpCode=406;throw e;
 };
 const p=f.ctx.mtsCommissionResolve_('https://my.mts-link.ru/j/5/10',[]);
 assert.equal(p.sid,'10');assert.equal(p.owner.id,'5');
 assert.equal(calls[1],'eventsessions/10/files');
 assert.ok(!calls.some(x=>x.startsWith('organization/events/')));
});
test('attachment from unrelated event and multiple original records fail closed',()=>{
 const f=fixture();f.enableAttachments();f.ctx.mtsRoomsItems_=v=>v;
 const file={id:30,typeFile:'record',createAt:'2024-01-03'};
 f.ctx.mtsRoomsApi_=(method,path)=>path==='events/10/files'?[{id:70,file}]:
   [{id:30,link:'https://my.mts-link.ru/5/99/record-new/999',eventSession:{id:20}}];
 assert.throws(()=>f.ctx.mtsCommissionResolve_('https://my.mts-link.ru/j/5/10',[]),/не совпадает/);
 f.ctx.mtsRoomsApi_=()=>[{id:70,file},{id:71,file:{...file,id:31}}];
 assert.throws(()=>f.ctx.mtsCommissionResolve_('https://my.mts-link.ru/j/5/10',[]),/несколько онлайн-записей/);
});
test('404/406 empty attachments fall back, other HTTP errors never silently trigger archive',()=>{
 const f=fixture();f.enableAttachments();
 const api=f.ctx.mtsRoomsApi_;
 f.ctx.mtsRoomsApi_=(method,path)=>{
  if(path.endsWith('/files')){const e=Error('Not Acceptable');e.httpCode=406;throw e;}
  return api(method,path);
 };
 assert.equal(f.ctx.mtsCommissionResolve_('https://my.mts-link.ru/j/5/10',[]).rid,'30');
 f.ctx.mtsRoomsApi_=()=>{const e=Error('Forbidden');e.httpCode=403;throw e;};
 assert.throws(()=>f.ctx.mtsCommissionResolve_('https://my.mts-link.ru/j/5/10',[]),/Forbidden/);
});

function passFixture(reasons){
 const f=fixture(),attempts=[],resolved=[],cells=new Map();
 const rows=Array.from({length:14},(_,i)=>({row:i+2,link:'https://my.mts-link.ru/j/5/'+(100+i)}));
 for(const item of rows)cells.set(item.row,{'МТС: исходная ссылка':item.link,'ID записи':String(item.row+1000),'ID сессии':String(item.row+2000),'Статус конвертации':'Найдена, не конвертирована'});
 f.ctx.mtsRecContext_=(_sh,row)=>({row,get:k=>cells.get(row)[k]||'',set:(k,v)=>{cells.get(row)[k]=v;}});
 f.ctx.mtsArchiveExpRemote_=()=>[];
 f.ctx.mtsRoomsListAll_=()=>[];
 f.ctx.mtsCommissionResolve_=link=>{const row=rows.find(x=>x.link===link).row;resolved.push(row);return {rid:String(row+1000),sid:String(row+2000)};};
 f.ctx.mtsRecColumns_=()=>({'ID записи':1});
 f.ctx.mtsRoomsNormalize_=x=>x;
 f.ctx.mtsCommissionFill_=()=>{};
 f.ctx.mtsCommissionSubmit_=(_book,c)=>{attempts.push(c.row);const reason=reasons[c.row];return reason?{kind:'deferred',reason}:{kind:'started',id:String(c.row+3000)};};
 f.ctx.mtsArchiveMetaError_=e=>e.message;
 const sh={getLastRow:()=>15,getRange:()=>({getDisplayValues:()=>rows.map(x=>[String(x.row+1000)])})};
 return {f,rows,sh,attempts,resolved,cells};
}
test('commission submits all 14 distinct records in one pass despite explicit organization and owner quota responses',()=>{
 const x=passFixture({2:'organization',3:'busy',8:'organization'});
 const r=x.f.ctx.mtsCommissionPass_({},x.sh,x.rows,'convert');
 assert.equal(x.attempts.length,14);
 assert.equal(r.stats.started,11);assert.equal(r.stats.deferred,3);assert.equal(r.retry.length,14);
});
test('HTTP 429 stops further POSTs but keeps all deferred rows for the next pass',()=>{
 const x=passFixture({3:'rate'});
 const r=x.f.ctx.mtsCommissionPass_({},x.sh,x.rows,'convert');
 assert.deepEqual(x.attempts,[2,3]);assert.equal(r.retry.length,14);assert.equal(r.stats.deferred,13);
});
test('already identified records get first dispatch opportunity before costly unresolved links',()=>{
 const x=passFixture({});
 x.cells.get(2)['ID записи']='';x.cells.get(2)['ID сессии']='';
 x.f.ctx.mtsCommissionPass_({},x.sh,x.rows,'convert');
 assert.equal(x.attempts[0],3);assert.equal(x.attempts.at(-1),2);
});
test('manual conversion merges running selection without duplicate or changed links',()=>{
 const f=fixture();f.ctx.mtsBulkCanonicalLink_=x=>x;
 const a={row:2,link:'a'},b={row:3,link:'b'};
 assert.deepEqual(Array.from(f.ctx.mtsCommissionMergeRows_([a],[a,b])),[a,b]);
 assert.throws(()=>f.ctx.mtsCommissionMergeRows_([a],[{row:2,link:'changed'}]),/изменилась/);
 assert.throws(()=>f.ctx.mtsCommissionMergeRows_([a],[{row:3,link:'a'}]),/Повтор/);
});

test('session conversion route requires one exact source in complete date inventory and attached files',()=>{
 const f=fixture();
 const p={rid:'30',sid:'20',owner:{id:'5'},session:{id:20,status:'STOP',createUserId:5,startsAt:'2024-01-03',endsAt:'2024-01-03'},record:{createAt:'2024-01-03'}};
 f.ctx.mtsCommissionAttachmentGet_=()=>[{id:30}];
 assert.equal(f.ctx.mtsCommissionConversionRoute_(p).path,'eventsessions/20/records/conversions');
 f.ctx.mtsArchiveSearch_=()=>[{id:30,eventSession:{id:20}},{id:31,eventSession:{id:20}}];
 assert.equal(f.ctx.mtsCommissionConversionRoute_(p).path,'records/30/conversions');
 f.ctx.mtsArchiveSearch_=()=>[{id:30,eventSession:{id:20}}];
 f.ctx.mtsCommissionAttachmentGet_=()=>[];
 assert.equal(f.ctx.mtsCommissionConversionRoute_(p).path,'records/30/conversions');
 assert.throws(()=>f.ctx.mtsCommissionConversionRoute_({...p,session:{...p.session,id:21}}),/ID сессии изменился/);
});
test('one POST per attempt, no fallback on quota denial; diagnostic identifies endpoint',()=>{
 const f=fixture(),calls=[],cells={'Статус конвертации':'Найдена, не конвертирована'},props=new Map();
 const c={get:k=>cells[k]||'',set:(k,v)=>{cells[k]=v;}},book={getId:()=> 'book',getSheetByName:()=>null};
 const p={rid:'30',sid:'20',owner:{id:'5'},session:{id:20,status:'STOP',createUserId:5,startsAt:'2024-01-03',endsAt:'2024-01-03'}};
 f.ctx.PropertiesService={getScriptProperties:()=>({getProperty:k=>props.get(k),setProperty:(k,v)=>props.set(k,v)})};
 f.ctx.mtsCommissionCheck_=()=>({kind:'missing',exact:{rows:[]}});
 f.ctx.mtsArchiveExpState_=()=>null;
 f.ctx.mtsRoomsItems_=v=>v;
 f.ctx.SpreadsheetApp={flush(){}};
 f.ctx.mtsRecTimingStart_=()=>{};
 f.ctx.mtsCommissionAttachmentGet_=()=>[{id:30}];
 f.ctx.mtsRoomsApi_=(method,path)=>{if(method==='get')return [];calls.push(path);throw Error('quota');};
 f.ctx.mtsRecPostRejection_=()=>({kind:'organization'});
 f.ctx.mtsRecRejectionNote_=()=> 'МТС HTTP 403: лимит организации';
 const r=f.ctx.mtsCommissionSubmit_(book,c,p,[]);
 assert.equal(r.kind,'deferred');
 assert.deepEqual(calls,['eventsessions/20/records/conversions']);
 assert.match(cells['Комментарий'],/HTTP 403.*eventsessionID/);
 assert.equal(cells['ID конвертации'],undefined);
});
