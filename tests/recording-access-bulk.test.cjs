'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');

function makeSheet(name,head,rows=[]){
  const cells=new Map();
  const set=(r,c,v)=>cells.set(r+':'+c,v);
  head.forEach((v,i)=>set(1,i+1,v));
  rows.forEach((row,i)=>row.forEach((v,j)=>set(i+2,j+1,v)));
  const sheet={
    getName:()=>name,
    getLastRow:()=>Math.max(1,...[...cells.keys()].filter(k=>
      cells.get(k)!==''&&cells.get(k)!=null).map(k=>Number(k.split(':')[0]))),
    getLastColumn:()=>head.length,
    getMaxRows:()=>1000,
    getRange:(row,col=1,n=1,w=1)=>{
      const range={
        getDisplayValues:()=>Array.from({length:n},(_,i)=>
          Array.from({length:w},(_,j)=>
            String(cells.get((row+i)+':'+(col+j))??''))),
        setValues:data=>{
          assert.equal(data.length,n);
          data.forEach((v,i)=>v.forEach((x,j)=>set(row+i,col+j,x)));
          return range;
        },
        setValue:v=>{set(row,col,v);return range;},
        setFontWeight:()=>range
      };
      return range;
    },
    setFrozenRows:()=>{},insertRowsAfter:()=>{},
    get cells(){return cells;}
  };
  return sheet;
}
const headers=['ID записи','ID сессии','Дата записи'];
function fixture(options={}){
 const bookSheets=new Map();
 const recordRows=options.recordRows||[
   ['1001','7001','2026-11-23 09:12:34'],
   ['1002','7001','2026-11-24 10:12:34']
 ];
 const recordings=makeSheet('МТС Записи',headers,recordRows);
 bookSheets.set(recordings.getName(),recordings);
 const book={
  getSheetByName:n=>bookSheets.get(n)||null,
  insertSheet:n=>{
    const names=['Объект','ID сессии','ID записи','Дисциплина','Аккаунт',
      'Состояние','Когда','Результат'];
    const sh=makeSheet(n,names);
    bookSheets.set(n,sh);
    return sh;
  }
 };
 const props=new Map(),api=[],audit=[],alerts=[],triggers=[],log=[];
 let lock=0,owner='101',selected=null,remoteRecordSession='7001';
 const link='https://my.mts-link.ru/organization/room7001';
 const masterState={sessionId:'7001',ownerId:'101',eventId:'999',link};
 const master=new Map([['7001',{sessionId:'7001',ownerId:'101',
   title:'Программирование',account:'room@example.edu',eventId:'999',
   row:2,link}]]);
 const remoteMeetings=[{id:7001,createdByUser:{id:101}}];
 const ui={
   ButtonSet:{OK:'OK',OK_CANCEL:'OK_CANCEL',YES_NO:'YES_NO'},
   Button:{YES:'YES',OK:'OK'},
   alert:(...a)=>{alerts.push(a);return options.declineAlert?'NO':'YES';},
   prompt:()=>({getSelectedButton:()=>options.cancelPrompt?'CANCEL':'OK',
     getResponseText:()=>options.badPhrase?'НЕ ПОДТВЕРЖДАЮ':'ПРИМЕНИТЬ'})
 };
 const sandbox={
   MTS_REC:{sheetName:'МТС Записи'},
   mtsRoomsNormalize_:v=>String(v||'').trim().toLowerCase(),
   mtsAutoIndex_:()=>master,
   mtsAutoMaster_:()=>({
     getRange:(row,col)=>{
       assert.equal(row,2);assert.equal(col,5);
       return {getDisplayValue:()=>link,getNote:()=>JSON.stringify(masterState)};
     }
   }),
   mtsRoomsHeaderMap_:()=>({'ссылка':[5]}),
   mtsRoomsReadState_:cell=>JSON.parse(cell.getNote()),
   mtsRecColumns_:sh=>{
     const h=sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0];
     return Object.fromEntries(h.map((v,i)=>[v.toLowerCase(),i+1]));
   },
   mtsRoomsListAll_:path=>{
     assert.equal(path,'eventsessions/endless');
     assert.equal(lock,1);
     return remoteMeetings;
   },
   mtsRoomsApi_:(method,route,payload)=>{
     assert.equal(lock,1,'each MTS action must hold ScriptLock');
     api.push({method,route,payload});
     if(method==='get'){
       assert.match(route,/^records\?from=/);
       const match=/&id=(\d+)&/.exec(route);
       const id=match?.[1];
       if(!id)return {items:[]};
       const goodRecord=recordRows.find(r=>r[0]===id);
       return {items:goodRecord?[{
         id:Number(id),
         eventSession:{id:Number(remoteRecordSession)},isDeleted:false
       }]:[]};
     }
     assert.equal(method,'put');
     if(options.putFails&&api.filter(x=>x.method==='put').length>=options.putFails){
       const e=Error('Forbidden');e.httpCode=403;throw e;
     }
     return {};
   },
   mtsRoomsItems_:resp=>resp.items,
   mtsAuditWrite_:(...args)=>audit.push(args),
   mtsRoomsError_:err=>{throw err;},
   LockService:{getScriptLock:()=>({
     tryLock:()=>{assert.equal(lock,0,'no nested lock');lock++;return true;},
     releaseLock:()=>{assert.equal(lock,1);lock--;}
   })},
   Utilities:{
     getUuid:()=> 'example-uuid',
     computeDigest:(_type,text)=>Array.from(Buffer.from(text,'utf8')),
     base64EncodeWebSafe:x=>Buffer.from(x).toString('base64url'),
     DigestAlgorithm:{SHA_256:'SHA_256'},
     formatDate:()=> '02.12.2026 13:15:00'
   },
   ScriptApp:{
     getProjectTriggers:()=>triggers.slice(),
     newTrigger:name=>({
       timeBased:()=>({
         everyMinutes:n=>({
           create:()=>{assert.equal(n,5);const t={
             getHandlerFunction:()=>name};
             triggers.push(t);return t;}
         })
       })
     }),
     deleteTrigger:t=>{
       const i=triggers.indexOf(t);
       if(i>=0)triggers.splice(i,1);
     }
   },
   PropertiesService:{getScriptProperties:()=>({
     getProperty:n=>props.get(n)||'',
     setProperty:(n,v)=>props.set(n,String(v))
   })},
   SpreadsheetApp:{
     getActiveSpreadsheet:()=>book,
     setActiveSheet:sh=>{selected=sh;},
     getUi:()=>ui,
     flush:()=>{}
   },
   Logger:{log:x=>log.push(x)}
 };
 const ctx=vm.createContext(sandbox);
 vm.runInContext(fs.readFileSync(path.resolve(
   __dirname,'../src/RecordingAccessBulk.js'),'utf8'),ctx);
 return {ctx,book,props,api,audit,alerts,log,master,remoteMeetings,
   recordings,recordRows,triggers,masterState,get active(){return selected;},
   get locked(){return lock;},
   setRecordSession:id=>{remoteRecordSession=id;}
 };
}

test('planning is read-only, scoped to verified managed sessions and exact records',()=>{
 const f=fixture();
 const preview=f.ctx.mtsRecAccessPrepareFromMenu();
 assert.equal(preview.sessions,1);
 assert.equal(preview.recordings,2);
 assert.equal(preview.total,3);
 assert.equal(f.api.length,0,'preview may fetch inventory, but not PUT');
 assert.equal(f.triggers.length,0,'no automated changes until approved');
 assert.equal(f.locked,0);
 const sh=f.book.getSheetByName('МТС Доступ к записям');
 assert.equal(sh.getRange(2,1,3,3).getDisplayValues().map(x=>x.join(',')).
   join(';'),'Встреча,7001,;Запись,7001,1001;Запись,7001,1002');
 const previewAgain=()=>f.ctx.mtsRecAccessPrepareFromMenu();
 assert.throws(previewAgain,/незаконченный план/);
});
test('explicit phrase approval sends session and record PUT using memberships, not public all',()=>{
 const f=fixture();
 f.ctx.mtsRecAccessPrepareFromMenu();
 const outcome=f.ctx.mtsRecAccessApproveFromMenu();
 assert.equal(outcome.applied,3);
 assert.equal(outcome.remaining,0);
 assert.equal(f.triggers.length,0,'trigger removed after full completion');
 assert.equal(f.locked,0);
 const updates=f.api.filter(x=>x.method==='put');
 assert.equal(updates.length,3);
 assert.deepEqual(updates.map(x=>x.route),[
   'eventsessions/7001/records','records/1001','records/1002']);
 for(const put of updates){
   assert.equal(put.payload.isViewable,'true');
   assert.equal(put.payload.viewAccess,'memberships');
   assert.equal(Object.keys(put.payload).length,2,'never clear a password');
 }
 assert.ok(f.api.some(x=>x.method==='get'&&x.route.includes('&id=1001&')));
 assert.equal(f.audit.length,3);
 const sheet=f.book.getSheetByName('МТС Доступ к записям');
 assert.ok(sheet.getRange(2,6,3,1).getDisplayValues()
   .every(x=>x[0]==='Применено'));
 assert.equal(f.ctx.mtsRecAccessStatusFromMenu().applied,3);
});
test('wrong phrase or decline causes zero requests and no trigger',()=>{
 const f=fixture({badPhrase:true});
 f.ctx.mtsRecAccessPrepareFromMenu();
 assert.throws(()=>f.ctx.mtsRecAccessApproveFromMenu(),/Подтверждение не совпало/);
 assert.equal(f.api.length,0);
 assert.equal(f.triggers.length,0);
 const canceled=fixture({cancelPrompt:true});
 canceled.ctx.mtsRecAccessPrepareFromMenu();
 assert.equal(canceled.ctx.mtsRecAccessApproveFromMenu().canceled,true);
 assert.equal(canceled.api.length,0);
});
test('verified owner mismatch blocks planning before any MTS mutation',()=>{
 const f=fixture();
 f.remoteMeetings[0].createdByUser.id=102;
 assert.throws(()=>f.ctx.mtsRecAccessPrepareFromMenu(),/владелец не совпадает/);
 assert.equal(f.api.length,0);
 assert.equal(f.book.getSheetByName('МТС Доступ к записям'),null);
});
test('a different record session blocks just that record, not another record',()=>{
 const f=fixture();
 f.ctx.mtsRecAccessPrepareFromMenu();
 f.setRecordSession('7002');
 const report=f.ctx.mtsRecAccessApproveFromMenu();
 assert.equal(report.applied,1,'session policy was applied');
 assert.equal(report.failed,2);
 assert.equal(f.api.filter(x=>x.method==='put').length,1);
 assert.equal(f.book.getSheetByName('МТС Доступ к записям')
   .getRange(3,6,1,1).getDisplayValues()[0][0],'Ошибка — проверить вручную');
});
test('a failed MTS PUT never automatically retries, is written ahead and stops on 403',()=>{
 const f=fixture({putFails:1});
 f.ctx.mtsRecAccessPrepareFromMenu();
 const report=f.ctx.mtsRecAccessApproveFromMenu();
 assert.equal(report.failed,1);
 assert.equal(report.stopped,true);
 assert.equal(f.api.filter(x=>x.method==='put').length,1);
 assert.equal(f.triggers.length,0);
 const sh=f.book.getSheetByName('МТС Доступ к записям');
 assert.equal(sh.getRange(2,6).getDisplayValues()[0][0],'Ошибка — проверить вручную');
 assert.equal(f.ctx.mtsRecAccessContinue().skipped,true);
 assert.equal(f.api.filter(x=>x.method==='put').length,1);
});
test('cancel remaining plan leaves completed actions unchanged and records audit',()=>{
 const f=fixture();
 f.ctx.mtsRecAccessPrepareFromMenu();
 const stopped=f.ctx.mtsRecAccessStopFromMenu();
 assert.equal(stopped.stopped,3);
 const sh=f.book.getSheetByName('МТС Доступ к записям');
 assert.ok(sh.getRange(2,6,3,1).getDisplayValues().every(x=>x[0]==='Отменено'));
 assert.equal(f.api.length,0);
 f.ctx.mtsRecAccessPrepareFromMenu();
 assert.equal(f.api.length,0);
});
test('editing immutable plan IDs or titles prevents any changes to MTS',()=>{
 const f=fixture();f.ctx.mtsRecAccessPrepareFromMenu();
 const sh=f.book.getSheetByName('МТС Доступ к записям');
 sh.getRange(2,2).setValue('7002');
 assert.throws(()=>f.ctx.mtsRecAccessApproveFromMenu(),/Состав подготовленного плана изменён/);
 assert.equal(f.api.length,0);
});
test('existing user sheet with same name is never overwritten',()=>{
 const f=fixture();
 const custom=f.book.insertSheet('МТС Доступ к записям');
 custom.getRange(1,1).setValue('User-owned information');
 assert.throws(()=>f.ctx.mtsRecAccessPrepareFromMenu(),/занят другими данными/);
 assert.equal(custom.getRange(1,1).getDisplayValues()[0][0],'User-owned information');
});
test('duplicate recording IDs or ambiguous source prevent planning',()=>{
 const f=fixture({recordRows:[['1001','7001','2026-11-23'],['1001','7001','2026-11-23']]});
 assert.throws(()=>f.ctx.mtsRecAccessPrepareFromMenu(),/дублируется/);
 assert.equal(f.api.length,0);
});


test('a large approved plan resumes automatically in bounded chunks and removes trigger on finish',()=>{
 const rows=Array.from({length:11},(_,i)=>
   [String(3001+i),'7001','2026-11-23 10:00:00']);
 const f=fixture({recordRows:rows});
 const preview=f.ctx.mtsRecAccessPrepareFromMenu();
 assert.equal(preview.total,12);
 const first=f.ctx.mtsRecAccessApproveFromMenu();
 assert.equal(first.applied,8);
 assert.equal(first.remaining,4);
 assert.equal(f.triggers.length,1);
 const second=f.ctx.mtsRecAccessContinue();
 assert.equal(second.applied,4);
 assert.equal(second.remaining,0);
 assert.equal(f.triggers.length,0);
 assert.equal(f.api.filter(x=>x.method==='put').length,12);
 assert.equal(f.audit.length,12);
 assert.equal(f.locked,0);
});

test('other organization sessions outside the connector are never put on the plan',()=>{
 const f=fixture();
 f.remoteMeetings.push({id:9008,createdByUser:{id:101}});
 f.ctx.mtsRecAccessPrepareFromMenu();
 const result=f.ctx.mtsRecAccessApproveFromMenu();
 assert.equal(result.applied,3);
 assert.ok(f.api.every(x=>!x.route.includes('9008')));
});

test('source owner changes after plan creation are blocked before modifying rights',()=>{
 const f=fixture();
 f.ctx.mtsRecAccessPrepareFromMenu();
 f.remoteMeetings[0].createdByUser.id=4321;
 const result=f.ctx.mtsRecAccessApproveFromMenu();
 assert.equal(result.applied,0);
 assert.equal(result.failed,3);
 assert.equal(f.api.length,0,'no GET or PUT when source session changed owner');
 const sh=f.book.getSheetByName('МТС Доступ к записям');
 assert.equal(sh.getRange(2,6).getDisplayValues()[0][0],
   'Ошибка — проверить вручную');
});


test('mismatched meeting link-state note prevents all rights changes',()=>{
 const f=fixture();
 f.masterState.link='https://my.mts-link.ru/other-room';
 assert.throws(()=>f.ctx.mtsRecAccessPrepareFromMenu(),/ссылка не совпадает/);
 assert.equal(f.api.length,0);
});


test('after 403 operator may resume only untouched pending PUTs, not failed ones',()=>{
 const opts={putFails:2};
 const f=fixture(opts);
 f.ctx.mtsRecAccessPrepareFromMenu();
 const first=f.ctx.mtsRecAccessApproveFromMenu();
 assert.equal(first.applied,1);
 assert.equal(first.failed,1);
 assert.equal(first.remaining,1);
 assert.equal(first.stopped,true);
 assert.equal(f.triggers.length,0);
 opts.putFails=0; // operator repaired credentials after failure
 const resume=f.ctx.mtsRecAccessResumeFromMenu();
 assert.equal(resume.applied,1);
 assert.equal(resume.remaining,0);
 const puts=f.api.filter(x=>x.method==='put');
 assert.deepEqual(puts.map(x=>x.route),[
   'eventsessions/7001/records','records/1001','records/1002']);
 assert.equal(f.triggers.length,0);
 assert.equal(f.locked,0);
 assert.equal(f.ctx.mtsRecAccessStatusFromMenu().blocked,1);
});

test('resume requires a previously approved plan; it cannot bypass first approval',()=>{
 const f=fixture();
 f.ctx.mtsRecAccessPrepareFromMenu();
 assert.throws(()=>f.ctx.mtsRecAccessResumeFromMenu(),/не был одобрен/);
 assert.equal(f.api.length,0);
});
