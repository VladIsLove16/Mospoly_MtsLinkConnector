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
 const lockWaits=[];
 const link='https://my.mts-link.ru/organization/room7001';
 const masterState={sessionId:'7001',ownerId:'101',eventId:'999',link};
 const master=new Map([['7001',{sessionId:'7001',ownerId:'101',
   title:'Программирование',account:'room@example.edu',eventId:'999',
   row:2,link}]]);
 const remoteMeetings=[{id:7001,createdByUser:{id:101}}];
 const cells=new Map([[2,{link,state:masterState}]]);
 function addMeeting(id,teacher=''){
   const sessionId=String(id),row=master.size+2;
   const link='https://my.mts-link.ru/organization/room'+sessionId;
   const state={sessionId,ownerId:'101',eventId:'999',link};
   cells.set(row,{link,state});
   master.set(sessionId,{...state,row,title:'Дисциплина '+id,
     account:'room@example.edu',teacher});
   remoteMeetings.push({id:Number(id),createdByUser:{id:101}});
   return state;
 }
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
       assert.equal(col,5);
       const cell=cells.get(row);assert.ok(cell);
       return {getDisplayValue:()=>cell.link,getNote:()=>JSON.stringify(cell.state)};
     }
   }),
   mtsRoomsHeaderMap_:()=>({'ссылка':[5]}),
   mtsRoomsReadState_:cell=>{const state=JSON.parse(cell.getNote());if(state.broken)throw Error('Повреждено примечание');return state;},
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
       const session=/^eventsessions\/(\d+)$/.exec(route);
       if(session){
         if(options.presenceError){const e=Error('read failed');e.httpCode=options.presenceError;throw e;}
         return {id:Number(session[1]),createUserId:101,startsAt:'2026-01-01',
           files:options.missingFiles?undefined:options.emptyFiles?[]:[{id:10001,fileType:'record'}]};
       }
       if(options.emptyFiles&&/^records\?from=/.test(route)&&!route.includes('&id='))return options.ownerRecords||[];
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
   mtsRoomsItems_:resp=>Array.isArray(resp)?resp:resp.items,
   mtsAuditWrite_:(...args)=>audit.push(args),
   mtsRoomsError_:err=>{throw err;},
   LockService:{getScriptLock:()=>({
     tryLock:ms=>{assert.equal(lock,0,'no nested lock');lockWaits.push(ms);
       if(options.busyApproval&&ms===30000)return false;
       lock++;return true;},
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
   recordings,recordRows,triggers,masterState,addMeeting,lockWaits,get active(){return selected;},
   get locked(){return lock;},
   setRecordSession:id=>{remoteRecordSession=id;}
 };
}

test('planning is read-only and contains one row per managed session',()=>{
 const f=fixture();
 const preview=f.ctx.mtsRecAccessPrepareFromMenu();
 assert.equal(preview.sessions,1);
 assert.equal(preview.recordings,0);
 assert.equal(preview.total,1);
 assert.equal(f.api.length,0);
 assert.equal(f.triggers.length,0);
 assert.equal(f.locked,0);
 const sh=f.book.getSheetByName('МТС Доступ к записям');
 assert.equal(sh.getRange(2,1,1,3).getDisplayValues()[0].join(','),'Встреча,7001,');
 assert.throws(()=>f.ctx.mtsRecAccessPrepareFromMenu(),/незаконченный план/);
});
test('approval sends only session PUT using memberships, not public all',()=>{
 const f=fixture();
 f.ctx.mtsRecAccessPrepareFromMenu();
 const outcome=f.ctx.mtsRecAccessApproveFromMenu();
 assert.equal(outcome.applied,1);
 assert.equal(outcome.remaining,0);
 assert.equal(f.triggers.length,0);
 assert.equal(f.locked,0);
 assert.deepEqual(f.api.filter(x=>x.method==='put').map(x=>x.route),['eventsessions/7001/records']);
 const put=f.api.find(x=>x.method==='put');
 assert.equal(put.method,'put');
 assert.equal(put.payload.isViewable,'true');
 assert.equal(put.payload.viewAccess,'memberships');
 assert.equal(Object.keys(put.payload).length,2);
 assert.equal(f.audit.length,1);
 assert.equal(f.ctx.mtsRecAccessStatusFromMenu().applied,1);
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
test('owner mismatch excludes just the affected session',()=>{
 const f=fixture();
 f.addMeeting(7002);
 f.remoteMeetings[0].createdByUser.id=102;
 const preview=f.ctx.mtsRecAccessPrepareFromMenu();
 assert.equal(preview.excluded,1);
 assert.equal(preview.pending,1);
 assert.equal(f.api.length,0);
 const report=f.ctx.mtsRecAccessApproveFromMenu();
 assert.equal(report.applied,1);
 assert.deepEqual(f.api.filter(x=>x.method==='put').map(x=>x.route),['eventsessions/7002/records']);
});
test('recording rows are irrelevant and missing teacher does not prevent access update',()=>{
 const f=fixture({recordRows:[['bad','bad','bad']]});
 f.addMeeting(7002,'');
 f.setRecordSession('9999');
 const preview=f.ctx.mtsRecAccessPrepareFromMenu();
 assert.equal(preview.pending,2);
 const report=f.ctx.mtsRecAccessApproveFromMenu();
 assert.equal(report.applied,2);
 assert.deepEqual(f.api.filter(x=>x.method==='put').map(x=>x.route),['eventsessions/7001/records','eventsessions/7002/records']);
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
 assert.equal(stopped.stopped,1);
 const sh=f.book.getSheetByName('МТС Доступ к записям');
 assert.ok(sh.getRange(2,6,1,1).getDisplayValues().every(x=>x[0]==='Отменено'));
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
test('duplicate recording IDs do not affect planning',()=>{
 const f=fixture({recordRows:[['1001','7001','2026-11-23'],['1001','7001','2026-11-23']]});
 const preview=f.ctx.mtsRecAccessPrepareFromMenu();
 assert.equal(preview.pending,1);
 assert.equal(f.api.length,0);
});


test('a large approved plan resumes automatically in bounded chunks and removes trigger on finish',()=>{
 const f=fixture();
 for(let id=7002;id<=7012;id++)f.addMeeting(id);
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
 assert.equal(result.applied,1);
 assert.ok(f.api.every(x=>!x.route.includes('9008')));
});

test('source owner changes after plan creation are blocked before modifying rights',()=>{
 const f=fixture();
 f.ctx.mtsRecAccessPrepareFromMenu();
 f.remoteMeetings[0].createdByUser.id=4321;
 const result=f.ctx.mtsRecAccessApproveFromMenu();
 assert.equal(result.applied,0);
 assert.equal(result.failed,1);
 assert.equal(f.api.length,0,'no GET or PUT when source session changed owner');
 const sh=f.book.getSheetByName('МТС Доступ к записям');
 assert.equal(sh.getRange(2,6).getDisplayValues()[0][0],
   'Ошибка — проверить вручную');
});


test('mismatched meeting link-state note excludes only affected meeting',()=>{
 const f=fixture();
 f.addMeeting(7002);
 f.masterState.link='https://my.mts-link.ru/other-room';
 const preview=f.ctx.mtsRecAccessPrepareFromMenu();
 assert.equal(preview.excluded,1);
 assert.equal(preview.pending,1);
 assert.equal(f.api.length,0);
 const report=f.ctx.mtsRecAccessApproveFromMenu();
 assert.equal(report.applied,1);
 assert.deepEqual(f.api.filter(x=>x.method==='put').map(x=>x.route),['eventsessions/7002/records']);
});


test('after 403 operator may resume only untouched pending PUTs, not failed ones',()=>{
 const opts={putFails:2};
 const f=fixture(opts);
 f.addMeeting(7002);f.addMeeting(7003);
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
   'eventsessions/7001/records','eventsessions/7002/records','eventsessions/7003/records']);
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

test('ambiguous remote ID excludes just that session',()=>{
 const f=fixture();f.addMeeting(7002);
 f.remoteMeetings.push({id:7001,createdByUser:{id:101}});
 const p=f.ctx.mtsRecAccessPrepareFromMenu();
 assert.equal(p.excluded,1);
 assert.equal(f.ctx.mtsRecAccessApproveFromMenu().applied,1);
 assert.deepEqual(f.api.filter(x=>x.method==='put').map(x=>x.route),['eventsessions/7002/records']);
});
test('legacy plan cannot send recording PUT even from an already approved trigger',()=>{
 const f=fixture();
 f.ctx.mtsRecAccessPrepareFromMenu();
 const sh=f.book.getSheetByName('МТС Доступ к записям');
 sh.getRange(3,1,1,8).setValues([['Запись','7001','1001','Программирование',
   'room@example.edu','Ожидает','','']]);
 const key='MTS_RECORD_ACCESS_PLAN_V1',state=JSON.parse(f.props.get(key));
 state.signature=f.ctx.mtsRecAccessSignature_(f.ctx.mtsRecAccessPlanRows_(sh));
 f.props.set(key,JSON.stringify(state));
 assert.throws(()=>f.ctx.mtsRecAccessApproveFromMenu(),/Устаревший план/);
 state.approved=true;state.approvedAt='old';
 f.props.set(key,JSON.stringify(state));
 assert.equal(f.ctx.mtsRecAccessContinue().stopped,true);
 assert.equal(f.api.length,0);
 assert.equal(sh.getRange(3,6).getDisplayValues()[0][0],'Ожидает');
 assert.equal(f.ctx.mtsRecAccessStopFromMenu().stopped,2);
 assert.equal(f.ctx.mtsRecAccessPrepareFromMenu().recordings,0);
});

test('specific owner mismatch and teaching context are exposed to the monitor',()=>{
 const f=fixture();f.master.get('7001').teacher='Иванов И.И.';
 f.remoteMeetings[0].createdByUser.id=4321;
 f.ctx.mtsRecAccessPrepareFromMenu();
 const rows=f.ctx.mtsRecAccessMonitorRows_(f.book);
 assert.equal(rows.length,1);
 assert.equal(rows[0].ref,'ID сессии 7001');
 assert.match(rows[0].detail,/фактический ID 4321/);
 assert.match(rows[0].detail,/строка основного листа 2/);
 assert.match(rows[0].detail,/Иванов И.И./);
 assert.equal(f.api.length,0);
});
test('missing session and missing remote owner are distinguished',()=>{
 const f=fixture();f.addMeeting(7002);
 f.remoteMeetings.shift();delete f.remoteMeetings[0].createdByUser;
 f.ctx.mtsRecAccessPrepareFromMenu();
 const rows=f.ctx.mtsRecAccessMonitorRows_(f.book);
 assert.equal(rows.length,2);
 assert.match(rows[0].detail,/Сессия не найдена/);
 assert.match(rows[1].detail,/не вернул ID владельца/);
});
test('a throwing state reader excludes only that meeting',()=>{
 const f=fixture();f.addMeeting(7002);f.masterState.broken=true;
 const p=f.ctx.mtsRecAccessPrepareFromMenu();
 assert.equal(p.excluded,1);assert.equal(p.pending,1);
 assert.match(f.ctx.mtsRecAccessMonitorRows_(f.book)[0].detail,/Повреждено примечание/);
 assert.equal(f.ctx.mtsRecAccessApproveFromMenu().applied,1);
 assert.deepEqual(f.api.filter(x=>x.method==='put').map(x=>x.route),['eventsessions/7002/records']);
});
test('monitor shows failed PUT and aggregate accepted-but-unverified rights',()=>{
 const f=fixture({putFails:2});f.addMeeting(7002);
 f.ctx.mtsRecAccessPrepareFromMenu();f.ctx.mtsRecAccessApproveFromMenu();
 const rows=f.ctx.mtsRecAccessMonitorRows_(f.book);
 assert.equal(rows.length,2);assert.equal(rows[0].ref,'ID сессии 7002');
 assert.match(rows[0].detail,/Forbidden/);
 assert.match(rows[1].status,/права не проверены/);
});

test('approval waits for the shared script lock and a timeout cannot approve or send PUT',()=>{
 const f=fixture({busyApproval:true});
 f.ctx.mtsRecAccessPrepareFromMenu();
 assert.throws(()=>f.ctx.mtsRecAccessApproveFromMenu(),/Подтверждение не применено, права не изменены/);
 assert.ok(f.lockWaits.includes(30000));
 assert.equal(f.ctx.mtsRecAccessPlanState_().approved,false);
 assert.equal(f.api.filter(x=>x.method==='put').length,0);
 assert.equal(f.triggers.length,0);
 assert.equal(f.locked,0);
});

test('after pending rows are exhausted, the same menu explicitly retries only blocked rows',()=>{
 const opts={putFails:2};const f=fixture(opts);
 f.addMeeting(7002);f.addMeeting(7003);
 f.ctx.mtsRecAccessPrepareFromMenu();
 f.ctx.mtsRecAccessApproveFromMenu();
 opts.putFails=0;
 f.ctx.mtsRecAccessResumeFromMenu(); // untouched 7003
 assert.equal(f.ctx.mtsRecAccessStatusFromMenu().blocked,1);
 const result=f.ctx.mtsRecAccessResumeFromMenu();
 assert.equal(result.applied,1);assert.equal(result.remaining,0);
 assert.deepEqual(f.api.filter(x=>x.method==='put').map(x=>x.route),['eventsessions/7001/records','eventsessions/7002/records','eventsessions/7003/records','eventsessions/7002/records']);
 assert.equal(f.ctx.mtsRecAccessStatusFromMenu().blocked,0);
 assert.equal(f.triggers.length,0);
 assert.ok(f.audit.some(x=>x[3]==='повтор подтверждён'));
});
test('retry does not reset unknown write-ahead results or applied rows',()=>{
 const opts={putFails:2};const f=fixture(opts);
 f.addMeeting(7002);f.addMeeting(7003);
 f.ctx.mtsRecAccessPrepareFromMenu();f.ctx.mtsRecAccessApproveFromMenu();
 const sh=f.book.getSheetByName('МТС Доступ к записям');
 sh.getRange(4,6).setValue('Отправлено — проверить');
 opts.putFails=0;
 const r=f.ctx.mtsRecAccessResumeFromMenu();assert.equal(r.applied,1);
 assert.deepEqual(f.api.filter(x=>x.method==='put').map(x=>x.route),['eventsessions/7001/records','eventsessions/7002/records','eventsessions/7002/records']);
 assert.equal(f.ctx.mtsRecAccessStatusFromMenu().sent,1);
 assert.equal(f.ctx.mtsRecAccessResumeFromMenu().skipped,true);
});
test('declining retry sends no request; changed owner still blocks the reattempt',()=>{
 const opts={putFails:1};const f=fixture(opts);
 f.ctx.mtsRecAccessPrepareFromMenu();f.ctx.mtsRecAccessApproveFromMenu();
 opts.putFails=0;opts.declineAlert=true;
 assert.equal(f.ctx.mtsRecAccessResumeFromMenu().canceled,true);
 assert.equal(f.api.filter(x=>x.method==='put').length,1);opts.declineAlert=false;
 f.remoteMeetings[0].createdByUser.id=4321;
 const r=f.ctx.mtsRecAccessResumeFromMenu();assert.equal(r.failed,1);
 assert.equal(f.api.filter(x=>x.method==='put').length,1);
});

test('confirmed no files and complete owner inventory skip PUT without reporting error',()=>{
 const f=fixture({emptyFiles:true});f.ctx.mtsRecAccessPrepareFromMenu();
 const r=f.ctx.mtsRecAccessApproveFromMenu();
 assert.equal(r.empty,1);assert.equal(r.failed,0);assert.equal(r.remaining,0);
 assert.equal(f.api.filter(x=>x.method==='put').length,0);
 assert.equal(f.ctx.mtsRecAccessStatusFromMenu().empty,1);
});
test('owner records are positive evidence even if permanent session files are empty',()=>{
 const f=fixture({emptyFiles:true,ownerRecords:[{id:1001,eventSession:{id:7001}}]});
 f.ctx.mtsRecAccessPrepareFromMenu();assert.equal(f.ctx.mtsRecAccessApproveFromMenu().applied,1);
 assert.equal(f.api.filter(x=>x.method==='put').length,1);
});
test('missing files, unbound records or GET errors never become no-record status',()=>{
 for(const opts of [{missingFiles:true},{emptyFiles:true,ownerRecords:[{id:1001}]},{presenceError:404}]){
   const f=fixture(opts);f.ctx.mtsRecAccessPrepareFromMenu();const r=f.ctx.mtsRecAccessApproveFromMenu();
   assert.equal(r.failed,1);assert.equal(r.empty,0);assert.equal(f.api.filter(x=>x.method==='put').length,0);
 }
});
test('no-record row can be checked again after recording appears',()=>{
 const opts={emptyFiles:true};const f=fixture(opts);
 f.ctx.mtsRecAccessPrepareFromMenu();assert.equal(f.ctx.mtsRecAccessApproveFromMenu().empty,1);
 opts.emptyFiles=false;
 assert.equal(f.ctx.mtsRecAccessResumeFromMenu().applied,1);
});

test('accepted PUT is not represented as verified access',()=>{
 const f=fixture();f.ctx.mtsRecAccessPrepareFromMenu();f.ctx.mtsRecAccessApproveFromMenu();
 const sh=f.book.getSheetByName('МТС Доступ к записям');
 assert.match(sh.getRange(2,6).getDisplayValues()[0][0],/права не проверены/);
 sh.getRange(2,6).setValue('Применено');
 assert.equal(f.ctx.mtsRecAccessStatusFromMenu().applied,1);
 assert.match(f.ctx.mtsRecAccessMonitorRows_(f.book)[0].detail,/не подтверждает viewAccess/);
});
