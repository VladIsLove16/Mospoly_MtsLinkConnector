'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs'),vm=require('node:vm'),path=require('node:path');
const src=fs.readFileSync(path.join(__dirname,'../src/ArchiveExperiment.js'),'utf8');
test('archive transfer requires one non-recurring session and unambiguous owner',()=>{
 const ctx=vm.createContext({});vm.runInContext(src,ctx);
 assert.equal(ctx.mtsArchiveExpOwner_({createUserId:42,createUser:{id:42}}),'42');
 assert.throws(()=>ctx.mtsArchiveExpOwner_({createUserId:42,createUser:{id:43}}));
 ctx.mtsArchiveExpSingle_({rule:'FREQ=DAILY;COUNT=1',eventSessions:[{id:2}]},'2');
 for(const e of [{rule:'FREQ=DAILY',eventSessions:[2]},{rule:'FREQ=DAILY;COUNT=1',eventSessions:[2,3]},{rule:'FREQ=DAILY;COUNT=1',eventSessions:[3]}])
   assert.throws(()=>ctx.mtsArchiveExpSingle_(e,'2'));
});
test('archive preflight resolves event through exact session schedule and rejects live/permanent/main rows',()=>{
 let status='STOP',permanent=[],master=new Map(),eventOwner=42;
 const calls=[],v={'ID записи':'3','ID сессии':'2','ID мероприятия':'','Дата записи':'2025-10-27'};
 const sel={sid:'2',rid:'3',c:{get:n=>v[n]||''},book:{getSheetByName:()=>null}};
 const ctx=vm.createContext({
  MTS_REC:{sheetName:'main'},
  mtsRoomsApi_:(method,route)=>{calls.push([method,route]);if(route==='eventsessions/2')return {id:2,status,startsAt:'2025-10-27T09:00:00+03:00',createUserId:42};
   if(route==='organization/events/1')return {id:1,rule:'FREQ=DAILY;COUNT=1',createUserId:eventOwner,eventSessions:[{id:2,status:'STOP'}]};
   return [{id:3,eventSession:{id:2,createUser:{id:42}}}];},
  mtsRoomsItems_:x=>x,
  mtsRoomsListAll_:route=>route==='eventsessions/endless'?permanent:route==='organization/members'?[{id:42,email:'a@b.c'}]:[{id:1,eventSessions:[2]}],
  mtsAutoIndex_:()=>master,mtsArchiveOwner_:(members,id)=>({id,email:'a@b.c'})});
 vm.runInContext(src,ctx);
 assert.equal(ctx.mtsArchiveExpDetails_(sel).eventId,'1');
 assert.ok(calls.every(x=>x[0]==='get'));
 status='ACTIVE';assert.throws(()=>ctx.mtsArchiveExpDetails_(sel),/STOP/);status='STOP';
 permanent=[{id:2}];assert.throws(()=>ctx.mtsArchiveExpDetails_(sel),/постоянная/);permanent=[];
 master=new Map([['2',{sessionId:'2',eventId:'1'}]]);assert.throws(()=>ctx.mtsArchiveExpDetails_(sel),/основным/);master=new Map();
 eventOwner=43;assert.throws(()=>ctx.mtsArchiveExpDetails_(sel),/владельца/);
});
test('conversion identity and unresolved active session fail closed',()=>{
 const ctx=vm.createContext({});vm.runInContext(src,ctx);
 const sel={rid:'3',sid:'2',c:{get:()=>''}};
 assert.throws(()=>ctx.mtsArchiveExpExact_([{id:9,recordFile:{id:3,eventSession:{id:8}}}],sel),/принадлежность/);
 assert.throws(()=>ctx.mtsArchiveExpNoActiveSession_([{state:'waiting',recordFile:{eventSession:{id:2}}}],sel),/незавершённая/);
 assert.equal(ctx.mtsArchiveExpExact_([{id:9,state:'completed',recordFile:{id:3,eventSession:{id:2}}}],sel).length,1);
});
