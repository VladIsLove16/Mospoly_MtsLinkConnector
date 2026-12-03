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

test('archive conversion supports recurring and permanent meetings without invoking transfer preflight',()=>{
 const values={'ID записи':'3','ID сессии':'2','ID мероприятия':'1','Дата записи':'2025-10-27','Тип встречи':'Постоянная'};
 const calls=[],writes=[];
 const sel={sid:'2',rid:'3',bookId:'book',c:{get:n=>values[n]||'',set:(n,v)=>{writes.push(n);values[n]=v;}},book:{getSheetByName:()=>null}};
 const ctx=vm.createContext({
   MTS_REC:{sheetName:'main'},
   mtsRoomsApi_:(method,route)=>{
     calls.push([method,route]);assert.equal(method,'get');
     if(route==='eventsessions/2')return {id:2,status:'ACTIVE',eventId:1,createUserId:42};
     if(route.startsWith('records?'))return [{id:3,eventSession:{id:2,createUser:{id:42}}}];
     if(route==='eventsessions/2/converted-records')return [{recordFile:{id:5}}];
     throw Error('Unexpected '+route);
   },mtsRoomsItems_:x=>x,
   mtsRoomsListAll_:route=>{if(route==='organization/members')return [{id:42,email:'a@b.c'}];if(route.startsWith('converted-records?'))return [];throw Error('Unexpected '+route);},
   mtsArchiveOwner_:(members,id)=>({id,email:'a@b.c'}),
   mtsRecSourceFields_:()=>({}),PropertiesService:{getScriptProperties:()=>({getProperty:()=>null})}
 });
 vm.runInContext(src,ctx);
 const p=ctx.mtsArchiveExpConvertPlan_(sel,[{id:99,state:'waiting',fileSystem:{user:{id:42}},recordFile:{id:77,eventSession:{id:88}}}]);
 assert.equal(p.p.owner.id,'42');assert.equal(p.existing,null);assert.equal(p.p.conversionOnly,true);
 ctx.mtsArchiveExpWrite_(sel,p.p);
 assert.equal(values['Тип встречи'],'Постоянная');assert.ok(!writes.includes('Тип встречи'));
 assert.ok(!calls.some(x=>x[1].startsWith('organization/events/')));
 assert.throws(()=>ctx.mtsArchiveExpDetails_(sel),/STOP/);
});
test('archive conversion identity, main queue overlap and unresolved transfer remain protected',()=>{
 let actualId=3,main=false,recordDeleted=false,mp4=[];
 const sel={sid:'2',rid:'3',bookId:'book',c:{get:n=>({'ID записи':'3','ID сессии':'2','ID мероприятия':'1','Дата записи':'2025-10-27'})[n]||''},book:{getSheetByName:()=>main?{}:null}};
 const ctx=vm.createContext({MTS_REC:{sheetName:'main'},mtsRoomsItems_:x=>x,
   mtsRoomsApi_:(m,r)=>r.startsWith('records?')?[{id:actualId,isDeleted:recordDeleted,eventSession:{id:2}}]:r==='eventsessions/2'?{id:2,createUserId:42,eventId:1}:mp4,
   mtsRoomsListAll_:r=>r==='organization/members'?[{id:42,email:'a@b.c'}]:[],
   mtsArchiveOwner_:(m,id)=>({id,email:'a@b.c'}),mtsRecExistingIds_:()=>new Set(['3']),
   PropertiesService:{getScriptProperties:()=>({getProperty:()=>null})}});
 vm.runInContext(src,ctx);
 actualId=4;assert.throws(()=>ctx.mtsArchiveExpConvertPlan_(sel),/онлайн-записи/);actualId=3;
 recordDeleted=true;assert.throws(()=>ctx.mtsArchiveExpConvertPlan_(sel),/онлайн-записи/);recordDeleted=false;
 main=true;assert.throws(()=>ctx.mtsArchiveExpConvertPlan_(sel),/основном журнале/);main=false;
 assert.throws(()=>ctx.mtsArchiveExpConversionDetails_(sel,{bookId:'book',eventId:'1',sid:'2',rid:'3',phase:'move-sent'}),/незавершённый/);
 mp4=[{downloadUrl:'https://example.test/record.mp4'}];assert.throws(()=>ctx.mtsArchiveExpConvertPlan_(sel),/принадлежности/);
 mp4=[{recordFile:{id:3}}];assert.throws(()=>ctx.mtsArchiveExpConvertPlan_(sel),/принадлежности/);
});

test('explicit POST rejection distinguishes same record, other record, API throttling and unknown failures',()=>{
 const ctx=vm.createContext({});vm.runInContext(fs.readFileSync(path.join(__dirname,'../src/MtsApi.js'),'utf8'),ctx);
 const err=(httpCode,message)=>Object.assign(Error(message),{httpCode});
 const pair='{"currentConversionID":900,"recordFileId":3}';
 assert.equal(ctx.mtsRecPostRejection_(err(409,pair),'3').kind,'existing');
 assert.equal(ctx.mtsRecPostRejection_(err(409,pair),'4').kind,'busy');
 assert.equal(ctx.mtsRecPostRejection_(err(400,pair),'4').kind,'unknown');
 const quota='Simultaneous conversions quantity exceeded';
 assert.equal(ctx.mtsRecPostRejection_(err(403,quota+' '+pair),'4').kind,'organization');
 assert.equal(ctx.mtsRecPostRejection_(err(403,quota+' '+pair),'3').kind,'existing');
 assert.equal(ctx.mtsRecPostRejection_(err(403,quota),'4').kind,'organization');
 assert.equal(ctx.mtsRecPostRejection_(err(403,'permission denied'),'4').kind,'unknown');
 assert.equal(ctx.mtsRecPostRejection_(err(429,'too many requests'),'3').kind,'rate');
 assert.equal(ctx.mtsRecPostRejection_(err(500,pair),'3').kind,'unknown');
 assert.equal(ctx.mtsRecPostRejection_(err(409,'generic conflict'),'3').kind,'busy');
 const long=err(409,'truncated response');long.mtsConflictIds={conversionId:'900',recordId:'3'};
 assert.equal(ctx.mtsRecPostRejection_(long,'4').kind,'busy');
 const ambiguous=err(409,pair);ambiguous.mtsConflictIds={conversionId:'900',recordId:''};
 assert.equal(ctx.mtsRecPostRejection_(ambiguous,'3').kind,'busy');
 assert.equal(ctx.mtsRecConflictIds_('{"recordFileId":3,"other":{"recordFileId":4}}').recordId,'');
});

test('archive submit handles real documented API rejection without marking unrelated ID or repeating POST',()=>{
 const apiSource=fs.readFileSync(path.join(__dirname,'../src/MtsApi.js'),'utf8');
 for(const [code,message,expected] of [
   [409,'{"currentConversionID":"900","recordFileId":"8"}','Ожидает лимита МТС'],
   [403,'Simultaneous conversions quantity exceeded','Ожидает лимита МТС'],
   [429,'too many requests','Ожидает API МТС'],
   [409,'{"currentConversionID":"900","recordFileId":"3"}','Конвертация уже выполняется'],
   [403,'permission denied','Ошибка запуска — проверить вручную'],
   [502,'bad gateway','Ошибка запуска — проверить вручную']
 ]){
   const values={'ID записи':'3','ID сессии':'2','ID конвертации':''};
   const sel={rid:'3',sid:'2',c:{get:n=>values[n]||'',set:(n,v)=>{values[n]=v;}}};
   let posts=0,flushes=0;
   const ctx=vm.createContext({SpreadsheetApp:{flush:()=>{flushes++;}},mtsArchiveMetaError_:e=>e.message});
   vm.runInContext(apiSource,ctx);vm.runInContext(src,ctx);
   ctx.mtsArchiveExpWrite_=()=>{};
   ctx.mtsRoomsApi_=(method,path,payload,options)=>{
     assert.equal(method,'post');assert.equal(path,'records/3/conversions');
     assert.equal(options.retry429,false);
     assert.equal(values['Статус конвертации'],'Запрос отправлен — проверить');
     posts++;throw Object.assign(Error(message),{httpCode:code});
   };
   if(expected==='Ошибка запуска — проверить вручную')
     assert.throws(()=>ctx.mtsArchiveExpSubmit_(sel,{p:{}}));
   else{
     const r=ctx.mtsArchiveExpSubmit_(sel,{p:{}});
     assert.equal(!!r.adopted,expected==='Конвертация уже выполняется');
     assert.equal(!!r.deferred,expected!=='Конвертация уже выполняется');
   }
   assert.equal(values['Статус конвертации'],expected);
   assert.equal(values['ID конвертации'],expected==='Конвертация уже выполняется'?'900':'');
   assert.equal(posts,1);assert.ok(flushes>=1);
 }
});
