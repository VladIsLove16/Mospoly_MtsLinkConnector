'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict');
const fs=require('node:fs'),vm=require('node:vm'),path=require('node:path');
const load=p=>fs.readFileSync(path.resolve(__dirname,'../src/'+p),'utf8');
function fixture({remoteState='canceled',ownerBusy=false,postUnknown=false,historyMissing=false}={}){
 const headers=['ID записи','ID сессии','ID конвертации','Статус конвертации',
    'Дата записи','MP4 ссылка','Яндекс: путь','Яндекс: операция','Яндекс: статус',
    'Комментарий','Прогресс конвертации, %'];
 const rows=[{
   'ID записи':'1001','ID сессии':'7001','ID конвертации':'9001',
   'Статус конвертации':'canceled','Дата записи':'2026-11-12 12:00:00',
   'MP4 ссылка':'','Яндекс: путь':'','Яндекс: операция':'','Яндекс: статус':'',
   'Комментарий':'','Прогресс конвертации, %':''
 }];
 const index=new Map([['7001',{sessionId:'7001',ownerId:'55'}]]);
 const props=new Map(),events=[],queries=[];
 const sh={getLastRow:()=>rows.length+1,getLastColumn:()=>headers.length,
    getRange:(row,col,n,width=1)=>({
      getDisplayValues:()=>Array.from({length:n},(_,i)=>
         headers.slice(col-1,col-1+width).map(name=>String(rows[row+i-2][name]??'')))
    })};
 const ctx=vm.createContext({
  MTS_REC:{sheetName:'МТС Записи'},
  mtsRecColumns_:()=>Object.fromEntries(headers.map((x,i)=>[x.toLowerCase(),i+1])),
  mtsRoomsNormalize_:s=>String(s).toLowerCase().trim(),
  mtsRecSheet_:()=>sh,mtsRecContext_:(_sh,row)=>({
    sh,row,get:name=>String(rows[row-2][name]??''),
    set:(name,value)=>{rows[row-2][name]=String(value);}
  }),
  mtsRoomsApi_:(method,url)=>{
    queries.push([method,url]);
    if(method==='get')return {id:9001,recordFileId:1001,state:remoteState};
    if(postUnknown)throw Error('Gateway timeout');
    return {id:9002};
  },
  mtsRoomsListAll_:url=>{
    queries.push(['list',url]);
    if(url==='eventsessions/endless')return [{id:7001,createdByUser:{id:55}}];
    if(url.startsWith('converted-records'))return [];
    throw Error(url);
  },
  mtsBulkRemoteConversions_:()=>({
    conversions:new Map([['1001',{id:9001,state:'canceled'}]]),
    busy:new Set(ownerBusy?['55']:[]),
    history:historyMissing?[]:[{id:9001,state:'canceled',recordFile:
      {id:1001,eventSession:{id:7001}}}]
  }),
  mtsRecProgressIndex_:()=>new Map(),
  mtsRecRefresh_:()=>{throw Error('Must not recheck an old canceled ID');},
  mtsRecFillSourceInfo_:()=>{},
  mtsRecordingAuditEvent_:(...args)=>events.push(args),
  mtsRecDiagObserve_:()=>{},
  PropertiesService:{getScriptProperties:()=>({
    getProperty:key=>props.get(key)||'',
    setProperty:(key,val)=>props.set(key,String(val))
  })},
  SpreadsheetApp:{flush:()=>{}},Logger:{log:()=>{}}
 });
 vm.runInContext(load('RecordingRetryCanceled.js'),ctx);
 vm.runInContext(load('RecordingAutomation.js'),ctx);
 return {ctx,rows,queries,events,index};
}
test('approved retry enters existing auto worker, preserves old ID until POST, then becomes waiting',()=>{
 const f=fixture();
 const c=f.ctx.mtsRecContext_(null,2);
 f.ctx.mtsRecRetryMark_(c);
 assert.equal(c.get('ID конвертации'),'9001');
 assert.equal(c.get('Статус конвертации'),'Повтор конвертации');
 const checks=f.ctx.mtsAutoCheckConversions_({deadline:Date.now()+120000});
 assert.equal(checks.checked,0,'old canceled ID must never overwrite pending state');
 const converted=f.ctx.mtsAutoConvert_({index:f.index,deadline:Date.now()+120000});
 assert.equal(converted.started,1);
 assert.equal(c.get('Статус конвертации'),'waiting');
 assert.equal(c.get('ID конвертации'),'9002');
 assert.equal(f.queries.filter(x=>x[0]==='post').length,1);
 assert.ok(f.events.some(x=>x[2]==='запущено'));
});
test('when owner is busy pending retry persists until next ordinary poll',()=>{
 const f=fixture({ownerBusy:true}),c=f.ctx.mtsRecContext_(null,2);
 f.ctx.mtsRecRetryMark_(c);
 assert.equal(f.ctx.mtsAutoConvert_({index:f.index,deadline:Date.now()+120000}).started,0);
 assert.equal(c.get('Статус конвертации'),'Повтор конвертации');
 assert.equal(c.get('ID конвертации'),'9001');
 assert.equal(f.queries.filter(x=>x[0]==='post').length,0);
});
test('remote completed previous attempt is NOT POSTed and remains pending with reason',()=>{
 const f=fixture({remoteState:'completed'}),c=f.ctx.mtsRecContext_(null,2);
 f.ctx.mtsRecRetryMark_(c);
 const done=f.ctx.mtsAutoConvert_({index:f.index,deadline:Date.now()+120000});
 assert.equal(done.started,0);
 assert.equal(f.queries.filter(x=>x[0]==='post').length,0);
 assert.equal(c.get('Статус конвертации'),'Повтор конвертации');
 assert.match(c.get('Комментарий'),/МТС больше не подтверждает canceled/);
});
test('ambiguous POST is not sent again in next automatic run',()=>{
 const f=fixture({postUnknown:true}),c=f.ctx.mtsRecContext_(null,2);
 f.ctx.mtsRecRetryMark_(c);
 f.ctx.mtsAutoConvert_({index:f.index,deadline:Date.now()+120000});
 assert.equal(c.get('Статус конвертации'),'Ошибка запуска — проверить вручную');
 f.ctx.mtsAutoConvert_({index:f.index,deadline:Date.now()+120000});
 assert.equal(f.queries.filter(x=>x[0]==='post').length,1);
});
test('old canceled conversion absent from list is verified via exact GET',()=>{
 const f=fixture({historyMissing:true}),c=f.ctx.mtsRecContext_(null,2);
 f.ctx.mtsRecRetryMark_(c);
 assert.equal(f.ctx.mtsAutoConvert_({index:f.index,deadline:Date.now()+120000}).started,1);
});
