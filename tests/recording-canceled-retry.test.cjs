'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');
const source=fs.readFileSync(path.join(__dirname,'../src/RecordingRetryCanceled.js'),'utf8');

function fixture(custom={}){
  const values={
    'ID записи':'1001','ID конвертации':'9001',
    'ID сессии':'7001','Дата записи':'2026-11-12T12:00:00Z',
    'Статус конвертации':'canceled','MP4 ссылка':'',
    'Прогресс конвертации, %':'42','Комментарий':'',
    'МТС: диагностика':'Конвертация отменена','МТС: действие':'Проверить вручную',
    'Яндекс: путь':'','Яндекс: операция':'','Яндекс: статус':'',
    ...(custom.values||{})
  };
  const cols={
    'id сессии':1,'статус конвертации':2,
    'яндекс: путь':3,'яндекс: операция':4,'яндекс: статус':5
  };
  const localRows=custom.localRows||[
    {session:'7001',status:'canceled'}
  ];
  const remote=custom.remote||[
    {id:9001,state:'canceled',recordFile:{id:1001,eventSession:{id:7001}}}
  ];
  const meetings=custom.meetings||[
    {id:7001,createdByUser:{id:5}},{id:7002,createdByUser:{id:5}}
  ];
  const api=[],audit=[],errors=[],alerts=[],flushes=[],diag=[];
  const ui={
    Button:{YES:'YES',NO:'NO'},ButtonSet:{YES_NO:'YES_NO'},
    alert:(...args)=>{alerts.push(args);return custom.decline?'NO':'YES';}
  };
  let posted=0;
  const c={
    row:2,sh:{getLastRow:()=>localRows.length+1,
      getRange:(row,col,n)=>{
        assert.equal(row,2);assert.equal(n,localRows.length);
        if(col===1)return {getDisplayValues:()=>localRows.map(x=>[x.session])};
        if(col===2)return {getDisplayValues:()=>localRows.map(x=>[x.status])};
        throw Error('Unexpected column '+col);
      }},
    get:name=>String(values[name]??''),
    set:(name,value)=>{values[name]=String(value);}
  };
  const sandbox={
    mtsRecSelected_:()=>c,
    mtsRecContext_:()=>c,
    mtsRecColumns_:()=>cols,
    mtsRoomsNormalize_:x=>String(x).toLowerCase(),
    mtsRoomsApi_:(method,url,payload)=>{
      api.push([method,url,payload]);
      if(method==='get')return custom.getResult||{id:9001,recordFileId:1001,state:'canceled'};
      posted++;
      if(custom.postError)throw Error(custom.postError);
      if(custom.postNoId)return {};
      return {id:custom.postSameOldId?9001:9002};
    },
    mtsRoomsListAll_:endpoint=>{
      api.push(['list',endpoint]);
      if(endpoint==='eventsessions/endless')return meetings;
      if(endpoint.startsWith('converted-records?from='))return remote;
      throw Error('Unexpected list '+endpoint);
    },
    mtsRecordingAuditEvent_:(...args)=>audit.push(args),
    mtsRecDiagSanitize_:s=>String(s).slice(0,150),
    mtsRecDiagObserve_:()=>diag.push(values['Статус конвертации']),
    SpreadsheetApp:{getUi:()=>ui,flush:()=>flushes.push(values['Статус конвертации'])},
    LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock(){}})},
    Logger:{log:()=>{}},
    mtsRoomsError_:e=>errors.push(String(e.message||e))
  };
  const ctx=vm.createContext(sandbox);
  vm.runInContext(source,ctx,{filename:'RecordingRetryCanceled.js'});
  return {ctx,c,values,remote,api,audit,errors,alerts,flushes,diag,get posted(){return posted;}};
}

test('selected canceled is marked pending without POST and keeps historical conversion ID',()=>{
  const f=fixture();
  f.ctx.mtsRecRetryCanceledSelected();
  assert.equal(f.errors.length,0);
  assert.equal(f.posted,0);
  assert.equal(f.api.length,0);
  assert.equal(f.values['ID конвертации'],'9001');
  assert.equal(f.values['Статус конвертации'],'Повтор конвертации');
  assert.match(f.values['Комментарий'],/старый ID конвертации 9001/);
  assert.equal(f.audit.length,1);
});

test('worker verifies old canceled by exact ID and then submits once',()=>{
  const f=fixture();
  f.ctx.mtsRecRetryMark_(f.c);
  const checked=f.ctx.mtsRecRetryCheckCanceled_(f.c);
  const result=f.ctx.mtsRecRetrySubmit_(f.c,checked);
  assert.equal(result.started,true);
  assert.equal(f.posted,1);
  assert.equal(f.values['ID конвертации'],'9002');
  assert.equal(f.values['Статус конвертации'],'waiting');
  assert.match(f.values['Комментарий'],/старый ID 9001, новый ID 9002/);
  assert.deepEqual(f.flushes,['Запрос отправлен — проверить']);
});

test('completed remote status blocks retry after approval',()=>{
  const f=fixture({getResult:{id:9001,state:'completed',recordFileId:1001}});
  f.ctx.mtsRecRetryMark_(f.c);
  assert.throws(()=>f.ctx.mtsRecRetryCheckCanceled_(f.c),
    /больше не подтверждает canceled/);
  assert.equal(f.posted,0);
  assert.equal(f.values['Статус конвертации'],'Повтор конвертации');
});

test('already completed second conversion blocks a new POST',()=>{
  const f=fixture({remote:[
    {id:9001,state:'canceled',recordFile:{id:1001,eventSession:{id:7001}}},
    {id:9008,state:'completed',recordFile:{id:1001,eventSession:{id:7001}}}
  ]});
  f.ctx.mtsRecRetryMark_(f.c);
  assert.throws(()=>f.ctx.mtsRecRetryCheckCanceled_(f.c),/уже есть конвертация/);
  assert.equal(f.posted,0);
});

test('owner-busy remote conversion delays retry',()=>{
  const f=fixture({remote:[
    {id:9001,state:'canceled',recordFile:{id:1001,eventSession:{id:7001}}},
    {id:9010,state:'processing',recordFile:{id:1002,eventSession:{id:7002}}}
  ]});
  f.ctx.mtsRecRetryMark_(f.c);
  assert.throws(()=>f.ctx.mtsRecRetryCheckCanceled_(f.c),/другая незавершённая/);
  assert.equal(f.values['ID конвертации'],'9001');
  assert.equal(f.posted,0);
});

test('missing historical canceled listing is okay when exact GET verifies record',()=>{
  const f=fixture({remote:[]});
  f.ctx.mtsRecRetryMark_(f.c);
  const checked=f.ctx.mtsRecRetryCheckCanceled_(f.c);
  assert.equal(checked.oldId,'9001');
  assert.equal(f.posted,0);
});
test('missing identity in exact GET and list blocks unsafe retry',()=>{
  const f=fixture({remote:[],getResult:{id:9001,state:'canceled'}});
  f.ctx.mtsRecRetryMark_(f.c);
  assert.throws(()=>f.ctx.mtsRecRetryCheckCanceled_(f.c),
    /не подтвердил, какой записи/);
  assert.equal(f.posted,0);
});

test('unknown POST result leaves manual-only unknown marker, never retry status',()=>{
  const f=fixture({postNoId:true});
  f.ctx.mtsRecRetryMark_(f.c);
  const checked=f.ctx.mtsRecRetryCheckCanceled_(f.c);
  assert.throws(()=>f.ctx.mtsRecRetrySubmit_(f.c,checked),/Не повторяйте вручную/);
  assert.equal(f.posted,1);
  assert.equal(f.values['ID конвертации'],'');
  assert.equal(f.values['Статус конвертации'],'Ошибка запуска — проверить вручную');
  assert.match(f.values['Комментарий'],/Предыдущая canceled: 9001/);
});

test('existing MP4/Yandex artifacts prevent marking canceled to retry',()=>{
  const f=fixture({values:{'Яндекс: путь':'disk:/test.mp4'}});
  assert.throws(()=>f.ctx.mtsRecRetryMark_(f.c),/следы загрузки/);
  assert.equal(f.values['Статус конвертации'],'canceled');
  assert.equal(f.posted,0);
});

test('declining prompt never calls MTS API',()=>{
  const f=fixture({decline:true});
  f.ctx.mtsRecRetryCanceledSelected();
  assert.equal(f.api.length,0);
  assert.equal(f.posted,0);
});

test('menu exposes individual and one-click bulk retry, never unattended retries',()=>{
  const menu=fs.readFileSync(path.join(__dirname,'../src/Menu.js'),'utf8');
  assert.match(menu,/Повторить canceled — выбранная запись/);
  assert.match(menu,/Повторить все canceled — весь лист/);
  assert.match(menu,/Остановить очередь повторов canceled/);
  assert.match(menu,/function mtsLogged_mtsRecRetryCanceledSelected/);
  const automation=fs.readFileSync(path.join(__dirname,'../src/RecordingAutomation.js'),'utf8');
  assert.match(automation,/Повтор конвертации/);
});


test('old canceled conversion ID returned by POST is not accepted as a new waiting job',()=>{
  const f=fixture({postSameOldId:true});
  f.ctx.mtsRecRetryMark_(f.c);
  const checked=f.ctx.mtsRecRetryCheckCanceled_(f.c);
  assert.throws(()=>f.ctx.mtsRecRetrySubmit_(f.c,checked),/Не повторяйте вручную/);
  assert.equal(f.values['Статус конвертации'],'Ошибка запуска — проверить вручную');
  assert.equal(f.values['ID конвертации'],'');
  assert.equal(f.posted,1);
});
