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
    'яндекс: путь':3,'яндекс: операция':4,'яндекс: статус':5,
    'id записи':6,'id конвертации':7
  };
  const localRows=custom.localRows||[
    {session:'7001',status:'canceled',recordId:'1001',conversionId:'9001'}
  ];
  const remote=custom.remote||[
    {id:9001,state:'canceled',recordFile:{id:1001,eventSession:{id:7001}}}
  ];
  const meetings=custom.meetings||[
    {id:7001,createdByUser:{id:5}},{id:7002,createdByUser:{id:5}}
  ];
  const api=[],audit=[],errors=[],alerts=[],flushes=[],diag=[];
  const journalRows=[['Время','ID запуска','Этап','Результат','Сообщение',
    'Дата','Тип операции','ID записи','Аккаунт','Источник']];
  if(custom.auditApproved)journalRows.push(['2026-11-18','','записи','ожидает',
    'Запись '+(custom.approvedRecordId||'1001')+
    '; Подтверждён переход canceled -> Повтор конвертации; старая конвертация '+
    (custom.approvedOldId||'9001')+'; запись '+(custom.approvedRecordId||'1001'),
    '2026-11-18','Повтор canceled',custom.approvedRecordId||'1001','','МТС/Яндекс']);
  const journal={
    getLastRow:()=>journalRows.length,getLastColumn:()=>journalRows[0].length,
    getRange:(r,c,n=1,w=1)=>({
      getDisplayValues:()=>Array.from({length:n},(_,i)=>
        Array.from({length:w},(_,j)=>String(journalRows[r+i-1]?.[c+j-1]??'')))
    })
  };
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
        if(col===6)return {getDisplayValues:()=>localRows.map(x=>[x.recordId||''])};
        if(col===7)return {getDisplayValues:()=>localRows.map(x=>[x.conversionId||''])};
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
      if(method==='get'){
        if(url.startsWith('records/conversions/'))
          return custom.getResult||{id:9001,recordFileId:1001,state:'canceled'};
        if(url.startsWith('records?from='))
          return custom.sourceResult||[{
            id:1001,eventSession:{id:custom.sourceSession||7001}
          }];
        throw Error('Unexpected GET '+url);
      }
      posted++;
      if(custom.postError)throw Error(custom.postError);
      if(custom.postNoId)return {};
      return {id:custom.postSameOldId?9001:9002};
    },
    mtsRoomsItems_:response=>Array.isArray(response)?response:response.items||response.data.items,
    mtsRoomsListAll_:endpoint=>{
      api.push(['list',endpoint]);
      if(endpoint==='eventsessions/endless')return meetings;
      if(endpoint.startsWith('converted-records?from='))return remote;
      throw Error('Unexpected list '+endpoint);
    },
    mtsRecordingAuditEvent_:(...args)=>{
      audit.push(args);
      if(custom.journalFromMark&&args[0]==='Повтор canceled'){
        const [operation,_ctx,status,note]=args;
        journalRows.push(['2026-11-22','','записи',status,
          'Запись '+values['ID записи']+'; '+note,'2026-11-22',
          operation,values['ID записи'],'','МТС/Яндекс']);
      }
    },
    mtsRecDiagSanitize_:s=>String(s).slice(0,150),
    mtsRecDiagObserve_:()=>diag.push(values['Статус конвертации']),
    SpreadsheetApp:{getUi:()=>ui,
      getActiveSpreadsheet:()=>({getSheetByName:name=>
        name==='МТС Журнал'?journal:null}),
      flush:()=>flushes.push(values['Статус конвертации'])},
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
test('state-only conversion GET cannot bypass missing operator audit and listing',()=>{
  const f=fixture({remote:[],getResult:{state:'canceled'}});
  f.ctx.mtsRecRetryMark_(f.c);
  assert.throws(()=>f.ctx.mtsRecRetryCheckCanceled_(f.c),
    /не найдено подтверждённое разрешение/);
  assert.equal(f.posted,0);
  assert.equal(f.api.filter(([kind,url])=>kind==='get'&&url.startsWith('records?')).length,0);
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


test('state-only canceled GET plus original approval and exact online record safely starts retry',()=>{
  const f=fixture({remote:[],getResult:{state:'canceled'},auditApproved:true});
  f.ctx.mtsRecRetryMark_(f.c);
  const checked=f.ctx.mtsRecRetryCheckCanceled_(f.c);
  assert.equal(checked.recordId,'1001');
  assert.equal(checked.oldId,'9001');
  const exact=f.api.find(([method,url])=>method==='get'&&url.startsWith('records?from='));
  assert.ok(exact,'live source GET is required to verify record and session');
  assert.match(exact[1],/&id=1001&limit=100&offset=0/);
  assert.equal(f.ctx.mtsRecRetrySubmit_(f.c,checked).started,true);
  assert.equal(f.values['Статус конвертации'],'waiting');
  assert.equal(f.values['ID конвертации'],'9002');
  assert.equal(f.posted,1);
});

test('wrong record or old conversion in audit cannot authorize fallback',()=>{
  for(const bad of [
    {approvedRecordId:'1002'},
    {approvedOldId:'9002'}
  ]){
    const f=fixture({remote:[],getResult:{state:'canceled'},auditApproved:true,...bad});
    f.ctx.mtsRecRetryMark_(f.c);
    assert.throws(()=>f.ctx.mtsRecRetryCheckCanceled_(f.c),
      /не найдено подтверждённое разрешение/);
    assert.equal(f.posted,0);
  }
});

test('old conversion with wrong record in authoritative history blocks even with local approval',()=>{
  const f=fixture({remote:[{id:9001,state:'canceled',recordFile:{
    id:1002,eventSession:{id:7001}
  }}],getResult:{state:'canceled'},auditApproved:true});
  f.ctx.mtsRecRetryMark_(f.c);
  assert.throws(()=>f.ctx.mtsRecRetryCheckCanceled_(f.c),
    /Старая конвертация в списке МТС относится к другой записи/);
  assert.equal(f.posted,0);
});

test('source ID and session must be exactly verified even when operator approved',()=>{
  for(const bad of [
    {sourceResult:[{id:1002,eventSession:{id:7001}}]},
    {sourceSession:7002},
    {sourceResult:[]},
    {sourceResult:[{id:1001,eventSession:{id:7001}},
      {id:1001,eventSession:{id:7001}}]}
  ]){
    const f=fixture({remote:[],getResult:{state:'canceled'},auditApproved:true,...bad});
    f.ctx.mtsRecRetryMark_(f.c);
    assert.throws(()=>f.ctx.mtsRecRetryCheckCanceled_(f.c),
      /не подтвердил исходную онлайн-запись|не подтвердил сессию/);
    assert.equal(f.posted,0);
    assert.equal(f.values['Статус конвертации'],'Повтор конвертации');
  }
});

test('duplicate local record ID or canceled conversion ID blocks state-only fallback',()=>{
  for(const duplicate of [
    {session:'7002',status:'canceled',recordId:'1001',conversionId:'9010'},
    {session:'7002',status:'canceled',recordId:'1002',conversionId:'9001'}
  ]){
    const f=fixture({remote:[],getResult:{state:'canceled'},auditApproved:true,
      localRows:[
        {session:'7001',status:'canceled',recordId:'1001',conversionId:'9001'},
        duplicate
      ]});
    f.ctx.mtsRecRetryMark_(f.c);
    assert.throws(()=>f.ctx.mtsRecRetryCheckCanceled_(f.c),
      /дублируется|также указан/);
    assert.equal(f.posted,0);
  }
});

test('status-only GET still refuses completed and unknown old jobs',()=>{
  for(const state of ['completed','waiting','processing','failed','']){
    const f=fixture({remote:[],getResult:{state},auditApproved:true});
    f.ctx.mtsRecRetryMark_(f.c);
    assert.throws(()=>f.ctx.mtsRecRetryCheckCanceled_(f.c),/больше не подтверждает canceled/);
    assert.equal(f.posted,0);
  }
});


test('fallback cannot guess date of an online recording',()=>{
  const f=fixture({remote:[],getResult:{state:'canceled'},auditApproved:true,
    values:{'Дата записи':'неизвестно'}});
  f.ctx.mtsRecRetryMark_(f.c);
  assert.throws(()=>f.ctx.mtsRecRetryCheckCanceled_(f.c),
    /Дата записи не в подтверждаемом формате/);
  assert.equal(f.posted,0);
});

test('fallback keeps per-owner active-conversion gate and never POSTs',()=>{
  const f=fixture({remote:[{id:9012,state:'processing',recordFile:{
    id:1002,eventSession:{id:7002}}}],getResult:{state:'canceled'},
    auditApproved:true});
  f.ctx.mtsRecRetryMark_(f.c);
  assert.throws(()=>f.ctx.mtsRecRetryCheckCanceled_(f.c),
    /другая незавершённая конвертация/);
  assert.equal(f.posted,0);
});

test('fallback refuses a pre-POST marker in another local row for same owner',()=>{
  const f=fixture({remote:[],getResult:{state:'canceled'},auditApproved:true,
    localRows:[
      {session:'7001',status:'canceled',recordId:'1001',conversionId:'9001'},
      {session:'7002',status:'Запрос отправлен — проверить',
        recordId:'1002',conversionId:''}
    ]});
  f.ctx.mtsRecRetryMark_(f.c);
  assert.throws(()=>f.ctx.mtsRecRetryCheckCanceled_(f.c),
    /неподтверждённый запрос/);
  assert.equal(f.posted,0);
});


test('fallback accepts Russian display date but refuses impossible calendar values',()=>{
  const okay=fixture({remote:[],getResult:{state:'canceled'},auditApproved:true,
    values:{'Дата записи':'12.11.2026 14:39:18'}});
  okay.ctx.mtsRecRetryMark_(okay.c);
  assert.equal(okay.ctx.mtsRecRetryCheckCanceled_(okay.c).oldId,'9001');
  assert.equal(okay.posted,0);
  for(const date of ['32.11.2026 14:00','2026-02-30T12:00:00Z']){
    const f=fixture({remote:[],getResult:{state:'canceled'},auditApproved:true,
      values:{'Дата записи':date}});
    f.ctx.mtsRecRetryMark_(f.c);
    assert.throws(()=>f.ctx.mtsRecRetryCheckCanceled_(f.c),
      /Некорректная дата исходной записи/);
    assert.equal(f.posted,0);
  }
});


test('regression: exact audit text from mtsRecRetryMark_ authorizes state-only canceled retry',()=>{
  const f=fixture({remote:[],getResult:{state:'canceled'},journalFromMark:true});
  f.ctx.mtsRecRetryMark_(f.c);
  assert.match(f.audit[0][3],
    /Подтверждён переход canceled -> Повтор конвертации; прежняя конвертация 9001; запись 1001/);
  const checked=f.ctx.mtsRecRetryCheckCanceled_(f.c);
  assert.equal(checked.recordId,'1001');
  assert.equal(checked.oldId,'9001');
  assert.equal(f.posted,0,'preflight must never POST');
  assert.ok(f.api.some(([method,url])=>method==='get'&&url.includes('&id=1001&')),
    'live original record must still be matched by exact ID');
});

test('journal approval must contain delimited exact IDs, not record or conversion prefixes',()=>{
  for(const bad of [
    {approvedRecordId:'10010'},
    {approvedOldId:'90010'}
  ]){
    const f=fixture({remote:[],getResult:{state:'canceled'},auditApproved:true,...bad});
    f.ctx.mtsRecRetryMark_(f.c);
    assert.throws(()=>f.ctx.mtsRecRetryCheckCanceled_(f.c),
      /не найдено подтверждённое разрешение/);
    assert.equal(f.posted,0);
  }
});

test('unapproved pending state with no journal remains blocked for safety',()=>{
  const f=fixture({remote:[],getResult:{state:'canceled'},
    values:{'Статус конвертации':'Повтор конвертации'}});
  assert.throws(()=>f.ctx.mtsRecRetryCheckCanceled_(f.c),
    /не найдено подтверждённое разрешение/);
  assert.equal(f.posted,0);
});

test('local capacity refusal restores the approved canceled retry and its original ID',()=>{
 const f=fixture();
 f.ctx.mtsRecRetryMark_(f.c);
 f.ctx.mtsRoomsApi_=()=>{const e=Error('Общий лимит наших аккаунтов: 10 / 10');e.mtsGateKind='capacity';throw e;};
 const r=f.ctx.mtsRecRetrySubmit_(f.c,{recordId:'1001',oldId:'9001',sessionId:'7001'});
 assert.equal(r.deferred,true);
 assert.equal(f.c.get('ID конвертации'),'9001');
 assert.equal(f.c.get('Статус конвертации'),'Повтор конвертации');
 assert.match(f.c.get('Комментарий'),/10 \/ 10/);
});
