'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs'),vm=require('node:vm'),path=require('node:path');
const source=fs.readFileSync(path.resolve(__dirname,'../src/RecordingSchedule.js'),'utf8');
function fixture({weekday='2026-10-29',hour=10,minute=25,active=true,enabled=true,
  autoUpload=false,existing=[],completedSlot=true,discoveryComplete=true,
  schedulePolicy=null}={}){
  const calls=[],properties=new Map(),triggers=existing.map(handler=>({getHandlerFunction:()=>handler}));
  if(enabled)for(const key of ['MTS_AUTO_ENABLED','MTS_AUTO_RECORDINGS','MTS_RECORD_SCHEDULE_ENABLED'])
    properties.set(key,'true');
  if(autoUpload)properties.set('MTS_RECORD_AUTO_UPLOAD','true');
  if(schedulePolicy)properties.set('MTS_RECORD_WORKFLOW_SCHEDULE_V1',JSON.stringify(schedulePolicy));
  if(completedSlot)properties.set('MTS_RECORD_DISCOVERY_COMPLETED_SLOT',
    weekday+(hour>=21?'-21:15':hour>=16?'-afternoon':'-morning'));
  const headers=['Статус конвертации','ID конвертации','Яндекс: путь',
    'Яндекс: статус','Яндекс: ошибка','Яндекс: ссылка','ID записи','ID сессии'];
  const rows=active?[['waiting','25','','','','','15','100']]:[['completed','','','Загружено','','','15','100']];
  const sh={
    getLastRow:()=>rows.length+1,getLastColumn:()=>headers.length,
    getRange:()=>({getDisplayValues:()=>rows.map(row=>row.slice())})
  };
  const book={getSheetByName:name=>name==='МТС Записи'?sh:null};
  const props={
    getProperty:k=>properties.get(k)||'',
    setProperty:(k,v)=>properties.set(k,v),deleteProperty:k=>properties.delete(k)
  };
  const fakeApi={getProjectTriggers:()=>triggers,deleteTrigger:t=>{
    triggers.splice(triggers.indexOf(t),1);
  },newTrigger:handler=>({
    timeBased(){return this;},everyDays(){return this;},atHour(){return this;},
    nearMinute(){return this;},inTimezone(){return this;},everyMinutes(n){
      assert.equal(n,10);return this;},
    create(){triggers.push({getHandlerFunction:()=>handler});return this;}
  })};
  const sandbox={
    PropertiesService:{getScriptProperties:()=>props},ScriptApp:fakeApi,
    LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock:()=>{}})},
    Utilities:{formatDate:(_d,_zone,pattern)=>
      pattern==='yyyy-MM-dd'?weekday:pattern==='m'?String(minute):String(hour)},
    SpreadsheetApp:{getActiveSpreadsheet:()=>book},
    MTS_REC:{sheetName:'МТС Записи'},
    mtsRecColumns_:()=>Object.fromEntries(headers.map((v,i)=>[v.toLowerCase(),i+1])),
    mtsRoomsNormalize_:v=>String(v).toLowerCase(),
    mtsAutoIndex_:()=>{calls.push('index');return new Map();},
    mtsAutoDiscover_:()=>{calls.push('discover');return {
      owners:2,checked:2,remote:3,matched:3,complete:discoveryComplete,added:1};},
    mtsAutoCheckConversions_:()=>{calls.push('check');return {checked:1};},
    mtsAutoConvert_:()=>{calls.push('convert');return {started:1};},
    mtsAutoUpload_:()=>{calls.push('upload');return {uploaded:1};},
    mtsAutoCheckUploads_:()=>{calls.push('uploadCheck');return {checked:0};},
    Logger:{log:()=>{}}
  };
  const ctx=vm.createContext(sandbox);
  vm.runInContext(source,ctx);
  return {ctx,calls,triggers,properties,rows,book};
}
test('a disabled schedule never invokes API helpers',()=>{
  const f=fixture({enabled:false});
  assert.equal(f.ctx.mtsRecordingSchedulePoll().skipped,true);
  assert.equal(f.ctx.mtsRecordingScheduleMorning().skipped,true);
  assert.equal(f.calls.length,0);
});
test('nights and weekends allow MP4 starts and checks, but not new discovery',()=>{
  for(const scenario of [{hour:8},{hour:18},{weekday:'2026-10-31',hour:11}]){
    const f=fixture(scenario);
    assert.equal(f.ctx.mtsRecordingScheduleMorning().skipped,true);
    assert.equal(f.ctx.mtsRecordingSchedulePoll().mode,'poll');
    assert.deepEqual(f.calls,['index','check','convert','uploadCheck']);
    assert.equal(f.calls.includes('discover'),false);
  }
});
test('nighttime and weekends remain fully idle with an empty queue',()=>{
  for(const scenario of [{hour:8,active:false},{weekday:'2026-10-31',hour:11,active:false}]){
    const f=fixture({...scenario,completedSlot:false});
    assert.equal(f.ctx.mtsRecordingSchedulePoll().skipped,true);
    assert.deepEqual(f.calls,[]);
  }
});

test('idle polling never loads meeting index or calls MTS API',()=>{
  const f=fixture({active:false});
  const result=f.ctx.mtsRecordingSchedulePoll();
  assert.equal(result.skipped,true);
  assert.match(result.reason,/Нет активных/);
  assert.equal(f.calls.length,0);
});
test('backlog with valid record ID polls, malformed ID does not',()=>{
  const f=fixture({active:false});
  f.rows[0]=['Найдена, не конвертирована','','','','','','16','100'];
  assert.equal(f.ctx.mtsRecordingSchedulePending_(),true);
  f.rows[0][6]='INVALID';
  assert.equal(f.ctx.mtsRecordingSchedulePending_(),false);
});
test('daily discovery calls only recording operations, no partner sync',()=>{
  const f=fixture({completedSlot:false});
  const result=f.ctx.mtsRecordingScheduleMorning();
  assert.equal(result.mode,'discover');
  assert.deepEqual(f.calls,['index','discover','check','convert','uploadCheck']);
});
test('pending conversion checks and starts next record without rediscovery',()=>{
  const f=fixture();
  const result=f.ctx.mtsRecordingSchedulePoll();
  assert.equal(result.mode,'poll');
  assert.deepEqual(f.calls,['index','check','convert','uploadCheck']);
});
test('upload to Yandex is separately opt-in',()=>{
  const f=fixture({autoUpload:true});
  f.ctx.mtsRecordingSchedulePoll();
  assert.deepEqual(f.calls,['index','check','convert','upload','uploadCheck']);
});
test('installer creates 3 inert triggers, is idempotent and rejects old full cycle',()=>{
  const f=fixture({enabled:false});
  f.ctx.mtsRecordingScheduleInstall_();
  assert.equal(f.triggers.length,3);
  assert.equal(f.ctx.mtsRecordingScheduleEnabled_(),false);
  f.ctx.mtsRecordingScheduleInstall_();
  assert.equal(f.triggers.length,3);
  const conflict=fixture({existing:['mtsCycleScheduled']});
  assert.throws(()=>conflict.ctx.mtsRecordingScheduleInstall_(),/старый триггер/i);
  assert.equal(conflict.triggers.length,1);
});

test('run identifiers use Moscow-local date and milliseconds, not UTC ISO timestamps',()=>{
  const f=fixture();
  const at=new Date('2026-11-02T11:39:05.814Z');
  const initial=f.ctx.Utilities.formatDate;
  f.ctx.Utilities.formatDate=(date,zone,pattern)=>{
    if(pattern==='dd.MM.yyyy_HH-mm-ss-SSS'){
      assert.equal(date.toISOString(),at.toISOString());
      assert.equal(zone,'Europe/Moscow');
      return '02.11.2026_14-39-05-814';
    }
    return initial(date,zone,pattern);
  };
  assert.equal(f.ctx.mtsRecordingRunId_('poll',at),
    'poll-02.11.2026_14-39-05-814');
  assert.equal(f.ctx.mtsRecordingRunId_('discover',at),
    'discover-02.11.2026_14-39-05-814');
  assert.throws(()=>f.ctx.mtsRecordingRunId_('unexpected',at),/Неизвестный режим/);
});

test('10-minute poll reuses the same readable ID for its summary and recording events',()=>{
  const f=fixture();
  const started=[],reports=[];
  f.ctx.Utilities.formatDate=(_at,_zone,pattern)=>
    pattern==='dd.MM.yyyy_HH-mm-ss-SSS'
      ?'02.11.2026_14-39-05-814':pattern==='yyyy-MM-dd'?'2026-11-02':'10';
  f.properties.set('MTS_RECORD_DISCOVERY_COMPLETED_SLOT','2026-11-02-morning');
  f.ctx.mtsAuditRun_=id=>{started.push(id);return 'previous';};
  f.ctx.mtsRecordingAuditPoll_=(status,note,id,operation)=>
    reports.push({status,note,id,operation});
  const result=f.ctx.mtsRecordingSchedulePoll();
  assert.equal(result.mode,'poll');
  assert.equal(started[0],'poll-02.11.2026_14-39-05-814');
  assert.equal(started.at(-1),'previous','restore previous audit scope');
  assert.equal(reports[0].id,started[0]);
  assert.equal(reports[0].operation,'Проверка 10 мин');
  assert.equal(reports[0].status,'выполнено');
});

test('confirmed failed Yandex upload wakes the poll only when retry is due',()=>{
  const f=fixture({active:false,autoUpload:true});
  f.rows[0]=['completed','91','disk:/Private/item.mp4','Ошибка загрузки',
    'Операция завершилась с ошибкой','','15','100'];
  f.ctx.mtsYdRetryReady_=()=>false;
  assert.equal(f.ctx.mtsRecordingSchedulePoll().skipped,true);
  assert.deepEqual(f.calls,[],'no MTS record discovery during idle');
  f.ctx.mtsYdRetryReady_=c=>{
    assert.equal(c.get('Яндекс: статус'),'Ошибка загрузки');
    return true;
  };
  assert.equal(f.ctx.mtsRecordingSchedulePoll().mode,'poll');
  assert.deepEqual(f.calls,['index','check','convert','upload','uploadCheck']);
  assert.equal(f.calls.includes('discover'),false);
});
test('legacy daily handlers and poll share one discovery per slot',()=>{
  const f=fixture({active:false,autoUpload:true,completedSlot:false});
  assert.equal(f.ctx.mtsRecordingScheduleMorning().mode,'discover');
  assert.equal(f.ctx.mtsRecordingScheduleAfternoon().skipped,true);
  assert.equal(f.ctx.mtsRecordingSchedulePoll().skipped,true);
  assert.equal(f.calls.filter(x=>x==='discover').length,1);
});

test('fallback discovers new recordings at the three daily windows only',()=>{
  for(const at of [{hour:9,minute:14},{hour:16,minute:14},{hour:21,minute:14}]){
    const f=fixture({...at,active:false,completedSlot:false});
    assert.equal(f.ctx.mtsRecordingSchedulePoll().skipped,true);
    assert.deepEqual(f.calls,[],'no discovery before the agreed search time');
  }
  for(const at of [{hour:9,minute:15},{hour:16,minute:15},{hour:21,minute:15}]){
    const f=fixture({...at,active:false,completedSlot:false});
    const result=f.ctx.mtsRecordingSchedulePoll();
    assert.equal(result.mode,'poll');
    assert.equal(result.discover.added,1);
    assert.deepEqual(f.calls,['index','discover','check','convert','uploadCheck']);
    assert.equal(f.properties.get('MTS_RECORD_DISCOVERY_COMPLETED_SLOT'),
      '2026-10-29-'+(at.hour===9?'morning':at.hour===16?'afternoon':'21:15'));
    const quiet=f.ctx.mtsRecordingSchedulePoll();
    assert.equal(quiet.skipped,true,'no second discovery in the same window');
    assert.equal(f.calls.filter(c=>c==='discover').length,1);
  }
});

test('afternoon window discovers again after a successful morning window',()=>{
  const f=fixture({hour:16,minute:15,active:false,completedSlot:false});
  f.properties.set('MTS_RECORD_DISCOVERY_COMPLETED_SLOT','2026-10-29-morning');
  assert.equal(f.ctx.mtsRecordingSchedulePoll().discover.added,1);
  assert.equal(f.properties.get('MTS_RECORD_DISCOVERY_COMPLETED_SLOT'),
    '2026-10-29-afternoon');
  assert.equal(f.ctx.mtsRecordingSchedulePoll().skipped,true);
});

test('blocked full-cycle stage can be bypassed for independent discovery without any pending uploads',()=>{
  const f=fixture({active:false,completedSlot:false,hour:10});
  const result=f.ctx.mtsRecordingSchedulePoll();
  assert.equal(result.discover.complete,true);
  assert.equal(f.calls.includes('discover'),true);
  assert.equal(f.calls.includes('partners'),false);
  assert.equal(f.calls.includes('meetings'),false);
});

test('incomplete owner scan continues in same window, then stops when confirmed',()=>{
  const f=fixture({active:false,completedSlot:false,hour:10,discoveryComplete:false});
  assert.equal(f.ctx.mtsRecordingSchedulePoll().discover.complete,false);
  assert.equal(f.properties.get('MTS_RECORD_DISCOVERY_COMPLETED_SLOT'),undefined);
  assert.equal(f.ctx.mtsRecordingSchedulePoll().discover.complete,false);
  assert.equal(f.calls.filter(x=>x==='discover').length,2);
  f.ctx.mtsAutoDiscover_=()=>{
    f.calls.push('discover');return {owners:2,checked:2,complete:true,added:0};
  };
  assert.equal(f.ctx.mtsRecordingSchedulePoll().discover.complete,true);
  assert.equal(f.ctx.mtsRecordingSchedulePoll().skipped,true);
  assert.equal(f.calls.filter(x=>x==='discover').length,3);
});

test('a failed discovery is retried no earlier than 30 minutes within same window',()=>{
  const f=fixture({active:false,completedSlot:false,hour:10});
  f.ctx.mtsAutoDiscover_=()=>{f.calls.push('discover');throw Error('MTS outage');};
  assert.throws(()=>f.ctx.mtsRecordingSchedulePoll(),/MTS outage/);
  assert.equal(f.ctx.mtsRecordingSchedulePoll().skipped,true);
  assert.equal(f.calls.filter(x=>x==='discover').length,1);
  const retry=JSON.parse(f.properties.get('MTS_RECORD_DISCOVERY_RETRY_V1'));
  assert.equal(retry.slot,'2026-10-29-morning');
  f.properties.set('MTS_RECORD_DISCOVERY_RETRY_V1',
    JSON.stringify({slot:retry.slot,after:Date.now()-1}));
  f.ctx.mtsAutoDiscover_=()=>{f.calls.push('discover');
    return {owners:1,checked:1,complete:true,added:1};};
  assert.equal(f.ctx.mtsRecordingSchedulePoll().discover.added,1);
  assert.equal(f.calls.filter(x=>x==='discover').length,2);
});

test('weekends and gaps before configured slots never discover new recordings',()=>{
  for(const scenario of [
    {weekday:'2026-10-31',hour:10,minute:25},
    {hour:18,minute:0},{hour:8,minute:55}
  ]){
    const f=fixture({...scenario,active:false,completedSlot:false});
    assert.equal(f.ctx.mtsRecordingSchedulePoll().skipped,true);
    assert.deepEqual(f.calls,[]);
  }
});

function policy(overrides={}){
  return {version:1,meetings:'work',discover:'work',convert:'work',
    check:'always',upload:'always',uploadCheck:'always',...overrides};
}
test('saved work-only policy disables nighttime polling without rebuilding triggers',()=>{
  const f=fixture({hour:20,schedulePolicy:policy({
    check:'work',upload:'work',uploadCheck:'work'
  })});
  assert.equal(f.ctx.mtsRecordingSchedulePoll().skipped,true);
  assert.deepEqual(f.calls,[]);
  f.properties.set('MTS_RECORD_WORKFLOW_SCHEDULE_V1',JSON.stringify(policy()));
  assert.equal(f.ctx.mtsRecordingSchedulePoll().mode,'poll');
  assert.deepEqual(f.calls,['check','uploadCheck']);
});
test('unsaved default processes unconverted backlog on weekends, no extra discovery',()=>{
  const f=fixture({weekday:'2026-10-31',hour:23,active:false});
  f.rows[0]=['Найдена, не конвертирована','','','','','','15','100'];
  const out=f.ctx.mtsRecordingSchedulePoll();
  assert.equal(out.mode,'poll');
  assert.deepEqual(f.calls,['index','check','convert','uploadCheck']);
  assert.equal(f.calls.includes('discover'),false);
});
test('an explicitly saved work-only convert policy is honored on weekends',()=>{
  const f=fixture({weekday:'2026-10-31',hour:23,active:false,
    schedulePolicy:policy({convert:'work'})});
  f.rows[0]=['Найдена, не конвертирована','','','','','','15','100'];
  assert.equal(f.ctx.mtsRecordingSchedulePending_(),false);
  assert.equal(f.ctx.mtsRecordingSchedulePoll().skipped,true);
  assert.equal(f.calls.length,0);
});
test('convert may be enabled overnight explicitly without enabling discovery',()=>{
  const f=fixture({hour:23,active:false,schedulePolicy:policy({convert:'always'})});
  f.rows[0]=['Найдена, не конвертирована','','','','','','15','100'];
  const r=f.ctx.mtsRecordingSchedulePoll();
  assert.equal(r.mode,'poll');
  assert.deepEqual(f.calls,['index','check','convert','uploadCheck']);
  assert.equal(f.calls.includes('discover'),false);
});
test('night upload respects separate Yandex opt-in and operation switch',()=>{
  const f=fixture({hour:21,autoUpload:true,active:false});
  f.rows[0]=['completed','91','','','','','15','100'];
  const result=f.ctx.mtsRecordingSchedulePoll();
  assert.equal(result.mode,'poll');
  assert.deepEqual(f.calls,['index','check','convert','upload','uploadCheck']);
  const off=fixture({hour:21,autoUpload:true,active:false,schedulePolicy:policy({upload:'off'})});
  off.rows[0]=['completed','91','','','','','15','100'];
  assert.equal(off.ctx.mtsRecordingSchedulePoll().skipped,true);
  assert.deepEqual(off.calls,[]);
});
test('canceled rows never become automatic nighttime retries',()=>{
  const f=fixture({hour:22,autoUpload:true});
  f.rows[0]=['canceled','91','','','','','15','100'];
  assert.equal(f.ctx.mtsRecordingSchedulePending_(),false);
  assert.equal(f.ctx.mtsRecordingSchedulePoll().skipped,true);
  assert.deepEqual(f.calls,[]);
});
test('disabled discovery cannot run in a daytime fallback slot',()=>{
  const f=fixture({hour:10,active:false,completedSlot:false,
    schedulePolicy:policy({discover:'off'})});
  assert.equal(f.ctx.mtsRecordingSchedulePoll().skipped,true);
  assert.equal(f.ctx.mtsRecordingScheduleMorning().skipped,true);
  assert.deepEqual(f.calls,[]);
});
test('invalid schedule fails closed before invoking any automatic worker',()=>{
  const f=fixture({hour:20,schedulePolicy:{...policy(),check:'invented'}});
  assert.throws(()=>f.ctx.mtsRecordingSchedulePoll(),/режим расписания/);
  assert.deepEqual(f.calls,[]);
});

test('ten-minute poll refreshes monitoring even when no recording tasks remain',()=>{
 const f=fixture({active:false,completedSlot:true});
 f.ctx.mtsMonitorRefresh_=()=>{f.calls.push('monitor');return {checked:true};};
 assert.equal(f.ctx.mtsRecordingSchedulePoll().skipped,true);
 assert.deepEqual(f.calls,['monitor'],
   'read-only partner reconciliation must run independently of conversion backlog');
});
test('failure in a recording operation does not suppress independent monitor refresh',()=>{
 const f=fixture({active:true});
 f.ctx.mtsAutoCheckConversions_=()=>{throw Error('MTS temporarily unavailable');};
 f.ctx.mtsMonitorRefresh_=()=>{f.calls.push('monitor');};
 assert.throws(()=>f.ctx.mtsRecordingSchedulePoll(),/temporarily unavailable/);
 assert.ok(f.calls.includes('monitor'));
});

test('evening discovery does not extend other work-only operations',()=>{
 const f=fixture({hour:21,minute:15,active:false,completedSlot:false,
   schedulePolicy:policy({check:'work',upload:'work',uploadCheck:'work'})});
 assert.equal(f.ctx.mtsRecordingScheduleAllowed_('meetings'),false);
 assert.equal(f.ctx.mtsRecordingScheduleAllowed_('convert'),false);
 assert.equal(f.ctx.mtsRecordingScheduleAllowed_('discover'),true);
 assert.equal(f.ctx.mtsRecordingSchedulePoll().discover.complete,true);
 assert.deepEqual(f.calls,['index','discover']);
 assert.equal(f.ctx.mtsRecordingSchedulePoll().skipped,true);
 assert.equal(f.triggers.length,0);
});
test('editing times in properties takes effect without installing triggers',()=>{
 const f=fixture({hour:21,minute:15,active:false,completedSlot:false});
 f.properties.set('MTS_RECORD_DISCOVERY_TIMES','09:15, 16:15, 22:00');
 assert.equal(f.ctx.mtsRecordingSchedulePoll().skipped,true);
 f.properties.set('MTS_RECORD_DISCOVERY_TIMES','21:00,09:15');
 assert.equal(f.ctx.mtsRecordingSchedulePoll().discover.complete,true);
 assert.equal(f.properties.get('MTS_RECORD_DISCOVERY_COMPLETED_SLOT'),'2026-10-29-21:00');
 assert.equal(f.ctx.mtsRecordingSchedulePoll().skipped,true);
 assert.equal(f.triggers.length,0);
});
test('disabled discovery stays disabled at the evening slot',()=>{
 const f=fixture({hour:21,minute:15,active:false,completedSlot:false,
   schedulePolicy:policy({discover:'off'})});
 assert.equal(f.ctx.mtsRecordingSchedulePoll().skipped,true);
 assert.deepEqual(f.calls,[]);
});
test('custom times are validated, sorted, and reject too-close slots',()=>{
 const f=fixture();
 assert.deepEqual(Array.from(f.ctx.mtsRecordingDiscoveryParseTimes_('21:15, 09:15,16:15')),['09:15','16:15','21:15']);
 for(const bad of ['','9:15','24:00','09:99','09:15,09:15','09:15,09:20','23:45'])
   assert.throws(()=>f.ctx.mtsRecordingDiscoveryParseTimes_(bad),/MTS_RECORD_DISCOVERY_TIMES/);
});

test('existing poll requests local timing synchronization only after conversion work',()=>{
 const f=fixture();
 f.ctx.mtsMonitorRefresh_=sync=>{assert.equal(sync,true);f.calls.push('local timing and monitor');};
 f.ctx.mtsRecordingSchedulePoll();
 assert.deepEqual(f.calls,['index','check','convert','uploadCheck','local timing and monitor']);
});
