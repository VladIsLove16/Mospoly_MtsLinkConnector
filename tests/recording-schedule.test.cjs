'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs'),vm=require('node:vm'),path=require('node:path');
const source=fs.readFileSync(path.resolve(__dirname,'../src/RecordingSchedule.js'),'utf8');
function fixture({weekday='2026-10-29',hour=10,active=true,enabled=true,autoUpload=false,existing=[]}={}){
  const calls=[],properties=new Map(),triggers=existing.map(handler=>({getHandlerFunction:()=>handler}));
  if(enabled)for(const key of ['MTS_AUTO_ENABLED','MTS_AUTO_RECORDINGS','MTS_RECORD_SCHEDULE_ENABLED'])
    properties.set(key,'true');
  if(autoUpload)properties.set('MTS_RECORD_AUTO_UPLOAD','true');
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
    Utilities:{formatDate:(_d,_zone,pattern)=>pattern==='yyyy-MM-dd'?weekday:String(hour)},
    SpreadsheetApp:{getActiveSpreadsheet:()=>book},
    MTS_REC:{sheetName:'МТС Записи'},
    mtsRecColumns_:()=>Object.fromEntries(headers.map((v,i)=>[v.toLowerCase(),i+1])),
    mtsRoomsNormalize_:v=>String(v).toLowerCase(),
    mtsAutoIndex_:()=>{calls.push('index');return new Map();},
    mtsAutoDiscover_:()=>{calls.push('discover');return {complete:true,added:1};},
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
test('outside Moscow work hours and on weekends no requests occur',()=>{
  for(const scenario of [{hour:8},{hour:18},{weekday:'2026-10-31',hour:11}]){
    const f=fixture(scenario);
    assert.equal(f.ctx.mtsRecordingScheduleMorning().skipped,true);
    assert.equal(f.ctx.mtsRecordingSchedulePoll().skipped,true);
    assert.equal(f.calls.length,0);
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
  const f=fixture();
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
test('morning and afternoon discovery run independently of idle conversion queue',()=>{
  const f=fixture({active:false,autoUpload:true});
  assert.equal(f.ctx.mtsRecordingSchedulePoll().skipped,true);
  assert.equal(f.ctx.mtsRecordingScheduleMorning().mode,'discover');
  assert.equal(f.ctx.mtsRecordingScheduleAfternoon().mode,'discover');
  assert.equal(f.calls.filter(x=>x==='discover').length,2);
});
