/**
 * Configurable recording scheduler backed by shared Script Properties.
 *
 * Two daily discovery runs plus a cheap ten-minute check for pending jobs.
 * Existing whole-cycle automation is NEVER invoked here.
 * Installing triggers alone does not enable any business operation.
 */
const MTS_RECORD_SCHEDULE=Object.freeze({
  zone:'Europe/Moscow',
  firstHour:9,secondHour:16,endHour:18,
  flags:['MTS_AUTO_ENABLED','MTS_AUTO_RECORDINGS','MTS_RECORD_SCHEDULE_ENABLED'],
  uploadFlag:'MTS_RECORD_AUTO_UPLOAD',
  configKey:'MTS_RECORD_WORKFLOW_SCHEDULE_V1',
  handlers:['mtsRecordingScheduleMorning','mtsRecordingScheduleAfternoon','mtsRecordingSchedulePoll'],
  oldHandlers:['mtsCycleScheduled','mtsAutoDaily','mtsAutoPartnerDaily','mtsAutoMeetingDaily'],
  maxMs:150000
});
/** Two daily search windows; fallback is executed by the existing 10-minute poll.
 * This does not add a third discovery time or a new user-owned trigger.
 */
const MTS_RECORD_DISCOVERY=Object.freeze({
  slotKey:'MTS_RECORD_DISCOVERY_COMPLETED_SLOT',
  lastAtKey:'MTS_RECORD_DISCOVERY_LAST_AT',
  lastAddedKey:'MTS_RECORD_DISCOVERY_LAST_ADDED',
  retryKey:'MTS_RECORD_DISCOVERY_RETRY_V1',
  retryMs:30*60000
});
function mtsRecordingScheduleProps_(){return PropertiesService.getScriptProperties();}
/**
 * The single durable operations policy. The 'work' window is Moscow weekdays
 * 09:00-18:00; the existing two daily discovery/meeting slots are unchanged.
 * Missing policy uses 24/7 conversion, checks and uploads; discovery and
 * meeting/partner cycles still run in their configured weekday windows.
 * Explicitly saved work/off policies are never overridden.
 */
const MTS_RECORD_SCHEDULE_DEFAULTS=Object.freeze({
  version:1,meetings:'work',discover:'work',convert:'always',
  check:'always',upload:'always',uploadCheck:'always'
});
function mtsRecordingScheduleValidate_(value){
  if(!value||typeof value!=='object'||Array.isArray(value)||
     Object.keys(value).sort().join('|')!==
       Object.keys(MTS_RECORD_SCHEDULE_DEFAULTS).sort().join('|')||
     value.version!==1)
    throw Error('Некорректный формат расписания MTS_RECORD_WORKFLOW_SCHEDULE_V1.');
  for(const key of ['meetings','discover','convert','check','upload','uploadCheck']){
    const choices=(key==='meetings'||key==='discover')?['work','off']:['work','always','off'];
    if(!choices.includes(value[key]))
      throw Error('Недопустимый режим расписания: '+key+'.');
  }
  return {...value};
}
function mtsRecordingScheduleConfig_(){
  const raw=mtsRecordingScheduleProps_().getProperty(MTS_RECORD_SCHEDULE.configKey);
  if(!raw)return {...MTS_RECORD_SCHEDULE_DEFAULTS};
  let data;
  try{data=JSON.parse(raw);}catch(_){
    throw Error('Повреждены настройки расписания; исправьте их через настройки GAS.');
  }
  return mtsRecordingScheduleValidate_(data);
}
function mtsRecordingScheduleAllowed_(operation,at){
  const policy=mtsRecordingScheduleConfig_();
  if(!Object.prototype.hasOwnProperty.call(policy,operation)||operation==='version')
    throw Error('Неизвестная операция расписания: '+operation);
  return policy[operation]==='always'||
    (policy[operation]==='work'&&mtsRecordingScheduleWindow_(at));
}
function mtsRecordingScheduleModes_(at){
  const policy=mtsRecordingScheduleConfig_(),work=mtsRecordingScheduleWindow_(at);
  const result={};
  for(const name of ['meetings','discover','convert','check','upload','uploadCheck'])
    result[name]=policy[name]==='always'||(policy[name]==='work'&&work);
  return result;
}
function mtsRecordingDiscoverySlot_(at){
  const date=at||new Date(),zone=MTS_RECORD_SCHEDULE.zone;
  const day=Utilities.formatDate(date,zone,'yyyy-MM-dd');
  const hour=Number(Utilities.formatDate(date,zone,'H'));
  const minute=Number(Utilities.formatDate(date,zone,'m'));
  const weekday=new Date(day+'T12:00:00Z').getUTCDay();
  if(weekday<1||weekday>5||hour<9||hour>=18)return null;
  const afternoon=hour>=16;
  const windowStart=afternoon?16:9;
  return {id:day+(afternoon?'-afternoon':'-morning'),
    eligible:hour>windowStart||(hour===windowStart&&minute>=15)};
}
function mtsRecordingDiscoveryCompleted_(at){
  const slot=mtsRecordingDiscoverySlot_(at);
  return !!slot&&mtsRecordingScheduleProps_().getProperty(
    MTS_RECORD_DISCOVERY.slotKey)===slot.id;
}
function mtsRecordingDiscoveryDue_(at){
  const now=at||new Date(),slot=mtsRecordingDiscoverySlot_(now);
  if(!slot||!slot.eligible||!mtsRecordingScheduleAllowed_('discover',now)||
     mtsRecordingDiscoveryCompleted_(now))return false;
  let retry=null;
  try{retry=JSON.parse(mtsRecordingScheduleProps_().getProperty(
    MTS_RECORD_DISCOVERY.retryKey)||'null');}catch(_){}
  return !retry||retry.slot!==slot.id||!Number.isFinite(Number(retry.after))||
    now.getTime()>=Number(retry.after);
}
function mtsRecordingDiscoveryRetry_(at){
  const now=at||new Date(),slot=mtsRecordingDiscoverySlot_(now);
  if(!slot)return;
  mtsRecordingScheduleProps_().setProperty(MTS_RECORD_DISCOVERY.retryKey,
    JSON.stringify({slot:slot.id,after:now.getTime()+MTS_RECORD_DISCOVERY.retryMs}));
}
function mtsRecordingDiscoveryMark_(report,at){
  if(!report||report.complete!==true)return false;
  const now=at||new Date(),slot=mtsRecordingDiscoverySlot_(now);
  if(!slot)return false;
  const p=mtsRecordingScheduleProps_();
  p.setProperty(MTS_RECORD_DISCOVERY.slotKey,slot.id);
  p.setProperty(MTS_RECORD_DISCOVERY.lastAtKey,now.toISOString());
  p.setProperty(MTS_RECORD_DISCOVERY.lastAddedKey,String(report.added||0));
  p.deleteProperty(MTS_RECORD_DISCOVERY.retryKey);
  return true;
}
function mtsRecordingDiscoveryState_(){
  const p=mtsRecordingScheduleProps_();
  return {completedSlot:p.getProperty(MTS_RECORD_DISCOVERY.slotKey)||'нет',
    lastAt:p.getProperty(MTS_RECORD_DISCOVERY.lastAtKey)||'нет',
    lastAdded:p.getProperty(MTS_RECORD_DISCOVERY.lastAddedKey)||'нет'};
}
function mtsRecordingScheduleEnabled_(){
  const p=mtsRecordingScheduleProps_();
  return MTS_RECORD_SCHEDULE.flags.every(k=>p.getProperty(k)==='true');
}
/** Fixed Moscow daytime window for 'work' policy; overnight queue may run. */
function mtsRecordingScheduleWindow_(date){
  const now=date||new Date();
  const day=Utilities.formatDate(now,MTS_RECORD_SCHEDULE.zone,'yyyy-MM-dd');
  const hour=Number(Utilities.formatDate(now,MTS_RECORD_SCHEDULE.zone,'H'));
  const weekday=new Date(day+'T12:00:00Z').getUTCDay();
  return weekday>=1&&weekday<=5&&hour>=MTS_RECORD_SCHEDULE.firstHour&&
    hour<MTS_RECORD_SCHEDULE.endHour;
}
/** Sheet-only query; no API calls and no tab creation if no jobs exist. */
function mtsRecordingSchedulePending_(allowed){
  allowed=allowed||mtsRecordingScheduleModes_();
  const sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(MTS_REC.sheetName);
  if(!sh||sh.getLastRow()<2)return false;
  const map=mtsRecColumns_(sh),key=k=>map[mtsRoomsNormalize_(k)]||0;
  const id=key('ID конвертации'),status=key('Статус конвертации');
  const recordId=key('ID записи'),sessionId=key('ID сессии');
  const ypath=key('Яндекс: путь'),ystatus=key('Яндекс: статус');
  const yerror=key('Яндекс: ошибка'),yurl=key('Яндекс: ссылка');
  if(!status)return false;
  const rows=sh.getRange(2,1,sh.getLastRow()-1,sh.getLastColumn()).getDisplayValues();
  const autoUpload=mtsRecordingScheduleProps_().getProperty(MTS_RECORD_SCHEDULE.uploadFlag)==='true';
  return rows.some(r=>{
    const at=k=>k?String(r[k-1]||'').trim():'';
    const state=at(status).toLowerCase();
    if(allowed.check&&id&&at(id)&&
       !['completed','failed','canceled','cancelled','повтор конвертации'].includes(state))return true;
    if(allowed.convert&&['найдена, не конвертирована','повтор конвертации'].includes(state)&&
       /^\d+$/.test(at(recordId))&&at(sessionId))
      return true; // other owner's slot may become free
    if(allowed.uploadCheck&&ypath&&at(ypath)&&ystatus&&
       !['Загружено','Ошибка загрузки'].includes(at(ystatus)))return true;
    if(allowed.upload&&autoUpload&&state==='completed'&&!at(ypath)&&!at(ystatus)&&
       !at(yerror)&&!at(yurl))return true;
    // A confirmed failed operation becomes pending only when its bounded
    // backoff has expired. This does not search for new MTS records.
    if(allowed.upload&&autoUpload&&at(ystatus)==='Ошибка загрузки'&&
       typeof mtsYdRetryReady_==='function'&&
       mtsYdRetryReady_({get:name=>at(key(name))}))return true;
    return false;
  });
}
/**
 * Human-readable, millisecond-precision audit ID in the same Moscow timezone
 * as the connector schedule. IDs are created once at run start and reused for
 * that run's summary and all individual recording events.
 *
 * Never rewrite historical run IDs: they are durable audit correlation keys.
 */
function mtsRecordingRunId_(mode,at){
  if(!['poll','discover'].includes(mode))
    throw Error('Неизвестный режим обработки записей.');
  return mode+'-'+Utilities.formatDate(at,MTS_RECORD_SCHEDULE.zone,
    'dd.MM.yyyy_HH-mm-ss-SSS');
}
function mtsRecordingScheduleRun_(mode){
  if(!['discover','poll'].includes(mode))throw Error('Неизвестный режим обработки записей.');
  // A stable ID joins the poll summary with per-record status transitions.
  const runId=mtsRecordingRunId_(mode,new Date());
  const log=(status,note)=>{
    if(typeof mtsRecordingAuditPoll_==='function')
      mtsRecordingAuditPoll_(status,note,runId,
        mode==='poll'?'Проверка 10 мин':'Поиск записей');
  };
  if(!mtsRecordingScheduleEnabled_())return {skipped:true,reason:'Автоматизация записей выключена'};
  const allowed=mtsRecordingScheduleModes_(new Date());
  if(mode==='discover'&&!allowed.discover)
    return {skipped:true,reason:'Поиск записей выключен расписанием'};
  if(mode==='poll'&&!['discover','convert','check','upload','uploadCheck']
    .some(name=>allowed[name]))
    return {skipped:true,reason:'Операции в это время выключены'};
  // The full-cycle runner owns partner/meeting updates and may also work on
  // recordings. Avoid simultaneous independent recording API operations.
  if(mode==='poll'){
    let lease=null;
    try{lease=JSON.parse(mtsRecordingScheduleProps_().getProperty('MTS_CYCLE_LEASE_V1')||'null');}
    catch(_){}
    if(lease&&Number(lease.until)>Date.now()){
      log('пропущено','Выполняется полный цикл');
      return {skipped:true,reason:'Выполняется полный цикл'};
    }
  }
  // Twice-daily fallback: the full cycle can be blocked before its records
  // stage, but a due search must still run at ~09:15 and ~16:15 Moscow.
  // All other empty 10-minute ticks remain sheet-only with no MTS API calls.
  const discoverDue=mode==='poll'&&mtsRecordingDiscoveryDue_(new Date());
  if(mode==='poll'&&!discoverDue&&!mtsRecordingSchedulePending_(allowed))
    return {skipped:true,reason:'Нет активных задач и нового окна поиска'};
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(1000)){
    log('пропущено','Другая обработка записей выполняется');
    return {skipped:true,reason:'Другая обработка записей выполняется'};
  }
  const previous=typeof mtsAuditRun_==='function'?mtsAuditRun_(runId):'';
  // Re-check after acquiring the lock: another scheduled stage may have
  // completed the same window since the initial poll decision.
  const doDiscover=mode==='poll'&&mtsRecordingDiscoveryDue_(new Date());
  try{
    const ctx={index:(allowed.convert||mode==='discover'||doDiscover)?
      mtsAutoIndex_():new Map(),deadline:Date.now()+MTS_RECORD_SCHEDULE.maxMs};
    const report={mode,at:new Date().toISOString()};
    // No partner sync, no meeting creation/updates, no public link publishing.
    if(mode==='discover'||doDiscover){
      report.discover=mtsAutoDiscover_(ctx);
      if(doDiscover){
        const d=report.discover;
        if(d.complete)mtsRecordingDiscoveryMark_(d);
        const summary='Автопоиск: владельцев '+(d.owners||0)+
          ', МТС вернул '+(d.remote||0)+
          ', совпало со встречами '+(d.matched||0)+
          ', добавлено в «МТС Записи» '+(d.added||0)+
          ', проверка завершена '+(d.complete?'да':'нет');
        if(typeof mtsRecordingAuditPoll_==='function')
          mtsRecordingAuditPoll_('выполнено',summary,runId,'Поиск записей');
      }
    }
    if(allowed.check&&Date.now()<ctx.deadline)report.check=mtsAutoCheckConversions_(ctx);
    if(allowed.convert&&Date.now()<ctx.deadline)report.convert=mtsAutoConvert_(ctx);
    if(allowed.upload&&
       mtsRecordingScheduleProps_().getProperty(MTS_RECORD_SCHEDULE.uploadFlag)==='true'&&
       Date.now()<ctx.deadline)report.upload=mtsAutoUpload_(ctx);
    if(allowed.uploadCheck&&Date.now()<ctx.deadline)
      report.uploadCheck=mtsAutoCheckUploads_(ctx);
    Logger.log(JSON.stringify(report));
    log('выполнено',(report.discover
        ?'Новых записей: '+(report.discover.added||0)+', ':'')+
      'MP4 проверено: '+(report.check?.checked||0)+
      ', готово: '+(report.check?.done||0)+
      ', запущено конвертаций: '+(report.convert?.started||0)+
      ', отправлено на Яндекс: '+(report.upload?.uploaded||0)+
      ', повторов Яндекса: '+(report.upload?.retried||0)+
      ', проверено загрузок: '+(report.uploadCheck?.checked||0)+
      ', подтверждено загрузок: '+(report.uploadCheck?.done||0));
    return report;
  }catch(e){
    // A failing owner query must not hammer the API at every poll.
    // The next permitted try remains in the SAME morning/afternoon window.
    if(doDiscover)mtsRecordingDiscoveryRetry_();
    // Keep API error details in restricted Apps Script Executions; never
    // inadvertently copy OAuth-bearing URLs or headers to the sheet.
    log('ошибка','Ошибка проверки записей. Подробности: Apps Script → Выполнения');
    throw e;
  }finally{
    if(typeof mtsAuditRun_==='function')mtsAuditRun_(previous);
    lock.releaseLock();
  }
}
function mtsRecordingScheduleMorning(){return mtsRecordingScheduleRun_('discover');}
function mtsRecordingScheduleAfternoon(){return mtsRecordingScheduleRun_('discover');}
function mtsRecordingSchedulePoll(){
  try{return mtsRecordingScheduleRun_('poll');}
  finally{
    // Local operational view refresh is independent of recording/MP4 work.
    // Partner API reconciliation runs on its own daily trigger, not here.
    if(typeof mtsMonitorRefresh_==='function'){
      try{mtsMonitorRefresh_();}
      catch(e){Logger.log('МТС Контроль: не удалось обновить мониторинг.');}
    }
  }
}
/**
 * Install scheduler, but DO NOT enable it. Gates are configured via script
 * properties after test deployment and an explicit pilot approval.
 */
function mtsRecordingScheduleInstall_(){
  const all=ScriptApp.getProjectTriggers();
  const existing=new Set(all.map(t=>t.getHandlerFunction()));
  const conflict=MTS_RECORD_SCHEDULE.oldHandlers.find(h=>existing.has(h));
  if(conflict)throw Error('Обнаружен старый триггер «'+conflict+
    '». Удалите или отключите его перед установкой расписания записей.');
  for(const [handler,hour] of [
    ['mtsRecordingScheduleMorning',MTS_RECORD_SCHEDULE.firstHour],
    ['mtsRecordingScheduleAfternoon',MTS_RECORD_SCHEDULE.secondHour]
  ])if(!existing.has(handler))
    ScriptApp.newTrigger(handler).timeBased().everyDays(1).atHour(hour)
      .nearMinute(15).inTimezone(MTS_RECORD_SCHEDULE.zone).create();
  if(!existing.has('mtsRecordingSchedulePoll'))
    ScriptApp.newTrigger('mtsRecordingSchedulePoll').timeBased().everyMinutes(10).create();
  return {installed:MTS_RECORD_SCHEDULE.handlers.length,enabled:mtsRecordingScheduleEnabled_()};
}
function mtsRecordingScheduleInstallFromMenu(){
  const ui=SpreadsheetApp.getUi();
  if(ui.alert('Расписание записей',
    'Подготовить два ежедневных поиска (~09:15 и ~16:15 МСК) и проверку каждые 10 минут? '+
    'Ночью и в выходные выполняются только разрешённые настройки операции. '+
    'Триггеры не включают автоматизацию, пока не настроены разрешающие свойства.',
    ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
  const r=mtsRecordingScheduleInstall_();
  ui.alert('Установлены триггеры записей: '+r.installed+
    '. Запуски '+(r.enabled?'РАЗРЕШЕНЫ':'ВЫКЛЮЧЕНЫ')+
    '. Для включения: MTS_AUTO_ENABLED=true, MTS_AUTO_RECORDINGS=true, '+
    'MTS_RECORD_SCHEDULE_ENABLED=true. Автоматическая загрузка на Яндекс '+
    'включается отдельно: MTS_RECORD_AUTO_UPLOAD=true.');
}
function mtsRecordingScheduleDisableFromMenu(){
  const ui=SpreadsheetApp.getUi();
  if(ui.alert('Отключить расписание записей',
    'Выключить только расписание записей и удалить три соответствующих триггера? '+
    'Существующие конвертации на серверах МТС Линк не будут остановлены.',
    ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
  mtsRecordingScheduleProps_().setProperty('MTS_RECORD_SCHEDULE_ENABLED','false');
  for(const t of ScriptApp.getProjectTriggers())
    if(MTS_RECORD_SCHEDULE.handlers.includes(t.getHandlerFunction()))ScriptApp.deleteTrigger(t);
  ui.alert('Расписание записей отключено. Другие триггеры не затронуты.');
}
