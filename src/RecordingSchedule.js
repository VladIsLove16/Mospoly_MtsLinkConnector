/**
 * Recording-only working-hours scheduler.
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
  handlers:['mtsRecordingScheduleMorning','mtsRecordingScheduleAfternoon','mtsRecordingSchedulePoll'],
  oldHandlers:['mtsCycleScheduled','mtsAutoDaily','mtsAutoPartnerDaily','mtsAutoMeetingDaily'],
  maxMs:150000
});
/** Independent discovery fallback: scheduled full cycles can be blocked by prior stages. */
const MTS_RECORD_DISCOVERY=Object.freeze({
  nextKey:'MTS_RECORD_DISCOVERY_NEXT_AT',
  lastKey:'MTS_RECORD_DISCOVERY_LAST_AT',
  resultKey:'MTS_RECORD_DISCOVERY_LAST_RESULT',
  intervalMs:120*60000,
  retryMs:30*60000,
  continueMs:10*60000
});
function mtsRecordingScheduleProps_(){return PropertiesService.getScriptProperties();}
function mtsRecordingDiscoveryDue_(now){
  const next=Number(mtsRecordingScheduleProps_().getProperty(MTS_RECORD_DISCOVERY.nextKey));
  return !Number.isFinite(next)||next<=0||(now||Date.now())>=next;
}
function mtsRecordingDiscoveryPlan_(ms,reason){
  const props=mtsRecordingScheduleProps_();
  props.setProperty(MTS_RECORD_DISCOVERY.nextKey,String(Date.now()+ms));
  if(reason)props.setProperty(MTS_RECORD_DISCOVERY.resultKey,String(reason).slice(0,170));
}
function mtsRecordingDiscoveryStatus_(){
  const props=mtsRecordingScheduleProps_();
  const last=props.getProperty(MTS_RECORD_DISCOVERY.lastKey);
  const result=props.getProperty(MTS_RECORD_DISCOVERY.resultKey);
  const next=Number(props.getProperty(MTS_RECORD_DISCOVERY.nextKey));
  const show=s=>{
    const date=new Date(s);
    return Number.isFinite(date.getTime())
      ?Utilities.formatDate(date,MTS_RECORD_SCHEDULE.zone,'dd.MM.yyyy HH:mm')
      :'нет данных';
  };
  return {last:last?show(last):'ещё не выполнялся',
    next:next>0?show(next):'при ближайшей десятиминутной проверке',
    result:result||'нет данных'};
}
function mtsRecordingScheduleEnabled_(){
  const p=mtsRecordingScheduleProps_();
  return MTS_RECORD_SCHEDULE.flags.every(k=>p.getProperty(k)==='true');
}
/** Wall clock in Moscow. Weekends and nights never call the MTS or Yandex API. */
function mtsRecordingScheduleWindow_(date){
  const now=date||new Date();
  const day=Utilities.formatDate(now,MTS_RECORD_SCHEDULE.zone,'yyyy-MM-dd');
  const hour=Number(Utilities.formatDate(now,MTS_RECORD_SCHEDULE.zone,'H'));
  const weekday=new Date(day+'T12:00:00Z').getUTCDay();
  return weekday>=1&&weekday<=5&&hour>=MTS_RECORD_SCHEDULE.firstHour&&
    hour<MTS_RECORD_SCHEDULE.endHour;
}
/** Sheet-only query; no API calls and no tab creation if no jobs exist. */
function mtsRecordingSchedulePending_(){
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
    if(id&&at(id)&&!['completed','failed','canceled','cancelled'].includes(state))return true;
    if(state==='найдена, не конвертирована'&&/^\d+$/.test(at(recordId))&&at(sessionId))
      return true; // other owner's slot may become free
    if(ypath&&at(ypath)&&ystatus&&
       !['Загружено','Ошибка загрузки'].includes(at(ystatus)))return true;
    if(autoUpload&&state==='completed'&&!at(ypath)&&!at(ystatus)&&
       !at(yerror)&&!at(yurl))return true;
    // A confirmed failed operation becomes pending only when its bounded
    // backoff has expired. This does not search for new MTS records.
    if(autoUpload&&at(ystatus)==='Ошибка загрузки'&&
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
  if(!mtsRecordingScheduleWindow_())return {skipped:true,reason:'Вне рабочего времени'};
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
  // Independently scan for new MTS records at a bounded cadence even if the
  // earlier partners/meeting stages of the full cycle are blocked. The other
  // 10-minute ticks remain completely local, including an empty queue.
  const discoverDue=mode==='poll'&&mtsRecordingDiscoveryDue_(Date.now());
  if(mode==='poll'&&!discoverDue&&!mtsRecordingSchedulePending_()){
    return {skipped:true,reason:'Нет ожидающих операций; поиск записей ещё не наступил'};
  }
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(1000)){
    log('пропущено','Другая обработка записей выполняется');
    return {skipped:true,reason:'Другая обработка записей выполняется'};
  }
  const previous=typeof mtsAuditRun_==='function'?mtsAuditRun_(runId):'';
  try{
    if(discoverDue){
      // Set a 30-minute retry *before* API calls so repeated failures never
      // hammer MTS at every 10-minute tick.
      mtsRecordingDiscoveryPlan_(MTS_RECORD_DISCOVERY.retryMs,'поиск начат; подтверждение ожидается');
      mtsRecordingScheduleProps_().setProperty(MTS_RECORD_DISCOVERY.lastKey,
        new Date().toISOString());
    }
    const ctx={index:mtsAutoIndex_(),deadline:Date.now()+MTS_RECORD_SCHEDULE.maxMs};
    const report={mode,at:new Date().toISOString()};
    // No partner sync, no meeting creation/updates, no public link publishing.
    if(mode==='discover'||discoverDue){
      report.discover=mtsAutoDiscover_(ctx);
      if(discoverDue){
        const d=report.discover;
        const summary='Владельцев: '+(d.owners||0)+
          '; проверено: '+(d.checked||0)+
          '; найдено у МТС: '+(d.remote||0)+
          '; совпало с привязанными встречами: '+(d.matched||0)+
          '; добавлено в «МТС Записи»: '+(d.added||0)+
          '; все владельцы проверены: '+(d.complete?'да':'нет');
        mtsRecordingDiscoveryPlan_(d.complete
          ?MTS_RECORD_DISCOVERY.intervalMs:MTS_RECORD_DISCOVERY.continueMs,summary);
        log('выполнено',summary);
      }
    }
    if(Date.now()<ctx.deadline)report.check=mtsAutoCheckConversions_(ctx);
    if(Date.now()<ctx.deadline)report.convert=mtsAutoConvert_(ctx);
    if(mtsRecordingScheduleProps_().getProperty(MTS_RECORD_SCHEDULE.uploadFlag)==='true'&&
       Date.now()<ctx.deadline)report.upload=mtsAutoUpload_(ctx);
    if(Date.now()<ctx.deadline)report.uploadCheck=mtsAutoCheckUploads_(ctx);
    Logger.log(JSON.stringify(report));
    log('выполнено',(report.discover
        ?'Найдено новых записей: '+(report.discover.added||0)+', ':'')+
      'MP4 проверено: '+(report.check?.checked||0)+
      ', готово: '+(report.check?.done||0)+
      ', запущено конвертаций: '+(report.convert?.started||0)+
      ', отправлено на Яндекс: '+(report.upload?.uploaded||0)+
      ', повторов Яндекса: '+(report.upload?.retried||0)+
      ', проверено загрузок: '+(report.uploadCheck?.checked||0)+
      ', подтверждено загрузок: '+(report.uploadCheck?.done||0));
    return report;
  }catch(e){
    // Do not expose OAuth secrets, URLs, or third-party API messages to the
    // sheet. Failed discovery has a bounded retry and a visible status.
    if(discoverDue)mtsRecordingScheduleProps_().setProperty(
      MTS_RECORD_DISCOVERY.resultKey,
      'ошибка поиска; подробности: Apps Script → Выполнения');
    log('ошибка','Ошибка проверки записей. Подробности: Apps Script → Выполнения');
    throw e;
  }finally{
    if(typeof mtsAuditRun_==='function')mtsAuditRun_(previous);
    lock.releaseLock();
  }
}
function mtsRecordingScheduleMorning(){return mtsRecordingScheduleRun_('discover');}
function mtsRecordingScheduleAfternoon(){return mtsRecordingScheduleRun_('discover');}
function mtsRecordingSchedulePoll(){return mtsRecordingScheduleRun_('poll');}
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
    'Ночью и в выходные запросы не выполняются. '+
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
