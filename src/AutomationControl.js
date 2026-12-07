/**
 * One owner for recurring workflows. This deliberately reuses the tested
 * full-cycle and recordings pipeline; it does NOT create a second sync engine.
 *
 * Full cycle at 09:15 / 16:15 Moscow on weekdays:
 * import partner rows -> partner sync -> create meetings -> update -> recordings.
 * Ten-minute poll: only pending recordings and Yandex operations.
 *
 * All triggers require explicit user confirmation and opt-in Script Properties.
 * Never touches delete flags, never publishes Yandex files.
 */
const MTS_UNIFIED_SCHEDULE=Object.freeze({
  timezone:'Europe/Moscow',
  expected:['mtsUnifiedMorning','mtsUnifiedAfternoon','mtsRecordingSchedulePoll','mtsMonitorDaily'],
  legacy:['mtsCycleScheduled','mtsRecordingScheduleMorning',
    'mtsRecordingScheduleAfternoon','mtsAutoDaily',
    'mtsAutoPartnerDaily','mtsAutoMeetingDaily'],
  flags:['MTS_AUTO_ENABLED','MTS_AUTO_IMPORT_PARTNERS','MTS_AUTO_PARTNERS','MTS_AUTO_CREATE_MEETINGS',
    'MTS_AUTO_UPDATE_MEETINGS','MTS_AUTO_RECORDINGS',
    'MTS_CYCLE_SCHEDULE_ENABLED','MTS_RECORD_SCHEDULE_ENABLED',
    'MTS_RECORD_AUTO_UPLOAD']
});
function mtsUnifiedSnapshot_() {
  const props=PropertiesService.getScriptProperties();
  const triggers=ScriptApp.getProjectTriggers();
  const counts={};
  triggers.forEach(t=>{
    const name=t.getHandlerFunction();
    counts[name]=(counts[name]||0)+1;
  });
  const present=MTS_UNIFIED_SCHEDULE.expected.filter(name=>counts[name]===1);
  const missing=MTS_UNIFIED_SCHEDULE.expected.filter(name=>!counts[name]);
  const duplicate=MTS_UNIFIED_SCHEDULE.expected.filter(name=>counts[name]>1);
  const legacy=MTS_UNIFIED_SCHEDULE.legacy.filter(name=>counts[name]);
  const missingFlags=MTS_UNIFIED_SCHEDULE.flags.filter(key=>props.getProperty(key)!=='true');
  const missingPrerequisites=['MTS_MASTER_SHEET','MTS_TOKEN','MTS_YANDEX_TOKEN']
    .filter(key=>!props.getProperty(key));
  const master=props.getProperty('MTS_MASTER_SHEET');
  if(master){
    try{
      const book=SpreadsheetApp.getActiveSpreadsheet();
      if(!book||!book.getSheetByName(master))missingPrerequisites.push('основной лист: '+master);
    }catch(_){missingPrerequisites.push('доступ к основной таблице');}
  }
  const paused=props.getProperty(MTS_CYCLE.pauseKey)==='true';
  const publicSharing=props.getProperty('MTS_AUTO_PUBLIC_YANDEX')==='true';
  return {triggers,counts,present,missing,duplicate,legacy,missingFlags,
    missingPrerequisites,paused,publicSharing,
    configured:missing.length===0&&duplicate.length===0&&
      legacy.length===0&&missingFlags.length===0&&
      missingPrerequisites.length===0&&!paused&&!publicSharing};
}
function mtsUnifiedStatusFromMenu(){
  try {
    const s=mtsUnifiedSnapshot_();
    const lines=['Единая автоматизация: '+(s.configured?'НАСТРОЕНА':'ТРЕБУЕТ ПРОВЕРКИ'),
      'Два полных цикла: ~09:15 и ~16:15 по будням, МСК',
      'Автоматическая сверка партнёров: ежедневно ~07:30 МСК, включая выходные',
      'Новые записи: отдельное расписание, независимо от ошибок предшествующих этапов полного цикла',
      'Проверки и загрузки: каждые 10 минут по настройкам операций (включая ночь)',
      'Установлены: '+(s.present.join(', ')||'нет'),
      'Отсутствуют: '+(s.missing.join(', ')||'нет'),
      'Старые/конфликтующие: '+(s.legacy.join(', ')||'нет'),
      'Дубли триггеров: '+(s.duplicate.join(', ')||'нет'),
      'Отключённые переключатели: '+(s.missingFlags.join(', ')||'нет'),
      'Отсутствующие параметры: '+(s.missingPrerequisites.join(', ')||'нет'),
      'Пауза полного цикла: '+(s.paused?'ДА':'нет'),
      'Публичные ссылки Яндекса: '+(s.publicSharing?'ВКЛЮЧЕНЫ — проверьте настройки':'выключены'),
      'Удаление записей: только вручную, никогда по расписанию.',
      'Изменение названий/описаний встреч: '+
        (PropertiesService.getScriptProperties().getProperty(
          'MTS_AUTO_MEETING_DETAILS')==='true'?'ВКЛЮЧЕНО':'выключено'),
      'Автоматическое изменение участников/ADMIN: '+
        (PropertiesService.getScriptProperties().getProperty(
          'MTS_AUTO_MEETING_PARTICIPANTS')==='true'?'ВКЛЮЧЕНО':'выключено')];
    if(typeof mtsRecordingScheduleConfig_==='function'){
      const c=mtsRecordingScheduleConfig_();
      const titles={work:'будни 09–18 МСК',always:'круглосуточно',off:'выключено'};
      lines.push('Расписание операций: встречи '+titles[c.meetings]+
        ', поиск '+(c.discover==='off'?'выключено':'по отдельному расписанию')+', старт MP4 '+titles[c.convert]+
        ', проверка MP4 '+titles[c.check]+', загрузка Яндекс '+titles[c.upload]+
        ', проверка Яндекс '+titles[c.uploadCheck]);
    }
    if(typeof mtsRecordingDiscoveryState_==='function'){
      const d=mtsRecordingDiscoveryState_();
      lines.push('Время поиска записей (будни, МСК): '+d.times.join(', '),
        'Последний завершённый поиск: '+d.lastAt,
        'Последнее окно поиска: '+d.completedSlot,
        'Новых записей в последнем завершённом поиске: '+d.lastAdded);
    }
    SpreadsheetApp.getUi().alert(lines.join('\n'));
    return s;
  }catch(e){mtsRoomsError_(e);}
}
function mtsUnifiedPreflight_(){
  const p=PropertiesService.getScriptProperties();
  // Do not expose credentials or read/modify existing user access rights.
  for(const key of ['MTS_MASTER_SHEET','MTS_TOKEN','MTS_YANDEX_TOKEN'])
    if(!p.getProperty(key))throw Error('Автоматизация не включена: не настроено свойство '+key+'.');
  const book=SpreadsheetApp.getActiveSpreadsheet();
  if(!book||!book.getSheetByName(p.getProperty('MTS_MASTER_SHEET')))
    throw Error('Не найден основной лист из MTS_MASTER_SHEET.');
  if(p.getProperty(MTS_CYCLE.pauseKey)==='true')
    throw Error('Полный цикл находится на паузе. Сначала используйте «Снять паузу».');
}
/** Only known connector handlers may be replaced. Preserve every other trigger. */
function mtsUnifiedInstall_(){
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(30000))throw Error('Уже выполняется другая настройка.');
  try{
    mtsUnifiedPreflight_();
    const old=mtsUnifiedSnapshot_();
    const existing=old.triggers;
    const needed=['mtsUnifiedMorning','mtsUnifiedAfternoon','mtsRecordingSchedulePoll','mtsMonitorDaily'];
    const unwanted=new Set(MTS_UNIFIED_SCHEDULE.legacy);
    // First create missing targets. All new triggers are inert until flags set.
    const newlyCreated=[];
    try{
      for(const [handler,hour] of [['mtsUnifiedMorning',9],['mtsUnifiedAfternoon',16]]){
        if(old.counts[handler])continue;
        const t=ScriptApp.newTrigger(handler).timeBased().everyDays(1)
          .atHour(hour).nearMinute(15).inTimezone(MTS_UNIFIED_SCHEDULE.timezone).create();
        newlyCreated.push(t);
      }
      if(!old.counts.mtsRecordingSchedulePoll) {
        const t=ScriptApp.newTrigger('mtsRecordingSchedulePoll')
          .timeBased().everyMinutes(10).create();
        newlyCreated.push(t);
      }
      if(!old.counts.mtsMonitorDaily){
        const t=ScriptApp.newTrigger('mtsMonitorDaily')
          .timeBased().everyDays(1).atHour(7).nearMinute(30)
          .inTimezone(MTS_UNIFIED_SCHEDULE.timezone).create();
        newlyCreated.push(t);
      }
    }catch(e){
      newlyCreated.forEach(t=>{try{ScriptApp.deleteTrigger(t);}catch(_){}});
      throw e;
    }
    // After all intended handlers exist, replace only known conflicting legacy
    // handlers and duplicate copies of our own, never unrelated user triggers.
    const seen=new Set();
    for(const t of ScriptApp.getProjectTriggers()){
      const name=t.getHandlerFunction();
      if(unwanted.has(name)){ScriptApp.deleteTrigger(t);continue;}
      if(needed.includes(name)){
        if(seen.has(name))ScriptApp.deleteTrigger(t);
        else seen.add(name);
      }
    }
    const after=mtsUnifiedSnapshot_();
    if(after.missing.length||after.duplicate.length||after.legacy.length)
      throw Error('Не удалось подтвердить единственное расписание. Проверьте триггеры.');
    const props=PropertiesService.getScriptProperties();
    // Reconciliation & upload are private. Never touch manual delete permission.
    props.setProperty('MTS_AUTO_PUBLIC_YANDEX','false');
    for(const key of MTS_UNIFIED_SCHEDULE.flags)props.setProperty(key,'true');
    return mtsUnifiedSnapshot_();
  }finally{lock.releaseLock();}
}
function mtsUnifiedSetupFromMenu(){
  const ui=SpreadsheetApp.getUi();
  try{
    const s=mtsUnifiedSnapshot_();
    if(s.configured){
      ui.alert('Автоматизация уже настроена. Повторная установка не нужна.');
      return;
    }
    if(ui.alert('Единая автоматизация МТС Линк',
      'Включить два полных цикла (~09:15 и ~16:15 МСК по будням) и проверку '+
      'ожидающих записей каждые 10 минут, а также ежедневную сверку партнёров '+
      'в 07:30 МСК (включая выходные)?\n\n'+
      'Это включает импорт новых строк партнёров, синхронизацию, создание встреч, '+
      'конвертацию и ПРИВАТНУЮ загрузку MP4. Изменение существующих встреч '+ 
      'и участников разрешается отдельно в меню «Встречи → Автоматизация встреч».\n'+
      'Публичный доступ Яндекса будет отключён; удаление записей не включается.\n'+
      'Продолжить?',ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
    if((s.legacy.length||s.duplicate.length)&&
      ui.alert('Замена старых расписаний',
        'Найдены старые или повторные триггеры:\n'+
        s.legacy.concat(s.duplicate).join('\n')+'\n\n'+
        'Удалить только перечисленные триггеры коннектора и заменить их новым расписанием? '+
        'Остальные триггеры не затрагиваются.',
        ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
    const next=mtsUnifiedInstall_();
    ui.alert('Расписание подготовлено и включено.\n'+
      'Триггеры: '+next.present.join(', ')+
      '\nСоздание встреч и загрузка MP4 включены. Обновление существующих встреч '+ 
      'требует отдельных разрешений.'+
      '\nУдаление записей не автоматизировано.\n' +
      'Проверить состояние можно через «Автоматизация → Состояние расписаний».');
  }catch(e){mtsRoomsError_(e);}
}
function mtsUnifiedDisableFromMenu(){
  const ui=SpreadsheetApp.getUi();
  if(ui.alert('Отключение автоматизации',
    'Остановить будущие запуски встреч и записей? '+
    'Уже начатые API-операции не отменяются, данные не удаляются.',
    ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
  try{
    const lock=LockService.getScriptLock();
    if(!lock.tryLock(30000))throw Error('Другая операция выполняется.');
    try{
      const p=PropertiesService.getScriptProperties();
      p.setProperty('MTS_CYCLE_SCHEDULE_ENABLED','false');
      p.setProperty('MTS_RECORD_SCHEDULE_ENABLED','false');
      p.setProperty('MTS_AUTO_ENABLED','false'); // also gates legacy daily handlers
      if(typeof mtsBulkCreatePause_==='function')mtsBulkCreatePause_();
      const all=new Set(MTS_UNIFIED_SCHEDULE.expected);
      for(const t of ScriptApp.getProjectTriggers())
        if(all.has(t.getHandlerFunction()))ScriptApp.deleteTrigger(t);
    }finally{lock.releaseLock();}
    ui.alert('Автоматизация выключена. Остальные триггеры пользователя не затронуты.');
  }catch(e){mtsRoomsError_(e);}
}
function mtsUnifiedScheduledRun_(){
  if(typeof mtsRecordingScheduleAllowed_==='function'&&
     !mtsRecordingScheduleAllowed_('meetings'))
    return {skipped:true,reason:'Полный цикл выключен настройкой расписания'};
  if(!mtsRecordingScheduleWindow_())return {skipped:true,reason:'Вне рабочего времени по Москве'};
  const props=PropertiesService.getScriptProperties();
  if(props.getProperty('MTS_RECORD_SCHEDULE_ENABLED')!=='true')
    return {skipped:true,reason:'Единое расписание выключено'};
  return mtsCycleRun_({mode:'scheduled'});
}
function mtsUnifiedMorning(){return mtsUnifiedScheduledRun_();}
function mtsUnifiedAfternoon(){return mtsUnifiedScheduledRun_();}
