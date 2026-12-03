/**
 * Spreadsheet-bound admin UI for per-operation recording schedule.
 * Stored centrally in Script Properties; no trigger recreation or redeploy
 * needed after saving a new mode. No OAuth tokens are returned to the browser.
 */
function mtsRecordingScheduleGetSettings(){
  const p=mtsRecordingScheduleProps_();
  return {policy:mtsRecordingScheduleConfig_(),discoveryTimes:mtsRecordingDiscoveryTimes_(),
    automationEnabled:mtsRecordingScheduleEnabled_(),
    autoUploadEnabled:p.getProperty(MTS_RECORD_SCHEDULE.uploadFlag)==='true'};
}
function mtsRecordingScheduleSaveSettings(value){
  const next=mtsRecordingScheduleValidate_(value);
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(20000))throw Error('Настройки сейчас редактирует другая операция.');
  try{
    const old=mtsRecordingScheduleConfig_();
    if(JSON.stringify(old)===JSON.stringify(next))return mtsRecordingScheduleGetSettings();
    mtsRecordingScheduleProps_().setProperty(
      MTS_RECORD_SCHEDULE.configKey,JSON.stringify(next));
    // A failed audit must not misreport the already persisted settings as unsaved.
    if(typeof mtsAuditWrite_==='function'){
      try{
        const changed=['meetings','discover','convert','check','upload','uploadCheck']
          .filter(k=>old[k]!==next[k])
          .map(k=>k+': '+old[k]+' → '+next[k]).join('; ');
        mtsAuditWrite_(new Date(),'settings-'+Utilities.getUuid(),'настройки',
          'изменено',changed,'Расписание обработки','','','меню МТС Линк');
      }catch(e){Logger.log('Журнал расписания: '+String(e.message||e));}
    }
    return mtsRecordingScheduleGetSettings();
  }finally{lock.releaseLock();}
}
function mtsRecordingScheduleSettingsFromMenu(){
  const out=HtmlService.createHtmlOutputFromFile('RecordingScheduleDialog')
    .setWidth(580).setHeight(650);
  SpreadsheetApp.getUi().showModalDialog(out,'Расписание автоматизации');
}

/** Native dialogs remain usable if the Google Sheets HTML iframe is blank. */
function mtsRecordingScheduleStatusNativeFromMenu(){
  const ui=SpreadsheetApp.getUi(),info=mtsRecordingScheduleGetSettings();
  const names={
    meetings:'Партнёры и встречи',discover:'Поиск новых записей',
    convert:'Запуск новых MP4',check:'Проверка конвертаций',
    upload:'Загрузка на Яндекс',uploadCheck:'Проверка загрузок на Яндекс'
  };
  const modes={work:'Будни 09:00–18:00 МСК',always:'Круглосуточно',off:'Выключено'};
  const lines=['Расписание действующего GAS (Москва):',
    ...Object.keys(names).map(k=>names[k]+': '+
      (k==='discover'&&info.policy[k]==='work'?'Будни, МСК: '+info.discoveryTimes.join(', '):
        k==='meetings'&&info.policy[k]==='work'?'Штатные дневные окна по будням':modes[info.policy[k]])),
    '',
    'Общая автоматизация записей: '+(info.automationEnabled?'включена':'ВЫКЛЮЧЕНА'),
    'Автозагрузка на Яндекс: '+(info.autoUploadEnabled?'разрешена':'выключена'),
    '',
    'Это сохранённые настройки. Для фактической работы нужны установленные триггеры.'];
  ui.alert('Расписание автоматизации (без HTML)',lines.join('\n'),ui.ButtonSet.OK);
  return info;
}
/** Narrowly changes only the conversion policy; never installs triggers. */
function mtsRecordingScheduleConvert247NativeFromMenu(){
  const ui=SpreadsheetApp.getUi();
  const before=mtsRecordingScheduleGetSettings();
  if(before.policy.convert==='always'){
    ui.alert('Запуск MP4 уже настроен круглосуточно.\n'+
      (before.automationEnabled?
        'Автоматизация записей включена.':
        'Автоматизация записей выключена: проверьте общие настройки и триггеры.'));
    return before;
  }
  if(ui.alert('Включить круглосуточную конвертацию MP4',
    'Сейчас новые конвертации: '+
      (before.policy.convert==='work'?'только по будням 09:00–18:00 МСК':'выключены')+
      '.\n\nРазрешить запуск новых MP4 и уже одобренных повторов '+
      '24 часа в сутки, включая выходные?\n'+
      'Поиск записей, партнёры, встречи и загрузка на Яндекс останутся без изменений.\n'+
      'Триггеры пересоздавать не нужно.',
    ui.ButtonSet.YES_NO)!==ui.Button.YES)return before;
  const updated=mtsRecordingScheduleSaveSettings({...before.policy,convert:'always'});
  ui.alert('Запуск MP4: круглосуточно.\n'+
    (updated.automationEnabled?
      'Автоматизация записей включена.':
      'Автоматизация записей выключена: включите её и проверьте триггеры.')+
    '\nНастройка действует со следующего запуска планировщика.');
  return updated;
}

/** Native editor for discovery times only; no trigger or gate changes. */
function mtsRecordingDiscoveryTimesFromMenu(){
  const ui=SpreadsheetApp.getUi();
  const raw=mtsRecordingScheduleProps_().getProperty(MTS_RECORD_DISCOVERY.timesKey);
  const old=raw||MTS_RECORD_DISCOVERY.defaultTimes;
  const response=ui.prompt('Время поиска новых записей',
    'По будням, МСК. Сейчас: '+old+
    '\nВведите 1–12 времён ЧЧ:ММ через запятую (интервал не менее 30 минут, последнее не позже 23:30).'+
    '\nНапример: 09:15,16:15,21:15. Полный цикл встреч не изменяется.'+
    '\nНастройка действует со следующего 10-минутного опроса.',ui.ButtonSet.OK_CANCEL);
  if(response.getSelectedButton()!==ui.Button.OK)return {canceled:true};
  const times=mtsRecordingDiscoveryParseTimes_(response.getResponseText());
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(20000))throw Error('Другая операция выполняется. Настройки не изменены.');
  try{
    const p=mtsRecordingScheduleProps_();
    if(p.getProperty(MTS_RECORD_DISCOVERY.timesKey)!==raw)
      throw Error('Расписание уже изменилось. Откройте настройки снова.');
    p.setProperty(MTS_RECORD_DISCOVERY.timesKey,times.join(','));
    if(typeof mtsAuditWrite_==='function')try{
      mtsAuditWrite_(new Date(),'settings-'+Utilities.getUuid(),'настройки','изменено',
        'Время поиска: '+old+' → '+times.join(', '),'Расписание обработки','','','меню МТС Линк');
    }catch(e){Logger.log('Журнал расписания: '+String(e.message||e));}
  }finally{lock.releaseLock();}
  ui.alert('Сохранено: '+times.join(', ')+' МСК, по будням. Триггеры не изменены.');
  return {times};
}
