/**
 * Spreadsheet-bound admin UI for per-operation recording schedule.
 * Stored centrally in Script Properties; no trigger recreation or redeploy
 * needed after saving a new mode. No OAuth tokens are returned to the browser.
 */
function mtsRecordingScheduleGetSettings(){
  const p=mtsRecordingScheduleProps_();
  return {policy:mtsRecordingScheduleConfig_(),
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
  const out=HtmlService.createHtmlOutputFromFile('RecordingScheduleSettings')
    .setWidth(580).setHeight(650);
  SpreadsheetApp.getUi().showModalDialog(out,'Расписание автоматизации');
}
