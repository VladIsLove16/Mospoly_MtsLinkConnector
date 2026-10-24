/**
 * HealthCheck.gs — safe prerequisites check and source sanity for clasp deploy.
 * Returns only flags and counts, never passwords or tokens.
 * Also ensures deploy.yml sees a real .gs module alongside imported .js modules.
 */
function mtsHealthCheck() {
  const props=PropertiesService.getScriptProperties();
  const book=SpreadsheetApp.getActiveSpreadsheet();
  const mainName=props.getProperty('MTS_MASTER_SHEET');
  const main=mainName&&book?book.getSheetByName(mainName):null;
  const sheet=book&&book.getSheetByName('МТС Партнёры');
  const result={
    time:new Date().toISOString(),
    masterSheetConfigured:!!mainName,
    masterSheetFound:!!main,
    partnerRegistryFound:!!sheet,
    mtsTokenConfigured:!!props.getProperty('MTS_TOKEN'),
    yandexTokenConfigured:!!props.getProperty('MTS_YANDEX_TOKEN'),
    automationEnabled:props.getProperty('MTS_AUTO_ENABLED')==='true',
    recordingAutomationEnabled:props.getProperty('MTS_AUTO_RECORDINGS')==='true',
    partnerRecordLinksEnabled:props.getProperty('MTS_AUTO_PARTNER_LINKS')==='true',
    rowsInMaster:main?Math.max(0,main.getLastRow()-1):0
  };
  Logger.log(JSON.stringify(result));
  return result;
}
function mtsHealthCheckFromMenu() {
  const result=mtsHealthCheck();
  SpreadsheetApp.getUi().alert('Состояние МТС Линк',JSON.stringify(result,null,2),
    SpreadsheetApp.getUi().ButtonSet.OK);
}
