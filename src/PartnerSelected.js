/**
 * Manual apply operation for selected master rows (never affects unselected rows).
 * Uses the same safety checks and stable key reconciliation as PartnerSync.js.
 */
function mtsPartnersApplySelected() {
  const ui = SpreadsheetApp.getUi();
  const preview = mtsPartnerRun_({dryRun:true, scope:'selected', deliverMissingLinks:true});
  if (preview.conflicts.length) {
    ui.alert('Синхронизация остановлена из-за конфликтов.\n' + mtsPartnerShow_(preview));
    return;
  }
  const choice = ui.alert('Обновление выбранных строк',
    'Обработать выбранные строки? Изменений: ' + preview.planned +
    '. Никакие несвязанные строки изменяться не будут.',
    ui.ButtonSet.YES_NO);
  if (choice !== ui.Button.YES) return;
  const result = mtsPartnerRun_({dryRun:false, scope:'selected', deliverMissingLinks:true});
  Logger.log(JSON.stringify(result));
  ui.alert(mtsPartnerShow_(result));
}
