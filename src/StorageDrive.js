
// МТС Линк | Модуль: StorageDrive.gs
// Скачивание через браузер и загрузка маленьких MP4 в Google Drive
// Версия: 2026-10-23 | Перенесено из рабочего исходника БЕЗ изменения логики.

function mtsRecDownloadToComputer() {
  try {
    const c = mtsRecSelected_();
    const url = c.get('MP4 ссылка');
    mtsRecRequireHttps_(url);
    const safeUrl = mtsRecHtml_(url);
    const safeName = mtsRecHtml_(c.get('Дисциплина') || 'Запись');
    const html = HtmlService.createHtmlOutput(
      '<html><body style="font:14px Arial;padding:12px;line-height:1.6">' +
      '<p><b>' + safeName + '</b></p>' +
      '<p><a href="' + safeUrl + '" target="_blank" rel="noopener noreferrer">' +
      'Открыть MP4 для скачивания</a></p>' +
      '<p>Сохраните файл через браузер. Apps Script не может напрямую ' +
      'записать его на диск Windows.</p></body></html>'
    ).setWidth(410).setHeight(220);
    SpreadsheetApp.getUi().showModalDialog(html, 'Скачать запись на компьютер');
  } catch (e) { mtsRoomsError_(e); }
}

/** Загрузить небольшой MP4 в Google Drive, не перезаписывая существующую ссылку. */
function mtsRecUploadSmallToDrive() {
  try {
    const c = mtsRecSelected_();
    if (c.get('Google Drive')) throw new Error('Ссылка на Google Drive уже заполнена.');
    const conversionId = c.get('ID конвертации');
    const url = c.get('MP4 ссылка');
    mtsRecRequireHttps_(url);
    if (!/^\d+$/.test(conversionId)) throw new Error('Не найден ID конвертации.');
    // Получаем размер с МТС Линк до загрузки: скачивать неизвестный большой
    // файл в память Apps Script нельзя.
    const meta = mtsRoomsApi_('get',
      'fileSystem/file/' + encodeURIComponent(conversionId));
    const size = Number(meta.size);
    if (!Number.isFinite(size) || size <= 0) {
      throw new Error('МТС Линк не вернул размер MP4. ' +
        'Из соображений безопасности большой файл не скачиваем через Apps Script.');
    }
    c.set('Размер MP4, байт', size);
    if (size > MTS_REC.maxUploadBytes) {
      throw new Error('MP4 слишком большой (' +
        Math.ceil(size / 1048576) + ' МБ). Предел безопасной загрузки — 35 МБ. ' +
        'Скачайте по ссылке на компьютер или настройте внешний сервер для облака.');
    }
    const answer = SpreadsheetApp.getUi().alert(
      'Загрузить в Google Drive',
      'Размер: ' + (size / 1048576).toFixed(1) + ' МБ.\n' +
      'Сохранить запись в Google Drive текущего Google-аккаунта?',
      SpreadsheetApp.getUi().ButtonSet.YES_NO
    );
    if (answer !== SpreadsheetApp.getUi().Button.YES) return;
    const response = UrlFetchApp.fetch(url, {muteHttpExceptions: true});
    if (response.getResponseCode() !== 200) {
      throw new Error('Не удалось скачать MP4: HTTP ' + response.getResponseCode());
    }
    const blob = response.getBlob();
    if (blob.getBytes().length > MTS_REC.maxUploadBytes) {
      throw new Error('Фактический размер оказался больше лимита 35 МБ.');
    }
    const safeName = (c.get('Дисциплина') || 'Запись')
      .replace(/[\\\/:*?"<>|\r\n]/g, '_').slice(0, 100) +
      '_' + c.get('ID записи') + '.mp4';
    blob.setName(safeName).setContentType('video/mp4');
    const folderId = PropertiesService.getScriptProperties()
      .getProperty('MTS_RECORD_FOLDER_ID');
    const file = folderId
      ? DriveApp.getFolderById(folderId).createFile(blob)
      : DriveApp.createFile(blob);
    c.set('Google Drive', file.getUrl());
    c.set('Комментарий', 'Загружено в Google Drive ' + new Date().toLocaleString());
    SpreadsheetApp.getUi().alert('Загружено. Ссылка записана в столбец «Google Drive».');
  } catch (e) { mtsRoomsError_(e); }
}


