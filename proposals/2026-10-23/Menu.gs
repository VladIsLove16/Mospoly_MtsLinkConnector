// МТС Линк | Модуль: Menu.gs
// Версия: 2026-10-23 + Яндекс Диск. Полная замена прежнего Menu.gs.
// Требует StorageYandex.gs наряду с остальными модулями.

function onOpen() {
  SpreadsheetApp.getUi().createMenu('МТС Линк')
    .addItem('1. Показать данные выбранной строки', 'mtsRoomsPreviewSelected')
    .addItem('2. Проверить API и доступ к сотрудникам', 'mtsRoomsTestApi')
    .addItem('3. Проверить комнаты и свободные места', 'mtsRoomsCheckCapacity')
    .addSeparator()
    .addItem('4. Создать одну встречу (Комната 270–350)', 'mtsRoomsCreateOne')
    .addItem('5. Создать до 10 встреч (Комната 270–350)', 'mtsRoomsCreateTen')
    .addSeparator()
    .addItem('Записи: создать/открыть журнал', 'mtsRecOpenRegister')
    .addItem('Записи: найти для выбранной встречи', 'mtsRecDiscoverForMeeting')
    .addItem('Записи: конвертировать выбранную', 'mtsRecStartConversion')
    .addItem('Записи: проверить одну конвертацию', 'mtsRecCheckConversion')
    .addItem('Записи: проверить следующие 10', 'mtsRecCheckTen')
    .addSeparator()
    .addItem('Записи: скачать MP4 на компьютер', 'mtsRecDownloadToComputer')
    .addItem('Записи: загрузить небольшой MP4 в Drive', 'mtsRecUploadSmallToDrive')
    .addSeparator()
    .addItem('Яндекс: проверить подключение', 'mtsYdTestConnection')
    .addItem('Яндекс: загрузить выбранную MP4', 'mtsYdStartSelected')
    .addItem('Яндекс: проверить загрузку', 'mtsYdCheckSelected')
    .addItem('Яндекс: проверить следующие 10', 'mtsYdCheckNextTen')
    .addItem('Яндекс: повторить неудачную загрузку', 'mtsYdRetryFailedSelected')
    .addItem('Яндекс: опубликовать ссылку (вручную)', 'mtsYdPublishSelected')
    .addSeparator()
    .addItem('Пакет: привязать ручные ссылки', 'mtsBulkBindSelected')
    .addItem('Пакет: создать встречи в выделенных строках', 'mtsBulkCreateSelected')
    .addItem('Пакет: найти записи для выделенных встреч', 'mtsBulkDiscoverSelected')
    .addItem('Пакет: конвертировать записи', 'mtsBulkConvertSelected')
    .addItem('Пакет: проверить конвертацию', 'mtsBulkCheckSelected')
    .addItem('Пакет: загрузить MP4 на Яндекс Диск', 'mtsBulkUploadSelected')
    .addItem('Пакет: проверить загрузку на Яндекс Диск', 'mtsBulkCheckYandexSelected')
    .addToUi();
}
