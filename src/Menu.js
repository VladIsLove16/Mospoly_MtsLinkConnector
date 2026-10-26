

// МТС Линк | Модуль: Menu.gs
// Все команды меню Google Таблиц: только onOpen()
// Версия: 2026-10-23 | Перенесено из рабочего исходника БЕЗ изменения логики.

function onOpen() {
  SpreadsheetApp.getUi().createMenu('МТС Линк')
    .addItem('Проверить конфигурацию автоматизации', 'mtsHealthCheckFromMenu')
    .addItem('Установить ежедневное расписание (без активации)', 'mtsAutoInstallDailyTrigger')
    .addSeparator()
    .addItem('1. Показать данные выбранной строки', 'mtsRoomsPreviewSelected')
    .addItem('2. Проверить API и доступ к сотрудникам', 'mtsRoomsTestApi')
    .addItem('3. Проверить комнаты и свободные места', 'mtsRoomsCheckCapacity')
    .addItem('Аккаунты: определить ID по email', 'mtsAccountsRefresh')
    .addItem('Аккаунты: показать разрешённые', 'mtsAccountsPreview')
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
    .addItem('Встречи: сверить выделенные строки', 'mtsMeetingsPreviewSelected')
    .addItem('Встречи: сверить весь лист (порциями)', 'mtsMeetingsPreviewAll')
    .addItem('Встречи: обновить выделенные', 'mtsMeetingsApplySelected')
    .addItem('Встречи: обновить весь лист (порциями)', 'mtsMeetingsApplyAll')
    .addSeparator()
    .addItem('Партнёры: проверить все строки', 'mtsPartnersPreviewAll')
    .addItem('Партнёры: проверить выделенные строки', 'mtsPartnersPreviewSelected')
    .addItem('Партнёры: применить выделенные строки', 'mtsPartnersApplySelected')
    .addItem('Партнёры: заполнить пустые поля', 'mtsPartnersApplyAll')
    .addSeparator()
    .addItem('Пакет: привязать существующие ссылки', 'mtsBulkBindSelected')
    .addItem('Пакет: создать встречи из выделения', 'mtsBulkCreateSelected')
    .addItem('Пакет: найти записи', 'mtsBulkDiscoverSelected')
    .addItem('Пакет: запустить конвертации', 'mtsBulkConvertSelected')
    .addItem('Пакет: проверить конвертации', 'mtsBulkCheckSelected')
    .addItem('Пакет: отправить MP4 в Яндекс Диск', 'mtsBulkUploadSelected')
    .addItem('Пакет: проверить Яндекс Диск', 'mtsBulkCheckYandexSelected')
    .addSeparator()
    .addItem('Яндекс: проверить подключение', 'mtsYdTestConnection')
    .addItem('Яндекс: загрузить выбранную MP4', 'mtsYdStartSelected')
    .addItem('Яндекс: проверить загрузку', 'mtsYdCheckSelected')
    .addToUi();
}


