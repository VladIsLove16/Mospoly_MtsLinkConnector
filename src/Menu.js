// Меню МТС Линк: четыре раздела, функции не содержат бизнес-логики.
// Для пакетных операций варианты "выделенные" и "весь лист" идут подряд.
function onOpen() {
  const ui = SpreadsheetApp.getUi();

  const meetings = ui.createMenu('Постоянные встречи')
    .addItem('Создать встречу в текущей строке', 'mtsRoomsCreateOne')
    .addItem('Создать до 10, начиная с текущей строки', 'mtsRoomsCreateTen')
    .addSeparator()
    .addItem('Создать — выделенные строки', 'mtsBulkCreateSelected')
    .addItem('Создать — весь лист', 'mtsBulkCreateAll')
    .addItem('Привязать существующие — выделенные', 'mtsBulkBindSelected')
    .addItem('Привязать существующие — весь лист', 'mtsBulkBindAll')
    .addSeparator()
    .addItem('Проверить — выделенные строки', 'mtsMeetingsPreviewSelected')
    .addItem('Проверить — весь лист', 'mtsMeetingsPreviewAll')
    .addItem('Изменить — выделенные строки', 'mtsMeetingsApplySelected')
    .addItem('Изменить — весь лист', 'mtsMeetingsApplyAll')
    .addSeparator()
    .addItem('Проверить свободные комнаты', 'mtsRoomsCheckCapacity');

  const recordings = ui.createMenu('Записи')
    .addItem('Открыть журнал записей', 'mtsRecOpenRegister')
    .addItem('Найти для текущей встречи', 'mtsRecDiscoverForMeeting')
    .addItem('Найти — выделенные строки', 'mtsBulkDiscoverSelected')
    .addItem('Найти — весь лист', 'mtsBulkDiscoverAll')
    .addSeparator()
    .addItem('Конвертировать одну запись', 'mtsRecStartConversion')
    .addItem('Конвертировать — выделенные строки', 'mtsBulkConvertSelected')
    .addItem('Конвертировать — весь лист', 'mtsBulkConvertAll')
    .addItem('Проверить конвертации — выделенные', 'mtsBulkCheckSelected')
    .addItem('Проверить конвертации — весь лист', 'mtsBulkCheckAll')
    .addItem('Проверить следующие 10 конвертаций', 'mtsRecCheckTen')
    .addSeparator()
    .addItem('Отправить MP4 в Яндекс — выделенные', 'mtsBulkUploadSelected')
    .addItem('Отправить MP4 в Яндекс — весь лист', 'mtsBulkUploadAll')
    .addItem('Проверить Яндекс — выделенные', 'mtsBulkCheckYandexSelected')
    .addItem('Проверить Яндекс — весь лист', 'mtsBulkCheckYandexAll')
    .addSeparator()
    .addItem('Скачать MP4 на компьютер', 'mtsRecDownloadToComputer')
    .addItem('Загрузить небольшой MP4 в Drive', 'mtsRecUploadSmallToDrive')
    .addItem('Яндекс: загрузить одну запись', 'mtsYdStartSelected')
    .addItem('Яндекс: проверить одну загрузку', 'mtsYdCheckSelected');

  const testing = ui.createMenu('Тестирование')
    .addItem('Проверить конфигурацию', 'mtsHealthCheckFromMenu')
    .addItem('Проверить API и сотрудников', 'mtsRoomsTestApi')
    .addItem('Проверить подключение Яндекс Диска', 'mtsYdTestConnection')
    .addItem('Показать данные текущей строки', 'mtsRoomsPreviewSelected')
    .addSeparator()
    .addItem('Сверить партнёров — выделенные', 'mtsPartnersPreviewSelected')
    .addItem('Сверить партнёров — все строки', 'mtsPartnersPreviewAll');

  const automation = ui.createMenu('Автоматизация')
    .addItem('Синхронизировать партнёров — выделенные', 'mtsPartnersApplySelected')
    .addItem('Синхронизировать партнёров — все', 'mtsPartnersApplyAll')
    .addSeparator()
    .addItem('Подготовить ежедневное расписание (без включения)', 'mtsAutoInstallDailyTrigger');

  ui.createMenu('МТС Линк')
    .addSubMenu(meetings)
    .addSubMenu(recordings)
    .addSubMenu(testing)
    .addSubMenu(automation)
    .addToUi();
}
