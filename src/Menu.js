// Меню МТС Линк: четыре раздела, функции не содержат бизнес-логики.
// Для пакетных операций варианты "выделенные" и "весь лист" идут подряд.
function onOpen() {
  const ui = SpreadsheetApp.getUi();

  const meetings = ui.createMenu('Постоянные встречи')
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
    .addItem('Перенести встречи аккаунтов «Нет» — выделенные', 'mtsTransferOwnerSelected')
    .addItem('Перенести встречи аккаунтов «Нет» — весь лист', 'mtsTransferOwnerAll')
    .addSeparator()
    .addItem('Удалить — выделенные строки', 'mtsDeleteSelected')
    .addItem('Удалить — весь лист', 'mtsDeleteAll')
    .addSeparator()
    .addItem('Проверить свободные комнаты', 'mtsRoomsCheckCapacity');

  const recordings = ui.createMenu('Записи')
    .addItem('Открыть журнал записей', 'mtsRecOpenRegister')
    .addItem('Найти — выделенные строки', 'mtsBulkDiscoverSelected')
    .addItem('Найти — весь лист', 'mtsBulkDiscoverAll')
    .addSeparator()
    .addItem('Конвертировать — выделенные строки', 'mtsBulkConvertSelected')
    .addItem('Конвертировать — весь лист', 'mtsBulkConvertAll')
    .addItem('Проверить конвертации — выделенные', 'mtsBulkCheckSelected')
    .addItem('Проверить конвертации — весь лист', 'mtsBulkCheckAll')
    .addSeparator()
    .addItem('Скачать MP4 на компьютер', 'mtsRecDownloadToComputer')
    .addItem('Загрузить небольшой MP4 в Google Drive', 'mtsRecUploadSmallToDrive')
    .addSubMenu(ui.createMenu('Яндекс Диск')
      .addItem('Загрузить — выделенные строки', 'mtsBulkUploadSelected')
      .addItem('Загрузить — весь лист', 'mtsBulkUploadAll')
      .addItem('Проверить загрузку — выделенные', 'mtsBulkCheckYandexSelected')
      .addItem('Проверить загрузку — весь лист', 'mtsBulkCheckYandexAll'));

  const testing = ui.createMenu('Проверка и настройки')
    .addItem('Версия программы', 'mtsVersionFromMenu')
    .addSeparator()
    .addItem('Создать листы тестовой таблицы', 'mtsTestPrepareSheets')
    .addItem('Обновить аккаунты из МТС Линк', 'mtsAccountsRefreshFromMenu')
    .addItem('Добавить первую свободную комнату', 'mtsAccountsAddFirstFreeFromMenu')
    .addItem('Настроить ссылки на редакторы встреч', 'mtsEditorSetupFromMenu')
    .addItem('Настроить список партнёров', 'mtsPartnerSetupFromMenu')
    .addItem('Проверить записи партнёров без ссылок', 'mtsPartnerCheckUnlinkedFromMenu')
    .addSeparator()
    .addItem('Проверить конфигурацию', 'mtsHealthCheckFromMenu')
    .addItem('Проверить API и сотрудников', 'mtsRoomsTestApi')
    .addItem('Проверить подключение Яндекс Диска', 'mtsYdTestConnection')
    .addItem('Показать данные текущей строки', 'mtsRoomsPreviewSelected')
    .addSeparator()
    .addItem('Сверить партнёров — выделенные', 'mtsPartnersPreviewSelected')
    .addItem('Сверить партнёров — все строки', 'mtsPartnersPreviewAll');

  const automation = ui.createMenu('Автоматизация')
    .addItem('Запустить / продолжить полный цикл', 'mtsCycleRunFromMenu')
    .addItem('Статус полного цикла', 'mtsCycleShowStatus')
    .addItem('Открыть журнал обработки', 'mtsCycleOpenJournal')
    .addItem('Приостановить продолжения', 'mtsCyclePause')
    .addItem('Возобновить после паузы', 'mtsCycleResume')
    .addSeparator()
    .addItem('Синхронизировать партнёров — выделенные', 'mtsPartnersApplySelected')
    .addItem('Синхронизировать партнёров — все', 'mtsPartnersApplyAll')
    .addSeparator()
    .addItem('Подготовить ежедневное расписание (выключено)', 'mtsCyclePrepareSchedule');

  ui.createMenu('МТС Линк')
    .addSubMenu(meetings)
    .addSubMenu(recordings)
    .addSubMenu(automation)
    .addSubMenu(testing)
    .addToUi();
}
