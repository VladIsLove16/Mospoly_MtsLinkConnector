/**
 * МТС Линк menu: one home per task.
 *
 * Автоматизация — launch/status/enable/disable only;
 * Встречи, Записи, Партнёры — business actions only;
 * Настройки — changing configuration or sheet layout;
 * Диагностика — read-only checks and version.
 *
 * Existing handler functions remain unchanged so old menu shortcuts,
 * recorded triggers and external references stay compatible.
 */
function onOpen(){
  const ui=SpreadsheetApp.getUi();

  const automation=ui.createMenu('Автоматизация')
    .addItem('Состояние расписаний', 'mtsUnifiedStatusFromMenu')
    .addItem('Настроить / включить автоматизацию', 'mtsUnifiedSetupFromMenu')
    .addItem('Отключить автоматизацию', 'mtsUnifiedDisableFromMenu')
    .addSeparator()
    .addItem('Запустить / продолжить полный цикл вручную', 'mtsCycleRunFromMenu')
    .addItem('Статус полного цикла', 'mtsCycleShowStatus')
    .addItem('Открыть журнал обработки', 'mtsCycleOpenJournal')
    .addSeparator()
    .addItem('Приостановить продолжения', 'mtsCyclePause')
    .addItem('Возобновить после паузы', 'mtsCycleResume');

  const meetings=ui.createMenu('Встречи')
    .addSubMenu(ui.createMenu('Создание и привязка')
      .addItem('Создать — выделенные', 'mtsBulkCreateSelected')
      .addItem('Создать — весь лист', 'mtsBulkCreateAll')
      .addItem('Привязать существующие — выделенные', 'mtsBulkBindSelected')
      .addItem('Привязать существующие — весь лист', 'mtsBulkBindAll'))
    .addSubMenu(ui.createMenu('Проверка и обновление')
      .addItem('Проверить — выделенные', 'mtsMeetingsPreviewSelected')
      .addItem('Проверить — весь лист', 'mtsMeetingsPreviewAll')
      .addItem('Изменить — выделенные', 'mtsMeetingsApplySelected')
      .addItem('Изменить — весь лист', 'mtsMeetingsApplyAll'))
    .addSubMenu(ui.createMenu('Владельцы и перенос')
      .addItem('Перенести встречи аккаунтов «Нет» — выделенные', 'mtsTransferOwnerSelected')
      .addItem('Перенести встречи аккаунтов «Нет» — весь лист', 'mtsTransferOwnerAll')
      .addItem('Восстановить владельцев — выделенные', 'mtsTransferRecoverSelected')
      .addItem('Восстановить владельцев — весь лист', 'mtsTransferRecoverAll')
      .addItem('Повторить обновление ссылок партнёров', 'mtsTransferRetryLinkHistory'))
    .addSubMenu(ui.createMenu('Удаление встреч — необратимо')
      .addItem('Удалить — выделенные', 'mtsDeleteSelected')
      .addItem('Удалить — весь лист', 'mtsDeleteAll'));

  const recordings=ui.createMenu('Записи')
    .addItem('Открыть журнал «МТС Записи»', 'mtsRecOpenRegister')
    .addSubMenu(ui.createMenu('Поиск и проверка')
      .addItem('Найти записи — выделенные', 'mtsBulkDiscoverSelected')
      .addItem('Найти записи — весь лист', 'mtsBulkDiscoverAll')
      .addItem('Дозаполнить ссылки и поля — выделенные (до 10)', 'mtsRecRefreshViewerLinksSelected'))
    .addSubMenu(ui.createMenu('Конвертация')
      .addItem('Конвертировать — выделенные', 'mtsBulkConvertSelected')
      .addItem('Конвертировать — весь лист', 'mtsBulkConvertAll')
      .addItem('Проверить конвертации — выделенные (до 10)', 'mtsBulkCheckSelected')
      .addItem('Проверить конвертации — весь лист (автопродолжение)', 'mtsBulkCheckAll'))
    .addSubMenu(ui.createMenu('Архивирование — Яндекс Диск')
      .addItem('Загрузить — выделенные', 'mtsBulkUploadSelected')
      .addItem('Загрузить — весь лист', 'mtsBulkUploadAll')
      .addItem('Проверить загрузку — выделенные (до 10)', 'mtsBulkCheckYandexSelected')
      .addItem('Проверить загрузку — весь лист (автопродолжение)', 'mtsBulkCheckYandexAll')
      .addItem('Повторить неудачную загрузку — одна запись', 'mtsYdRetryFailedSelected'))
    .addSubMenu(ui.createMenu('Скачать или экспортировать')
      .addItem('Скачать MP4 на компьютер', 'mtsRecDownloadToComputer')
      .addItem('Загрузить небольшой MP4 в Google Drive', 'mtsRecUploadSmallToDrive'))
    .addSubMenu(ui.createMenu('Удаление исходника — необратимо')
      .addItem('Удалить исходную запись МТС — одна строка', 'mtsRecDeleteSelected'));

  const partners=ui.createMenu('Партнёры')
    .addItem('Обработать нового партнёра', 'mtsPartnerOnboardFromMenu')
    .addItem('Остановить обработку партнёра', 'mtsPartnerOnboardPauseFromMenu')
    .addSeparator()
    .addSubMenu(ui.createMenu('Синхронизация')
      .addItem('Синхронизировать — выделенные', 'mtsPartnersApplySelected')
      .addItem('Синхронизировать — весь лист', 'mtsPartnersApplyAll')
      .addItem('Сверить — выделенные', 'mtsPartnersPreviewSelected')
      .addItem('Сверить — все строки', 'mtsPartnersPreviewAll'))
    .addSubMenu(ui.createMenu('Записи партнёров')
      .addItem('Проверить записи без ссылок', 'mtsPartnerCheckUnlinkedFromMenu')
      .addItem('Проверить новые записи', 'mtsPartnerImportPreview')
      .addItem('Импортировать новые записи (без встреч)', 'mtsPartnerImportFromMenu'))
    .addSubMenu(ui.createMenu('Передача ссылок')
      .addItem('Передать ссылки — выделенные', 'mtsPartnerDeliverSelected')
      .addItem('Передать ссылки — весь лист', 'mtsPartnerDeliverAll'));

  const settings=ui.createMenu('Настройки')
    .addSubMenu(ui.createMenu('Листы и отображение')
      .addItem('Настроить лист «МТС Записи» (порядок и видимость)', 'mtsRecLayoutSetupFromMenu')
      .addItem('Создать листы тестовой таблицы', 'mtsTestPrepareSheets'))
    .addSubMenu(ui.createMenu('Аккаунты и комнаты')
      .addItem('Обновить аккаунты из МТС Линк', 'mtsAccountsRefreshFromMenu')
      .addItem('Добавить первую свободную комнату', 'mtsAccountsAddFirstFreeFromMenu')
      .addItem('Настроить ссылки на редакторы встреч', 'mtsEditorSetupFromMenu'))
    .addItem('Настроить список партнёров', 'mtsPartnerSetupFromMenu');

  const diagnostics=ui.createMenu('Диагностика')
    .addItem('Версия программы', 'mtsVersionFromMenu')
    .addItem('Проверить конфигурацию', 'mtsHealthCheckFromMenu')
    .addItem('Проверить API и сотрудников', 'mtsRoomsTestApi')
    .addItem('Проверить подключение Яндекс Диска', 'mtsYdTestConnection')
    .addItem('Проверить свободные комнаты', 'mtsRoomsCheckCapacity')
    .addItem('Показать данные текущей строки', 'mtsRoomsPreviewSelected');

  ui.createMenu('МТС Линк')
    .addSubMenu(automation)
    .addSubMenu(meetings)
    .addSubMenu(recordings)
    .addSubMenu(partners)
    .addSubMenu(settings)
    .addSubMenu(diagnostics)
    .addToUi();
}
