/**
 * Native menu organised by user intent, not implementation module.
 * Keep one canonical home per operation. Search reads the same menu tree.
 * Routine data work, task control, repair, configuration and diagnostics
 * are separate. Existing audited handlers are deliberately unchanged.
 */
function onOpen(){
  mtsMenuBuild_(SpreadsheetApp.getUi()).addToUi();
}
function mtsMenuBuild_(ui){
  const recordings=ui.createMenu('Записи')
    .addSubMenu(ui.createMenu('Открыть реестр')
      .addItem('МТС Записи', 'mtsLogged_mtsRecOpenRegister')
      .addItem('Комиссионные записи', 'mtsLogged_mtsCommissionOpen')
      .addItem('МТС Архив записей', 'mtsLogged_mtsArchiveOpenFromMenu'))
    .addSubMenu(ui.createMenu('Поиск и импорт записей')
      .addItem('Найти записи — выделенные встречи', 'mtsLogged_mtsBulkDiscoverSelected')
      .addItem('Найти записи — все встречи', 'mtsLogged_mtsBulkDiscoverAll')
      .addItem('Архив: найти записи аккаунта за период', 'mtsLogged_mtsArchiveDiscoverFromMenu')
      .addItem('Найти комиссионные записи по ссылкам — выделенные', 'mtsLogged_mtsCommissionFindSelected')
      .addItem('Найти комиссионные записи по ссылкам — весь лист', 'mtsLogged_mtsCommissionFindAll')
      .addItem('Импортировать графики комиссий и запустить конвертацию', 'mtsLogged_mtsCommissionScheduleFromMenu'))
    .addSubMenu(ui.createMenu('Конвертация')
      .addItem('Конвертировать — выделенные', 'mtsLogged_mtsBulkConvertSelected')
      .addItem('Конвертировать — весь лист', 'mtsLogged_mtsBulkConvertAll')
      .addItem('Проверить конвертации — выделенные', 'mtsLogged_mtsBulkCheckSelected')
      .addItem('Проверить конвертации — весь лист', 'mtsLogged_mtsBulkCheckAll'))
    .addSubMenu(ui.createMenu('Загрузка на Яндекс Диск')
      .addItem('Загрузить на Яндекс Диск — выделенные', 'mtsLogged_mtsBulkUploadSelected')
      .addItem('Загрузить на Яндекс Диск — весь лист', 'mtsLogged_mtsBulkUploadAll')
      .addItem('Проверить загрузку — выделенные (до 10)', 'mtsLogged_mtsBulkCheckYandexSelected')
      .addItem('Проверить загрузку — весь лист (автопродолжение)', 'mtsLogged_mtsBulkCheckYandexAll'))
    .addSubMenu(ui.createMenu('Скачивание и экспорт')
      .addItem('Скачать MP4 на компьютер', 'mtsLogged_mtsRecDownloadToComputer')
      .addItem('Загрузить небольшой MP4 в Google Drive', 'mtsLogged_mtsRecUploadSmallToDrive'))
    .addSubMenu(ui.createMenu('Доступ к онлайн-записям')
      .addItem('Подготовить план: сотрудники Московского Политеха', 'mtsLogged_mtsRecAccessPrepareFromMenu')
      .addItem('Подтвердить и начать выдачу прав', 'mtsLogged_mtsRecAccessApproveFromMenu')
      .addItem('Открыть план и статус выдачи прав', 'mtsLogged_mtsRecAccessStatusFromMenu')
      .addItem('Продолжить / повторить ошибки выдачи прав', 'mtsLogged_mtsRecAccessResumeFromMenu')
      .addItem('Остановить оставшиеся изменения прав', 'mtsLogged_mtsRecAccessStopFromMenu'));

  const meetings=ui.createMenu('Встречи')
    .addSubMenu(ui.createMenu('Создание и привязка')
      .addItem('Создать — выделенные', 'mtsLogged_mtsBulkCreateSelected')
      .addItem('Создать — весь лист', 'mtsLogged_mtsBulkCreateAll')
      .addItem('Привязать существующие — выделенные', 'mtsLogged_mtsBulkBindSelected')
      .addItem('Привязать существующие — весь лист', 'mtsLogged_mtsBulkBindAll')
      .addItem('Заменить ссылку встречи и найти её записи', 'mtsLogged_mtsMeetingReplaceFromMenu'))
    .addSubMenu(ui.createMenu('Сверка с МТС Линк')
      .addItem('Сверить встречи — выделенные', 'mtsLogged_mtsMeetingsPreviewSelected')
      .addItem('Сверить встречи — весь лист', 'mtsLogged_mtsMeetingsPreviewAll'))
    .addSubMenu(ui.createMenu('Название и описание')
      .addItem('Изменить название/описание — выделенные', 'mtsLogged_mtsMeetingsDetailsSelected')
      .addItem('Изменить название/описание — весь лист', 'mtsLogged_mtsMeetingsDetailsAll'))
    .addSubMenu(ui.createMenu('Преподаватели и администраторы')
      .addItem('Обновить преподавателей/менеджеров — выделенные', 'mtsLogged_mtsMeetingsParticipantsSelected')
      .addItem('Обновить преподавателей/менеджеров — весь лист', 'mtsLogged_mtsMeetingsParticipantsAll')
      .addItem('Добавить одного администратора — выделенные встречи', 'mtsLogged_mtsMeetingAdminsSelected')
      .addItem('Добавить одного администратора — весь лист', 'mtsLogged_mtsMeetingAdminsAll'))
    .addSubMenu(ui.createMenu('Смена владельца')
      .addItem('Сменить владельца — выделенные', 'mtsLogged_mtsTransferOwnerManualSelected')
      .addItem('Перенести встречи аккаунтов «Нет» — выделенные', 'mtsLogged_mtsTransferOwnerSelected')
      .addItem('Перенести встречи аккаунтов «Нет» — весь лист', 'mtsLogged_mtsTransferOwnerAll'));

  const partners=ui.createMenu('Партнёры и аккаунты')
    .addItem('Обработать выбранного партнёра', 'mtsLogged_mtsPartnerOnboardFromMenu')
    .addSubMenu(ui.createMenu('Импорт данных партнёров')
      .addItem('Проверить записи без ссылок', 'mtsLogged_mtsPartnerCheckUnlinkedFromMenu')
      .addItem('Проверить новые записи', 'mtsLogged_mtsPartnerImportPreview')
      .addItem('Импортировать новые записи (без встреч)', 'mtsLogged_mtsPartnerImportFromMenu'))
    .addSubMenu(ui.createMenu('Синхронизация данных и ссылок')
      .addItem('Сверить — выделенные', 'mtsLogged_mtsPartnersPreviewSelected')
      .addItem('Сверить — все строки', 'mtsLogged_mtsPartnersPreviewAll')
      .addItem('Синхронизировать — выделенные', 'mtsLogged_mtsPartnersApplySelected')
      .addItem('Синхронизировать — весь лист', 'mtsLogged_mtsPartnersApplyAll')
      .addItem('Передать ссылки — выделенные', 'mtsLogged_mtsPartnerDeliverSelected')
      .addItem('Передать ссылки — весь лист', 'mtsLogged_mtsPartnerDeliverAll'))
    .addSubMenu(ui.createMenu('Аккаунты и комнаты')
      .addItem('Обновить аккаунты из МТС Линк', 'mtsLogged_mtsAccountsRefreshFromMenu')
      .addItem('Проверить свободные комнаты', 'mtsLogged_mtsRoomsCheckCapacity')
      .addItem('Добавить первую свободную комнату', 'mtsLogged_mtsAccountsAddFirstFreeFromMenu')
      .addItem('Добавить комнаты массово', 'mtsLogged_mtsAccountsAddBulkFromMenu'));

  const reports=ui.createMenu('Отчёты и нагрузка')
    .addItem('Открыть обзор нагрузки', 'mtsLogged_mtsWorkloadOverviewView')
    .addItem('Открыть единый реестр записей', 'mtsLogged_mtsWorkloadRegistryView')
    .addItem('Открыть нагрузку по расписанию', 'mtsLogged_mtsScheduleWorkloadView')
    .addItem('Обновить прогноз нагрузки', 'mtsLogged_mtsWorkloadFromMenu')
    .addSubMenu(ui.createMenu('Сверка занятий и отчётов')
      .addItem('Сверить отчёт DOCX с записями', 'mtsLogged_mtsReportDocxDialog')
      .addItem('Обновить сверку занятий / записи — текущий лист', 'mtsLogged_mtsReportRecheckFromMenu'));

  const automation=ui.createMenu('Контроль и задачи')
    .addItem('Открыть «МТС Контроль»', 'mtsLogged_mtsMonitorOpenFromMenu')
    .addItem('Открыть журнал обработки', 'mtsLogged_mtsCycleOpenJournal')
    .addItem('Обновить контроль и сверить партнёров', 'mtsLogged_mtsMonitorCheckNowFromMenu')
    .addSubMenu(ui.createMenu('Общий цикл обработки')
      .addItem('Статус полного цикла', 'mtsLogged_mtsCycleShowStatus')
      .addItem('Запустить / продолжить полный цикл вручную', 'mtsLogged_mtsCycleRunFromMenu')
      .addItem('Приостановить продолжения цикла', 'mtsLogged_mtsCyclePause')
      .addItem('Возобновить цикл после паузы', 'mtsLogged_mtsCycleResume'))
    .addSubMenu(ui.createMenu('Очередь конвертаций')
      .addItem('Очередь конвертаций — открыть', 'mtsLogged_mtsOrgQueueView')
      .addItem('Очередь конвертаций — обновить', 'mtsLogged_mtsOrgQueueOpen')
      .addItem('Остановить обновление очереди', 'mtsLogged_mtsOrgQueueStop')
      .addItem('Отменить ожидающие (waiting) — выделенные', 'mtsLogged_mtsOrgCancelWaiting')
      .addItem('Прервать выполняемые (processing) — выделенные', 'mtsLogged_mtsOrgCancelProcessing')
      .addItem('Отменить отложенные ручные запросы', 'mtsLogged_mtsManualConversionCancelFromMenu'))
    .addSubMenu(ui.createMenu('Приоритет отдельных записей')
      .addItem('Повысить приоритет — выделенные записи', 'mtsLogged_mtsPriorityStart')
      .addItem('Приоритет — статус / продолжить', 'mtsLogged_mtsPriorityContinue')
      .addItem('Приоритет — восстановить без приоритета', 'mtsLogged_mtsPriorityRestore'))
    .addSubMenu(ui.createMenu('Остановка отдельных очередей')
      .addItem('Статус архивной очереди / теста', 'mtsLogged_mtsArchiveQueueStatus')
      .addItem('Остановить очередь архива', 'mtsLogged_mtsArchiveQueueStop')
      .addItem('Остановить очередь комиссионных записей', 'mtsLogged_mtsCommissionStop')
      .addItem('Приостановить обработку выбранного партнёра', 'mtsLogged_mtsPartnerOnboardPauseFromMenu'));

  const repair=ui.createMenu('Исправление и восстановление')
    .addItem('Исправить — выделенные проблемы', 'mtsLogged_mtsRecoverySelected')
    .addSubMenu(ui.createMenu('Ошибки конвертации')
      .addItem('Диагностировать ошибки — весь лист', 'mtsLogged_mtsRecDiagFromMenu')
      .addItem('Повторить отменённую конвертацию (canceled) — одна запись', 'mtsLogged_mtsRecRetryCanceledSelected')
      .addItem('Повторить все canceled — весь лист', 'mtsLogged_mtsRecRetryCanceledAll')
      .addItem('Остановить очередь повторов canceled', 'mtsLogged_mtsRecRetryCanceledAllStop'))
    .addSubMenu(ui.createMenu('Ошибки загрузки и сверка архива')
      .addItem('Повторить неудачную загрузку — одна запись', 'mtsLogged_mtsYdRetryFailedSelected')
      .addItem('Сверить файлы в настроенной папке (только чтение)', 'mtsLogged_mtsYdArchiveVerifyFromMenu')
      .addItem('Применить проверенные пути архива', 'mtsLogged_mtsYdArchiveApplyFromMenu'))
    .addSubMenu(ui.createMenu('Дозаполнение данных записей')
      .addItem('Сверить и восстановить длительность — автоматически', 'mtsLogged_mtsRecDurationRepairFromMenu')
      .addItem('Статус сверки длительности', 'mtsLogged_mtsRecDurationRepairStatusFromMenu')
      .addItem('Остановить сверку длительности', 'mtsLogged_mtsRecDurationRepairStopFromMenu')
      .addItem('Дозаполнить преподавателей — весь лист', 'mtsLogged_mtsRecTeacherBackfillFromMenu')
      .addItem('Восстановить время MP4 от запроса (история до 90 дней)', 'mtsLogged_mtsRecTimingBackfillFromMenu')
      .addItem('Дозаполнить ссылки и поля — выделенные (до 10)', 'mtsLogged_mtsRecRefreshViewerLinksSelected'))
    .addSubMenu(ui.createMenu('Ссылки на записи')
      .addItem('Сверить ссылки онлайн-записей — весь лист (только чтение)', 'mtsLogged_mtsRecViewerAuditFromMenu')
      .addItem('Исправить подтверждённые ссылки онлайн-записей', 'mtsLogged_mtsRecViewerApplyFromMenu'))
    .addSubMenu(ui.createMenu('Исторические записи и метаданные архива')
      .addItem('Найти архивные записи прежних владельцев — разово', 'mtsLogged_mtsRecHistoricalFromMenu')
      .addItem('Архив: дозаполнить длительность и размер — автоматически', 'mtsLogged_mtsArchiveMetadataFromMenu')
      .addItem('Архив: статус дозаполнения', 'mtsLogged_mtsArchiveMetadataStatusFromMenu')
      .addItem('Архив: остановить дозаполнение', 'mtsLogged_mtsArchiveMetadataStopFromMenu'))
    .addSubMenu(ui.createMenu('Владельцы и ссылки встреч')
      .addItem('Восстановить фактических владельцев — выделенные', 'mtsLogged_mtsTransferRecoverSelected')
      .addItem('Восстановить фактических владельцев — весь лист', 'mtsLogged_mtsTransferRecoverAll')
      .addItem('Повторить обновление ссылок партнёров — выделенные', 'mtsLogged_mtsTransferRetryLinkHistorySelected')
      .addItem('Повторить обновление ссылок партнёров — весь лист', 'mtsLogged_mtsTransferRetryLinkHistoryAll'))
    .addSubMenu(ui.createMenu('Исключения из контроля')
      .addItem('Открыть «МТС Исключения»', 'mtsLogged_mtsExceptionOpenFromMenu')
      .addItem('Допустимое исключение — выбранная проблема', 'mtsLogged_mtsExceptionAllowSelectedFromMenu')
      .addItem('Игнорировать постоянно — выбранная проблема', 'mtsLogged_mtsExceptionPermanentSelectedFromMenu')
      .addItem('Ожидает до даты — выбранная проблема', 'mtsLogged_mtsExceptionWaitSelectedFromMenu')
      .addItem('Вернуть в работу — из «МТС Исключения»', 'mtsLogged_mtsExceptionReopenSelectedFromMenu'));

  const settings=ui.createMenu('Настройки')
    .addItem('Настроить / включить автоматизацию', 'mtsLogged_mtsUnifiedSetupFromMenu')
    .addItem('Отключить автоматизацию', 'mtsLogged_mtsUnifiedDisableFromMenu')
    .addItem('Состояние расписаний', 'mtsLogged_mtsUnifiedStatusFromMenu')
    .addSubMenu(ui.createMenu('Расписание обработки')
      .addItem('Расписание обработки встреч и записей…', 'mtsLogged_mtsRecordingScheduleSettingsFromMenu')
      .addItem('Показать расписание (без HTML)', 'mtsLogged_mtsRecordingScheduleStatusNativeFromMenu')
      .addItem('Время поиска новых записей', 'mtsLogged_mtsRecordingDiscoveryTimesFromMenu')
      .addItem('Запуск MP4 — круглосуточно (без HTML)', 'mtsLogged_mtsRecordingScheduleConvert247NativeFromMenu'))
    .addSubMenu(ui.createMenu('Автоматические изменения встреч')
      .addItem('Состояние автоизменений встреч', 'mtsLogged_mtsMeetingAutoStatusFromMenu')
      .addItem('Вкл./выкл. автоизменение названия/описания', 'mtsLogged_mtsMeetingAutoDetailsToggleFromMenu')
      .addItem('Вкл./выкл. автоизменение участников/ADMIN', 'mtsLogged_mtsMeetingAutoParticipantsToggleFromMenu'))
    .addItem('Настроить приоритеты автоматической очереди', 'mtsLogged_mtsDispatchOpen')
    .addSubMenu(ui.createMenu('Листы и отображение')
      .addItem('Настроить вид трёх листов записей', 'mtsLogged_mtsRecLayoutAllFromMenu')
      .addItem('Настроить лист «МТС Записи» (порядок и видимость)', 'mtsLogged_mtsRecLayoutSetupFromMenu')
      .addItem('Настроить вид архивного листа', 'mtsLogged_mtsArchiveLayoutFromMenu'))
    .addSubMenu(ui.createMenu('Настройки встреч и партнёров')
      .addItem('Настроить ссылки на редакторы встреч', 'mtsLogged_mtsEditorSetupFromMenu')
      .addItem('Настроить список партнёров', 'mtsLogged_mtsPartnerSetupFromMenu'));

  const diagnostics=ui.createMenu('Диагностика и сервис')
    .addItem('Самопроверка — проверить реальные данные', 'mtsLogged_mtsSelfCheck')
    .addItem('Проверить конфигурацию', 'mtsLogged_mtsHealthCheckFromMenu')
    .addItem('Проверить API и сотрудников', 'mtsLogged_mtsRoomsTestApi')
    .addItem('Проверить подключение Яндекс Диска', 'mtsLogged_mtsYdTestConnection')
    .addItem('Проверить архивную папку Яндекс Диска', 'mtsLogged_mtsArchiveYdCheckFromMenu')
    .addItem('Версия программы', 'mtsLogged_mtsVersionFromMenu')
    .addItem('Показать данные текущей строки', 'mtsLogged_mtsRoomsPreviewSelected')
    .addSubMenu(ui.createMenu('Тесты и специальные операции')
      .addItem('Создать листы тестовой таблицы', 'mtsLogged_mtsTestPrepareSheets')
      .addItem('Тест лимита конвертации — до 10 выделенных (архив)', 'mtsLogged_mtsArchiveQueueProbeSelected')
      .addItem('Получить данные мероприятия — одна запись', 'mtsLogged_mtsArchiveExperimentInspect')
      .addItem('Временно сменить владельца — одна запись', 'mtsLogged_mtsArchiveExperimentMove')
      .addItem('Вернуть исходного владельца — одна запись', 'mtsLogged_mtsArchiveExperimentRestore'))
    .addSubMenu(ui.createMenu('Удаление в МТС — необратимо')
      .addItem('Удалить встречи — выделенные', 'mtsLogged_mtsDeleteSelected')
      .addItem('Удалить встречи — весь лист', 'mtsLogged_mtsDeleteAll')
      .addItem('Удалить исходную запись МТС — одна строка', 'mtsLogged_mtsRecDeleteSelected'));

  return ui.createMenu('МТС Линк')
    .addItem('Найти команду…', 'mtsLogged_mtsMenuFindCommand')
    .addSeparator()
    .addSubMenu(recordings)
    .addSubMenu(meetings)
    .addSubMenu(partners)
    .addSubMenu(reports)
    .addSubMenu(automation)
    .addSubMenu(repair)
    .addSubMenu(settings)
    .addSubMenu(diagnostics);
}

/** Collect paths from the actual native menu builder; never invoke a command. */
function mtsMenuCatalog_(){
  const ui={createMenu(name){
    return {name,children:[],
      addItem(label,handler){this.children.push({label,handler});return this;},
      addSubMenu(child){this.children.push(child);return this;},
      addSeparator(){return this;}
    };
  }};
  const root=mtsMenuBuild_(ui),out=[];
  function walk(node,path){
    const here=path.concat(node.name);
    for(const child of node.children){
      if(child.handler)out.push({label:child.label,handler:child.handler,path:here.concat(child.label)});
      else walk(child,here);
    }
  }
  walk(root,[]);
  return out;
}
function mtsMenuNormalize_(value){
  return String(value||'').toLowerCase().replace(/ё/g,'е').replace(/[^a-zа-я0-9]+/g,' ').trim();
}
function mtsMenuSearch_(query){
  const words=mtsMenuNormalize_(query).split(/\s+/).filter(Boolean);
  if(!words.length)return [];
  const synonyms={
    mtsLogged_mtsRecoverySelected:'ошибка починить исправление ремонт восстановление',
    mtsLogged_mtsRecRetryCanceledSelected:'отмена отмененные повтор перезапуск ошибка',
    mtsLogged_mtsRecRetryCanceledAll:'отмена отмененные повтор перезапуск ошибка',
    mtsLogged_mtsRecDurationRepairFromMenu:'хронометраж время продолжительность видео',
    mtsLogged_mtsRecTimingBackfillFromMenu:'хронометраж завершение дата конвертации',
    mtsLogged_mtsBulkUploadSelected:'архивирование диск yandex сохранить',
    mtsLogged_mtsBulkUploadAll:'архивирование диск yandex сохранить',
    mtsLogged_mtsYdRetryFailedSelected:'архивирование диск yandex ошибка',
    mtsLogged_mtsOrgQueueView:'processing waiting очередь статус конвертер',
    mtsLogged_mtsOrgQueueOpen:'processing waiting очередь статус конвертер',
    mtsLogged_mtsDispatchOpen:'лимит очередность авто конвертер',
    mtsLogged_mtsRecordingScheduleSettingsFromMenu:'время триггер график расписание',
    mtsLogged_mtsHealthCheckFromMenu:'ip токен подключение конфигурация',
    mtsLogged_mtsSelfCheck:'тест диагностика проверка приложения',
    mtsLogged_mtsMenuFindCommand:'поиск справка меню'
  };
  return mtsMenuCatalog_().map(x=>{
    const label=mtsMenuNormalize_(x.label),hay=mtsMenuNormalize_(x.path.join(' ')+' '+(synonyms[x.handler]||''));
    if(!words.every(w=>hay.includes(w)))return null;
    return {...x,score:words.reduce((sum,w)=>sum+(label.includes(w)?3:1),0)+(label.includes(words.join(' '))?2:0)};
  }).filter(Boolean).sort((a,b)=>b.score-a.score||a.path.join(' ').localeCompare(b.path.join(' '),'ru'));
}
/** Native Sheets dialogs work even when HtmlService is unavailable.
 * This is a safe command finder, not a second execution interface:
 * all original confirmation dialogs and sheet/selection checks remain intact.
 */
function mtsMenuFindCommand_(){
  const ui=SpreadsheetApp.getUi();
  const response=ui.prompt('Найти команду МТС Линк',
    'Введите слова из названия или задачи, например: отмен, Яндекс, расписание, владелец, права. Поиск покажет путь в меню и не запустит команды.',
    ui.ButtonSet.OK_CANCEL);
  if(response.getSelectedButton()!==ui.Button.OK)return {canceled:true};
  const query=response.getResponseText(),matches=mtsMenuSearch_(query);
  const lines=matches.slice(0,12).map((x,i)=>(i+1)+'. '+x.path.join(' → '));
  const result=lines.length?lines.join('\n\n')+(matches.length>12?'\n\nНайдено '+matches.length+' команд. Уточните запрос, чтобы увидеть остальные.':''):
    'Команды не найдены. Попробуйте часть слова, например «конверт» или «загруз».';
  ui.alert('Команды: '+query,result,ui.ButtonSet.OK);
  return {found:matches.length};
}
function mtsLogged_mtsMenuFindCommand(){
  return mtsMenuAuditRun_('Справка','Найти команду',()=>mtsMenuFindCommand_(),true);
}
function mtsLogged_mtsScheduleWorkloadView(){
  return mtsMenuAuditRun_('Отчёты','Открыть нагрузку по расписанию',()=>mtsMenuOpenSheet_('МТС Нагрузка — по расписанию'),true);
}

/**
 * User-visible commands all pass through a single, filterable MTS Journal audit.
 * Old named handlers remain unchanged for triggers and external callers.
 * Status "обработчик вернулся" does NOT claim that the user accepted a dialog
 * or that a nested handler which caught its own error changed anything.
 */
function mtsMenuAuditRun_(operation,label,handler,quiet){
  const runId='menu-'+Utilities.getUuid();
  const audit=(status,message)=>{
    if(typeof mtsAuditWrite_!=='function')return;
    try{
      mtsAuditWrite_(new Date(),runId,'команда',status,
        message,operation,'','','меню МТС Линк');
    }catch(e){Logger.log('Ошибка журнала команды: '+String(e.message||e));}
  };
  if(!quiet)audit('вызвана','Команда «'+label+'» запущена.');
  try{
    const result=handler();
    if(!quiet)audit('обработчик вернулся',
      'Команда «'+label+'»: обработчик завершился без исключения. '+
      'Это не подтверждение фактического изменения; действие могло быть отменено.');
    return result;
  }catch(e){
    const err=String(e&&e.message||e)
      .replace(/https?:\/\/\S+/gi,'[URL скрыт]')
      .replace(/\b(?:OAuth|Bearer)\s+\S+/gi,'[токен скрыт]')
      .slice(0,350);
    audit('исключение','Команда «'+label+'»: '+err);
    throw e;
  }
}

function mtsLogged_mtsUnifiedStatusFromMenu(){
  return mtsMenuAuditRun_("Автоматизация","Состояние расписаний",()=>mtsUnifiedStatusFromMenu(),true);
}
function mtsLogged_mtsUnifiedSetupFromMenu(){
  return mtsMenuAuditRun_("Автоматизация","Настроить / включить автоматизацию",()=>mtsUnifiedSetupFromMenu());
}
function mtsLogged_mtsUnifiedDisableFromMenu(){
  return mtsMenuAuditRun_("Автоматизация","Отключить автоматизацию",()=>mtsUnifiedDisableFromMenu());
}
function mtsLogged_mtsCycleRunFromMenu(){
  return mtsMenuAuditRun_("Автоматизация","Запустить / продолжить полный цикл вручную",()=>mtsCycleRunFromMenu());
}
function mtsLogged_mtsCycleShowStatus(){
  return mtsMenuAuditRun_("Автоматизация","Статус полного цикла",()=>mtsCycleShowStatus());
}
function mtsLogged_mtsCycleOpenJournal(){
  return mtsMenuAuditRun_("Автоматизация","Открыть журнал обработки",()=>mtsCycleOpenJournal(),true);
}
function mtsLogged_mtsMonitorOpenFromMenu(){
  return mtsMenuAuditRun_("Автоматизация",
    "Открыть мониторинг текущих операций",()=>mtsMonitorOpenFromMenu(),true);
}
function mtsLogged_mtsExceptionOpenFromMenu(){
  return mtsMenuAuditRun_('Мониторинг',
    'Открыть «МТС Исключения»',()=>mtsExceptionOpenFromMenu(),true);
}
function mtsLogged_mtsExceptionAllowSelectedFromMenu(){
  return mtsMenuAuditRun_('Мониторинг',
    'Допустимое исключение — выбранная проблема',
    ()=>mtsExceptionAllowSelectedFromMenu());
}
function mtsLogged_mtsExceptionWaitSelectedFromMenu(){
  return mtsMenuAuditRun_('Мониторинг',
    'Ожидает до даты — выбранная проблема',
    ()=>mtsExceptionWaitSelectedFromMenu());
}
function mtsLogged_mtsExceptionReopenSelectedFromMenu(){
  return mtsMenuAuditRun_('Мониторинг',
    'Вернуть в работу — из «МТС Исключения»',
    ()=>mtsExceptionReopenSelectedFromMenu());
}
function mtsLogged_mtsMonitorCheckNowFromMenu(){
  return mtsMenuAuditRun_("Диагностика",
    "Обновить мониторинг и сверить партнёров",()=>mtsMonitorCheckNowFromMenu());
}
function mtsLogged_mtsCyclePause(){
  return mtsMenuAuditRun_("Автоматизация","Приостановить продолжения",()=>mtsCyclePause());
}
function mtsLogged_mtsCycleResume(){
  return mtsMenuAuditRun_("Автоматизация","Возобновить после паузы",()=>mtsCycleResume());
}
function mtsLogged_mtsBulkCreateSelected(){
  return mtsMenuAuditRun_("Создание ссылки","Создать — выделенные",()=>mtsBulkCreateSelected());
}
function mtsLogged_mtsBulkCreateAll(){
  return mtsMenuAuditRun_("Создание ссылки","Создать — весь лист",()=>mtsBulkCreateAll());
}
function mtsLogged_mtsBulkBindSelected(){
  return mtsMenuAuditRun_("Привязка ссылки","Привязать существующие — выделенные",()=>mtsBulkBindSelected());
}
function mtsLogged_mtsBulkBindAll(){
  return mtsMenuAuditRun_("Привязка ссылки","Привязать существующие — весь лист",()=>mtsBulkBindAll());
}
function mtsLogged_mtsMeetingsPreviewSelected(){
  return mtsMenuAuditRun_("Встречи","Проверить — выделенные",()=>mtsMeetingsPreviewSelected());
}
function mtsLogged_mtsMeetingsPreviewAll(){
  return mtsMenuAuditRun_("Встречи","Проверить — весь лист",()=>mtsMeetingsPreviewAll());
}
function mtsLogged_mtsMeetingsApplySelected(){
  return mtsMenuAuditRun_("Встречи","Изменить — выделенные",()=>mtsMeetingsApplySelected());
}
function mtsLogged_mtsMeetingsApplyAll(){
  return mtsMenuAuditRun_("Встречи","Изменить — весь лист",()=>mtsMeetingsApplyAll());
}
function mtsLogged_mtsMeetingsDetailsSelected(){
  return mtsMenuAuditRun_("Редактирование встреч",
    "Изменить название/описание — выделенные",()=>mtsMeetingsDetailsSelected());
}
function mtsLogged_mtsMeetingsDetailsAll(){
  return mtsMenuAuditRun_("Редактирование встреч",
    "Изменить название/описание — весь лист",()=>mtsMeetingsDetailsAll());
}
function mtsLogged_mtsMeetingsParticipantsSelected(){
  return mtsMenuAuditRun_("Управление участниками",
    "Обновить преподавателей/менеджеров — выделенные",
    ()=>mtsMeetingsParticipantsSelected());
}
function mtsLogged_mtsMeetingsParticipantsAll(){
  return mtsMenuAuditRun_("Управление участниками",
    "Обновить преподавателей/менеджеров — весь лист",
    ()=>mtsMeetingsParticipantsAll());
}
function mtsLogged_mtsMeetingAutoStatusFromMenu(){
  return mtsMenuAuditRun_("Автоматизация встреч",
    "Состояние автоизменений встреч",()=>mtsMeetingAutoStatusFromMenu(),true);
}
function mtsLogged_mtsMeetingAutoDetailsToggleFromMenu(){
  return mtsMenuAuditRun_("Автоматизация встреч",
    "Вкл./выкл. автоизменение названия/описания",
    ()=>mtsMeetingAutoDetailsToggleFromMenu());
}
function mtsLogged_mtsMeetingAutoParticipantsToggleFromMenu(){
  return mtsMenuAuditRun_("Автоматизация встреч",
    "Вкл./выкл. автоизменение участников/ADMIN",
    ()=>mtsMeetingAutoParticipantsToggleFromMenu());
}

function mtsLogged_mtsTransferOwnerManualSelected(){
  return mtsMenuAuditRun_("Перенос владельца","Сменить владельца — выделенные",()=>mtsTransferOwnerManualSelected());
}
function mtsLogged_mtsTransferOwnerSelected(){
  return mtsMenuAuditRun_("Перенос владельца","Перенести встречи аккаунтов «Нет» — выделенные",()=>mtsTransferOwnerSelected());
}
function mtsLogged_mtsTransferOwnerAll(){
  return mtsMenuAuditRun_("Перенос владельца","Перенести встречи аккаунтов «Нет» — весь лист",()=>mtsTransferOwnerAll());
}
function mtsLogged_mtsTransferRecoverSelected(){
  return mtsMenuAuditRun_("Перенос владельца","Восстановить фактических владельцев — выделенные",()=>mtsTransferRecoverSelected());
}
function mtsLogged_mtsTransferRecoverAll(){
  return mtsMenuAuditRun_("Перенос владельца","Восстановить фактических владельцев — весь лист",()=>mtsTransferRecoverAll());
}
function mtsLogged_mtsTransferRetryLinkHistorySelected(){
  return mtsMenuAuditRun_("Перенос владельца",
    "Повторить обновление ссылок партнёров — выделенные",
    ()=>mtsTransferRetryLinkHistorySelected());
}
function mtsLogged_mtsTransferRetryLinkHistoryAll(){
  return mtsMenuAuditRun_("Перенос владельца",
    "Повторить обновление ссылок партнёров — весь лист",
    ()=>mtsTransferRetryLinkHistoryAll());
}
/** Backward-compatible programmatic entrypoint (not an extra menu item). */
function mtsLogged_mtsTransferRetryLinkHistory(){
  return mtsLogged_mtsTransferRetryLinkHistoryAll();
}
function mtsLogged_mtsDeleteSelected(){
  return mtsMenuAuditRun_("Удаление","Удалить — выделенные",()=>mtsDeleteSelected());
}
function mtsLogged_mtsDeleteAll(){
  return mtsMenuAuditRun_("Удаление","Удалить — весь лист",()=>mtsDeleteAll());
}
function mtsLogged_mtsRecOpenRegister(){
  return mtsMenuAuditRun_("Записи","Открыть журнал «МТС Записи»",()=>mtsRecOpenRegister());
}
function mtsLogged_mtsBulkDiscoverSelected(){
  return mtsMenuAuditRun_("Записи","Найти записи — выделенные",()=>mtsBulkDiscoverSelected());
}
function mtsLogged_mtsBulkDiscoverAll(){
  return mtsMenuAuditRun_("Записи","Найти записи — весь лист",()=>mtsBulkDiscoverAll());
}
function mtsLogged_mtsRecHistoricalFromMenu(){
  return mtsMenuAuditRun_("Поиск архивных записей",
    "Найти архивные записи прежних владельцев — разово",
    ()=>mtsRecHistoricalFromMenu());
}
function mtsLogged_mtsRecAccessPrepareFromMenu(){
  return mtsMenuAuditRun_('Доступ к онлайн-записям',
    'Подготовить план: сотрудники организации',
    ()=>mtsRecAccessPrepareFromMenu());
}
function mtsLogged_mtsRecAccessApproveFromMenu(){
  return mtsMenuAuditRun_('Доступ к онлайн-записям',
    'Подтвердить и начать выдачу прав',
    ()=>mtsRecAccessApproveFromMenu());
}
function mtsLogged_mtsRecAccessResumeFromMenu(){
  return mtsMenuAuditRun_('Доступ к онлайн-записям',
    'Продолжить / повторить ошибки выдачи прав',
    ()=>mtsRecAccessResumeFromMenu());
}
function mtsLogged_mtsRecAccessStatusFromMenu(){
  return mtsMenuAuditRun_('Доступ к онлайн-записям',
    'Открыть план и статус выдачи прав',
    ()=>mtsRecAccessStatusFromMenu(),true);
}
function mtsLogged_mtsRecAccessStopFromMenu(){
  return mtsMenuAuditRun_('Доступ к онлайн-записям',
    'Остановить оставшиеся изменения прав',
    ()=>mtsRecAccessStopFromMenu());
}
function mtsLogged_mtsRecTimingBackfillFromMenu(){
  return mtsMenuAuditRun_('Время конвертации',
    'Восстановить время MP4 из истории МТС',
    ()=>mtsRecTimingBackfillFromMenu());
}
function mtsLogged_mtsRecTeacherBackfillFromMenu(){
  return mtsMenuAuditRun_("Преподаватели записей",
    "Дозаполнить преподавателей — весь лист",
    ()=>mtsRecTeacherBackfillFromMenu());
}
function mtsLogged_mtsRecViewerAuditFromMenu(){
  return mtsMenuAuditRun_("Ссылки онлайн-записей",
    "Сверить ссылки онлайн-записей — весь лист (только чтение)",
    ()=>mtsRecViewerAuditFromMenu());
}
function mtsLogged_mtsRecViewerApplyFromMenu(){
  return mtsMenuAuditRun_("Ссылки онлайн-записей",
    "Исправить подтверждённые ссылки онлайн-записей",
    ()=>mtsRecViewerApplyFromMenu());
}
function mtsLogged_mtsRecRefreshViewerLinksSelected(){
  return mtsMenuAuditRun_("Записи","Дозаполнить ссылки и поля — выделенные (до 10)",()=>mtsRecRefreshViewerLinksSelected());
}
function mtsLogged_mtsRecDiagFromMenu(){
  return mtsMenuAuditRun_("Диагностика конвертаций",
    "Диагностировать ошибки — весь лист",
    ()=>mtsRecDiagFromMenu());
}
function mtsLogged_mtsRecRetryCanceledSelected(){
  return mtsMenuAuditRun_("Конвертация",
    "Повторить canceled — выбранная запись",()=>mtsRecRetryCanceledSelected());
}
function mtsLogged_mtsRecRetryCanceledAll(){
  return mtsMenuAuditRun_("Конвертация",
    "Повторить все canceled — весь лист",()=>mtsRecRetryCanceledAll());
}
function mtsLogged_mtsRecRetryCanceledAllStop(){
  return mtsMenuAuditRun_("Конвертация",
    "Остановить очередь повторов canceled",()=>mtsRecRetryCanceledAllStop());
}
function mtsLogged_mtsBulkConvertSelected(){
  return mtsMenuAuditRun_("Записи","Конвертировать — выделенные",()=>mtsRecMenuDispatch_('convert','selected'));
}
function mtsLogged_mtsBulkConvertAll(){
  return mtsMenuAuditRun_("Записи","Конвертировать — весь лист",()=>mtsRecMenuDispatch_('convert','all'));
}
function mtsLogged_mtsBulkCheckSelected(){
  return mtsMenuAuditRun_("Записи","Проверить конвертации — выделенные (до 10)",()=>mtsRecMenuDispatch_('check','selected'));
}
function mtsLogged_mtsBulkCheckAll(){
  return mtsMenuAuditRun_("Записи","Проверить конвертации — весь лист (автопродолжение)",()=>mtsRecMenuDispatch_('check','all'));
}
function mtsLogged_mtsBulkUploadSelected(){
  return mtsMenuAuditRun_("Яндекс Диск","Загрузить — выделенные",()=>mtsRecMenuDispatch_('upload','selected'));
}
function mtsLogged_mtsBulkUploadAll(){
  return mtsMenuAuditRun_("Яндекс Диск","Загрузить — весь лист",()=>mtsRecMenuDispatch_('upload','all'));
}
function mtsLogged_mtsBulkCheckYandexSelected(){
  return mtsMenuAuditRun_("Яндекс Диск","Проверить загрузку — выделенные (до 10)",()=>mtsRecMenuDispatch_('storageCheck','selected'));
}
function mtsLogged_mtsBulkCheckYandexAll(){
  return mtsMenuAuditRun_("Яндекс Диск","Проверить загрузку — весь лист (автопродолжение)",()=>mtsRecMenuDispatch_('storageCheck','all'));
}
function mtsLogged_mtsYdRetryFailedSelected(){
  return mtsMenuAuditRun_("Яндекс Диск","Повторить неудачную загрузку — одна запись",()=>mtsYdRetryFailedSelected());
}
function mtsLogged_mtsRecDownloadToComputer(){
  return mtsMenuAuditRun_("Записи","Скачать MP4 на компьютер",()=>mtsRecDownloadToComputer());
}
function mtsLogged_mtsRecUploadSmallToDrive(){
  return mtsMenuAuditRun_("Записи","Загрузить небольшой MP4 в Google Drive",()=>mtsRecUploadSmallToDrive());
}
function mtsLogged_mtsRecDeleteSelected(){
  return mtsMenuAuditRun_("Удаление","Удалить исходную запись МТС — одна строка",()=>mtsRecDeleteSelected());
}
function mtsLogged_mtsPartnerOnboardFromMenu(){
  return mtsMenuAuditRun_("Партнёры","Обработать выбранного партнёра",()=>mtsPartnerOnboardFromMenu());
}
function mtsLogged_mtsPartnerOnboardPauseFromMenu(){
  return mtsMenuAuditRun_("Партнёры","Приостановить обработку выбранного партнёра",()=>mtsPartnerOnboardPauseFromMenu());
}
function mtsLogged_mtsPartnersApplySelected(){
  return mtsMenuAuditRun_("Синхронизация ссылок","Синхронизировать — выделенные",()=>mtsPartnersApplySelected());
}
function mtsLogged_mtsPartnersApplyAll(){
  return mtsMenuAuditRun_("Синхронизация ссылок","Синхронизировать — весь лист",()=>mtsPartnersApplyAll());
}
function mtsLogged_mtsPartnersPreviewSelected(){
  return mtsMenuAuditRun_("Партнёры","Сверить — выделенные",()=>mtsPartnersPreviewSelected());
}
function mtsLogged_mtsPartnersPreviewAll(){
  return mtsMenuAuditRun_("Партнёры","Сверить — все строки",()=>mtsPartnersPreviewAll());
}
function mtsLogged_mtsPartnerCheckUnlinkedFromMenu(){
  return mtsMenuAuditRun_("Партнёры","Проверить записи без ссылок",()=>mtsPartnerCheckUnlinkedFromMenu());
}
function mtsLogged_mtsPartnerImportPreview(){
  return mtsMenuAuditRun_("Партнёры","Проверить новые записи",()=>mtsPartnerImportPreview());
}
function mtsLogged_mtsPartnerImportFromMenu(){
  return mtsMenuAuditRun_("Партнёры","Импортировать новые записи (без встреч)",()=>mtsPartnerImportFromMenu());
}
function mtsLogged_mtsPartnerDeliverSelected(){
  return mtsMenuAuditRun_("Синхронизация ссылок","Передать ссылки — выделенные",()=>mtsPartnerDeliverSelected());
}
function mtsLogged_mtsPartnerDeliverAll(){
  return mtsMenuAuditRun_("Синхронизация ссылок","Передать ссылки — весь лист",()=>mtsPartnerDeliverAll());
}
function mtsLogged_mtsRecordingScheduleSettingsFromMenu(){
  return mtsMenuAuditRun_('Настройки',
    'Расписание обработки встреч и записей (HTML)',()=>mtsRecordingScheduleSettingsFromMenu(),true);
}
function mtsLogged_mtsRecordingScheduleStatusNativeFromMenu(){
  return mtsMenuAuditRun_('Настройки',
    'Показать расписание (без HTML)',()=>mtsRecordingScheduleStatusNativeFromMenu(),true);
}
function mtsLogged_mtsRecordingScheduleConvert247NativeFromMenu(){
  return mtsMenuAuditRun_('Настройки',
    'Запуск MP4 — круглосуточно (без HTML)',
    ()=>mtsRecordingScheduleConvert247NativeFromMenu());
}
function mtsLogged_mtsRecLayoutSetupFromMenu(){
  return mtsMenuAuditRun_("Настройки","Настроить лист «МТС Записи» (порядок и видимость)",()=>mtsRecLayoutSetupFromMenu());
}
function mtsLogged_mtsTestPrepareSheets(){
  return mtsMenuAuditRun_("Настройки","Создать листы тестовой таблицы",()=>mtsTestPrepareSheets());
}
function mtsLogged_mtsAccountsRefreshFromMenu(){
  return mtsMenuAuditRun_("Настройки","Обновить аккаунты из МТС Линк",()=>mtsAccountsRefreshFromMenu());
}
function mtsLogged_mtsAccountsAddFirstFreeFromMenu(){
  return mtsMenuAuditRun_("Настройки","Добавить первую свободную комнату",()=>mtsAccountsAddFirstFreeFromMenu());
}
function mtsLogged_mtsEditorSetupFromMenu(){
  return mtsMenuAuditRun_("Настройки","Настроить ссылки на редакторы встреч",()=>mtsEditorSetupFromMenu());
}
function mtsLogged_mtsPartnerSetupFromMenu(){
  return mtsMenuAuditRun_("Настройки","Настроить список партнёров",()=>mtsPartnerSetupFromMenu());
}
function mtsLogged_mtsVersionFromMenu(){
  return mtsMenuAuditRun_("Диагностика","Версия программы",()=>mtsVersionFromMenu(),true);
}
function mtsLogged_mtsHealthCheckFromMenu(){
  return mtsMenuAuditRun_("Диагностика","Проверить конфигурацию",()=>mtsHealthCheckFromMenu());
}
function mtsLogged_mtsRoomsTestApi(){
  return mtsMenuAuditRun_("Диагностика","Проверить API и сотрудников",()=>mtsRoomsTestApi());
}
function mtsLogged_mtsYdTestConnection(){
  return mtsMenuAuditRun_("Диагностика","Проверить подключение Яндекс Диска",()=>mtsYdTestConnection());
}
function mtsLogged_mtsRoomsCheckCapacity(){
  return mtsMenuAuditRun_("Диагностика","Проверить свободные комнаты",()=>mtsRoomsCheckCapacity());
}
function mtsLogged_mtsRoomsPreviewSelected(){
  return mtsMenuAuditRun_("Диагностика","Показать данные текущей строки",()=>mtsRoomsPreviewSelected());
}

function mtsLogged_mtsYdArchiveVerifyFromMenu(){
  return mtsMenuAuditRun_("Яндекс Диск",
    "Сверить файлы в настроенной папке (только чтение)",
    ()=>mtsYdArchiveVerifyFromMenu());
}
function mtsLogged_mtsYdArchiveApplyFromMenu(){
  return mtsMenuAuditRun_("Миграция архива Яндекс",
    "Применить проверенные пути архива",
    ()=>mtsYdArchiveApplyFromMenu());
}

function mtsLogged_mtsMeetingAdminsSelected(){
  return mtsMenuAuditRun_("Добавление администратора",
    "Добавить одного администратора — выделенные встречи",
    ()=>mtsMeetingAdminsSelected());
}
function mtsLogged_mtsMeetingAdminsAll(){
  return mtsMenuAuditRun_("Добавление администратора",
    "Добавить одного администратора — весь лист",
    ()=>mtsMeetingAdminsAll());
}

function mtsLogged_mtsArchiveDiscoverFromMenu(){
  return mtsMenuAuditRun_("Архивная конвертация","Найти записи аккаунта за период",()=>mtsArchiveDiscoverFromMenu());
}
function mtsLogged_mtsArchiveOpenFromMenu(){
  return mtsMenuAuditRun_("Архивная конвертация","Открыть архив записей",()=>mtsArchiveOpenFromMenu(),true);
}
function mtsLogged_mtsArchiveYdCheckFromMenu(){
  return mtsMenuAuditRun_("Архивная конвертация","Проверить архивную папку Яндекс Диска",()=>mtsArchiveYdCheckFromMenu(),true);
}

function mtsLogged_mtsArchiveLayoutFromMenu(){return mtsMenuAuditRun_('Архивная конвертация','Настроить вид архивного листа',()=>mtsArchiveLayoutFromMenu());}

function mtsLogged_mtsArchiveMetadataFromMenu(){return mtsMenuAuditRun_('Архивная конвертация','Дозаполнить длительность и размер — автоматически',()=>mtsArchiveMetadataFromMenu());}

function mtsLogged_mtsArchiveExperimentInspect(){return mtsMenuAuditRun_('Архивная конвертация','Получить данные мероприятия — одна запись',()=>mtsArchiveExperimentInspect());}

function mtsLogged_mtsArchiveExperimentMove(){return mtsMenuAuditRun_('Архивная конвертация','Временно сменить владельца — одна запись',()=>mtsArchiveExperimentMove());}

function mtsLogged_mtsArchiveExperimentConvert(){return mtsMenuAuditRun_('Архивная конвертация','Конвертировать — одна запись',()=>mtsArchiveExperimentConvert());}

function mtsLogged_mtsArchiveExperimentCheck(){return mtsMenuAuditRun_('Архивная конвертация','Проверить конвертацию — одна запись',()=>mtsArchiveExperimentCheck());}

function mtsLogged_mtsArchiveExperimentRestore(){return mtsMenuAuditRun_('Архивная конвертация','Вернуть исходного владельца — одна запись',()=>mtsArchiveExperimentRestore());}

function mtsLogged_mtsArchiveMetadataStatusFromMenu(){return mtsMenuAuditRun_('Архивная конвертация','Статус дозаполнения архива',()=>mtsArchiveMetadataStatusFromMenu(),true);}
function mtsLogged_mtsArchiveMetadataStopFromMenu(){return mtsMenuAuditRun_('Архивная конвертация','Остановить дозаполнение архива',()=>mtsArchiveMetadataStopFromMenu());}

function mtsLogged_mtsRecordingDiscoveryTimesFromMenu(){return mtsMenuAuditRun_('Настройки','Время поиска новых записей',()=>mtsRecordingDiscoveryTimesFromMenu());}

function mtsLogged_mtsAccountsAddBulkFromMenu(){
  return mtsMenuAuditRun_("Настройки","Добавить комнаты массово",()=>mtsAccountsAddBulkFromMenu());
}

function mtsLogged_mtsRecDurationRepairFromMenu(){return mtsMenuAuditRun_('Данные и ссылки записей','Сверить длительность с МТС — автоматически',()=>mtsRecDurationRepairFromMenu());}
function mtsLogged_mtsRecDurationRepairStatusFromMenu(){return mtsMenuAuditRun_('Данные и ссылки записей','Статус сверки длительности',()=>mtsRecDurationRepairStatusFromMenu(),true);}
function mtsLogged_mtsRecDurationRepairStopFromMenu(){return mtsMenuAuditRun_('Данные и ссылки записей','Остановить сверку длительности',()=>mtsRecDurationRepairStopFromMenu());}

function mtsLogged_mtsArchiveQueueStart(){return mtsMenuAuditRun_('Архивная конвертация','Конвертировать архив — автоматически',()=>mtsArchiveQueueStart());}
function mtsLogged_mtsArchiveQueueStatus(){return mtsMenuAuditRun_('Архивная конвертация','Статус очереди архива',()=>mtsArchiveQueueStatus(),true);}
function mtsLogged_mtsArchiveQueueStop(){return mtsMenuAuditRun_('Архивная конвертация','Остановить очередь архива',()=>mtsArchiveQueueStop());}

function mtsLogged_mtsRecLayoutAllFromMenu(){return mtsMenuAuditRun_('Настройки','Настроить вид трёх листов записей',()=>mtsRecLayoutAllFromMenu());}

function mtsLogged_mtsArchiveQueueProbeSelected(){
  return mtsMenuAuditRun_('Конвертация','Проверить лимит — до 10 выделенных',()=>mtsArchiveQueueProbeSelected());
}
function mtsLogged_mtsCommissionOpen(){
  return mtsMenuAuditRun_('Записи','Комиссионные записи',()=>mtsRecCommissionOpen_(),true);
}

function mtsLogged_mtsOrgQueueOpen(){return mtsMenuAuditRun_('Мониторинг','Очередь конвертаций — обновить',()=>mtsOrgQueueOpen(),true);}
function mtsLogged_mtsOrgQueueStop(){return mtsMenuAuditRun_('Конвертация','Остановить мониторинг очереди организации',()=>mtsOrgQueueStop());}

function mtsLogged_mtsOrgCancelWaiting(){return mtsMenuAuditRun_('Конвертация','Отменить waiting — выделенные',()=>mtsOrgCancelSelected_('waiting'));}
function mtsLogged_mtsOrgCancelProcessing(){return mtsMenuAuditRun_('Конвертация','Прервать processing — выделенные',()=>mtsOrgCancelSelected_('processing'));}

function mtsLogged_mtsCommissionFindSelected(){return mtsMenuAuditRun_('Поиск записей','Комиссионные: заполнить по ссылкам — выделенные',()=>mtsCommissionMenu_('find','selected'));}
function mtsLogged_mtsCommissionFindAll(){return mtsMenuAuditRun_('Поиск записей','Комиссионные: заполнить по ссылкам — весь лист',()=>mtsCommissionMenu_('find','all'));}
function mtsLogged_mtsCommissionStop(){return mtsMenuAuditRun_('Конвертация','Остановить очередь комиссионных записей',()=>mtsCommissionStop());}

function mtsLogged_mtsPriorityStart(){return mtsMenuAuditRun_('Конвертация','Повысить приоритет — выделенные записи',()=>mtsPriorityStart());}
function mtsLogged_mtsPriorityContinue(){return mtsMenuAuditRun_('Конвертация','Приоритет — статус / продолжить',()=>mtsPriorityContinue());}
function mtsLogged_mtsPriorityRestore(){return mtsMenuAuditRun_('Конвертация','Приоритет — восстановить без приоритета',()=>mtsPriorityRestore());}

function mtsLogged_mtsRecoverySelected(){return mtsMenuAuditRun_('Мониторинг','Исправить — выделенные проблемы',()=>mtsRecoverySelected());}

function mtsLogged_mtsExceptionPermanentSelectedFromMenu(){
  return mtsMenuAuditRun_('Мониторинг','Игнорировать постоянно — выбранная проблема',()=>mtsExceptionPermanentSelectedFromMenu());
}

function mtsLogged_mtsSelfCheck(){return mtsMenuAuditRun_('Мониторинг','Самопроверка — проверить реальные данные',()=>mtsSelfCheck());}

function mtsLogged_mtsManualConversionCancelFromMenu(){
  return mtsMenuAuditRun_('Конвертация','Отменить отложенные ручные запросы',()=>mtsManualConversionCancelFromMenu());
}

function mtsLogged_mtsWorkloadFromMenu(){return mtsMenuAuditRun_('Мониторинг','Обновить прогноз нагрузки',()=>mtsWorkloadFromMenu());}

function mtsLogged_mtsCommissionScheduleFromMenu(){return mtsMenuAuditRun_('Поиск записей','Комиссионные 2026-2027: импорт графиков и конвертация',()=>mtsCommissionScheduleFromMenu());}

function mtsLogged_mtsOrgQueueView(){return mtsMenuAuditRun_('Мониторинг','Очередь конвертаций — открыть',()=>mtsOrgQueueView_(),true);}
function mtsLogged_mtsWorkloadOverviewView(){return mtsMenuAuditRun_('Мониторинг','Открыть обзор нагрузки',()=>mtsMenuOpenSheet_('МТС Нагрузка — обзор'),true);}
function mtsLogged_mtsWorkloadRegistryView(){return mtsMenuAuditRun_('Мониторинг','Открыть единый реестр записей',()=>mtsMenuOpenSheet_('МТС Единый реестр записей'),true);}
function mtsMenuOpenSheet_(name){
  const book=SpreadsheetApp.getActiveSpreadsheet(),sh=book.getSheetByName(name);
  if(!sh)throw Error('Лист «'+name+'» ещё не создан.');
  book.setActiveSheet(sh);return {opened:true};
}

function mtsLogged_mtsReportDocxDialog(){return mtsMenuAuditRun_('Мониторинг','Сверить отчёт DOCX с записями',()=>mtsReportDocxDialog_(),true);}

function mtsLogged_mtsReportRecheckFromMenu(){return mtsMenuAuditRun_('Мониторинг','Обновить сверку занятий / записи — текущий лист',()=>mtsReportRecheckFromMenu(),true);}

function mtsLogged_mtsMeetingReplaceFromMenu(){return mtsMenuAuditRun_('Замена ссылки встречи','Заменить ссылку существующей встречей и найти записи',()=>mtsMeetingReplaceFromMenu());}

function mtsLogged_mtsDispatchOpen(){return mtsMenuAuditRun_('Конвертация','Приоритеты автоматической очереди — настроить',()=>mtsDispatchOpen_(),true);}
