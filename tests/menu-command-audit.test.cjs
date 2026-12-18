'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');

const source=fs.readFileSync(path.join(__dirname,'../src/Menu.js'),'utf8');
function fixture(){
 const calls=[],audits=[],items=[],menus=[];
 let counter=0;
 const ctx=vm.createContext({
  Utilities:{getUuid:()=>String(++counter)},
  Logger:{log:s=>calls.push(['log',s])},
  mtsAuditWrite_:(...args)=>{audits.push(args);return true;},
  SpreadsheetApp:{getUi:()=>({
    createMenu(name){
      const menu={
        name,addItem(label,handler){items.push({label,handler,menu:name});return menu;},
        addSubMenu(child){return menu;},addSeparator(){return menu;},
        addToUi(){return menu;}
      };menus.push(menu);return menu;
    }
  })},
  mtsBulkCreateSelected:()=>{calls.push(['create']);return 'created';},
  mtsTransferOwnerSelected:()=>{calls.push(['transfer']);return undefined;},
  mtsTransferOwnerManualSelected:()=>{calls.push(['transfer-manual']);return undefined;},
  mtsTransferRetryLinkHistorySelected:()=>{calls.push(['retry-link:selected']);return {scope:'selected'};},
  mtsTransferRetryLinkHistoryAll:()=>{calls.push(['retry-link:all']);return {scope:'all'};},
  mtsAccountsRefreshFromMenu:()=>{calls.push(['accounts']);return {updated:3};},
  mtsCycleOpenJournal:()=>{calls.push(['journal']);},
  mtsVersionFromMenu:()=>{calls.push(['version']);},
  mtsYdArchiveVerifyFromMenu:()=>{calls.push(['archive']);},
  mtsYdArchiveApplyFromMenu:()=>{calls.push(['archive-apply']);return {complete:true};},
  mtsRecHistoricalFromMenu:()=>{calls.push(['history-recordings']);return {complete:true};},
  mtsRecTeacherBackfillFromMenu:()=>{calls.push(['teacher-backfill']);return {complete:true};},
  mtsRecTimingBackfillFromMenu:()=>{calls.push(['timing-backfill']);return {restored:2};},
  mtsRecAccessPrepareFromMenu:()=>{calls.push(['access-preview']);return {total:5};},
  mtsRecAccessApproveFromMenu:()=>{calls.push(['access-approve']);return {applied:5};},
  mtsRecAccessStatusFromMenu:()=>{calls.push(['access-status']);return {total:5};},
  mtsRecAccessResumeFromMenu:()=>{calls.push(['access-resume']);return {applied:2};},
  mtsRecAccessStopFromMenu:()=>{calls.push(['access-stop']);return {stopped:2};},
  mtsRecViewerAuditFromMenu:()=>{calls.push(['links-audit']);return {complete:true};},
  mtsRecViewerApplyFromMenu:()=>{calls.push(['links-apply']);return {complete:true};},
  mtsRecDiagFromMenu:()=>{calls.push(['conversion-diagnose']);return {complete:true};},
  mtsMonitorOpenFromMenu:()=>{calls.push(['monitor-open']);},
  mtsMonitorCheckNowFromMenu:()=>{calls.push(['monitor-refresh']);return {problems:2};},
  mtsExceptionOpenFromMenu:()=>{calls.push(['exceptions-open']);return {opened:true};},
  mtsExceptionAllowSelectedFromMenu:()=>{calls.push(['exceptions-allow']);return {status:'Допустимо'};},
  mtsExceptionWaitSelectedFromMenu:()=>{calls.push(['exceptions-wait']);return {status:'Ожидает'};},
  mtsExceptionReopenSelectedFromMenu:()=>{calls.push(['exceptions-reopen']);return {status:'Открыто'};},
  mtsRecRetryCanceledAll:()=>{calls.push(['canceled-all']);return {complete:false};},
  mtsRecRetryCanceledAllStop:()=>{calls.push(['canceled-stop']);},
  mtsMeetingAdminsSelected:()=>{calls.push(['admins:selected']);return {complete:true};},
  mtsMeetingAdminsAll:()=>{calls.push(['admins:all']);return {complete:false};},
  mtsMeetingsDetailsSelected:()=>{calls.push(['details:selected']);return {changed:1};},
  mtsMeetingsDetailsAll:()=>{calls.push(['details:all']);return {changed:2};},
  mtsMeetingsParticipantsSelected:()=>{calls.push(['participants:selected']);return {changed:1};},
  mtsMeetingsParticipantsAll:()=>{calls.push(['participants:all']);return {changed:2};},
  mtsMeetingAutoStatusFromMenu:()=>{calls.push(['meeting-auto:status']);return {details:false,participants:false};},
  mtsMeetingAutoDetailsToggleFromMenu:()=>{calls.push(['meeting-auto:details']);return {changed:true};},
  mtsMeetingAutoParticipantsToggleFromMenu:()=>{calls.push(['meeting-auto:participants']);return {changed:true};},
  mtsDeleteAll:()=>{throw Error('Delete rejected by safety check');},
  mtsRecordingScheduleSettingsFromMenu:()=>{calls.push(['schedule-dialog']);},
  mtsRecordingScheduleStatusNativeFromMenu:()=>{calls.push(['schedule-native:status']);return {policy:{convert:'work'}};},
  mtsRecordingScheduleConvert247NativeFromMenu:()=>{calls.push(['schedule-native:convert247']);return {policy:{convert:'always'}};},
  mtsDispatchOpen_:()=>{calls.push(['dispatch-priorities']);return {opened:true};},
  mtsUnifiedStatusFromMenu:()=>undefined
 });
 vm.runInContext(source,ctx,{filename:'Menu.js'});
 return {ctx,calls,audits,items,menus};
}

test('all 141 commands are routed through declared static journal wrappers',()=>{
 const f=fixture();
 f.ctx.onOpen();
 assert.equal(f.items.length,141);
 const names=new Set();
 for(const item of f.items){
   assert.match(item.handler,/^mtsLogged_/);
   assert.equal(typeof f.ctx[item.handler],'function',item.handler);
   assert.equal(names.has(item.handler),false,'duplicate menu callback '+item.handler);
   names.add(item.handler);
 }
 assert.ok(f.items.some(item=>item.handler==='mtsLogged_mtsTransferOwnerSelected'));
 assert.ok(f.items.some(item=>item.handler==='mtsLogged_mtsBulkCreateSelected'));
});

test('meeting creation and owner transfer have independently filterable operation type and correlation ID',()=>{
 const f=fixture();
 assert.equal(f.ctx.mtsLogged_mtsBulkCreateSelected(),'created');
 f.ctx.mtsLogged_mtsTransferOwnerSelected();
 assert.deepEqual(f.calls.map(x=>x[0]),['create','transfer']);
 assert.equal(f.audits.length,4);
 assert.deepEqual(f.audits.map(x=>x[3]),[
   'вызвана','обработчик вернулся','вызвана','обработчик вернулся']);
 assert.equal(f.audits[0][1],f.audits[1][1]);
 assert.notEqual(f.audits[1][1],f.audits[2][1]);
 assert.equal(f.audits[0][5],'Создание ссылки');
 assert.equal(f.audits[2][5],'Перенос владельца');
 assert.ok(f.audits.every(x=>x[2]==='команда'));
 assert.ok(f.audits.every(x=>x[8]==='меню МТС Линк'));
 assert.match(f.audits[1][4],/не подтверждение/);
});

test('exceptions are journaled and rethrown; no false success status',()=>{
 const f=fixture();
 assert.throws(()=>f.ctx.mtsLogged_mtsDeleteAll(),/Delete rejected/);
 assert.equal(f.audits.length,2);
 assert.deepEqual(f.audits.map(x=>x[3]),['вызвана','исключение']);
 assert.equal(f.audits[1][5],'Удаление');
 assert.match(f.audits[1][4],/Delete rejected/);
});

test('successful informational views stay out of the journal while real operations remain auditable',()=>{
 const f=fixture();
 f.ctx.mtsLogged_mtsUnifiedStatusFromMenu();
 f.ctx.mtsLogged_mtsVersionFromMenu();
 f.ctx.mtsLogged_mtsCycleOpenJournal();
 assert.equal(f.audits.length,0,'reading version, status or journal must be quiet');
 f.ctx.mtsLogged_mtsAccountsRefreshFromMenu();
 f.ctx.mtsLogged_mtsYdArchiveVerifyFromMenu();
 assert.equal(f.audits.length,4,'account update and archive check remain logged');
 assert.deepEqual(f.calls.map(x=>x[0]),['version','journal','accounts','archive']);
 assert.deepEqual(f.audits.filter(x=>x[3]==='вызвана').map(x=>x[5]),
   ['Настройки','Яндекс Диск']);
});

test('informational view exception is recorded even though successful view is quiet',()=>{
 const f=fixture();
 f.ctx.mtsVersionFromMenu=()=>{throw Error('No version metadata');};
 assert.throws(()=>f.ctx.mtsLogged_mtsVersionFromMenu(),/No version metadata/);
 assert.equal(f.audits.length,1);
 assert.equal(f.audits[0][3],'исключение');
 assert.equal(f.audits[0][5],'Диагностика');
});

test('audit sheet failure does not prevent a user command',()=>{
 const f=fixture();
 f.ctx.mtsAuditWrite_=()=>{throw Error('Journal temporarily inaccessible');};
 assert.equal(f.ctx.mtsLogged_mtsBulkCreateSelected(),'created');
 assert.deepEqual(f.calls.filter(x=>x[0]==='create').length,1);
});

test('both administrator commands appear in participants section and are audited',()=>{
 const f=fixture();
 f.ctx.onOpen();
 const labels=f.items.filter(x=>x.label.includes('Добавить одного администратора'));
 assert.equal(labels.length,2);
 assert.equal(labels[0].handler,'mtsLogged_mtsMeetingAdminsSelected');
 assert.equal(labels[1].handler,'mtsLogged_mtsMeetingAdminsAll');
 assert.equal(f.ctx.mtsLogged_mtsMeetingAdminsSelected().complete,true);
 assert.equal(f.ctx.mtsLogged_mtsMeetingAdminsAll().complete,false);
 assert.deepEqual(f.calls.filter(x=>x[0].startsWith('admins:')).map(x=>x[0]),
   ['admins:selected','admins:all']);
 assert.equal(f.audits.length,4);
 assert.ok(f.audits.every(x=>x[5]==='Добавление администратора'));
});

test('Yandex archive apply is a separate audited and discoverable menu action',()=>{
 const f=fixture();
 f.ctx.onOpen();
 const verify=f.items.find(x=>x.handler==='mtsLogged_mtsYdArchiveVerifyFromMenu');
 const apply=f.items.find(x=>x.handler==='mtsLogged_mtsYdArchiveApplyFromMenu');
 assert.ok(verify);assert.ok(apply);
 assert.match(verify.label,/только чтение/);
 assert.match(apply.label,/Применить проверенные пути/);
 assert.equal(f.ctx.mtsLogged_mtsYdArchiveApplyFromMenu().complete,true);
 assert.deepEqual(f.calls.map(x=>x[0]),['archive-apply']);
 assert.deepEqual(f.audits.map(x=>x[3]),['вызвана','обработчик вернулся']);
 assert.ok(f.audits.every(x=>x[5]==='Миграция архива Яндекс'));
});

test('one-time old-owner recovery is in recording search menu and audited independently',()=>{
 const f=fixture();f.ctx.onOpen();
 const found=f.items.find(x=>x.handler==='mtsLogged_mtsRecHistoricalFromMenu');
 assert.ok(found);
 assert.match(found.label,/разово/);
 assert.equal(f.ctx.mtsLogged_mtsRecHistoricalFromMenu().complete,true);
 assert.deepEqual(f.calls.map(x=>x[0]),['history-recordings']);
 assert.ok(f.audits.every(x=>x[5]==='Поиск архивных записей'));
});

test('teacher backfill has its own audited menu action',()=>{
 const f=fixture();f.ctx.onOpen();
 const match=f.items.find(x=>x.handler==='mtsLogged_mtsRecTeacherBackfillFromMenu');
 assert.ok(match);
 assert.match(match.label,/преподавател/);
 assert.equal(f.ctx.mtsLogged_mtsRecTeacherBackfillFromMenu().complete,true);
 assert.deepEqual(f.calls.map(x=>x[0]),['teacher-backfill']);
 assert.ok(f.audits.every(x=>x[5]==='Преподаватели записей'));
});

test('viewer URL audit and explicit repair use distinct journaled menu actions',()=>{
 const f=fixture();f.ctx.onOpen();
 for(const fn of ['Audit','Apply']){
   const handler='mtsLogged_mtsRecViewer'+fn+'FromMenu';
   const hit=f.items.find(x=>x.handler===handler);
   assert.ok(hit);
   assert.equal(f.ctx[handler]().complete,true);
 }
 assert.deepEqual(f.calls.map(x=>x[0]),['links-audit','links-apply']);
 assert.equal(f.audits.filter(x=>x[5]==='Ссылки онлайн-записей').length,4);
});

test('inline conversion diagnosis is a manually invoked audited command',()=>{
 const f=fixture();f.ctx.onOpen();
 const item=f.items.find(x=>x.handler==='mtsLogged_mtsRecDiagFromMenu');
 assert.ok(item);
 assert.match(item.label,/Диагностировать ошибки/);
 assert.equal(f.ctx.mtsLogged_mtsRecDiagFromMenu().complete,true);
 assert.deepEqual(f.calls.map(x=>x[0]),['conversion-diagnose']);
 assert.ok(f.audits.every(x=>x[5]==='Диагностика конвертаций'));
});

test('schedule settings dialog is under settings, does not audit mere opening',()=>{
 const f=fixture();
 f.ctx.onOpen();
 const item=f.items.find(x=>x.handler==='mtsLogged_mtsRecordingScheduleSettingsFromMenu');
 assert.ok(item);
 assert.match(item.label,/Расписание обработки/);
 f.ctx.mtsLogged_mtsRecordingScheduleSettingsFromMenu();
 assert.deepEqual(f.calls,[['schedule-dialog']]);
 assert.equal(f.audits.length,0,'the actual change is audited by the save handler');
});

test('all canceled retry has separate audited start and stop commands in conversion',()=>{
 const f=fixture();f.ctx.onOpen();
 const start=f.items.find(x=>x.handler==='mtsLogged_mtsRecRetryCanceledAll');
 const stop=f.items.find(x=>x.handler==='mtsLogged_mtsRecRetryCanceledAllStop');
 assert.ok(start);assert.ok(stop);
 assert.match(start.label,/все canceled/);
 assert.match(stop.label,/Остановить очередь/);
 assert.equal(f.ctx.mtsLogged_mtsRecRetryCanceledAll().complete,false);
 f.ctx.mtsLogged_mtsRecRetryCanceledAllStop();
 assert.deepEqual(f.calls,[['canceled-all'],['canceled-stop']]);
 assert.equal(f.audits.length,4);
 assert.ok(f.audits.every(x=>x[5]==='Конвертация'));
});


test('monitor menu has a quiet view and separate audited on-demand reconciliation',()=>{
 const f=fixture();f.ctx.onOpen();
 const open=f.items.find(x=>x.handler==='mtsLogged_mtsMonitorOpenFromMenu');
 const check=f.items.find(x=>x.handler==='mtsLogged_mtsMonitorCheckNowFromMenu');
 assert.ok(open&&check);
 assert.match(open.label,/МТС Контроль/);
 assert.match(check.label,/сверить партнёров/);
 f.ctx.mtsLogged_mtsMonitorOpenFromMenu();
 assert.equal(f.audits.length,0,'opening read-only view should be quiet');
 assert.equal(f.ctx.mtsLogged_mtsMonitorCheckNowFromMenu().problems,2);
 assert.deepEqual(f.calls,[['monitor-open'],['monitor-refresh']]);
 assert.equal(f.audits.length,2);
 assert.ok(f.audits.every(x=>x[5]==='Диагностика'));
});

test('meeting menu separates read-only audit, participants, metadata and automation',()=>{
 const f=fixture();f.ctx.onOpen();
 const labels=f.items.map(x=>x.label);
 for(const label of [
  'Сверить встречи — выделенные','Сверить встречи — весь лист',
  'Обновить преподавателей/менеджеров — выделенные',
  'Обновить преподавателей/менеджеров — весь лист',
  'Изменить название/описание — выделенные',
  'Изменить название/описание — весь лист',
  'Состояние автоизменений встреч',
  'Вкл./выкл. автоизменение названия/описания',
  'Вкл./выкл. автоизменение участников/ADMIN'
 ])assert.ok(labels.includes(label),label);
 assert.ok(!labels.includes('Изменить — выделенные'),
  'legacy mixed mutation is not selectable from the menu');
 const counts=[
  f.ctx.mtsLogged_mtsMeetingsDetailsSelected().changed,
  f.ctx.mtsLogged_mtsMeetingsParticipantsAll().changed
 ];
 assert.deepEqual(counts,[1,2]);
 assert.deepEqual(f.calls.map(x=>x[0]),['details:selected','participants:all']);
 assert.equal(f.audits.length,4);
 f.ctx.mtsLogged_mtsMeetingAutoStatusFromMenu();
 assert.equal(f.audits.length,4,'status view should remain read-only and quiet');
});


test('every row-based Meetings command offers Selected and All in the same submenu',()=>{
 const f=fixture();f.ctx.onOpen();
 const entries=f.items.filter(x=>[
   /^Создать —/,/^Привязать существующие —/,/^Сверить встречи —/,
   /^Обновить преподавателей\/менеджеров —/,
   /^Добавить одного администратора —/,
   /^Изменить название\/описание —/,
   /^Перенести встречи аккаунтов «Нет» —/,
   /^Восстановить фактических владельцев —/,
   /^Повторить обновление ссылок партнёров —/,/^Удалить встречи —/
 ].some(re=>re.test(x.label)));
 assert.equal(entries.length,20,'ten actions must expose both scopes');
 const scope=entries.map(x=>x.label.endsWith('— весь лист')?'all':
   /— выделенные(?: встречи)?$/.test(x.label)?'selected':'missing');
 assert.equal(scope.filter(x=>x==='selected').length,10);
 assert.equal(scope.filter(x=>x==='all').length,10);
 assert.equal(scope.includes('missing'),false);
 const selected=f.ctx.mtsLogged_mtsTransferRetryLinkHistorySelected();
 const all=f.ctx.mtsLogged_mtsTransferRetryLinkHistoryAll();
 assert.equal(selected.scope,'selected');
 assert.equal(all.scope,'all');
 assert.deepEqual(f.calls.map(x=>x[0]),['retry-link:selected','retry-link:all']);
 assert.equal(f.audits.length,4);
});


test('native schedule fallback is visible, status is quiet, change is journaled',()=>{
 const f=fixture();f.ctx.onOpen();
 for(const handler of [
  'mtsLogged_mtsRecordingScheduleStatusNativeFromMenu',
  'mtsLogged_mtsRecordingScheduleConvert247NativeFromMenu'
 ]){
   const hit=f.items.find(item=>item.handler===handler);
   assert.ok(hit);
   assert.match(hit.label,/без HTML/);
 }
 assert.equal(f.ctx.mtsLogged_mtsRecordingScheduleStatusNativeFromMenu().policy.convert,'work');
 assert.deepEqual(f.calls,[['schedule-native:status']]);
 assert.equal(f.audits.length,0,'read-only status must remain audit-quiet');
 assert.equal(f.ctx.mtsLogged_mtsRecordingScheduleConvert247NativeFromMenu().policy.convert,'always');
 assert.deepEqual(f.calls,[['schedule-native:status'],['schedule-native:convert247']]);
 assert.deepEqual(f.audits.map(v=>v[3]),['вызвана','обработчик вернулся']);
});


test('exception menu shows read-only ledger and distinct audited decisions',()=>{
 const f=fixture();f.ctx.onOpen();
 const labels=[
  ['mtsLogged_mtsExceptionOpenFromMenu','МТС Исключения'],
  ['mtsLogged_mtsExceptionAllowSelectedFromMenu','Допустимое исключение'],
  ['mtsLogged_mtsExceptionWaitSelectedFromMenu','Ожидает до даты'],
  ['mtsLogged_mtsExceptionReopenSelectedFromMenu','Вернуть в работу']
 ];
 for(const [handler,label] of labels){
   const item=f.items.find(x=>x.handler===handler);
   assert.ok(item,'missing menu command '+handler);
   assert.match(item.label,new RegExp(label));
 }
 f.ctx.mtsLogged_mtsExceptionOpenFromMenu();
 assert.equal(f.audits.length,0,'opening history must be quiet');
 f.ctx.mtsLogged_mtsExceptionAllowSelectedFromMenu();
 f.ctx.mtsLogged_mtsExceptionWaitSelectedFromMenu();
 f.ctx.mtsLogged_mtsExceptionReopenSelectedFromMenu();
 assert.deepEqual(f.calls.slice(-4),[
  ['exceptions-open'],['exceptions-allow'],
  ['exceptions-wait'],['exceptions-reopen']
 ]);
 assert.equal(f.audits.length,6);
 assert.ok(f.audits.every(e=>e[5]==='Мониторинг'));
});


test('conversion timing history recovery is a separate explicit audited menu command',()=>{
 const f=fixture();f.ctx.onOpen();
 const item=f.items.find(x=>x.handler==='mtsLogged_mtsRecTimingBackfillFromMenu');
 assert.ok(item);
 assert.match(item.label,/Восстановить время MP4/);
 const outcome=f.ctx.mtsLogged_mtsRecTimingBackfillFromMenu();
 assert.equal(outcome.restored,2);
 assert.deepEqual(f.calls,[['timing-backfill']]);
 assert.equal(f.audits.length,2);
 assert.ok(f.audits.every(x=>x[5]==='Время конвертации'));
});


test('organization-only recording rights have staged menu and audited change operations',()=>{
 const f=fixture();f.ctx.onOpen();
 for(const handler of [
  'mtsLogged_mtsRecAccessPrepareFromMenu',
  'mtsLogged_mtsRecAccessApproveFromMenu',
  'mtsLogged_mtsRecAccessStatusFromMenu',
  'mtsLogged_mtsRecAccessResumeFromMenu',
  'mtsLogged_mtsRecAccessStopFromMenu'
 ])assert.ok(f.items.some(item=>item.handler===handler),handler);
 assert.equal(f.ctx.mtsLogged_mtsRecAccessPrepareFromMenu().total,5);
 assert.equal(f.ctx.mtsLogged_mtsRecAccessApproveFromMenu().applied,5);
 assert.equal(f.ctx.mtsLogged_mtsRecAccessStatusFromMenu().total,5);
 assert.equal(f.ctx.mtsLogged_mtsRecAccessResumeFromMenu().applied,2);
 assert.equal(f.ctx.mtsLogged_mtsRecAccessStopFromMenu().stopped,2);
 assert.deepEqual(f.calls,[
  ['access-preview'],['access-approve'],['access-status'],['access-resume'],['access-stop']]);
 assert.equal(f.audits.length,8,'status inspection is quiet');
 assert.ok(f.audits.every(x=>x[5]==='Доступ к онлайн-записям'));
});

test('manual owner change is exposed only for selected meetings and uses existing audit',()=>{
 const f=fixture();
 f.ctx.onOpen();
 const item=f.items.find(x=>x.handler==='mtsLogged_mtsTransferOwnerManualSelected');
 assert.ok(item);
 assert.equal(item.label,'Сменить владельца — выделенные');
 assert.ok(!f.items.some(x=>x.label==='Сменить владельца — весь лист'));
 f.ctx.mtsLogged_mtsTransferOwnerManualSelected();
 assert.deepEqual(f.calls.map(x=>x[0]),['transfer-manual']);
 assert.equal(f.audits.length,2);
});

test('recording conversion has one menu home; archive setup is under settings',()=>{
 const f=fixture();f.ctx.onOpen();
 for(const handler of ['mtsLogged_mtsBulkConvertSelected','mtsLogged_mtsBulkConvertAll','mtsLogged_mtsBulkCheckSelected','mtsLogged_mtsBulkCheckAll'])
   assert.equal(f.items.find(i=>i.handler===handler).menu,'Конвертация');
 assert.equal(f.items.find(i=>i.handler==='mtsLogged_mtsArchiveQueueProbeSelected').menu,'Тесты и специальные операции');
 assert.equal(f.items.find(i=>i.handler==='mtsLogged_mtsArchiveQueueStop').menu,'Остановка отдельных очередей');
 assert.equal(f.items.find(i=>i.handler==='mtsLogged_mtsOrgQueueView').menu,'Очередь конвертаций');
 assert.equal(f.items.find(i=>i.handler==='mtsLogged_mtsOrgQueueOpen').menu,'Очередь конвертаций');
 assert.ok(!f.menus.some(m=>m.name==='Архивная конвертация'));
 assert.equal(f.items.find(i=>i.handler==='mtsLogged_mtsArchiveLayoutFromMenu').menu,'Листы и отображение');
 assert.equal(f.items.find(i=>i.handler==='mtsLogged_mtsArchiveDiscoverFromMenu').menu,'Поиск и импорт записей');
});

test('automatic priority settings are separated from operating the queue',()=>{
 const f=fixture();f.ctx.onOpen();
 const item=f.items.find(x=>x.handler==='mtsLogged_mtsDispatchOpen');
 assert.ok(item);assert.equal(item.menu,'Настройки');
 assert.equal(f.ctx.mtsLogged_mtsDispatchOpen().opened,true);
 assert.deepEqual(f.calls,[['dispatch-priorities']]);
});

test('one workload refresh command updates the registry and forecast; views and DOCX report remain separate',()=>{
 const f=fixture();f.ctx.onOpen();
 const items=f.items.filter(x=>x.handler==='mtsLogged_mtsWorkloadFromMenu');
 assert.equal(items.length,1);assert.equal(items[0].label,'Обновить прогноз нагрузки');assert.equal(items[0].menu,'Отчёты и нагрузка');
 assert.equal(f.items.some(x=>x.label==='Обновить единый реестр записей'),false);
 assert.ok(f.items.some(x=>x.handler==='mtsLogged_mtsReportDocxDialog'&&x.label==='Сверить отчёт DOCX с записями'));
 assert.ok(f.items.some(x=>x.handler==='mtsLogged_mtsWorkloadOverviewView'));
 f.ctx.mtsWorkloadFromMenu=()=>({phase:'running'});assert.equal(f.ctx.mtsLogged_mtsWorkloadFromMenu().phase,'running');
});

test('native catalog exposes the exact same 141 commands and stable paths',()=>{
 const f=fixture();f.ctx.onOpen();
 const catalog=f.ctx.mtsMenuCatalog_();
 assert.equal(catalog.length,f.items.length);
 assert.deepEqual(new Set(Array.from(catalog,x=>x.handler)),new Set(f.items.map(x=>x.handler)));
 assert.ok(catalog.every(x=>x.path[0]==='МТС Линк'&&x.path.length<=4));
 const paths=new Map(Array.from(catalog,x=>[x.handler,Array.from(x.path)]));
 assert.deepEqual(paths.get('mtsLogged_mtsDispatchOpen').slice(0,2),['МТС Линк','Настройки']);
 assert.deepEqual(paths.get('mtsLogged_mtsRecoverySelected').slice(0,2),['МТС Линк','Исправление и восстановление']);
 assert.deepEqual(paths.get('mtsLogged_mtsBulkUploadSelected').slice(0,3),['МТС Линк','Записи','Загрузка на Яндекс Диск']);
 assert.deepEqual(paths.get('mtsLogged_mtsDeleteAll').slice(0,3),['МТС Линк','Диагностика и сервис','Удаление в МТС — необратимо']);
});
test('command finder searches Russian labels, partial words and paths without executing actions',()=>{
 const f=fixture();
 for(const [query,handler] of [
  ['отмен конверт','mtsLogged_mtsRecRetryCanceledSelected'],
  ['яндекс загруз','mtsLogged_mtsBulkUploadSelected'],
  ['приоритеты автоматической','mtsLogged_mtsDispatchOpen'],
  ['исправить проблемы','mtsLogged_mtsRecoverySelected'],
  ['нагрузка расписанию','mtsLogged_mtsScheduleWorkloadView']
 ])assert.ok(f.ctx.mtsMenuSearch_(query).some(x=>x.handler===handler),query);
 assert.equal(f.ctx.mtsMenuSearch_('  ').length,0);
 assert.equal(f.ctx.mtsMenuSearch_('нессуществующийзапрос').length,0);
 assert.equal(f.calls.length,0);assert.equal(f.audits.length,0);
});
