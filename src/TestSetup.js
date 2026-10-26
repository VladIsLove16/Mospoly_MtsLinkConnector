/**
 * Creates a clean, empty test workbook structure. No production records or
 * links are copied. Never deletes sheets, rows, values or cell notes.
 */
const MTS_TEST_SETUP=Object.freeze({
  master:'МТС Тест',
  registry:'МТС Партнёры',
  records:'МТС Записи',
  journal:'МТС Журнал'
});
function mtsTestTemplates_(){
  return [
    {name:MTS_TEST_SETUP.master,headers:MTS_ROOMS.columns.concat(['ID связи'])},
    {name:MTS_TEST_SETUP.registry,headers:['таблица','лист','активен']},
    {name:MTS_TEST_SETUP.records,headers:MTS_REC.headers},
    {name:MTS_TEST_SETUP.journal,headers:['Время','ID запуска','Этап','Результат','Сообщение']}
  ];
}
function mtsTestPrepareSheets_(){
  const book=SpreadsheetApp.getActiveSpreadsheet();
  const props=PropertiesService.getScriptProperties();
  const configured=props.getProperty('MTS_MASTER_SHEET');
  if(configured&&configured!==MTS_TEST_SETUP.master)
    throw Error('Скрипт уже настроен на лист «'+configured+'». '+
      'Для тестирования используйте отдельный проект Apps Script, '+
      'а не рабочий скрипт.');
  const templates=mtsTestTemplates_();
  // Validate ALL existing tabs before modifying anything.
  for(const template of templates){
    const sh=book.getSheetByName(template.name);
    if(!sh||sh.getLastRow()===0)continue;
    const headings=sh.getRange(1,1,1,Math.max(sh.getLastColumn(),template.headers.length))
      .getDisplayValues()[0];
    if(template.headers.some((expected,i)=>
      mtsRoomsNormalize_(headings[i])!==mtsRoomsNormalize_(expected)))
      throw Error('Лист «'+template.name+'» уже существует с другими заголовками. '+
        'Никакие данные не изменены. Исправьте имя листа вручную.');
  }
  const created=[],existing=[];
  for(const template of templates){
    let sh=book.getSheetByName(template.name);
    const isNew=!sh;
    if(isNew)sh=book.insertSheet(template.name);
    if(isNew||sh.getLastRow()===0){
      if(sh.getMaxColumns()<template.headers.length)
        sh.insertColumnsAfter(sh.getMaxColumns(),template.headers.length-sh.getMaxColumns());
      sh.getRange(1,1,1,template.headers.length).setValues([template.headers])
        .setFontWeight('bold');
      sh.setFrozenRows(1);
      created.push(template.name);
    }else existing.push(template.name);
  }
  if(!configured)props.setProperty('MTS_MASTER_SHEET',MTS_TEST_SETUP.master);
  return {created,existing,master:MTS_TEST_SETUP.master,
    ownerConfigured:!!String(props.getProperty('MTS_ALLOWED_OWNER_EMAILS')||'').trim()};
}
function mtsTestPrepareSheets(){
  const ui=SpreadsheetApp.getUi();
  if(ui.alert('Подготовка тестовой таблицы',
    'Создать пустые листы «МТС Тест», «МТС Партнёры», «МТС Записи», «МТС Журнал»?\n'+
    'Существующие данные не удаляются и не заменяются.\n'+
    'Запускайте команду только в НОВОЙ тестовой таблице.',
    ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
  try{
    const result=mtsTestPrepareSheets_();
    ui.alert('Подготовлено.\nНовые листы: '+
      (result.created.join(', ')||'нет')+'\nРанее созданные: '+
      (result.existing.join(', ')||'нет')+
      '\nОсновной лист: '+result.master+
      '\nСледующий шаг: заполните тестовую строку и настройте '+
      'MTS_ALLOWED_OWNER_EMAILS и MTS_TOKEN в свойствах тестового скрипта.'+
      (result.ownerConfigured?'':'\nВНИМАНИЕ: белый список аккаунтов ещё не задан.'));
    return result;
  }catch(e){
    ui.alert('Листы не подготовлены: '+String(e.message||e));
    throw e;
  }
}
