/**
 * Explicit opt-in for each type of automatic MTS meeting modification.
 * Legacy MTS_AUTO_UPDATE_MEETINGS merely permits a full-cycle stage; it
 * must NEVER implicitly opt into changing participant roles or metadata.
 *
 * Existing unified triggers and schedule settings are left untouched.
 */
const MTS_MEETING_AUTO=Object.freeze({
  details:'MTS_AUTO_MEETING_DETAILS',
  participants:'MTS_AUTO_MEETING_PARTICIPANTS'
});
function mtsMeetingAutoEnabled_(operation){
  const key=MTS_MEETING_AUTO[operation];
  if(!key)throw Error('Неизвестный тип автоматического изменения встреч.');
  return PropertiesService.getScriptProperties().getProperty(key)==='true';
}
function mtsMeetingAutoStatus_(){
  return {
    details:mtsMeetingAutoEnabled_('details'),
    participants:mtsMeetingAutoEnabled_('participants')
  };
}
function mtsMeetingAutoStatusFromMenu(){
  const s=mtsMeetingAutoStatus_();
  SpreadsheetApp.getUi().alert('Автоматические изменения встреч\n'+
    'Названия/описания: '+(s.details?'ВКЛЮЧЕНО':'выключено')+'\n'+
    'Преподаватели, менеджеры и роли ADMIN: '+
    (s.participants?'ВКЛЮЧЕНО':'выключено')+'\n\n'+
    'Это отдельные разрешения. Расписание и остальные задачи '+
    'проверяйте в «Автоматизация → Состояние расписаний».');
  return s;
}
function mtsMeetingAutoToggle_(operation){
  const key=MTS_MEETING_AUTO[operation];
  if(!key)throw Error('Неизвестная операция.');
  const ui=SpreadsheetApp.getUi();
  const now=mtsMeetingAutoEnabled_(operation),next=!now;
  const title=operation==='details'?'Названия и описания':
    'Преподаватели, менеджеры и ADMIN';
  const warning=operation==='participants'?
    '\nВНИМАНИЕ: это может приглашать новых ADMIN, повышать '+
    'участников до ADMIN и удалять ранее отслеживаемых преподавателей. '+
    'Ручное подтверждение каждого автоматического изменения НЕ запрашивается.':
    '\nЭтот режим не изменяет участников, права доступа и роли ADMIN.';
  if(ui.alert('Автоматическое изменение встреч',
    (next?'ВКЛЮЧИТЬ':'ВЫКЛЮЧИТЬ')+
    ' автоматическое обновление «'+title+'»?\n'+
    (next?'Изменения будут применяться существующим планировщиком, '+
      'если общая автоматизация и обработка встреч включены.':
      'Будущие автоматические изменения этого типа будут отключены.')+
    warning,ui.ButtonSet.YES_NO)!==ui.Button.YES)return {changed:false};
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(20000))throw Error('Настройки встреч сейчас изменяются.');
  try{
    // Re-read after acquiring the lock; another operator may have updated it.
    if(mtsMeetingAutoEnabled_(operation)!==now)
      throw Error('Настройки изменились другим пользователем. Повторите команду.');
    PropertiesService.getScriptProperties().setProperty(key,String(next));
    if(typeof mtsAuditWrite_==='function')
      try{mtsAuditWrite_(new Date(),'meeting-auto-'+Utilities.getUuid(),
        'настройки встреч','изменено',
        title+': '+(now?'включено':'выключено')+' → '+(next?'включено':'выключено'),
        'Автоматизация встреч','','','ручное подтверждение');}
      catch(e){Logger.log('Запись изменения настроек недоступна.');}
    ui.alert(title+': '+(next?'ВКЛЮЧЕНО':'выключено')+
      '. Новое правило действует на будущие шаги автоматизации.');
    return {changed:true,enabled:next};
  }finally{lock.releaseLock();}
}
function mtsMeetingAutoDetailsToggleFromMenu(){
  return mtsMeetingAutoToggle_('details');
}
function mtsMeetingAutoParticipantsToggleFromMenu(){
  return mtsMeetingAutoToggle_('participants');
}
