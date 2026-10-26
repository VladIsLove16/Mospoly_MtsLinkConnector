/**
 * MeetingBulkUpdate.js — bulk wrappers around independent mtsUpdateMeeting.
 * Source of truth: the verified link-state note created by Meetings.js.
 * No fuzzy matching by title: legacy links must be bound first.
 * Missing historical teacher emails => no automatic removal.
 */
const MTS_UPD = Object.freeze({limit:12,maxMs:210000});
function mtsMeetingMaster_(){
  const book=SpreadsheetApp.getActiveSpreadsheet();
  const name=PropertiesService.getScriptProperties().getProperty('MTS_MASTER_SHEET');
  if(name){
    const sh=book.getSheetByName(name);
    if(!sh)throw Error('Не найден MTS_MASTER_SHEET: '+name);
    return sh;
  }
  return SpreadsheetApp.getActiveSheet();
}
function mtsMeetingBulk_(opts){
  opts=opts||{};
  const dryRun=opts.dryRun!==false;
  const all=opts.scope==='all';
  const sh=mtsMeetingMaster_();
  if(sh.getName()==='МТС Записи'||sh.getName()==='МТС Партнёры')throw Error('Открой лист дисциплин.');
  const map=mtsRoomsHeaderMap_(sh);
  if(!map['ссылка'].length||!map['дисциплина'].length)throw Error('Нет колонок ссылка/дисциплина.');
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(30000))throw Error('Другая операция уже выполняется.');
  const prop=PropertiesService.getScriptProperties();
  const key=dryRun?'MTS_UPDATE_PREVIEW_ROW':'MTS_UPDATE_APPLY_ROW';
  const start=all?Math.max(2,Number(prop.getProperty(key)||2)):-1;
  const rows=all?Array.from({length:Math.max(0,sh.getLastRow()-start+1)},(_,i)=>start+i):mtsBulkRows_(sh);
  const limit=Math.min(Math.max(1,Number(opts.limit||MTS_UPD.limit)),50);
  const allowed = typeof mtsAccountsAllowed_ === 'function' ? mtsAccountsAllowed_() : null;
  const report={dryRun,scope:all?'all':'selected',scanned:0,changed:0,skipped:0,details:[],errors:[],nextRow:null};
  const begun=Date.now();
  try{
    for(const row of rows){
      if(report.scanned>=limit||Date.now()-begun>MTS_UPD.maxMs){report.nextRow=row;break;}
      report.scanned++;
      try{
        const d=mtsRoomsRow_(sh,row,map);
        if(!d.title||!d.link){report.skipped++;continue;}
        const cell=sh.getRange(row,map['ссылка'][0]);
        const state=mtsRoomsReadState_(cell);
        if(!state||!state.sessionId||!state.eventId||!state.link||
           mtsBulkCanonicalLink_(state.link)!==mtsBulkCanonicalLink_(d.link)){
          report.errors.push('Строка '+row+': нет подтверждённого ID или ссылка не совпадает с сохранённой.');
          continue;
        }
        if (allowed !== null) mtsAccountsAssertOwner_(state.ownerId, d.account, allowed);
        if(!d.teacherEmails.length){
          report.errors.push('Строка '+row+': отсутствует email преподавателя. Участников не меняли.');
          continue;
        }
        const managed=Array.isArray(state.teacherEmails)?state.teacherEmails:null;
        // Keep unknown legacy teachers; old teachers are removed only when this program tracked them.
        const staleTeachers=managed?managed.filter(e=>!d.teacherEmails.includes(e)):[];
        const legacyWarning=!managed?'Нет истории прежних преподавателей — их удаление пропущено.':'';
        const planned=mtsUpdateMeeting({
          eventId:state.eventId,sessionId:state.sessionId,title:d.title,description:d.description,
          teachers:d.teacherEmails,managers:d.managerEmails,previousTeachers:staleTeachers,
          removeFormerTeachers:!!managed,allowRecordAccess:state.recordAccessApplied!==true,
          sendInvitation:true,dryRun
        });
        if(legacyWarning)planned.warnings.push(legacyWarning);
        if(!dryRun){
          state.title=d.title;state.description=d.description;
          state.teacherEmails=d.teacherEmails.slice();state.managerEmails=d.managerEmails.slice();
          if(planned.steps.includes('record-access-requested'))state.recordAccessApplied=true;
          state.lastReconciledAt=new Date().toISOString();
          mtsRoomsSaveState_(cell,state);
        }
        const meaningful=planned.updateDetails||planned.addAdmins.length||
          planned.promoteAdmins.length||planned.removeFormerTeachers.length||
          planned.recordAccessRequested;
        if(meaningful)report.changed++;else report.skipped++;
        report.details.push({row,title:d.title,changes:planned,warnings:planned.warnings});
      }catch(e){report.errors.push('Строка '+row+': '+String(e.message||e).slice(0,350));}
    }
    if(all){
      if(report.nextRow)prop.setProperty(key,String(report.nextRow));
      else prop.deleteProperty(key);
    }
  }finally{lock.releaseLock();}
  return report;
}
function mtsMeetingReport_(r){return [
  'Режим: '+(r.dryRun?'проверка':'применение'),
  'Область: '+r.scope,
  'Проверено: '+r.scanned,'Изменения: '+r.changed,'Пропущено: '+r.skipped,
  'Ошибок: '+r.errors.length,
  r.nextRow?'Следующий запуск продолжит со строки '+r.nextRow:'Диапазон завершён',
  r.errors.slice(0,15).join('\n'),
  'Детали — в журнале Apps Script.'
].filter(Boolean).join('\n');}
function mtsMeetingsPreviewSelected(){
  const r=mtsMeetingBulk_({dryRun:true,scope:'selected'});
  Logger.log(JSON.stringify(r));SpreadsheetApp.getUi().alert(mtsMeetingReport_(r));
}
function mtsMeetingsPreviewAll(){
  const r=mtsMeetingBulk_({dryRun:true,scope:'all'});
  Logger.log(JSON.stringify(r));SpreadsheetApp.getUi().alert(mtsMeetingReport_(r));
}
function mtsMeetingsApplySelected(){
  const ui=SpreadsheetApp.getUi();
  if(ui.alert('Изменение встреч','Редактировать выбранные встречи, пригласить новых администраторов и удалить только отслеживаемых прежних преподавателей?',ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
  const r=mtsMeetingBulk_({dryRun:false,scope:'selected'});
  Logger.log(JSON.stringify(r));ui.alert(mtsMeetingReport_(r));
}
function mtsMeetingsApplyAll(){
  const ui=SpreadsheetApp.getUi();
  if(ui.alert('Массовое изменение встреч','Выполнить одну порцию обновлений (до '+MTS_UPD.limit+' строк)? Повторные запуски продолжат с последней строки.',ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
  const r=mtsMeetingBulk_({dryRun:false,scope:'all'});
  Logger.log(JSON.stringify(r));ui.alert(mtsMeetingReport_(r));
}
