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
  const task=opts.task||(dryRun?'audit':'details');
  if(!['audit','details','participants'].includes(task)||
     (task==='audit'&&!dryRun))
    throw Error('Неверный режим изменения встреч: '+task+'.');
  const all=opts.scope==='all';
  const sh=mtsMeetingMaster_();
  if(sh.getName()==='МТС Записи'||sh.getName()==='МТС Партнёры')throw Error('Открой лист дисциплин.');
  const map=mtsRoomsHeaderMap_(sh);
  if(!map['ссылка'].length||!map['дисциплина'].length)throw Error('Нет колонок ссылка/дисциплина.');
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(30000))throw Error('Другая операция уже выполняется.');
  const prop=PropertiesService.getScriptProperties();
  // Independent cursors: a metadata update cannot consume the participant
  // cursor or the read-only preview position (including legacy V1 cursors).
  const key='MTS_MEETING_'+task.toUpperCase()+
    (dryRun?'_PREVIEW_ROW':'_APPLY_ROW');
  const start=all?Math.max(2,Number(opts.startRow??(prop.getProperty(key)||2))):-1;
  const rows=all?Array.from({length:Math.max(0,sh.getLastRow()-start+1)},(_,i)=>start+i):mtsBulkRows_(sh);
  const limit=Math.min(Math.max(1,Number(opts.limit||MTS_UPD.limit)),50);
  const report={dryRun,task,scope:all?'all':'selected',
    scanned:0,changed:0,skipped:0,details:[],errors:[],nextRow:null};
  const begun=Date.now(),excluded=new Set((opts.excludePartners||[]).map(value=>mtsRoomsNormalize_(value)));
  const target=opts.partnerName==null?null:mtsRoomsNormalize_(opts.partnerName);
  try{
    let partnerCol=0;
    if(target!==null||excluded.size){
      const h=mtsPartnerHeader_(sh);partnerCol=h[mtsPartnerNorm_(MTS_PARTNERS.partnerName)];
      if(!partnerCol)throw Error('Не найден столбец «Партнёр» для области обновления.');
    }
    for(const row of rows){
      if(partnerCol){
        const partner=mtsRoomsNormalize_(sh.getRange(row,partnerCol).getDisplayValue());
        if(target!==null&&partner!==target||excluded.has(partner))continue;
      }
      if(report.scanned>=limit||Date.now()-begun>MTS_UPD.maxMs||Date.now()>(opts.deadline??Infinity)){report.nextRow=row;break;}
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
        const hasTeacherEmail=d.teacherEmails.length>0;
        if(task==='participants'&&!hasTeacherEmail){
          report.errors.push('Строка '+row+': отсутствует email преподавателя. Участников не меняли.');
          continue;
        }
        const doDetails=task!=='participants';
        const doParticipants=task!=='details'&&hasTeacherEmail;
        const managed=Array.isArray(state.teacherEmails)?state.teacherEmails:null;
        // Keep unknown legacy teachers; old teachers are removed only when this program tracked them.
        const staleTeachers=managed?managed.filter(e=>!d.teacherEmails.includes(e)):[];
        const legacyWarning=!managed?'Нет истории прежних преподавателей — их удаление пропущено.':'';
        const planned=mtsUpdateMeeting({
          eventId:state.eventId,sessionId:state.sessionId,title:d.title,description:d.description,
          teachers:d.teacherEmails,managers:d.managerEmails,previousTeachers:staleTeachers,
          removeFormerTeachers:!!managed,sendInvitation:true,dryRun,
          changeDetails:doDetails,changeParticipants:doParticipants
        });
        if(task!=='details'&&legacyWarning)planned.warnings.push(legacyWarning);
        if(task==='audit'&&!hasTeacherEmail)
          planned.warnings.push('Нет email преподавателя: участники не сверены.');
        if(!dryRun){
          if(doDetails){state.title=d.title;state.description=d.description;}
          if(doParticipants){
            state.teacherEmails=d.teacherEmails.slice();
            state.managerEmails=d.managerEmails.slice();
          }
          state.lastReconciledAt=new Date().toISOString();
          mtsRoomsSaveState_(cell,state);
        }
        const meaningful=planned.updateDetails||planned.addAdmins.length||
          planned.promoteAdmins.length||planned.removeFormerTeachers.length;
        if(meaningful)report.changed++;else report.skipped++;
        report.details.push({row,title:d.title,changes:planned,
          teachers:d.teacherEmails.slice(),managers:d.managerEmails.slice(),
          warnings:planned.warnings});
      }catch(e){report.errors.push('Строка '+row+': '+String(e.message||e).slice(0,350));}
    }
    if(all&&opts.startRow==null){
      if(report.nextRow)prop.setProperty(key,String(report.nextRow));
      else prop.deleteProperty(key);
    }
  }finally{lock.releaseLock();}
  return report;
}
/**
 * Human-readable read-only diff. Full details are also logged as structured
 * JSON; no user should have to infer missing teachers from aggregate counts.
 */
function mtsMeetingReport_(r){
  const changes=(r.details||[]).filter(x=>x.changes&&(
    x.changes.updateDetails||
    (x.changes.addAdmins||[]).length||
    (x.changes.promoteAdmins||[]).length||
    (x.changes.removeFormerTeachers||[]).length||
    (x.warnings||[]).length));
  const detail=changes.slice(0,12).map(x=>{
    const p=x.changes,actions=[];
    if(p.updateDetails)actions.push('Название/описание отличаются');
    const roleName=email=>
      (x.teachers||[]).includes(email)?'преподаватель '+email:
      (x.managers||[]).includes(email)?'менеджер '+email:email;
    if(p.addAdmins&&p.addAdmins.length)
      actions.push('Отсутствуют в МТС: '+p.addAdmins.map(roleName).join(', '));
    if(p.promoteAdmins&&p.promoteAdmins.length)
      actions.push('Повысить до ADMIN: '+p.promoteAdmins.map(roleName).join(', '));
    if(p.removeFormerTeachers&&p.removeFormerTeachers.length)
      actions.push('Убрать прежних преподавателей: '+p.removeFormerTeachers.join(', '));
    if(x.warnings&&x.warnings.length)actions.push('Внимание: '+x.warnings.join('; '));
    return 'Строка '+x.row+' ('+String(x.title||'').slice(0,60)+'): '+
      actions.join('; ');
  });
  const lines=[
    'Режим: '+(r.dryRun?'СВЕРКА, БЕЗ ИЗМЕНЕНИЙ':
      r.task==='details'?'Обновление названий и описаний':
      'Изменение участников и ролей'),
    'Область: '+(r.scope==='all'?'весь лист':'выделенные'),
    'Проверено: '+r.scanned+'; различий/изменений: '+r.changed+
      '; без изменений: '+r.skipped+'; ошибок: '+r.errors.length,
    r.nextRow?'Продолжить со строки '+r.nextRow:'Диапазон завершён',
    detail.length?'Различия по встречам:\n'+detail.join('\n'):'Различий не найдено.',
    changes.length>detail.length?
      'Ещё '+(changes.length-detail.length)+' строк — в журнале Apps Script.':'',
    (r.errors||[]).slice(0,8).join('\n')
  ].filter(Boolean);
  const result=lines.join('\n');
  return result.length<=3500?result:result.slice(0,3450)+'\n(Сообщение сокращено. Детали в журнале Apps Script.)';
}
function mtsMeetingRunFromMenu_(task,scope){
  const ui=SpreadsheetApp.getUi();
  const noun=task==='details'?'названий и описаний':'преподавателей, менеджеров и ролей';
  const risk=task==='participants'?
    '\nНовые участники будут приглашены/повышены до ADMIN. '+
    'Известные системе прежние преподаватели могут быть удалены '+
    'после подтверждения нового состава. Названия/описания не изменятся.':
    '\nУчастники и права доступа НЕ меняются.';
  if(ui.alert('Изменение '+noun,
    'Применить изменения '+noun+(scope==='all'?' для всего листа':' для выделенных встреч')+
    '?'+risk+'\nОбработка ограничена порциями; для всего листа '+
    'повторные запуски продолжат со следующей строки.',
    ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
  const result=mtsMeetingBulk_({dryRun:false,scope,task});
  Logger.log(JSON.stringify(result));
  ui.alert(mtsMeetingReport_(result));
  return result;
}
function mtsMeetingsPreviewSelected(){
  const r=mtsMeetingBulk_({dryRun:true,scope:'selected',task:'audit'});
  Logger.log(JSON.stringify(r));SpreadsheetApp.getUi().alert(mtsMeetingReport_(r));
  return r;
}
function mtsMeetingsPreviewAll(){
  const r=mtsMeetingBulk_({dryRun:true,scope:'all',task:'audit'});
  Logger.log(JSON.stringify(r));SpreadsheetApp.getUi().alert(mtsMeetingReport_(r));
  return r;
}
function mtsMeetingsDetailsSelected(){return mtsMeetingRunFromMenu_('details','selected');}
function mtsMeetingsDetailsAll(){return mtsMeetingRunFromMenu_('details','all');}
function mtsMeetingsParticipantsSelected(){return mtsMeetingRunFromMenu_('participants','selected');}
function mtsMeetingsParticipantsAll(){return mtsMeetingRunFromMenu_('participants','all');}
/** Compatibility aliases: old mixed-action handlers now change ONLY metadata. */
function mtsMeetingsApplySelected(){return mtsMeetingsDetailsSelected();}
function mtsMeetingsApplyAll(){return mtsMeetingsDetailsAll();}
