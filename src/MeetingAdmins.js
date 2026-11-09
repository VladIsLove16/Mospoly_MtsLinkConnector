/**
 * Safe, additive-only administration of existing permanent MTS meetings.
 * Adds exactly ONE explicitly entered email as ADMIN to each chosen meeting,
 * or promotes that same existing participant. Never reads target admins from
 * teacher/manager columns. No event edits, owner changes or removals.
 */
const MTS_MEETING_ADMINS=Object.freeze({
  // Separate queue/handler from legacy multi-email commands: never resume them.
  key:'MTS_MEETING_SINGLE_ADMIN_V1',
  handler:'mtsMeetingSingleAdminContinue',
  batch:12,
  maxMs:160000,
  maxSelected:500
});

function mtsMeetingAdminsState_(){
  const raw=PropertiesService.getScriptProperties().getProperty(MTS_MEETING_ADMINS.key);
  if(!raw)return null;
  let job;
  try{job=JSON.parse(raw);}catch(_){throw Error('Состояние добавления администраторов повреждено.');}
  if(!job||!['selected','all'].includes(job.mode)||!job.runId||
     !job.email||mtsMeetingAdminsEmail_(job.email)!==job.email||
     !Number.isSafeInteger(job.next)||job.next<0||
     !Number.isSafeInteger(job.sheetId)||!job.stats||
     (job.mode==='all'&&(!Number.isSafeInteger(job.lastRow)||job.lastRow<1))||
     (job.mode==='selected'&&(!Array.isArray(job.rows)||
       job.rows.length>MTS_MEETING_ADMINS.maxSelected)))
    throw Error('Состояние добавления администраторов некорректно; продолжение остановлено.');
  return job;
}
function mtsMeetingAdminsJournal_(job,status,message,account){
  if(typeof mtsAuditWrite_!=='function')return;
  try{mtsAuditWrite_(new Date(),job.runId,'администраторы',status,
    String(message||'').slice(0,680),'Добавление администратора','',
    account||'','МТС Линк');}
  catch(e){Logger.log('Не удалось записать администраторов в журнал: '+String(e.message||e));}
}
function mtsMeetingAdminsTriggersClear_(){
  for(const trigger of ScriptApp.getProjectTriggers())
    if(trigger.getHandlerFunction()===MTS_MEETING_ADMINS.handler)
      ScriptApp.deleteTrigger(trigger);
}
function mtsMeetingAdminsTriggersSet_(){
  if(ScriptApp.getProjectTriggers().some(t=>
    t.getHandlerFunction()===MTS_MEETING_ADMINS.handler))return;
  ScriptApp.newTrigger(MTS_MEETING_ADMINS.handler).timeBased().after(60000).create();
}
function mtsMeetingAdminsMaster_(scope){
  const sh=mtsMeetingMaster_(),selected=SpreadsheetApp.getActiveSheet();
  if(['МТС Записи','МТС Партнёры','МТС Аккаунты','МТС История ссылок','МТС Журнал']
      .includes(sh.getName()))
    throw Error('Для добавления администраторов нужен основной лист дисциплин.');
  if(scope==='selected'&&
     (!selected||selected.getSheetId()!==sh.getSheetId()))
    throw Error('Выделите строки на основном листе дисциплин.');
  const map=mtsRoomsHeaderMap_(sh);
  if(!map['ссылка']||map['ссылка'].length!==1||
     !map['дисциплина']||map['дисциплина'].length!==1)
    throw Error('Нужны однозначные столбцы «ссылка» и «дисциплина».');
  return {sh,map};
}
/** Reject lists and free-form names: one explicit email per job. */
function mtsMeetingAdminsEmail_(value){
  const email=String(value||'').trim().toLowerCase();
  if(email.length>254||!(/^[^\\s@,;<>]+@[^\\s@,;<>]+\\.[^\\s@,;<>]+$/).test(email))
    throw Error('Введите один корректный email администратора, без списка адресов.');
  return email;
}
function mtsMeetingAdminsRemote_(meetings){
  const byId=new Map();
  for(const m of meetings||[]){
    if(!m||m.id==null)continue;
    const id=String(m.id);
    if(!/^\d+$/.test(id))continue;
    if(byId.has(id))throw Error('Неоднозначный sessionId '+id+' в API МТС Линк.');
    byId.set(id,m);
  }
  return byId;
}
function mtsMeetingAdminsRow_(sh,map,row,remote,email){
  email=mtsMeetingAdminsEmail_(email);
  const d=mtsRoomsRow_(sh,row,map);
  if(!d.link)return {kind:'skipped',detail:'Нет постоянной ссылки'};
  const cell=sh.getRange(row,map['ссылка'][0]),state=mtsRoomsReadState_(cell);
  if(!state||!/^\d+$/.test(String(state.sessionId||''))||
     !/^\d+$/.test(String(state.eventId||''))||!state.link||
     !mtsBulkCanonicalLink_(d.link)||
     mtsBulkCanonicalLink_(state.link)!==mtsBulkCanonicalLink_(d.link))
    throw Error('Нет проверенной привязки ссылки к eventId/sessionId. Сначала привяжите встречу.');
  const meeting=remote.get(String(state.sessionId));
  if(!meeting||String(meeting.eventId||'')!==String(state.eventId)||
     !mtsBulkCanonicalLink_(meeting.link)||
     mtsBulkCanonicalLink_(meeting.link)!==mtsBulkCanonicalLink_(d.link))
    throw Error('API не подтвердил соответствие sessionId/eventId и ссылки; участники не изменялись.');
  if(state.ownerId&&(!meeting.createdByUser||
    String(meeting.createdByUser.id)!==String(state.ownerId)))
    throw Error('Владелец встречи изменился относительно сохранённых ID; нужна сверка привязки.');
  const participants=mtsRoomsParticipants_(String(state.sessionId));
  const byEmail=new Map();
  for(const p of participants){
    if(!p||!p.email||['DELETED','REMOVED'].includes(String(p.status||'').toUpperCase()))continue;
    const email=String(p.email).trim().toLowerCase();
    if(byEmail.has(email))throw Error('API вернул дублирующегося участника '+email);
    byEmail.set(email,p);
  }
  const existing=byEmail.get(email);
  if(existing&&String(existing.role||'').toUpperCase()==='ADMIN')
    return {kind:'unchanged',detail:'Указанный участник уже ADMIN'};
  // Only this single entered email is passed to the proven role helper.
  // It performs POST /register or PUT /participations/update and verifies.
  mtsRoomsEnsureAdmins_(String(state.sessionId),[email]);
  return {kind:'changed',account:String(d.account||''),
    detail:'Строка '+row+'; sessionId '+state.sessionId+
      '; '+(existing?'повышен до ADMIN: ':'приглашён как ADMIN: ')+email};
}
function mtsMeetingAdminsStats_(){
  return {checked:0,changed:0,skipped:0,unchanged:0,errors:0};
}
function mtsMeetingAdminsSummary_(job){
  const s=job.stats,total=job.mode==='all'?Math.max(0,job.lastRow-1):job.rows.length;
  return 'Администратор: '+job.email+'; проверено строк: '+s.checked+' из '+total+
    '; встречи изменены: '+s.changed+'; уже ADMIN: '+s.unchanged+
    '; пропущено: '+s.skipped+'; ошибок: '+s.errors;
}
function mtsMeetingAdminsRun_(continued){
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(15000))throw Error('Другая операция со встречами выполняется.');
  let job=null;
  try{
    if(continued)mtsMeetingAdminsTriggersClear_();
    job=mtsMeetingAdminsState_();
    if(!job)return {skipped:true};
    const {sh,map}=mtsMeetingAdminsMaster_('all');
    if(sh.getSheetId()!==job.sheetId)
      throw Error('Основной лист изменился со времени начала обработки.');
    const remote=mtsMeetingAdminsRemote_(mtsRoomsListAll_('eventsessions/endless'));
    const deadline=Date.now()+MTS_MEETING_ADMINS.maxMs;
    let processed=0;
    const examples=[];
    const finished=()=>job.mode==='all'?job.next>job.lastRow:job.next>=job.rows.length;
    while(!finished()&&processed<MTS_MEETING_ADMINS.batch&&Date.now()<deadline){
      const row=job.mode==='all'?job.next:job.rows[job.next];
      // A row newly inserted or deleted after the initial confirmation may
      // change the sheet order; exact remote identity guards every write.
      try{
        if(row>sh.getLastRow()){
          job.stats.skipped++;
        }else{
          const r=mtsMeetingAdminsRow_(sh,map,row,remote,job.email);
          job.stats[r.kind]++;
          if(r.kind==='changed')
            mtsMeetingAdminsJournal_(job,'готово',r.detail,r.account);
          else if(r.kind==='skipped'&&examples.length<8)
            examples.push('Строка '+row+': '+r.detail);
        }
      }catch(e){
        job.stats.errors++;
        const safe='Строка '+row+': '+String(e.message||e).slice(0,240);
        if(examples.length<8)examples.push(safe);
        mtsMeetingAdminsJournal_(job,'ошибка',safe);
      }
      job.stats.checked++;
      job.next++;
      processed++;
      PropertiesService.getScriptProperties().setProperty(
        MTS_MEETING_ADMINS.key,JSON.stringify(job));
    }
    const complete=finished();
    if(complete){
      PropertiesService.getScriptProperties().deleteProperty(MTS_MEETING_ADMINS.key);
      mtsMeetingAdminsTriggersClear_();
    }else{
      mtsMeetingAdminsTriggersSet_();
    }
    const summary=mtsMeetingAdminsSummary_(job)+
      (complete?'; завершено':'; продолжение автоматически запланировано');
    mtsMeetingAdminsJournal_(job,complete?'завершено':'продолжение',summary);
    if(!continued){
      SpreadsheetApp.getUi().alert('Добавление администраторов',
        summary+(examples.length?'\n'+examples.join('\n'):'')+
        '\nНазвания, описания, владельцы и ссылки встреч не изменялись.',
        SpreadsheetApp.getUi().ButtonSet.OK);
    }
    return {complete,processed,next:job.next,stats:job.stats};
  }catch(e){
    if(job)mtsMeetingAdminsJournal_(job,'ошибка',
      'Обработка приостановлена; курсор сохранён: '+String(e.message||e).slice(0,250));
    if(continued)throw e;
    SpreadsheetApp.getUi().alert('Не удалось продолжить добавление администраторов: '+
      String(e.message||e));
    return {error:true};
  }finally{lock.releaseLock();}
}
/**
 * A previous production revision queued every teacher/manager as ADMIN.
 * Its trigger is intentionally inert after this release; cancel its cursor.
 */
function mtsMeetingAdminsCancelLegacy_(){
  const props=PropertiesService.getScriptProperties();
  const had=!!props.getProperty('MTS_MEETING_ADMINS_V1');
  for(const t of ScriptApp.getProjectTriggers())
    if(t.getHandlerFunction()==='mtsMeetingAdminsContinue')
      ScriptApp.deleteTrigger(t);
  if(had)props.deleteProperty('MTS_MEETING_ADMINS_V1');
  return had;
}
function mtsMeetingAdminsStart_(mode){
  const ui=SpreadsheetApp.getUi();
  const props=PropertiesService.getScriptProperties();
  const existing=mtsMeetingAdminsState_();
  const {sh}=mtsMeetingAdminsMaster_(mode);
  if(existing&&existing.sheetId!==sh.getSheetId())
    throw Error('Незавершённая обработка относится к другому листу.');
  if(existing&&existing.mode!==mode)
    throw Error('Сначала завершите текущую обработку одного администратора ('+
      existing.mode+'), затем запускайте другой режим.');
  let rows=[];
  if(mode==='selected'&&!existing){
    rows=mtsBulkRows_(sh,'selected');
    if(rows.length>MTS_MEETING_ADMINS.maxSelected)
      throw Error('Выделено более '+MTS_MEETING_ADMINS.maxSelected+
        ' строк. Для такого объёма выберите «Весь лист».');
  }
  if(!existing&&mode==='all'&&sh.getLastRow()<2){
    ui.alert('На основном листе нет встреч.');return;
  }
  const total=existing?
    (existing.mode==='all'?Math.max(0,existing.lastRow-1):existing.rows.length):
    (mode==='selected'?rows.length:sh.getLastRow()-1);
  let email=existing?existing.email:'';
  if(!existing){
    const input=ui.prompt('Один администратор для встреч',
      'Введите email одного человека, которому требуется роль ADMIN '+
      'на выбранных встречах (другие почты из таблицы НЕ используются):',
      ui.ButtonSet.OK_CANCEL);
    if(input.getSelectedButton()!==ui.Button.OK)return;
    try{email=mtsMeetingAdminsEmail_(input.getResponseText());}
    catch(e){ui.alert('Неверный email: '+String(e.message||e));return;}
  }
  const legacy=!!props.getProperty('MTS_MEETING_ADMINS_V1');
  const question=existing?
    'Продолжить текущую обработку именно для '+email+' с сохранённой позиции?':
    'Добавить ТОЛЬКО '+email+' как ADMIN в '+total+
    (mode==='selected'?' выделенных строках?':' строках всего листа?');
  if(ui.alert('Подтверждение одного ADMIN',
    question+'\\nДругие почты преподавателей и менеджеров из таблицы НЕ добавляются.'+
    '\\nЕсли человек уже участник, его роль будет повышена до ADMIN.'+
    '\\nВладелец, ссылка, название и описание встречи не меняются; '+
    'никто не удаляется.'+
    (legacy?'\\nОбнаружена старая очередь добавления нескольких администраторов — она будет отменена.':'')+
    '\\nОбрабатывается до '+MTS_MEETING_ADMINS.batch+
    ' строк за запуск; остальное — автоматически.',
    ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
  if(!existing){
    const lock=LockService.getScriptLock();
    if(!lock.tryLock(15000))throw Error('Другая операция со встречами выполняется.');
    try{
      if(mtsMeetingAdminsState_())throw Error('Проверка уже запущена; повторите команду.');
      mtsMeetingAdminsCancelLegacy_();
      const state={mode,runId:'single-admin-'+Utilities.getUuid(),
        email,next:mode==='all'?2:0,
        rows:mode==='selected'?rows:[],lastRow:sh.getLastRow(),
        sheetId:sh.getSheetId(),stats:mtsMeetingAdminsStats_()};
      props.setProperty(MTS_MEETING_ADMINS.key,JSON.stringify(state));
    }finally{lock.releaseLock();}
  }
  return mtsMeetingAdminsRun_(false);
}
function mtsMeetingAdminsSelected(){return mtsMeetingAdminsStart_('selected');}
function mtsMeetingAdminsAll(){return mtsMeetingAdminsStart_('all');}
function mtsMeetingSingleAdminContinue(){return mtsMeetingAdminsRun_(true);}
/** Obsolete trigger from previous release: never continue the multi-email job. */
function mtsMeetingAdminsContinue(){
  return {skipped:true,legacyQueueCancelled:mtsMeetingAdminsCancelLegacy_()};
}
