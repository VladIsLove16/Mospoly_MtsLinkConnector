/**
 * Admin-approved, resumable access policy for MTS online-recordings.
 *
 * Scope: verified meetings managed by this connector, plus their EXACT
 * recording IDs in "МТС Записи". No effect on unrelated organization events.
 * Policy: isViewable=true, viewAccess=memberships (ORGANIZATION EMPLOYEES).
 * Never changes the password, meeting roles, Yandex links, MP4 or membership.
 *
 * Preview writes a local plan but performs NO MTS PUT. Apply requires a
 * deliberate phrase and a separate confirmation; resumable 8-PUT batches
 * run under the same ScriptLock as recording conversion.
 *
 * Fail-closed: a row is marked "Отправлено — проверить" BEFORE each PUT.
 * If the PUT outcome is unknown, it is never automatically retried.
 */
const MTS_RECORD_ACCESS=Object.freeze({
  sheet:'МТС Доступ к записям',
  key:'MTS_RECORD_ACCESS_PLAN_V1',
  handler:'mtsRecAccessContinue',
  policy:'memberships',
  batch:8,
  maxMs:150000,
  headers:['Объект','ID сессии','ID записи','Дисциплина','Аккаунт',
    'Состояние','Когда','Результат'],
  pending:'Ожидает',
  sent:'Отправлено — проверить',
  applied:'Применено',
  blocked:'Ошибка — проверить вручную',
  canceled:'Отменено'
});
function mtsRecAccessProps_(){return PropertiesService.getScriptProperties();}
function mtsRecAccessPlanState_(){
  const raw=mtsRecAccessProps_().getProperty(MTS_RECORD_ACCESS.key);
  if(!raw)return null;
  let state;
  try{state=JSON.parse(raw);}catch(_){throw Error('Повреждено состояние плана прав записи.');}
  if(!state||typeof state.runId!=='string'||typeof state.signature!=='string'||
     state.mode!==MTS_RECORD_ACCESS.policy)
    throw Error('Некорректное состояние плана прав записи.');
  return state;
}
function mtsRecAccessSave_(state){
  mtsRecAccessProps_().setProperty(MTS_RECORD_ACCESS.key,JSON.stringify(state));
}
function mtsRecAccessSheet_(book,create){
  let sh=book.getSheetByName(MTS_RECORD_ACCESS.sheet);
  if(!sh&&create){
    sh=book.insertSheet(MTS_RECORD_ACCESS.sheet);
    sh.getRange(1,1,1,MTS_RECORD_ACCESS.headers.length)
      .setValues([MTS_RECORD_ACCESS.headers]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }else if(sh){
    const headers=sh.getRange(1,1,1,MTS_RECORD_ACCESS.headers.length)
      .getDisplayValues()[0];
    if(headers.some((x,i)=>x!==MTS_RECORD_ACCESS.headers[i]))
      throw Error('Лист «МТС Доступ к записям» занят другими данными. Ничего не перезаписано.');
  }
  return sh;
}
function mtsRecAccessPlanRows_(sh){
  if(!sh||sh.getLastRow()<2)return [];
  return sh.getRange(2,1,sh.getLastRow()-1,MTS_RECORD_ACCESS.headers.length)
    .getDisplayValues();
}
function mtsRecAccessSignature_(rows){
  const payload=JSON.stringify(rows.map(r=>r.slice(0,5)));
  return Utilities.base64EncodeWebSafe(
    Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,payload))
    .replace(/=+$/,'');
}
function mtsRecAccessEnsure_(book){
  const state=mtsRecAccessPlanState_(),sh=mtsRecAccessSheet_(book,false);
  if(!state||!sh)throw Error('Сначала подготовьте план изменения доступа.');
  const rows=mtsRecAccessPlanRows_(sh);
  if(mtsRecAccessSignature_(rows)!==state.signature)
    throw Error('Состав подготовленного плана изменён вручную. '+
      'Применение заблокировано, создайте новый план.');
  return {state,sh,rows};
}
function mtsRecAccessSummary_(rows){
  const statuses={};
  rows.forEach(r=>{const s=String(r[5]||'');statuses[s]=(statuses[s]||0)+1;});
  return {total:rows.length,sessions:rows.filter(r=>r[0]==='Встреча').length,
    recordings:rows.filter(r=>r[0]==='Запись').length,statuses,
    pending:statuses[MTS_RECORD_ACCESS.pending]||0,
    applied:statuses[MTS_RECORD_ACCESS.applied]||0,
    blocked:statuses[MTS_RECORD_ACCESS.blocked]||0,
    sent:statuses[MTS_RECORD_ACCESS.sent]||0};
}
function mtsRecAccessReadRecords_(book,managed){
  const sh=book.getSheetByName(MTS_REC.sheetName);
  if(!sh||sh.getLastRow()<2)return [];
  const cols=mtsRecColumns_(sh);
  const required=['ID записи','ID сессии','Дата записи'];
  if(required.some(name=>!cols[mtsRoomsNormalize_(name)]))
    throw Error('МТС Записи: нет ID записи/сессии или даты.');
  const headers=['ID записи','ID сессии','Дата записи'];
  const ids=new Map(),values=sh.getRange(2,1,sh.getLastRow()-1,
    sh.getLastColumn()).getDisplayValues();
  for(let i=0;i<values.length;i++){
    const get=name=>String(values[i][cols[mtsRoomsNormalize_(name)]-1]||'').trim();
    const id=get('ID записи'),session=get('ID сессии');
    if(!id)continue;
    if(!/^\d+$/.test(id)||!/^\d+$/.test(session))
      throw Error('МТС Записи, строка '+(i+2)+': некорректные ID.');
    if(ids.has(id))throw Error('ID записи '+id+' дублируется в «МТС Записи».');
    ids.set(id,{id,session,date:get('Дата записи')});
  }
  return [...ids.values()].filter(r=>managed.has(r.session));
}
/** A link-state note is authoritative only when it still matches its cell.
 * mtsAutoIndex_ includes some legacy mismatches for read-only indexing, so
 * dangerous permission PUTs MUST use this stricter source verification.
 */
function mtsRecAccessVerifiedIndex_(){
  const index=mtsAutoIndex_(),sh=mtsAutoMaster_(),
    h=mtsRoomsHeaderMap_(sh),col=(h['ссылка']||[])[0];
  if(!col)throw Error('Основной лист: нет столбца «ссылка».');
  for(const meeting of index.values()){
    const cell=sh.getRange(meeting.row,col);
    const state=mtsRoomsReadState_(cell);
    const live=String(cell.getDisplayValue()||'').trim();
    if(!state||String(state.sessionId||'')!==meeting.sessionId||
       String(state.ownerId||'')!==meeting.ownerId||
       String(state.eventId||'')!==meeting.eventId||
       String(state.link||'').trim()!==live||live!==String(meeting.link||'').trim())
      throw Error('Основной лист, строка '+meeting.row+
        ': ссылка не совпадает с проверенным ID сессии. Права не изменены.');
  }
  return index;
}
function mtsRecAccessPlan_(book){
  const index=mtsRecAccessVerifiedIndex_();
  if(!index.size)throw Error('Нет проверенных встреч в MTS_MASTER_SHEET.');
  const remote=mtsRoomsListAll_('eventsessions/endless');
  const bySession=new Map();
  for(const session of remote){
    if(session&&session.id!=null){
      const id=String(session.id);
      if(bySession.has(id))throw Error('МТС вернул повтор ID сессии '+id);
      bySession.set(id,session);
    }
  }
  const meetings=[...index.values()];
  const used=new Set();
  for(const meeting of meetings){
    const s=bySession.get(meeting.sessionId);
    if(!/^\d+$/.test(meeting.sessionId)||!/^\d+$/.test(meeting.ownerId)||
       !s||!s.createdByUser||String(s.createdByUser.id)!==meeting.ownerId)
      throw Error('Сессия '+meeting.sessionId+
        ' отсутствует в организации или владелец не совпадает. '+
        'Остановлено без изменения прав.');
    if(used.has(meeting.sessionId))throw Error('Повтор ID сессии '+meeting.sessionId);
    used.add(meeting.sessionId);
  }
  const records=mtsRecAccessReadRecords_(book,index);
  const byId=new Map(records.map(r=>[r.id,r]));
  const rows=[];
  meetings.sort((a,b)=>a.sessionId.localeCompare(b.sessionId)).forEach(m=>{
    rows.push(['Встреча',m.sessionId,'',String(m.title||'').slice(0,150),
      String(m.account||'').slice(0,120),MTS_RECORD_ACCESS.pending,'','']);
    records.filter(r=>r.session===m.sessionId).sort((a,b)=>a.id.localeCompare(b.id))
      .forEach(r=>rows.push(['Запись',m.sessionId,r.id,
        String(m.title||'').slice(0,150),String(m.account||'').slice(0,120),
        MTS_RECORD_ACCESS.pending,'','']));
  });
  return {rows,records:byId};
}
function mtsRecAccessTime_(){
  return Utilities.formatDate(new Date(),'Europe/Moscow','dd.MM.yyyy HH:mm:ss');
}
function mtsRecAccessStopTrigger_(){
  for(const t of ScriptApp.getProjectTriggers())
    if(t.getHandlerFunction()===MTS_RECORD_ACCESS.handler)ScriptApp.deleteTrigger(t);
}
function mtsRecAccessInstallTrigger_(){
  mtsRecAccessStopTrigger_();
  ScriptApp.newTrigger(MTS_RECORD_ACCESS.handler).timeBased().everyMinutes(5).create();
}
function mtsRecAccessPrepareFromMenu(){
  try{
    const lock=LockService.getScriptLock();
    if(!lock.tryLock(1000))throw Error('Очередь МТС занята. Повторите позже.');
    let preview;
    try{
      const book=SpreadsheetApp.getActiveSpreadsheet();
      const old=mtsRecAccessPlanState_();
      if(old){
        const prior=mtsRecAccessEnsure_(book);
        const summary=mtsRecAccessSummary_(prior.rows);
        if(summary.pending||summary.sent||old.approved)
          throw Error('Есть незаконченный план. Завершите или отмените оставшиеся операции.');
      }
      const result=mtsRecAccessPlan_(book);
      const sh=mtsRecAccessSheet_(book,true);
      const prior=Math.max(0,sh.getLastRow()-1);
      const height=Math.max(prior,result.rows.length);
      if(height){
        if(sh.getMaxRows()<height+1)
          sh.insertRowsAfter(sh.getMaxRows(),height+1-sh.getMaxRows());
        const values=result.rows.concat(Array.from(
          {length:height-result.rows.length},
          ()=>Array(MTS_RECORD_ACCESS.headers.length).fill('')));
        sh.getRange(2,1,height,MTS_RECORD_ACCESS.headers.length).setValues(values);
      }
      const state={
        runId:'record-access-'+Utilities.getUuid(),
        signature:mtsRecAccessSignature_(result.rows),
        mode:MTS_RECORD_ACCESS.policy,approved:false,
        preparedAt:new Date().toISOString(),errors:0
      };
      mtsRecAccessSave_(state);
      preview={...mtsRecAccessSummary_(result.rows),runId:state.runId,sheet:sh};
    }finally{lock.releaseLock();}
    SpreadsheetApp.setActiveSheet(preview.sheet);
    SpreadsheetApp.getUi().alert('План доступа — только просмотр',
      'Подготовлено встреч: '+preview.sessions+
      '\nОтдельных записей: '+preview.recordings+
      '\nПрава: просмотр ВСЕМИ сотрудниками организации МТС Линк.'+
      '\nТолько встречи, управляемые текущим коннектором.'+
      '\n\nПока никаких PUT-запросов МТС не выполнено.'+
      '\nПроверьте лист «МТС Доступ к записям», затем нажмите «Подтвердить и запустить».',
      SpreadsheetApp.getUi().ButtonSet.OK);
    return preview;
  }catch(e){mtsRoomsError_(e);}
}
function mtsRecAccessApproveFromMenu(){
  try{
    const ui=SpreadsheetApp.getUi(),book=SpreadsheetApp.getActiveSpreadsheet();
    const plan=mtsRecAccessEnsure_(book),summary=mtsRecAccessSummary_(plan.rows);
    if(plan.state.approved)throw Error('План уже выполняется.');
    if(!summary.pending)throw Error('Нет ожидающих запросов в плане.');
    if(summary.sent||summary.blocked)
      throw Error('В плане есть неподтверждённые или ошибочные запросы. '+
        'Сначала проверьте их вручную, не создавайте дубликатов.');
    const answer=ui.prompt('Открыть доступ сотрудникам Московского Политеха',
      'Будут изменены права просмотра '+summary.sessions+' встреч и '+
      summary.recordings+' записей. Это доступ ВСЕМ сотрудникам '+
      'организации, даже если они не участвовали во встрече.\n'+
      'Для подтверждения напишите: ПРИМЕНИТЬ',
      ui.ButtonSet.OK_CANCEL);
    if(answer.getSelectedButton()!==ui.Button.OK)return {canceled:true};
    if(String(answer.getResponseText()||'').trim()!=='ПРИМЕНИТЬ')
      throw Error('Подтверждение не совпало. Ничего не изменено.');
    if(ui.alert('Последнее подтверждение',
      'Открыть онлайн-записи для всех сотрудников организации?\n'+
      'Это не публичные ссылки, но доступ шире круга участников.'+
      '\nПароли записей не будут сняты. Изменения записываются в журнал.',
      ui.ButtonSet.YES_NO)!==ui.Button.YES)return {canceled:true};
    const lock=LockService.getScriptLock();
    if(!lock.tryLock(1000))throw Error('МТС занят. Подтверждение не применено.');
    try{
      const now=mtsRecAccessEnsure_(book);
      if(now.state.runId!==plan.state.runId||
         mtsRecAccessSignature_(now.rows)!==plan.state.signature||
         now.state.approved)throw Error('План изменился после подтверждения.');
      now.state.approved=true;now.state.approvedAt=new Date().toISOString();
      mtsRecAccessSave_(now.state);
      mtsRecAccessInstallTrigger_();
    }finally{lock.releaseLock();}
    // Apply first batch synchronously; subsequent batches run on trigger.
    return mtsRecAccessRunBatch_();
  }catch(e){mtsRoomsError_(e);}
}
function mtsRecAccessRecordDate_(value){
  const text=String(value||'').trim();
  const iso=/^(\d{4})-(\d{2})-(\d{2})/.exec(text);
  const ru=/^(\d{2})\.(\d{2})\.(\d{4})/.exec(text);
  const day=iso?iso[0]:ru?ru[3]+'-'+ru[2]+'-'+ru[1]:'';
  if(!day)throw Error('Нет проверенной даты исходной записи.');
  const millis=Date.parse(day+'T00:00:00Z');
  if(!Number.isFinite(millis)||new Date(millis).toISOString().slice(0,10)!==day)
    throw Error('Дата записи некорректна.');
  return day;
}
function mtsRecAccessFindRecord_(book,id,session){
  const sh=book.getSheetByName(MTS_REC.sheetName),cols=sh&&mtsRecColumns_(sh);
  if(!sh||!cols)throw Error('Лист «МТС Записи» недоступен.');
  const needed=['ID записи','ID сессии','Дата записи'];
  if(needed.some(n=>!cols[mtsRoomsNormalize_(n)]))throw Error('Нет полей идентичности записи.');
  const values=sh.getRange(2,1,Math.max(0,sh.getLastRow()-1),
    sh.getLastColumn()).getDisplayValues();
  const get=(r,n)=>String(r[cols[mtsRoomsNormalize_(n)]-1]||'').trim();
  const matched=values.filter(r=>get(r,'ID записи')===id);
  if(matched.length!==1||get(matched[0],'ID сессии')!==session)
    throw Error('Запись и сессия больше не совпадают с подготовленным планом.');
  const day=mtsRecAccessRecordDate_(get(matched[0],'Дата записи'));
  const api=mtsRoomsApi_('get','records?from='+
    encodeURIComponent(day+' 00:00:00')+'&id='+id+'&limit=100&offset=0');
  const items=mtsRoomsItems_(api).filter(x=>String(x&&x.id||'')===id);
  if(items.length!==1||items[0].isDeleted===true||
     !items[0].eventSession||
     String(items[0].eventSession.id||'')!==session)
    throw Error('МТС не подтвердил точное соответствие записи и сессии.');
  return true;
}
function mtsRecAccessAudit_(state,id,status,detail){
  if(typeof mtsAuditWrite_!=='function')return;
  try{
    mtsAuditWrite_(new Date(),state.runId,'права записей',status,
      'ID '+id+': '+String(detail||'').slice(0,160),
      'Доступ к онлайн-записям',id,'','МТС Линк');
  }catch(e){Logger.log('Не удалось записать аудит изменения доступа');}
}
function mtsRecAccessRunBatch_(){
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(1000))return {skipped:true,reason:'Глобальная блокировка занята'};
  try{
    const book=SpreadsheetApp.getActiveSpreadsheet();
    const plan=mtsRecAccessEnsure_(book);
    if(!plan.state.approved)return {skipped:true,reason:'Нет разрешения оператора'};
    const report={checked:0,applied:0,failed:0,remaining:0,stopped:false};
    const master=mtsRecAccessVerifiedIndex_();
    const endless=mtsRoomsListAll_('eventsessions/endless'),remote=new Map();
    for(const obj of endless)if(obj&&obj.id!=null){
      const key=String(obj.id);
      if(remote.has(key))throw Error('Дубликат ID сессии МТС '+key);
      remote.set(key,obj);
    }
    const started=Date.now();
    for(let i=0;i<plan.rows.length;i++){
      if(report.checked>=MTS_RECORD_ACCESS.batch||
         Date.now()-started>MTS_RECORD_ACCESS.maxMs-15000)break;
      const r=plan.rows[i];
      if(r[5]!==MTS_RECORD_ACCESS.pending)continue;
      const type=r[0],session=String(r[1]),record=String(r[2]);
      const m=master.get(session),actual=remote.get(session);
      // Freeze source identity per PUT. If meeting was moved, DO NOT PUT.
      const good=!!(m&&actual&&actual.createdByUser&&
        String(actual.createdByUser.id)===m.ownerId&&
        String(r[3])===String(m.title||'').slice(0,150)&&
        String(r[4])===String(m.account||'').slice(0,120)&&
        ((type==='Встреча'&&!record)||
         (type==='Запись'&&/^\d+$/.test(record))));
      if(!good) {
        plan.sh.getRange(i+2,6,1,3)
          .setValues([[MTS_RECORD_ACCESS.blocked,mtsRecAccessTime_(),
            'Владелец или идентификатор встречи изменился']]);
        report.failed++;report.checked++;continue;
      }
      // A verified, time-bounded GET is mandatory before widening a specific
      // recording's access. No guessing from a bare sheet ID.
      if(type==='Запись'){
        try{mtsRecAccessFindRecord_(book,record,session);}
        catch(e){
          plan.sh.getRange(i+2,6,1,3)
            .setValues([[MTS_RECORD_ACCESS.blocked,mtsRecAccessTime_(),
              String(e&&e.message||e).slice(0,240)]]);
          report.failed++;report.checked++;continue;
        }
      }
      // Write-ahead marker before PUT. Never blindly resubmit after an error.
      plan.sh.getRange(i+2,6,1,3)
        .setValues([[MTS_RECORD_ACCESS.sent,mtsRecAccessTime_(),'PUT отправляется']]);
      SpreadsheetApp.flush();
      const id=type==='Встреча'?session:record;
      const endpoint=type==='Встреча'?'eventsessions/'+session+'/records':
        'records/'+record;
      try{
        mtsRoomsApi_('put',endpoint,
          {isViewable:'true',viewAccess:MTS_RECORD_ACCESS.policy});
        plan.sh.getRange(i+2,6,1,3)
          .setValues([[MTS_RECORD_ACCESS.applied,mtsRecAccessTime_(),
            'МТС принял PUT: memberships (ответ без чтения прав)']]);
        mtsRecAccessAudit_(plan.state,id,'применено','memberships');
        report.applied++;
      }catch(e){
        const message=String(e&&e.message||e).replace(/https?:\/\/\S+/gi,'[URL]')
          .slice(0,220);
        plan.sh.getRange(i+2,6,1,3)
          .setValues([[MTS_RECORD_ACCESS.blocked,mtsRecAccessTime_(),message]]);
        mtsRecAccessAudit_(plan.state,id,'не подтверждено',message);
        report.failed++;
        if([401,403,429].includes(Number(e&&e.httpCode)))report.stopped=true;
      }
      report.checked++;
      if(report.stopped)break;
    }
    const current=mtsRecAccessSummary_(mtsRecAccessPlanRows_(plan.sh));
    report.remaining=current.pending;
    if(!current.pending||report.stopped){
      mtsRecAccessStopTrigger_();
      plan.state.approved=false;
      plan.state.completedAt=!current.pending?new Date().toISOString():'';
      plan.state.errors=current.blocked+current.sent;
      mtsRecAccessSave_(plan.state);
    }
    return report;
  }finally{lock.releaseLock();}
}
function mtsRecAccessContinue(){
  try{return mtsRecAccessRunBatch_();}
  catch(e){
    Logger.log('Автопродолжение прав записей: '+String(e&&e.message||e));
    mtsRecAccessStopTrigger_();
    // Never re-run automatically after a planning or MTS API invariant failure.
    const state=mtsRecAccessPlanState_();
    if(state){state.approved=false;mtsRecAccessSave_(state);}
    return {stopped:true,error:String(e&&e.message||e).slice(0,200)};
  }
}
/** Explicitly resume ONLY untouched pending rows after an API outage.
 * Previously sent/blocked rows are never retried, even if they had HTTP 403.
 */
function mtsRecAccessResumeFromMenu(){
  try{
    const ui=SpreadsheetApp.getUi(),book=SpreadsheetApp.getActiveSpreadsheet();
    const plan=mtsRecAccessEnsure_(book),summary=mtsRecAccessSummary_(plan.rows);
    if(plan.state.approved)throw Error('План уже выполняется.');
    if(!plan.state.approvedAt)
      throw Error('План ещё не был одобрен. Сначала подтвердите его.');
    if(!summary.pending)throw Error('Нет ожидающих запросов.');
    if(ui.alert('Продолжить оставшиеся права',
      'Продолжить только '+summary.pending+' ранее НЕ отправленных запросов? '+
      'Ошибочные и неподтверждённые операции ('+
      (summary.blocked+summary.sent)+') повторяться НЕ будут.',
      ui.ButtonSet.YES_NO)!==ui.Button.YES)return {canceled:true};
    const lock=LockService.getScriptLock();
    if(!lock.tryLock(1000))throw Error('МТС занят. Повторите позже.');
    try{
      const latest=mtsRecAccessEnsure_(book);
      if(latest.state.runId!==plan.state.runId||latest.state.approved)
        throw Error('План изменился после подтверждения.');
      latest.state.approved=true;
      mtsRecAccessSave_(latest.state);
      mtsRecAccessInstallTrigger_();
    }finally{lock.releaseLock();}
    return mtsRecAccessRunBatch_();
  }catch(e){mtsRoomsError_(e);}
}
function mtsRecAccessStatusFromMenu(){
  try{
    const book=SpreadsheetApp.getActiveSpreadsheet(),
      {sh,rows,state}=mtsRecAccessEnsure_(book);
    const stats=mtsRecAccessSummary_(rows);
    SpreadsheetApp.setActiveSheet(sh);
    SpreadsheetApp.getUi().alert('План доступа к записям',
      'Встреч: '+stats.sessions+'\nЗаписей: '+stats.recordings+
      '\nПрименено: '+stats.applied+'\nОжидает: '+stats.pending+
      '\nНе подтверждено: '+(stats.blocked+stats.sent)+
      '\nАвтоматическое выполнение: '+(state.approved?'включено':'выключено')+
      '\nВызовы МТС здесь не выполняются.',
      SpreadsheetApp.getUi().ButtonSet.OK);
    return stats;
  }catch(e){mtsRoomsError_(e);}
}
function mtsRecAccessStopFromMenu(){
  try{
    const ui=SpreadsheetApp.getUi();
    if(ui.alert('Остановить массовую выдачу прав',
      'Остановить необработанные запросы? Уже применённые права НЕ отменяются. '+
      'Записи с неизвестным результатом не будут повторены.',
      ui.ButtonSet.YES_NO)!==ui.Button.YES)return {canceled:true};
    const lock=LockService.getScriptLock();
    if(!lock.tryLock(1000))throw Error('Другая операция выполняется.');
    let stopped=0;
    try{
      const book=SpreadsheetApp.getActiveSpreadsheet();
      const plan=mtsRecAccessEnsure_(book);
      for(let i=0;i<plan.rows.length;i++){
        if(plan.rows[i][5]!==MTS_RECORD_ACCESS.pending)continue;
        plan.sh.getRange(i+2,6,1,3)
          .setValues([[MTS_RECORD_ACCESS.canceled,mtsRecAccessTime_(),
            'План остановлен пользователем']]);
        stopped++;
      }
      plan.state.approved=false;
      mtsRecAccessSave_(plan.state);
      mtsRecAccessStopTrigger_();
    }finally{lock.releaseLock();}
    ui.alert('Остановлено ожидающих операций: '+stopped);
    return {stopped};
  }catch(e){mtsRoomsError_(e);}
}