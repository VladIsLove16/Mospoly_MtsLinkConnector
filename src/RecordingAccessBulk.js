/**
 * Admin-approved, resumable access policy for MTS online-recordings.
 *
 * Scope: verified permanent meetings managed by this connector, once per
 * session ID. No effect on unrelated organization events.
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
  applied:'Принято МТС — права не проверены',
  legacyApplied:'Применено',
  blocked:'Ошибка — проверить вручную',
  empty:'Нет записей',
  excluded:'Пропущено — проверить данные',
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
    applied:(statuses[MTS_RECORD_ACCESS.applied]||0)+(statuses[MTS_RECORD_ACCESS.legacyApplied]||0),
    canceled:statuses[MTS_RECORD_ACCESS.canceled]||0,
    blocked:statuses[MTS_RECORD_ACCESS.blocked]||0,
    sent:statuses[MTS_RECORD_ACCESS.sent]||0,
    excluded:statuses[MTS_RECORD_ACCESS.excluded]||0,
    empty:statuses[MTS_RECORD_ACCESS.empty]||0};
}
/** Old plans remain inspectable/cancelable, but cannot send individual PUTs. */
function mtsRecAccessRequireSessions_(plan){
  if(plan.rows.some(r=>r[0]!=='Встреча'||String(r[2]||'')!==''))
    throw Error('Устаревший план с отдельными записями. Остановите оставшиеся операции и подготовьте новый план по встречам.');
}
/** Reuse the managed index, but isolate duplicate/mismatched source sessions. */
function mtsRecAccessVerifiedIndex_(){
  const issues=new Map();
  const index=mtsAutoIndex_((first,other)=>{
    issues.set(first.sessionId,{meeting:first,reason:
      'ID сессии сопоставлен нескольким строкам: '+first.row+', '+other.row});
  }),sh=mtsAutoMaster_(),h=mtsRoomsHeaderMap_(sh),col=(h['ссылка']||[])[0];
  if(!col)throw Error('Основной лист: нет столбца «ссылка».');
  for(const meeting of index.values()){
    const cell=sh.getRange(meeting.row,col);
    let state,reason='';
    try{state=mtsRoomsReadState_(cell);}catch(e){
      reason='Повреждено примечание к ссылке: проверьте привязку встречи';
    }
    const live=String(cell.getDisplayValue()||'').trim();
    if(!/^\d+$/.test(meeting.sessionId)||!/^\d+$/.test(meeting.ownerId)||
       !/^\d+$/.test(meeting.eventId))
      reason='Некорректный ID сессии, мероприятия или владельца';
    else if(!reason&&(!state||String(state.sessionId||'')!==meeting.sessionId||
       String(state.ownerId||'')!==meeting.ownerId||
       String(state.eventId||'')!==meeting.eventId||
       !live||String(state.link||'').trim()!==live||live!==String(meeting.link||'').trim()))
      reason='Основной лист, строка '+meeting.row+': ссылка не совпадает с проверенным ID сессии';
    if(reason){
      issues.set(meeting.sessionId,{meeting,reason});
      index.delete(meeting.sessionId);
    }
  }
  return {index,issues};
}
function mtsRecAccessRemote_(){
  const remote=new Map();
  for(const obj of mtsRoomsListAll_('eventsessions/endless')){
    if(!obj||obj.id==null)continue;
    const id=String(obj.id);
    // Null means ambiguous, not a verified match; do not affect other IDs.
    remote.set(id,remote.has(id)?null:obj);
  }
  return remote;
}
function mtsRecAccessRemoteIssue_(meeting,remote){
  const actual=remote.get(meeting.sessionId);
  if(remote.has(meeting.sessionId)&&!actual)return 'МТС вернул повтор ID сессии';
  if(!actual)return 'Сессия не найдена в списке постоянных встреч МТС';
  const actualId=String(actual.createdByUser?.id??'');
  if(!actualId)return 'МТС не вернул ID владельца сессии';
  if(actualId!==meeting.ownerId)
    return 'Владелец не совпадает: сохранённый ID '+meeting.ownerId+', фактический ID '+actualId;
  return '';
}
/** Context is persisted in the existing result cell for the derived monitor. */
function mtsRecAccessDetail_(meeting,reason){
  let teacher=String(meeting?.teacher||'').trim();
  if(meeting&&!teacher&&typeof mtsRoomsRow_==='function'){
    try{
      const sh=mtsAutoMaster_();
      teacher=String(mtsRoomsRow_(sh,meeting.row,mtsRoomsHeaderMap_(sh)).description||'').trim();
    }catch(_){}
  }
  const compact=value=>String(value||'').replace(/[\r\n\t]+/g,' ').slice(0,100);
  return String(reason||'')+(meeting?
    '; строка основного листа '+meeting.row+
    '; преподаватель в таблице: '+(compact(teacher)||'не указан')+
    '; сохранённый ID владельца: '+(compact(meeting.ownerId)||'не указан'):'');
}
function mtsRecAccessPlan_(book){
  const {index,issues}=mtsRecAccessVerifiedIndex_();
  if(!index.size&&!issues.size)throw Error('Нет проверенных встреч в MTS_MASTER_SHEET.');
  const remote=mtsRecAccessRemote_(),rows=[];
  for(const meeting of index.values()){
    const reason=mtsRecAccessRemoteIssue_(meeting,remote);
    if(reason)issues.set(meeting.sessionId,{meeting,reason});
  }
  const all=new Map([...index.values()].map(m=>[m.sessionId,m]));
  for(const {meeting} of issues.values())all.set(meeting.sessionId,meeting);
  [...all.values()].sort((a,b)=>a.sessionId.localeCompare(b.sessionId)).forEach(m=>{
    const issue=issues.get(m.sessionId);
    rows.push(['Встреча',m.sessionId,'',String(m.title||'').slice(0,150),
      String(m.account||'').slice(0,120),
      issue?MTS_RECORD_ACCESS.excluded:MTS_RECORD_ACCESS.pending,
      issue?mtsRecAccessTime_():'',issue?mtsRecAccessDetail_(m,issue.reason):'']);
  });
  return {rows};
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
      for(const row of result.rows)if(row[5]===MTS_RECORD_ACCESS.excluded)
        mtsRecAccessAudit_(state,row[1],'пропущено',row[7]);
      preview={...mtsRecAccessSummary_(result.rows),runId:state.runId,sheet:sh};
    }finally{lock.releaseLock();}
    SpreadsheetApp.setActiveSheet(preview.sheet);
    SpreadsheetApp.getUi().alert('План доступа — только просмотр',
      'Подготовлено встреч: '+preview.sessions+
      '\nГотово к обработке: '+preview.pending+
      '\nПропущено (проверьте данные): '+preview.excluded+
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
    mtsRecAccessRequireSessions_(plan);
    if(plan.state.approved)throw Error('План уже выполняется.');
    if(!summary.pending)throw Error('Нет ожидающих запросов в плане.');
    if(summary.sent||summary.blocked)
      throw Error('В плане есть неподтверждённые или ошибочные запросы. '+
        'Сначала проверьте их вручную, не создавайте дубликатов.');
    const answer=ui.prompt('Открыть доступ сотрудникам Московского Политеха',
      'Будут изменены права записей '+summary.pending+' встреч. '+
      'Пропущено из-за данных: '+summary.excluded+'. Это доступ ВСЕМ сотрудникам '+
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
    if(!lock.tryLock(30000))throw Error('Другая операция Apps Script удерживает общую блокировку. Подтверждение не применено, права не изменены. Повторите подтверждение позже.');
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
function mtsRecAccessAudit_(state,id,status,detail){
  if(typeof mtsAuditWrite_!=='function')return;
  try{
    mtsAuditWrite_(new Date(),state.runId,'права записей',status,
      'ID '+id+': '+String(detail||'').slice(0,160),
      'Доступ к онлайн-записям',id,'','МТС Линк');
  }catch(e){Logger.log('Не удалось записать аудит изменения доступа');}
}
/** Read-only projection of the current plan; the monitor never calls MTS here. */
function mtsRecAccessMonitorRows_(book){
  if(!mtsRecAccessPlanState_())return [];
  const {rows}=mtsRecAccessEnsure_(book);
  const items=rows.flatMap((r,i)=>{
    const status=r[5];
    if(![MTS_RECORD_ACCESS.excluded,MTS_RECORD_ACCESS.blocked,MTS_RECORD_ACCESS.sent].includes(status))
      return [];
    return [{ref:'ID сессии '+r[1]+(r[2]?' / ID записи '+r[2]:''),
      title:r[3]||'Встреча '+r[1],account:r[4],status,detail:r[7],
      action:status===MTS_RECORD_ACCESS.excluded?
        'Встречи → Сверка с МТС Линк — только чтение; затем новый план':
        'Записи → Права онлайн-записей → Открыть план и статус; проверить вручную',
      at:r[6]}];
  });
  const stats=mtsRecAccessSummary_(rows);
  if(stats.applied)items.push({type:'Проблема',ref:'План прав',title:'Проверка фактических прав',account:'',status:'Принято МТС — права не проверены',detail:'Успешных PUT: '+stats.applied+'. Ответ API не подтверждает viewAccess; требуется контроль из интерфейса МТС.',action:'Проверить доступ сотрудника организации, не участвовавшего во встрече.',at:''});
  return items;
}
/** Session files plus an owner-scoped, complete dated inventory are used
 * as independent evidence. Missing/malformed results never mean no records. */
function mtsRecAccessPresence_(meeting,cache,deadline=Infinity){
  const checkTime=()=>{if(Date.now()>deadline-15000){const e=Error('Продолжение проверки в следующем пакете.');e.accessDeferred=true;throw e;}};
  checkTime();
  const session=meeting.sessionId,owner=meeting.ownerId;
  const detail=mtsRoomsApi_('get','eventsessions/'+session);
  if(String(detail?.id||'')!==session)throw Error('API не подтвердил ID сессии.');
  const owners=[detail.createUserId,detail.createUser?.id,detail.createdByUser?.id]
    .filter(x=>x!=null).map(String);
  if(owners.some(x=>x!==owner))throw Error('API данных сессии вернул другого владельца.');
  if(!Array.isArray(detail.files)||detail.files.some(f=>!f||typeof f.fileType!=='string'))
    throw Error('API не вернул однозначный список файлов сессии.');
  const notDeleted=f=>![true,1,'true','1'].includes(f.isDeleted);
  if(detail.files.some(f=>f.fileType==='record'&&notDeleted(f)&&/^[1-9]\d*$/.test(String(f.id||''))))
    return {present:true};
  if(detail.files.some(f=>f.fileType==='record'&&notDeleted(f)))
    throw Error('API вернул онлайн-запись без корректного ID.');
  const today=new Date(),end=today.toISOString().slice(0,10);
  // A dated GET cannot prove absence outside its range. Use explicit
  // dates, and report them in the result rather than infer global absence.
  const fallback=new Date(today.getTime()-365*86400000).toISOString().slice(0,10);
  const started=String(detail.startsAt||'').slice(0,10);
  const configured=mtsRecAccessProps_().getProperty('MTS_RECORDS_FROM');
  const from=configured||(/^\d{4}-\d{2}-\d{2}$/.test(started)&&started<end?started:fallback);
  if(!/^\d{4}-\d{2}-\d{2}$/.test(from)||from>end||
     !Number.isFinite(Date.parse(from+'T00:00:00Z'))||
     new Date(from+'T00:00:00Z').toISOString().slice(0,10)!==from)
    throw Error('Некорректная дата проверки наличия онлайн-записей.');
  const key=owner+'|'+from+'|'+end;
  if(!cache.has(key)){
    const ids=new Set(),sessions=new Set();
    let complete=false,unbound=false;
    for(let page=0;page<20;page++){
      checkTime();
      const route='records?from='+encodeURIComponent(from+' 00:00:00')+
        '&to='+encodeURIComponent(end+' 23:59:59')+
        '&userId='+encodeURIComponent(owner)+'&limit=500&offset='+(page*500);
      const batch=mtsRoomsItems_(mtsRoomsApi_('get',route));
      if(batch.length>500)throw Error('API нарушил лимит страницы записей.');
      for(const r of batch){
        const id=String(r?.id||''),sid=String(r?.eventSession?.id||'');
        if(!/^[1-9]\d*$/.test(id)||ids.has(id))throw Error('Некорректный или повторный ID в списке записей.');
        ids.add(id);
        if(!notDeleted(r))continue;
        const stamp=String(r.createAt||r.createdAt||'').slice(0,10);
        if(stamp&&(!/^\d{4}-\d{2}-\d{2}$/.test(stamp)||stamp<from||stamp>end))
          throw Error('API вернул запись вне проверяемого периода.');
        if(!/^[1-9]\d*$/.test(sid)){unbound=true;continue;}
        sessions.add(sid);
      }
      if(batch.length<500){complete=true;break;}
    }
    if(!complete)throw Error('Список записей не дочитан: наличие записей не установлено.');
    cache.set(key,{sessions,unbound});
  }
  const inventory=cache.get(key);
  if(inventory.sessions.has(session))return {present:true};
  if(inventory.unbound)throw Error('В списке есть записи без ID сессии; отсутствие записей не подтверждено.');
  return {present:false,reason:'В API сессии нет файлов record; GET /records не вернул записей этой сессии за '+from+' — '+end+'.'};
}
function mtsRecAccessRunBatch_(){
  const lock=typeof mtsTrackedScriptLock_==='function'?mtsTrackedScriptLock_('Права онлайн-записей / пакет'):LockService.getScriptLock();
  if(!lock.tryLock(1000))return {skipped:true,reason:'Глобальная блокировка занята'};
  try{
    const book=SpreadsheetApp.getActiveSpreadsheet();
    const plan=mtsRecAccessEnsure_(book);
    if(!plan.state.approved)return {skipped:true,reason:'Нет разрешения оператора'};
    mtsRecAccessRequireSessions_(plan);
    const report={checked:0,applied:0,failed:0,empty:0,remaining:0,stopped:false};
    const presenceCache=new Map();
    const {index:master,issues}=mtsRecAccessVerifiedIndex_();
    const remote=mtsRecAccessRemote_();
    const started=Date.now();
    for(let i=0;i<plan.rows.length;i++){
      if(report.checked>=MTS_RECORD_ACCESS.batch||
         Date.now()-started>MTS_RECORD_ACCESS.maxMs-15000)break;
      const r=plan.rows[i];
      if(r[5]!==MTS_RECORD_ACCESS.pending)continue;
      const session=String(r[1]),m=master.get(session);
      const reason=issues.get(session)?.reason||
        (!m?'Встреча больше не подтверждена основным листом':
          mtsRecAccessRemoteIssue_(m,remote))||
        ((String(r[3])!==String(m?.title||'').slice(0,150)||
          String(r[4])!==String(m?.account||'').slice(0,120))?
          'Дисциплина или аккаунт изменились после подготовки плана':'');
      if(reason){
        const detail=mtsRecAccessDetail_(m||issues.get(session)?.meeting,reason);
        plan.sh.getRange(i+2,6,1,3)
          .setValues([[MTS_RECORD_ACCESS.blocked,mtsRecAccessTime_(),detail]]);
        mtsRecAccessAudit_(plan.state,session,'пропущено',detail);
        report.failed++;report.checked++;continue;
      }
      try{
        const presence=mtsRecAccessPresence_(m,presenceCache,started+MTS_RECORD_ACCESS.maxMs);
        if(!presence.present){
          plan.sh.getRange(i+2,6,1,3)
            .setValues([[MTS_RECORD_ACCESS.empty,mtsRecAccessTime_(),presence.reason]]);
          mtsRecAccessAudit_(plan.state,session,'нет записей',presence.reason);
          report.empty++;report.checked++;continue;
        }
      }catch(e){
        if(e.accessDeferred)break;
        const message='Проверка наличия записей: '+String(e.message||e)
          .replace(/https?:\/\/\S+/gi,'[URL]').slice(0,220);
        plan.sh.getRange(i+2,6,1,3)
          .setValues([[MTS_RECORD_ACCESS.blocked,mtsRecAccessTime_(),mtsRecAccessDetail_(m,message)]]);
        mtsRecAccessAudit_(plan.state,session,'ошибка проверки',message);
        report.failed++;report.checked++;
        if([401,403,429].includes(Number(e.httpCode))){report.stopped=true;break;}
        continue;
      }
      if(Date.now()>started+MTS_RECORD_ACCESS.maxMs-15000)break;
      // Write-ahead marker before PUT. Never blindly resubmit after an error.
      plan.sh.getRange(i+2,6,1,3)
        .setValues([[MTS_RECORD_ACCESS.sent,mtsRecAccessTime_(),mtsRecAccessDetail_(m,'PUT отправляется')]]);
      SpreadsheetApp.flush();
      const id=session;
      const endpoint='eventsessions/'+session+'/records';
      try{
        mtsRoomsApi_('put',endpoint,
          {isViewable:'true',viewAccess:MTS_RECORD_ACCESS.policy});
        plan.sh.getRange(i+2,6,1,3)
          .setValues([[MTS_RECORD_ACCESS.applied,mtsRecAccessTime_(),
            'МТС принял PUT: memberships; фактические права не подтверждены']]);
        mtsRecAccessAudit_(plan.state,id,'PUT принят','memberships; права не проверены');
        report.applied++;
      }catch(e){
        const message=String(e&&e.message||e).replace(/https?:\/\/\S+/gi,'[URL]')
          .slice(0,220);
        const code=Number(e?.httpCode)||0;
        // Transport/5xx errors and malformed replies do not prove rejection.
        const rejected=code>=400&&code<500&&code!==408;
        plan.sh.getRange(i+2,6,1,3)
          .setValues([[rejected?MTS_RECORD_ACCESS.blocked:MTS_RECORD_ACCESS.sent,mtsRecAccessTime_(),mtsRecAccessDetail_(m,message)]]);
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
/** Continue pending rows first; when none remain, explicitly retry blocked
 * rows under the original desired policy. Never automatically retry a row
 * with a write-ahead marker (unknown result), canceled or already applied. */
function mtsRecAccessResumeFromMenu(){
  try{
    const ui=SpreadsheetApp.getUi(),book=SpreadsheetApp.getActiveSpreadsheet();
    const plan=mtsRecAccessEnsure_(book),summary=mtsRecAccessSummary_(plan.rows);
    mtsRecAccessRequireSessions_(plan);
    if(plan.state.approved)throw Error('План уже выполняется.');
    if(!plan.state.approvedAt)
      throw Error('План ещё не был одобрен. Сначала подтвердите его.');
    const retry=summary.pending===0&&(summary.blocked+summary.empty)>0;
    if(!summary.pending&&!retry){
      ui.alert('Нет запросов для продолжения.'+
        (summary.sent?' Не подтверждено после отправки: '+summary.sent+'. Проверьте права в МТС вручную.':'')+
        (summary.excluded?' Пропущено при проверке данных: '+summary.excluded+'. Исправьте данные и подготовьте новый план.':''));
      return {skipped:true,pending:0,blocked:summary.blocked,sent:summary.sent};
    }
    const statuses=retry?[MTS_RECORD_ACCESS.blocked,MTS_RECORD_ACCESS.empty]:[MTS_RECORD_ACCESS.pending];
    const selection=plan.rows.map((r,i)=>statuses.includes(r[5])?i:-1).filter(i=>i>=0);
    if(ui.alert(retry?'Повторить ошибки выдачи прав':'Продолжить оставшиеся права',
      retry?
      'Повторно применить доступ всем сотрудникам организации для '+selection.length+
        ' встреч со статусами «Ошибка — проверить вручную» или «Нет записей»? Перед PUT проверяются привязка, владелец и наличие записи. '+
        'Запросы с неизвестным результатом («Отправлено — проверить»), применённые и отменённые операции не повторяются.'+
        '\nЭто повтор установки прав, а не конвертация MP4.':
      'Продолжить только '+summary.pending+' ранее НЕ отправленных запросов? '+
        'Ошибочные и неподтверждённые операции ('+(summary.blocked+summary.sent)+
        ') пока не повторяются. Когда ожидающие закончатся, этой же командой можно отдельно подтвердить повтор ошибок.',
      ui.ButtonSet.YES_NO)!==ui.Button.YES)return {canceled:true};
    const lock=LockService.getScriptLock();
    if(!lock.tryLock(30000))throw Error('Другая операция удерживает общую блокировку. Права не изменены; повторите позже.');
    try{
      const latest=mtsRecAccessEnsure_(book);
      if(latest.state.runId!==plan.state.runId||latest.state.approved||
        JSON.stringify(latest.rows.map(r=>r[5]))!==JSON.stringify(plan.rows.map(r=>r[5])))
        throw Error('План изменился после подтверждения.');
      if(retry){
        for(const i of selection){
          const row=latest.rows[i];
          // Retain prior failure in audit; the result cell is updated by the
          // normal worker. No signature change (only status/time/detail).
          mtsRecAccessAudit_(latest.state,row[1],'повтор подтверждён',row[7]);
          latest.sh.getRange(i+2,6,1,3)
            .setValues([[MTS_RECORD_ACCESS.pending,mtsRecAccessTime_(),'Повтор ошибки подтверждён; '+String(row[7]||'').slice(0,220)]]);
        }
        SpreadsheetApp.flush();
      }
      // Install before setting the approval gate, so trigger creation failure
      // does not leave a falsely running job. The next explicit action can
      // continue any newly queued rows without resending successful ones.
      mtsRecAccessInstallTrigger_();
      latest.state.approved=true;latest.state.completedAt='';
      mtsRecAccessSave_(latest.state);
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
      'Встреч: '+stats.sessions+'\nОтдельных записей (старый план): '+stats.recordings+
      '\nПропущено (данные): '+stats.excluded+
      '\nPUT принят, фактические права не проверены: '+stats.applied+'\nНет записей: '+stats.empty+'\nОжидает: '+stats.pending+'\nОтменено: '+stats.canceled+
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