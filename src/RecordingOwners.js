/**
 * ONE-TIME manual recovery of historical recordings after transfer of
 * permanent meetings. Normal scheduled/manual discovery is NOT modified.
 *
 * Owners: ONLY former account emails in completed, exact sessionId/eventId
 * transfers from "МТС История ссылок", resolved to numeric IDs using MTS API.
 * No unscoped organisation-wide /records requests. No conversion/upload.
 */
const MTS_REC_HISTORY=Object.freeze({
  key:'MTS_RECORD_HISTORY_RECOVERY_V1',
  handler:'mtsRecHistoricalContinue',
  maxMs:210000,
  reserveMs:18000
});
function mtsRecHistoricalProps_(){return PropertiesService.getScriptProperties();}
function mtsRecHistoricalFromDate_(){
  const saved=String(mtsRecHistoricalProps_().getProperty('MTS_RECORDS_FROM')||'').trim();
  if(saved&&!/^\d{4}-\d{2}-\d{2}$/.test(saved))
    throw Error('MTS_RECORDS_FROM: используйте формат yyyy-MM-dd.');
  return (saved||Utilities.formatDate(
    new Date(Date.now()-365*86400000),'Europe/Moscow','yyyy-MM-dd'))+' 00:00:00';
}
function mtsRecHistoricalPlan_(){
  const book=SpreadsheetApp.getActiveSpreadsheet();
  const history=book.getSheetByName('МТС История ссылок');
  if(!history||history.getLastRow()<2)
    throw Error('На листе «МТС История ссылок» нет переносов владельцев.');
  const all=history.getDataRange().getDisplayValues();
  const h=all[0].map(v=>String(v||'').trim().toLowerCase());
  const at=name=>h.indexOf(name.toLowerCase());
  const fields=['sessionId','eventId','Старый владелец','Статус'];
  for(const field of fields)
    if(at(field)<0)throw Error('В истории переносов нет столбца «'+field+'».');
  const current=mtsAutoIndex_(),links=[],rejected={pending:0,mismatch:0,invalid:0};
  const unique=new Set();
  for(const line of all.slice(1)){
    const status=String(line[at('Статус')]||'').trim().toLowerCase();
    if(status!=='готово'){rejected.pending++;continue;}
    const session=String(line[at('sessionId')]||'').trim();
    const event=String(line[at('eventId')]||'').trim();
    const email=String(line[at('Старый владелец')]||'').trim().toLowerCase();
    if(!/^\d+$/.test(session)||!/^\d+$/.test(event)||
       !/^[^@\s]+@[^@\s]+$/.test(email)){rejected.invalid++;continue;}
    const meeting=current.get(session);
    if(!meeting||String(meeting.eventId)!==event){rejected.mismatch++;continue;}
    const key=email+'|'+session;
    if(unique.has(key))continue;
    unique.add(key);
    links.push({email,session,event,meeting});
  }
  if(!links.length)
    throw Error('Нет завершённых переносов, совпадающих по ID с текущими встречами. '+
      'Проверьте лист «МТС История ссылок» и привязку встреч.');
  const members=mtsRoomsListAll_('organization/members');
  const ids=new Map();
  for(const member of members){
    const email=String(member&&member.email||'').trim().toLowerCase();
    const id=String(member&&member.id||'').trim();
    if(!email||!/^\d+$/.test(id))continue;
    if(ids.has(email)&&ids.get(email)!==id)
      throw Error('Дублированный email сотрудника с разными ID: '+email);
    ids.set(email,id);
  }
  const groups=new Map(),unavailable=new Set();
  for(const entry of links){
    const owner=ids.get(entry.email);
    if(!owner){unavailable.add(entry.email);continue;}
    // If the previous account is also the current owner, its historical
    // records already belong to the ordinary scheduled search scope.
    // This recovery should target former owners only.
    if(owner===String(entry.meeting.ownerId))continue;
    if(!groups.has(owner))groups.set(owner,{email:entry.email,sessions:new Map()});
    const group=groups.get(owner);
    if(group.email!==entry.email)
      throw Error('Один ID старого владельца относится к разным email.');
    group.sessions.set(entry.session,entry.meeting);
  }
  const ordered=[...groups.entries()].sort((a,b)=>a[0].localeCompare(b[0],'en',{numeric:true}))
    .map(([owner,group])=>({owner,email:group.email,sessions:group.sessions}));
  const from=mtsRecHistoricalFromDate_();
  const fingerprint=JSON.stringify({
    from,groups:ordered.map(g=>[g.owner,g.email,
      [...g.sessions].map(([id,m])=>[id,m.eventId]).sort((a,b)=>a[0].localeCompare(b[0]))]),
    unavailable:[...unavailable].sort(),rejected
  });
  const bytes=Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,fingerprint);
  const signature=Utilities.base64EncodeWebSafe(bytes);
  return {groups:ordered,from,signature,unavailable:[...unavailable].sort(),
    rejected,matchedSessions:links.length};
}
function mtsRecHistoricalAudit_(state,status,note,id,email){
  if(typeof mtsAuditWrite_!=='function')return;
  try{mtsAuditWrite_(new Date(),state.runId,'архивные записи',status,
    String(note||'').slice(0,650),'Поиск архивных записей',
    String(id||''),String(email||''),'разовый поиск по прежним владельцам');}
  catch(e){Logger.log('Не удалось записать аудит поиска архива: '+String(e.message||e));}
}
function mtsRecHistoricalClearTrigger_(){
  for(const t of ScriptApp.getProjectTriggers())
    if(t.getHandlerFunction()===MTS_REC_HISTORY.handler)ScriptApp.deleteTrigger(t);
}
function mtsRecHistoricalSchedule_(){
  if(ScriptApp.getProjectTriggers().some(t=>
    t.getHandlerFunction()===MTS_REC_HISTORY.handler))return;
  ScriptApp.newTrigger(MTS_REC_HISTORY.handler).timeBased().after(60000).create();
}
function mtsRecHistoricalState_(){
  const raw=mtsRecHistoricalProps_().getProperty(MTS_REC_HISTORY.key);
  if(!raw)return null;
  let state;
  try{state=JSON.parse(raw);}catch(_){throw Error('Неверный курсор архивного поиска.');}
  if(!state||state.version!==1||!state.runId||!state.signature||
     !Number.isSafeInteger(state.ownerIndex)||state.ownerIndex<0||
     !Number.isSafeInteger(state.offset)||state.offset<0||!state.totals)
    throw Error('Повреждён прогресс поиска архивных записей.');
  return state;
}
function mtsRecHistoricalTotals_(){
  return {ownersChecked:0,remote:0,matched:0,added:0,existing:0};
}
function mtsRecHistoricalSummary_(state,plan){
  const t=state.totals;
  return 'Прежние владельцы: '+plan.groups.length+
    '; проверено аккаунтов: '+t.ownersChecked+
    '; получено записей МТС: '+t.remote+
    '; совпало с ID постоянных встреч: '+t.matched+
    '; добавлено в «МТС Записи»: '+t.added+
    '; уже было в таблице: '+t.existing+
    '; не удалось проверить аккаунтов: '+plan.unavailable.length+
    '; прогресс '+state.ownerIndex+' из '+plan.groups.length+
    ' прежних владельцев';
}
function mtsRecHistoricalRun_(continued){
  const props=mtsRecHistoricalProps_(),lock=LockService.getScriptLock();
  if(!lock.tryLock(20000))throw Error('Архивный поиск: выполняется другой процесс.');
  let state=null;
  try{
    if(continued)mtsRecHistoricalClearTrigger_();
    state=mtsRecHistoricalState_();
    if(!state)return {skipped:true};
    const plan=mtsRecHistoricalPlan_();
    if(state.signature!==plan.signature)
      throw Error('История встреч, сотрудники или дата поиска изменились. '+
        'Поиск остановлен, чтобы не пропустить записи. '+
        'Проверьте изменения и запустите поиск заново.');
    const sh=mtsRecSheet_(),known=mtsRecExistingIds_(sh),
      end=Date.now()+MTS_REC_HISTORY.maxMs;
    let processed=0;
    while(state.ownerIndex<plan.groups.length&&
          Date.now()<end-MTS_REC_HISTORY.reserveMs){
      const g=plan.groups[state.ownerIndex];
      // One owner-scoped API inventory at a time. If the API fails, keep
      // the same cursor and stop; never substitute a global /records scan.
      const records=mtsRecAllRecords_(plan.from,g.owner);
      if(state.offset>records.length)
        throw Error('Список записей владельца '+g.email+
          ' изменился. Для безопасности повторите поиск с начала.');
      if(state.offset===0)state.totals.remote+=records.length;
      let index=state.offset;
      for(;index<records.length;index++){
        if(Date.now()>=end-MTS_REC_HISTORY.reserveMs)break;
        const item=records[index],id=String(item&&item.id||'');
        const session=String(item&&item.eventSession&&item.eventSession.id||'');
        const master=g.sessions.get(session);
        if(master&&/^\d+$/.test(id)){
          state.totals.matched++;
          if(known.has(id))state.totals.existing++;
          else{
            mtsRecAppend_(sh,{
              'Дисциплина':master.title,
              'Преподаватель':String(master.teacher||''),
              'Аккаунт':g.email,
              'ID сессии':session,
              'ID записи':id,
              'Дата записи':String(item.createAt||item.createdAt||''),
              'Название записи':String(item.name||master.title),
              'Статус конвертации':'Найдена, не конвертирована',
              ...mtsRecSourceFields_(item),
              'Комментарий':item.link?'Онлайн-запись: '+item.link:''
            });
            known.add(id);state.totals.added++;
            mtsRecHistoricalAudit_(state,'добавлено','Найдена запись прежнего владельца '+g.email+
              ', sessionId '+session,id,g.email);
          }
        }
        state.offset=index+1;processed++;
        props.setProperty(MTS_REC_HISTORY.key,JSON.stringify(state));
      }
      if(index<records.length)break;
      state.ownerIndex++;state.offset=0;state.totals.ownersChecked++;
      props.setProperty(MTS_REC_HISTORY.key,JSON.stringify(state));
    }
    const complete=state.ownerIndex>=plan.groups.length;
    const summary=mtsRecHistoricalSummary_(state,plan)+
      (complete?'; обработка завершена':
        '; продолжение автоматически запланировано');
    mtsRecHistoricalAudit_(state,complete?'завершено':'продолжение',summary);
    if(complete){
      props.deleteProperty(MTS_REC_HISTORY.key);
      mtsRecHistoricalClearTrigger_();
    }else mtsRecHistoricalSchedule_();
    if(!continued){
      const issues=plan.unavailable.length?
        '\nНе найдены в API бывшие владельцы: '+
          plan.unavailable.slice(0,8).join(', '):'';
      SpreadsheetApp.getUi().alert('Разовый поиск архивных записей',
        summary+issues+'\n'+(complete?
          'Завершено. Автоматическое расписание поиска не изменено.':
          'Продолжение выполнится автоматически; итог в «МТС Журнал».'),
        SpreadsheetApp.getUi().ButtonSet.OK);
    }
    return {complete,next:state.ownerIndex,offset:state.offset,processed,
      totals:state.totals,unavailable:plan.unavailable};
  }catch(e){
    if(state)mtsRecHistoricalAudit_(state,'ошибка',String(e.message||e));
    if(continued)throw e;
    SpreadsheetApp.getUi().alert('Архивный поиск остановлен: '+String(e.message||e));
    return {error:true};
  }finally{lock.releaseLock();}
}
function mtsRecHistoricalFromMenu(){
  const ui=SpreadsheetApp.getUi(),props=mtsRecHistoricalProps_();
  let plan;
  try{plan=mtsRecHistoricalPlan_();}
  catch(e){ui.alert('Архивный поиск не подготовлен: '+String(e.message||e));return {error:true};}
  if(!plan.groups.length){
    ui.alert('Не найдено доступных прежних владельцев по завершённым переносам.'+
      (plan.unavailable.length?'\nНет в API: '+plan.unavailable.join(', '):''));
    return {skipped:true};
  }
  const existing=mtsRecHistoricalState_();
  const changed=!!existing&&existing.signature!==plan.signature;
  const prompt=changed?
    'История/настройки изменились. Сбросить только курсор и начать заново?':
    existing?'Продолжить со старого места (аккаунт '+(existing.ownerIndex+1)+')?':
    'Разово найти записи у '+plan.groups.length+
      ' прежних владельцев, только для '+plan.matchedSessions+
      ' проверенных связей сессий из истории переносов?\nДата начала: '+plan.from;
  if(ui.alert('Поиск записей прежних владельцев',
    prompt+'\nНовые записи добавляются в «МТС Записи» без дублей. '+
    'Конвертация, загрузка, владельцы встреч и ежедневный поиск не меняются.'+
    '\nОбработка всех аккаунтов с автопродолжением по времени.',
    ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
  if(!existing||changed){
    const lock=LockService.getScriptLock();
    if(!lock.tryLock(20000))throw Error('Другой поиск архивных записей уже запущен.');
    try{
      mtsRecHistoricalClearTrigger_();
      const state={version:1,runId:'history-records-'+Utilities.getUuid(),
        signature:plan.signature,ownerIndex:0,offset:0,
        totals:mtsRecHistoricalTotals_()};
      props.setProperty(MTS_REC_HISTORY.key,JSON.stringify(state));
    }finally{lock.releaseLock();}
  }
  return mtsRecHistoricalRun_(false);
}
function mtsRecHistoricalContinue(){return mtsRecHistoricalRun_(true);}
