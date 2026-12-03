/**
 * Move permanent meetings away from accounts explicitly marked "Нет".
 * Does not create meetings or access records. Updates links when the API changes them.
 * The authoritative source is the organisation API, never a title match.
 */
const MTS_OWNER_TRANSFER=Object.freeze({maxBatch:10,verifyAttempts:3});

function mtsTransferEmail_(value){return String(value||'').trim().toLowerCase();}
/** Address comparison, not event/session identity or a canonical meeting key. */
function mtsTransferUrlChanged_(before,after){
  return String(before||'').trim()!==String(after||'').trim();
}
/**
 * The history sheet is unchanged: it remains a recovery queue with old/new
 * URLs. Emit a parallel, filterable journal event for each actual transfer,
 * recovery, error and retry outcome.
 */
function mtsTransferJournal_(item,status,detail){
  if(typeof mtsAuditWrite_!=='function')return false;
  const target=item&&item.target||{};
  const note='Строка '+String(item&&item.row||'?')+
    '; eventId '+String(item&&item.eventId||'?')+
    '; sessionId '+String(item&&item.sessionId||'?')+
    '; владелец '+String(item&&item.sourceEmail||'?')+
    ' → '+String(target.email||'?')+'; '+String(detail||'').slice(0,350);
  try{
    return mtsAuditWrite_(new Date(),'','перенос владельца',status,note,
      'Перенос владельца','',String(target.email||''),'МТС История ссылок');
  }catch(e){
    Logger.log('Ошибка параллельной записи переноса в МТС Журнал: '+String(e.message||e));
    return false;
  }
}

const MTS_LINK_HISTORY=Object.freeze({
  sheet:'МТС История ссылок',
  headers:['Время','Строка','Партнёр','eventId','sessionId','Старая ссылка',
    'Новая ссылка','Старый владелец','Новый владелец','Статус','Комментарий',
    'Изменилась ли ссылка']
});
/** Keep the existing history layout; append and backfill the new flag in place. */
function mtsTransferLinkHistorySheet_(){
  const book=SpreadsheetApp.getActiveSpreadsheet();
  let history=book.getSheetByName(MTS_LINK_HISTORY.sheet);
  if(!history)history=book.insertSheet(MTS_LINK_HISTORY.sheet);
  const headers=MTS_LINK_HISTORY.headers;
  if(!history.getLastRow())history.getRange(1,1,1,headers.length).setValues([headers]);
  else{
    const actual=history.getRange(1,1,1,headers.length).getDisplayValues()[0];
    if(headers.slice(0,-1).some((s,i)=>actual[i]!==s))
      throw Error('На листе «'+MTS_LINK_HISTORY.sheet+'» неожиданные заголовки.');
    if(!actual[headers.length-1]){
      const last=history.getLastRow();
      const newCol=history.getRange(1,headers.length,last,1).getDisplayValues();
      if(newCol.slice(1).some(row=>row[0]))
        throw Error('В истории ссылок уже заняты ячейки нового столбца.');
      history.getRange(1,headers.length).setValue(headers[headers.length-1]);
      if(last>1){
        const links=history.getRange(2,6,last-1,2).getDisplayValues();
        history.getRange(2,headers.length,last-1,1).setValues(links.map(v=>[
          mtsTransferUrlChanged_(v[0],v[1])?'Да':'Нет']));
      }
    }else if(actual[headers.length-1]!==headers[headers.length-1])
      throw Error('На листе «'+MTS_LINK_HISTORY.sheet+'» неожиданный новый столбец.');
  }
  return history;
}
/** Audit every confirmed owner change, even if the public URL stays the same. */
function mtsTransferLinkHistoryStart_(sh,item,oldLink,newLink){
  const history=mtsTransferLinkHistorySheet_();
  const map=mtsRoomsHeaderMap_(sh),partner=map['партнёр']&&map['партнёр'][0]?
    mtsRoomsCell_(sh,item.row,map['партнёр'][0]):'';
  history.appendRow([new Date(),item.row,partner,item.eventId,item.sessionId,
    oldLink,newLink,item.sourceEmail,item.target.email,'Ожидает синхронизации','',
    mtsTransferUrlChanged_(oldLink,newLink)?'Да':'Нет']);
  return {sheet:history,row:history.getLastRow()};
}
function mtsTransferLinkHistoryFinish_(entry,status,message){
  if(!entry)return;
  entry.sheet.getRange(entry.row,10).setValue(status);
  entry.sheet.getRange(entry.row,11).setValue(message||'');
}
/** Retry only partner link writes left incomplete after an owner move.
 * Never sends another MTS /move request and never changes a link by row guess.
 */
function mtsTransferRetryLinkHistoryScope_(scope){
  if(!['selected','all'].includes(scope))
    throw Error('Неверная область повтора передачи ссылок партнёрам.');
  const ui=SpreadsheetApp.getUi(),book=SpreadsheetApp.getActiveSpreadsheet();
  // Selection always refers to rows of the authoritative meeting sheet, not
  // history rows, so a selected retry cannot affect unrelated meetings.
  const master=mtsMeetingMaster_();
  let selected=null;
  if(scope==='selected'){
    const active=SpreadsheetApp.getActiveSheet();
    if(!active||active.getSheetId()!==master.getSheetId())
      throw Error('Для выделенных встреч откройте основной лист дисциплин.');
    selected=new Set(mtsBulkRows_(master,'selected'));
    if(!selected.size){ui.alert('Не выделено ни одной встречи.');return;}
  }
  const history=book.getSheetByName(MTS_LINK_HISTORY.sheet);
  if(!history||history.getLastRow()<2){ui.alert('Нет незавершённых замен ссылок.');return;}
  mtsTransferLinkHistorySheet_();
  const map=mtsRoomsHeaderMap_(master);
  if(!map['ссылка']||map['ссылка'].length!==1)
    throw Error('Для повторной передачи ссылок нужен один столбец «ссылка».');
  const pending=history.getRange(2,1,history.getLastRow()-1,MTS_LINK_HISTORY.headers.length)
    .getDisplayValues().map((v,i)=>({values:v,historyRow:i+2}))
    .filter(x=>x.values[9]==='Требуется исправление'&&
      (scope==='all'||selected.has(Number(x.values[1])))).slice(0,10);
  if(!pending.length){ui.alert('Нет незавершённых замен ссылок для '+
    (scope==='all'?'всего листа.':'выделенных встреч.'));return;}
  if(ui.alert('Повторить передачу ссылок партнёрам',
    'Повторить до '+pending.length+' неудачных обновлений ссылок из истории '+
    (scope==='all'?'по всему листу':'только для выделенных встреч')+'? '+
    'Встречи МТС НЕ переносятся; ссылки в основном листе не меняются.',
    ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
  let updated=0;const errors=[];
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(30000))throw Error('Другая операция работает с партнёрами.');
  try{
    for(const p of pending){
      const v=p.values,row=Number(v[1]);
      try{
        if(!Number.isInteger(row)||row<2||row>master.getLastRow())
          throw Error('Недопустимая строка основного листа.');
        const cell=master.getRange(row,map['ссылка'][0]),state=mtsRoomsReadState_(cell);
        if(!state||String(state.eventId)!==String(v[3])||
           String(state.sessionId)!==String(v[4])||
           cell.getDisplayValue().trim()!==String(v[6]).trim())
          throw Error('Новая ссылка или ID в основном листе уже не совпадают с историей.');
        const result=mtsPartnerReplaceLinkForRow_(master,row,v[5],v[6]);
        mtsTransferLinkHistoryFinish_({sheet:history,row:p.historyRow},'Готово',
          result.backup?'Резервная копия Excel: '+result.backup:'Обновление подтверждено.');
        mtsTransferJournal_({row,eventId:v[3],sessionId:v[4],sourceEmail:v[7],
          target:{email:v[8]}},'готово',
          'Повторная передача ссылки партнёру из истории подтверждена; строка истории '+p.historyRow);
        updated++;
      }catch(e){
        const message=String(e.message||e);
        mtsTransferLinkHistoryFinish_({sheet:history,row:p.historyRow},
          'Требуется исправление',message);
        mtsTransferJournal_({row,eventId:v[3],sessionId:v[4],sourceEmail:v[7],
          target:{email:v[8]}},'ошибка',
          'Повторная передача ссылки; строка истории '+p.historyRow+': '+message);
        errors.push('Строка истории '+p.historyRow+': '+message);
      }
    }
  }finally{lock.releaseLock();}
  ui.alert('Подтверждено обновлений: '+updated+'\nОшибок: '+errors.length+'\n'+
    errors.slice(0,8).join('\n'));
  return {scope,attempted:pending.length,updated,errors};
}
function mtsTransferRetryLinkHistorySelected(){
  return mtsTransferRetryLinkHistoryScope_('selected');
}
function mtsTransferRetryLinkHistoryAll(){
  return mtsTransferRetryLinkHistoryScope_('all');
}
/** Keep the previous direct handler as a whole-sheet compatibility alias. */
function mtsTransferRetryLinkHistory(){
  return mtsTransferRetryLinkHistoryAll();
}
/** Persist actual API owner and link, then update the partner by the OLD URL. */
function mtsTransferCommit_(sh,map,item,newLink){
  const cell=sh.getRange(item.row,map['ссылка'][0]);
  const oldLink=cell.getDisplayValue().trim(),state=mtsRoomsReadState_(cell);
  if(!state||String(state.sessionId)!==item.sessionId||
     String(state.eventId)!==item.eventId||
     mtsBulkCanonicalLink_(oldLink)!==mtsBulkCanonicalLink_(item.link))
    throw Error('Привязка к событию изменилась; повторите проверку.');
  const targetLink=String(newLink||'').trim();
  if(!/^https:\/\//i.test(targetLink)||!mtsBulkCanonicalLink_(targetLink))
    throw Error('API не вернул проверяемую новую HTTPS-ссылку.');
  const changed=mtsTransferUrlChanged_(oldLink,targetLink);
  const history=mtsTransferLinkHistoryStart_(sh,item,oldLink,targetLink);
  try{
    if(changed)cell.setValue(targetLink);
    state.ownerId=String(item.target.id);
    state.ownerEmail=item.target.email;
    state.room=item.target.number;
    state.link=changed?targetLink:oldLink;
    mtsRoomsSaveState_(cell,state);
    sh.getRange(item.row,map['аккаунт'][0]).setValue(item.target.email);
    if(changed&&item.localOnly){
      mtsTransferLinkHistoryFinish_(history,'Готово','Восстановлены локальные данные по API. Ссылка партнёра не изменялась.');
    }else if(changed){
      const partner=mtsPartnerReplaceLinkForRow_(sh,item.row,oldLink,targetLink);
      mtsTransferLinkHistoryFinish_(history,'Готово',
        partner.backup?'Резервная копия Excel: '+partner.backup:'Ссылка партнёра обновлена или уже совпадает.');
    }else mtsTransferLinkHistoryFinish_(history,'Готово','Владелец обновлён, ссылка не изменилась.');
    mtsTransferJournal_(item,'готово',
      (item.recovery?'Фактический владелец восстановлен в таблице; запрос переноса не отправлялся; ссылка изменилась: ':
        'Смена владельца подтверждена; ссылка изменилась: ')+(changed?'Да':'Нет')+
      '; строка истории '+history.row);
    return {linkChanged:changed};
  }catch(e){
    if(history){try{mtsTransferLinkHistoryFinish_(history,
      changed&&!item.localOnly?'Требуется исправление':'Ошибка сохранения',String(e.message||e));}
      catch(logError){console.warn('Ошибка истории ссылок: '+String(logError));}}
    mtsTransferJournal_(item,'ошибка',
      (item.recovery?'Восстановление локальных данных не завершено: ':
        'Владелец мог измениться в МТС Линк; локальная синхронизация не завершена: ')+
      String(e.message||e).slice(0,240)+
      (history?'; строка истории '+history.row:''));
    if(e&&typeof e==='object')e.mtsTransferJournalWritten=true;
    throw e;
  }
}

/** Only explicit "Нет" is a source; a blank flag must not authorize a move. */
function mtsTransferDisabledSources_(members){
  const {rows}=mtsAccountsRead_();
  const disabled=rows.filter(r=>['нет','false','0'].includes(
    mtsRoomsNormalize_(r.raw[3])));
  if(!disabled.length)throw Error('На листе «МТС Аккаунты» нет аккаунтов с «Использовать» = Нет.');
  const {byEmail}=mtsAccountsMembers_(members),sources=new Map();
  for(const r of disabled){
    const email=mtsTransferEmail_(r.email),member=byEmail.get(email);
    if(!email||!r.id||!member||String(member.id)!==String(r.id))
      throw Error('Аккаунт в строке '+r.row+' листа «МТС Аккаунты» не подтверждён. '+
        'Укажите email и выполните «Обновить аккаунты из МТС Линк».');
    sources.set(email,{email,id:String(member.id)});
  }
  return sources;
}

function mtsTransferOwnerPlan_(options){
  const scope=options.scope,mode=options.mode||'disabled';
  if(scope!=='selected'&&scope!=='all')throw Error('Неизвестный режим переноса владельца.');
  if(!['disabled','manual'].includes(mode)||(mode==='manual'&&scope!=='selected'))
    throw Error('Ручная смена владельца доступна только для выделенных встреч.');

  const sh=mtsMeetingMaster_();
  if(scope==='selected'&&SpreadsheetApp.getActiveSheet().getSheetId()!==sh.getSheetId())
    throw Error('Для выделенных строк откройте основной лист со встречами.');
  const map=mtsRoomsHeaderMap_(sh);
  if(map['ссылка'].length!==1||map['аккаунт'].length!==1)
    throw Error('Нужны ровно по одному столбцу «ссылка» и «аккаунт».');
  const rows=scope==='all'
    ?Array.from({length:Math.max(0,sh.getLastRow()-1)},(_,i)=>i+2)
    :mtsBulkRows_(sh,'selected');
  const members=mtsRoomsListAll_('organization/members');
  const sources=mode==='manual'?new Map():mtsTransferDisabledSources_(members);
  const memberById=mode==='manual'?mtsAccountsMembers_(members).byId:null;
  const targets=mtsAccountsSelected_(members,false)
    .filter(m=>m.number!=null&&m.number>=MTS_ROOMS.firstRoom&&
      m.number<=MTS_ROOMS.lastRoom)
    .sort((a,b)=>a.number-b.number);
  if(!targets.length)throw Error('Нет разрешённых комнат '+MTS_ROOMS.firstRoom+
    '–'+MTS_ROOMS.lastRoom+' на листе «МТС Аккаунты».');
  const meetings=mtsRoomsListAll_('eventsessions/endless');
  const index=mtsBulkMeetingIndex_(meetings);
  const disabledById=new Map([...sources.values()].map(x=>[x.id,x]));
  const counts=mtsAccountsCount_(meetings);
  const capacity=new Map(targets.map(m=>[String(m.id),
    Math.max(0,MTS_ROOMS.standardLimit-(counts.get(String(m.id))||0))]));
  if(![...capacity.values()].some(n=>n>0))
    throw Error('У всех разрешённых рабочих комнат достигнут лимит встреч ('+
      MTS_ROOMS.standardLimit+').');
  const byEvent=new Map();
  meetings.forEach(m=>{
    if(m.eventId==null)return;
    const key=String(m.eventId);
    byEvent.set(key,(byEvent.get(key)||0)+1);
  });
  const seen=new Set(),eligible=[],issues=[];
  let skipped=0;
  for(const row of rows){
    try{
      const recorded=mtsTransferEmail_(mtsRoomsCell_(sh,row,map['аккаунт'][0]));
      const cell=sh.getRange(row,map['ссылка'][0]);
      const link=cell.getDisplayValue().trim();
      if(!link){skipped++;continue;}
      const state=mtsRoomsReadState_(cell);
      const matched=mtsBulkMatchMeeting_(link,index);
      const meeting=state&&state.sessionId&&index.byId.get(String(state.sessionId))||matched.meeting;
      if(!meeting){
        if(mode==='manual'||sources.has(recorded))issues.push('Строка '+row+': '+matched.reason);
        else skipped++;
        continue;
      }
      const actualOwnerId=String(meeting.createdByUser&&meeting.createdByUser.id||'');
      const member=mode==='manual'?memberById.get(actualOwnerId):null;
      const source=mode==='manual'?
        (member&&member.email?{id:actualOwnerId,email:mtsTransferEmail_(member.email)}:null):
        disabledById.get(actualOwnerId);
      if(!source){
        if(mode==='manual')issues.push('Строка '+row+': фактический владелец не подтверждён в организации.');
        else skipped++;
        continue;
      }
      if(mode==='manual'&&(!matched.meeting||String(matched.meeting.id)!==String(meeting.id))){
        issues.push('Строка '+row+': текущая ссылка не подтверждает сохранённую сессию. Сначала выполните «Привязать существующие».');
        continue;
      }
      const eventId=String(meeting.eventId||''),sessionId=String(meeting.id);
      if(!/^\d+$/.test(eventId)||!/^\d+$/.test(sessionId)){
        issues.push('Строка '+row+': API не вернул числовые ID встречи.');continue;
      }
      if(!mtsBulkCanonicalLink_(meeting.link)){
        issues.push('Строка '+row+': API не вернул проверяемую HTTPS-ссылку.');continue;
      }
      if(seen.has(sessionId)){
        issues.push('Строка '+row+': одна встреча указана в нескольких строках.');continue;
      }
      seen.add(sessionId);
      if((byEvent.get(eventId)||0)!==1){
        issues.push('Строка '+row+': у мероприятия несколько сессий; перенос затронет их все.');continue;
      }
      if(!state||String(state.sessionId)!==sessionId||
         String(state.eventId)!==eventId||
         mtsBulkCanonicalLink_(state.link)!==mtsBulkCanonicalLink_(link)){
        issues.push('Строка '+row+': нет корректной привязки ссылки к ID/владельцу. '+
          'Сначала выполните «Привязать существующие».');continue;
      }
      eligible.push({row,sourceEmail:source.email,sourceId:source.id,
        recordedEmail:recorded,eventId,sessionId,link,apiLink:String(meeting.link||'')});
    }catch(e){
      issues.push('Строка '+row+': ошибка проверки — '+String(e.message||e));
    }
  }
  const candidates=[];
  for(const item of eligible){
    if(scope==='all'&&candidates.length>=MTS_OWNER_TRANSFER.maxBatch)break;
    const target=targets.find(m=>capacity.get(String(m.id))>0&&
      (mode!=='manual'||String(m.id)!==item.sourceId));
    if(!target){
      if(mode!=='manual')break;
      issues.push('Строка '+item.row+': нет другого разрешённого аккаунта со свободным лимитом.');
      continue;
    }
    candidates.push({...item,target});
    capacity.set(String(target.id),capacity.get(String(target.id))-1);
  }
  return {scope,mode,disabledOwners:sources.size,
    sh,map,eligible:eligible.length,skipped,candidates,issues};
}

function mtsTransferOwnerApply_(previous){
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(30000))throw Error('Перенос владельца: уже выполняется другая операция.');
  const result={moved:0,attempted:0,remaining:0,error:'',errors:[],warnings:[]};
  try{
    // The dialog happens without a lock. Recheck ownership, capacity and IDs after confirmation.
    const plan=mtsTransferOwnerPlan_({scope:previous.scope,mode:previous.mode});
    const fingerprint=p=>JSON.stringify(p.candidates.map(x=>
      [x.row,x.sourceId,x.eventId,x.sessionId,x.target.id,x.link,x.apiLink]));
    if(fingerprint(plan)!==fingerprint(previous))
      throw Error('Список встреч изменился после подтверждения. Проверьте его заново.');
    result.warnings.push(...plan.issues);
    for(const item of plan.candidates){
      result.attempted++;
      try{
        // API is authoritative. First reconcile stale local ownership to the
        // confirmed API source, so a failed move cannot leave a wrong owner.
        const currentCell=plan.sh.getRange(item.row,plan.map['ссылка'][0]);
        const currentState=mtsRoomsReadState_(currentCell);
        if(item.recordedEmail!==item.sourceEmail||String(currentState.ownerId)!==item.sourceId){
          currentState.ownerId=item.sourceId;
          currentState.ownerEmail=item.sourceEmail;
          mtsRoomsSaveState_(currentCell,currentState);
          plan.sh.getRange(item.row,plan.map['аккаунт'][0]).setValue(item.sourceEmail);
        }
        mtsTransferMoveEvent_(item.eventId,item.target.id);
        let verified=false,reason='',verifiedMeeting=null;
        for(let attempt=0;attempt<MTS_OWNER_TRANSFER.verifyAttempts;attempt++){
          const now=mtsRoomsListAll_('eventsessions/endless')
            .find(m=>String(m.id)===item.sessionId);
          if(!now){reason='встреча не найдена в API после переноса';}
          else if(String(now.eventId)!==item.eventId){reason='изменился eventId';break;}
          else if(String(now.createdByUser&&now.createdByUser.id)!==String(item.target.id)){
            reason='API пока не подтвердил нового владельца';
          }else{
            verified=true;
            verifiedMeeting=now;
            break;
          }
          if(attempt+1<MTS_OWNER_TRANSFER.verifyAttempts)Utilities.sleep(1200);
        }
        if(!verified)throw Error(reason||'не удалось подтвердить перенос');
        const saved=mtsTransferCommit_(plan.sh,plan.map,item,verifiedMeeting.link);
        if(saved.linkChanged)result.warnings.push('Строка '+item.row+
          ': ссылка обновлена у нас и у партнёра; изменение записано в историю.');
        result.moved++;
      }catch(e){
        if(!e||!e.mtsTransferJournalWritten)
          mtsTransferJournal_(item,'ошибка',
            'Перенос не подтверждён, результат API может быть неопределённым: '+
            String(e.message||e));
        result.errors.push('Строка '+item.row+': '+String(e.message||e)+
          '. API-запрос мог уже перенести встречу! Проверьте владельца и ссылку вручную.');
        // Never retry this uncertain API operation automatically. Continue with
        // the other selected meetings and report each failure independently.
      }
    }
    result.error=result.errors.join('\n');
    result.remaining=plan.eligible-result.moved;
    return result;
  }finally{lock.releaseLock();}
}

/** Reconcile the table with the actual organisation owner; never call PUT /move.
 * Ordinary recovery only changes local owner metadata. Keep the existing,
 * narrower recovery of a previously transferred meeting with a changed URL.
 */
function mtsTransferRecoverPlan_(scope){
  if(scope!=='selected'&&scope!=='all')throw Error('Неизвестный режим восстановления переноса.');
  const sh=mtsMeetingMaster_();
  if(scope==='selected'&&SpreadsheetApp.getActiveSheet().getSheetId()!==sh.getSheetId())
    throw Error('Для выделенных строк откройте основной лист со встречами.');
  const map=mtsRoomsHeaderMap_(sh);
  if(map['ссылка'].length!==1||map['аккаунт'].length!==1)
    throw Error('Нужны ровно по одному столбцу «ссылка» и «аккаунт».');
  const rows=scope==='all'
    ?Array.from({length:Math.max(0,sh.getLastRow()-1)},(_,i)=>i+2)
    :mtsBulkRows_(sh,'selected');
  const members=mtsRoomsListAll_('organization/members');
  const {byId}=mtsAccountsMembers_(members);
  const numbers=new Map((typeof mtsRoomsFindMembers_==='function'?
    mtsRoomsFindMembers_(members):[]).map(x=>[String(x.id),x.number]));
  const meetings=mtsRoomsListAll_('eventsessions/endless');
  const index=mtsBulkMeetingIndex_(meetings);
  const seen=new Map(),duplicates=new Set(),candidates=[],issues=[];
  let legacy=null;
  function legacySources(){
    if(!legacy){
      try{
        legacy={sources:mtsTransferDisabledSources_(members),
          targets:new Map(mtsAccountsSelected_(members,true)
            .filter(m=>m.number!=null&&m.number>=MTS_ROOMS.firstRoom&&
              m.number<=MTS_ROOMS.lastRoom).map(m=>[String(m.id),m]))};
      }catch(_){legacy={sources:new Map(),targets:new Map()};}
    }
    return legacy;
  }
  for(const row of rows){
    try{
      const recorded=mtsTransferEmail_(mtsRoomsCell_(sh,row,map['аккаунт'][0]));
      const cell=sh.getRange(row,map['ссылка'][0]);
      const link=cell.getDisplayValue().trim();
      if(!link)continue;
      const state=mtsRoomsReadState_(cell);
      if(!state||!/^\d+$/.test(String(state.eventId||''))||
         !/^\d+$/.test(String(state.sessionId||''))||
         mtsBulkCanonicalLink_(state.link)!==mtsBulkCanonicalLink_(link)||
         !mtsBulkCanonicalLink_(link)){
        issues.push('Строка '+row+': нет проверенной привязки к ссылке и ID.');continue;
      }
      const sessionId=String(state.sessionId),eventId=String(state.eventId);
      if(seen.has(sessionId)){
        duplicates.add(sessionId);
        issues.push('Строки '+seen.get(sessionId)+' и '+row+': одна сессия указана несколько раз; обе пропущены.');
        continue;
      }
      seen.set(sessionId,row);
      const now=index.byId.get(sessionId);
      if(!now||String(now.eventId)!==eventId){
        issues.push('Строка '+row+': ID сохранённой встречи не подтверждены API.');continue;
      }
      if((index.byEvent.get(eventId)||[]).length!==1){
        issues.push('Строка '+row+': у мероприятия несколько сессий.');continue;
      }
      const matched=mtsBulkMatchMeeting_(link,index);
      if(!matched.meeting||String(matched.meeting.id)!==sessionId){
        issues.push('Строка '+row+': ссылка не подтверждает сохранённую сессию.');continue;
      }
      const ownerId=String(now.createdByUser&&now.createdByUser.id||'');
      const member=byId.get(ownerId),email=mtsTransferEmail_(member&&member.email);
      if(!/^\d+$/.test(ownerId)||!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)){
        issues.push('Строка '+row+': фактический владелец не подтверждён в организации.');continue;
      }
      const sourceId=String(state.ownerId||''),
        sourceEmail=recorded||mtsTransferEmail_(state.ownerEmail),
        noteEmail=mtsTransferEmail_(state.ownerEmail),
        apiLink=String(now.link||'').trim();
      if(!/^https:\/\//i.test(apiLink)||!mtsBulkCanonicalLink_(apiLink)){
        issues.push('Строка '+row+': API не вернул проверяемую HTTPS-ссылку.');continue;
      }
      const linkChanged=mtsTransferUrlChanged_(link,apiLink);
      if(sourceId===ownerId&&recorded===email&&noteEmail===email&&!linkChanged)continue;
      let target={id:ownerId,email,number:numbers.get(ownerId)||null};
      let localOnly=true;
      if(linkChanged){
        // Verify the new URL independently, too. Never infer identity from its owner alias.
        const remoteMatch=mtsBulkMatchMeeting_(apiLink,index);
        if(!remoteMatch.meeting||String(remoteMatch.meeting.id)!==sessionId||
           String(remoteMatch.meeting.eventId)!==eventId){
          issues.push('Строка '+row+': новая ссылка API не подтверждает сохранённую встречу.');continue;
        }
        // Keep the existing interrupted-transfer recovery when it qualifies.
        // For all other discrepancies, update only the master sheet.
        const old=legacySources(),source=old.sources.get(recorded),room=old.targets.get(ownerId);
        if(source&&room&&source.id!==ownerId&&
           (sourceId===source.id||sourceId===ownerId)){
          target=room;
          localOnly=false;
        }
      }
      candidates.push({row,sourceId,sourceEmail,recorded,noteEmail,target,
        eventId,sessionId,link,apiLink,recovery:true,linkChanged,localOnly});
    }catch(e){
      issues.push('Строка '+row+': ошибка проверки — '+String(e.message||e));
    }
  }
  const eligible=candidates.filter(x=>!duplicates.has(x.sessionId));
  return {scope,sh,map,candidates:eligible.slice(0,MTS_OWNER_TRANSFER.maxBatch),
    issues,remaining:Math.max(0,eligible.length-MTS_OWNER_TRANSFER.maxBatch)};
}
function mtsTransferRecoverApply_(previous){
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(30000))throw Error('Восстановление владельцев: другая операция выполняется.');
  try{
    const plan=mtsTransferRecoverPlan_(previous.scope);
    const fingerprint=p=>JSON.stringify(p.candidates.map(x=>
      [x.row,x.sourceId,x.sourceEmail,x.recorded,x.noteEmail,x.eventId,x.sessionId,
        x.target.id,x.target.email,x.target.number,x.link,x.apiLink,x.localOnly]));
    if(fingerprint(plan)!==fingerprint(previous))
      throw Error('Владельцы изменились после подтверждения; повторите проверку.');
    const result={recovered:0,warnings:[],errors:[],issues:plan.issues,remaining:plan.remaining};
    for(const item of plan.candidates){
      try{
        const cell=plan.sh.getRange(item.row,plan.map['ссылка'][0]);
        const state=mtsRoomsReadState_(cell);
        if(!state||String(state.sessionId)!==item.sessionId||
           String(state.eventId)!==item.eventId||
           String(state.ownerId||'')!==item.sourceId||
           mtsTransferEmail_(state.ownerEmail)!==item.noteEmail||
           mtsTransferEmail_(mtsRoomsCell_(plan.sh,item.row,plan.map['аккаунт'][0]))!==item.recorded||
           String(cell.getDisplayValue()).trim()!==item.link||
           mtsBulkCanonicalLink_(state.link)!==mtsBulkCanonicalLink_(item.link))
          throw Error('Данные таблицы изменились после подтверждения.');
        const saved=mtsTransferCommit_(plan.sh,plan.map,item,item.apiLink);
        if(saved.linkChanged)result.warnings.push('Строка '+item.row+
          (item.localOnly?': актуальная ссылка записана только в основной лист; партнёры не изменялись.':
            ': новая ссылка записана у нас и у партнёра, история сохранена.'));
        result.recovered++;
      }catch(e){
        const detail=String(e.message||e);
        if(!e.mtsTransferJournalWritten)mtsTransferJournal_(item,'ошибка',
          'Восстановление локальных данных не завершено: '+detail);
        result.errors.push('Строка '+item.row+': '+detail);
      }
    }
    return result;
  }finally{lock.releaseLock();}
}
function mtsTransferRecover_(scope){
  const ui=SpreadsheetApp.getUi();
  try{
    const plan=mtsTransferRecoverPlan_(scope);
    const issueText=plan.issues.length?'\nПропущено при проверке: '+plan.issues.length+
      '\n'+plan.issues.slice(0,12).join('\n'):'';
    if(!plan.candidates.length){
      ui.alert('Нет подтверждённых расхождений владельцев для исправления.'+issueText);return;
    }
    const list=plan.candidates.map(x=>'Строка '+x.row+': '+(x.sourceEmail||'не указан')+
      ' (ID '+x.sourceId+') → '+x.target.email+' (ID '+x.target.id+')'+
      (x.linkChanged?'\nСтарая ссылка: '+x.link+'\nAPI: '+x.apiLink+
        (x.localOnly?'\nТолько основной лист.':'\nВосстановление прежнего переноса, включая партнёра.'):'')).join('\n');
    const changed=plan.candidates.filter(x=>x.linkChanged&&!x.localOnly).length;
    const localChanged=plan.candidates.filter(x=>x.linkChanged&&x.localOnly).length;
    if(ui.alert('Восстановить фактических владельцев в таблице',
      'Исправить локальные данные '+plan.candidates.length+' встреч по API. '+
      'Встречи и владельцы в МТС Линк НЕ изменяются.\n'+list+
      (localChanged?'\n\nДля '+localChanged+' встреч актуальный URL будет записан только в основной лист.':'')+
      (changed?'\n\nДля '+changed+' ранее перенесённых встреч будет восстановлена синхронизация ссылки у нас и у партнёра.':
        '\n\nТаблицы партнёров не изменяются.')+
      issueText+(plan.remaining?'\nОсталось за пределом пакета: '+plan.remaining:'')+
      '\nПродолжить?',ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
    const result=mtsTransferRecoverApply_(plan);
    const notes=[...result.errors,...result.warnings];
    ui.alert('Согласовано владельцев: '+result.recovered+
      '\nОшибок записи: '+result.errors.length+
      (result.remaining?'\nОсталось: '+result.remaining+'. Повторите команду.':'')+
      (notes.length?'\n'+notes.slice(0,18).join('\n'):'')+issueText+
      '\nЗапросы переноса в МТС Линк не отправлялись.');
    return result;
  }catch(e){ui.alert('Восстановление отменено: '+String(e.message||e));throw e;}
}
function mtsTransferRecoverSelected(){return mtsTransferRecover_('selected');}
function mtsTransferRecoverAll(){return mtsTransferRecover_('all');}

function mtsTransferOwnerPrompt_(scope,mode='disabled'){
  const ui=SpreadsheetApp.getUi();
  try{
    const plan=mtsTransferOwnerPlan_({scope,mode});
    if(!plan.candidates.length){
      ui.alert('Нет встреч, которые можно безопасно перенести. '+
        'Другие строки не менялись.'+(plan.issues.length?
        '\nТребуют внимания:\n'+plan.issues.slice(0,12).join('\n')+
        (plan.issues.length>12?'\nОстальных проблем: '+(plan.issues.length-12):''):''));return;
    }
    const list=plan.candidates.slice(0,20).map(x=>'Строка '+x.row+': '+x.sourceEmail+
      ' / '+x.sessionId+' → Комната '+x.target.number).join('\n');
    const answer=ui.alert('Подтвердите перенос владельца',
      (mode==='manual'?'Источники: только выделенные встречи, независимо от флага текущего владельца. Новый владелец отличается от текущего.\n':
        'Источники: аккаунты с «Использовать» = Нет ('+plan.disabledOwners+').\n')+
      'Запланировано '+plan.candidates.length+' встреч (из '+plan.eligible+' подходящих).\n'+
      (scope==='all'?'В режиме всего листа — не более '+MTS_OWNER_TRANSFER.maxBatch+' за запуск.\n':'')+
      list+(plan.candidates.length>20?'\nИ ещё '+(plan.candidates.length-20)+' встреч.':'')+
      (plan.issues.length?'\nПроблемных строк будет пропущено: '+plan.issues.length+'.':'')+
      '\n\nЭто изменит владельца в МТС Линк! Если API изменит ссылку, '+
      'она будет обновлена у нас и у партнёра, а прежняя сохранится в истории. '+
      'Для Excel создаётся резервная копия. Ошибка отдельной строки не остановит остальные. '+
      'Продолжить?',ui.ButtonSet.YES_NO);
    if(answer!==ui.Button.YES)return;
    const result=mtsTransferOwnerApply_(plan);
    const notes=[...result.errors,...result.warnings];
    ui.alert('Перенесено: '+result.moved+' из '+result.attempted+' попыток'+
      '\nОшибок переноса: '+result.errors.length+
      '\nПропущено при проверке: '+plan.issues.length+
      '\nОсталось подходящих: '+result.remaining+
      (notes.length?'\nТребуют внимания:\n'+notes.slice(0,18).join('\n')+
        (notes.length>18?'\nОстальных сообщений: '+(notes.length-18):''):
        '\nВладельцы и ID подтверждены.')+
      (result.remaining?(mode==='manual'?'\nПеред повтором выделите только ещё не перенесённые встречи; не повторяйте неопределённые операции без проверки МТС.':'\nДля оставшихся встреч повторите команду.') :''));
  }catch(e){ui.alert('Перенос отменён: '+String(e.message||e));throw e;}
}
function mtsTransferOwnerSelected(){return mtsTransferOwnerPrompt_('selected');}
function mtsTransferOwnerAll(){return mtsTransferOwnerPrompt_('all');}

/** Explicit operator action only; never use this mode for all rows or automation. */
function mtsTransferOwnerManualSelected(){return mtsTransferOwnerPrompt_('selected','manual');}

/** Shared move operation. Callers verify event identity, scope, lock and confirmation. */
function mtsTransferMoveEvent_(eventId,ownerId){
  if(!/^[1-9]\d*$/.test(String(eventId))||!/^[1-9]\d*$/.test(String(ownerId)))
    throw Error('Для переноса нужны числовые ID мероприятия и владельца.');
  return mtsRoomsApi_('put','organization/events/'+encodeURIComponent(eventId)+'/move',
    {userId:String(ownerId)});
}
