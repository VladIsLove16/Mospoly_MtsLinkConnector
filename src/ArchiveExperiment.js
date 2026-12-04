/** Manual pilot only. Never transfer permanent, active, recurring or main-sheet meetings. */
const MTS_ARCHIVE_EXP_KEY='MTS_ARCHIVE_EXPERIMENT_V1';
function mtsArchiveExpId_(v){return /^[1-9]\d*$/.test(String(v||''))?String(v):'';}
function mtsArchiveExpOwner_(o){
  const values=[o?.createUserId,o?.createUser?.id,o?.createdByUser?.id].filter(x=>x!=null&&String(x)!=='');
  const ids=values.map(mtsArchiveExpId_);
  if(!ids.length||ids.some(x=>!x||x!==ids[0]))throw Error('API не подтвердил однозначный ID владельца мероприятия.');
  return ids[0];
}
function mtsArchiveExpDay_(date,delta){
  const d=new Date(String(date||'').slice(0,10)+'T00:00:00Z');
  if(!Number.isFinite(d.getTime()))throw Error('Не удалось определить дату сессии или записи.');
  return new Date(d.getTime()+delta*86400000).toISOString().slice(0,10);
}
function mtsArchiveExpSessionIds_(event){
  if(!Array.isArray(event?.eventSessions))throw Error('API не вернул состав серии.');
  const ids=event.eventSessions.map(x=>mtsArchiveExpId_(typeof x==='object'?x?.id:x));
  if(ids.some(x=>!x)||new Set(ids).size!==ids.length)throw Error('Неоднозначный состав серии.');
  return ids;
}
function mtsArchiveExpSingle_(event,sid){
  const ids=mtsArchiveExpSessionIds_(event);
  const rule=String(event.rule||'').toUpperCase().split(';').filter(Boolean).sort().join(';');
  if(ids.length!==1||ids[0]!==sid||rule!=='COUNT=1;FREQ=DAILY')
    throw Error('Не подтверждено разовое мероприятие с единственной сессией. Перенос запрещён.');
}
function mtsArchiveExpSelected_(){
  const {book,sh}=mtsArchiveExistingSheet_(),active=SpreadsheetApp.getActiveSheet(),r=SpreadsheetApp.getActiveRange();
  if(!active||active.getSheetId()!==sh.getSheetId())throw Error('Откройте «МТС Архив записей».');
  if(!r||r.getNumRows()!==1||r.getRow()<2||r.getRow()>sh.getLastRow())throw Error('Выберите одну строку архива.');
  const c=mtsRecContext_(sh,r.getRow()),sid=mtsArchiveExpId_(c.get('ID сессии')),rid=mtsArchiveExpId_(c.get('ID записи'));
  if(!sid||!rid)throw Error('Нужны числовые ID сессии и записи.');
  return {book,sh,c,sid,rid,bookId:book.getId(),row:r.getRow()};
}
function mtsArchiveExpLock_(fn){
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(30000))throw Error('Другая операция Apps Script выполняется; запрос не отправлен.');
  try{return fn();}finally{lock.releaseLock();}
}
function mtsArchiveExpState_(){
  const raw=PropertiesService.getScriptProperties().getProperty(MTS_ARCHIVE_EXP_KEY);
  if(!raw)return null;
  let s;try{s=JSON.parse(raw);}catch(_){throw Error('Повреждён журнал эксперимента.');}
  if(!s||s.version!==1||!s.bookId||![s.eventId,s.sid,s.rid,s.original,s.target].every(mtsArchiveExpId_)||
     s.original===s.target||!['move-sent','moved','restore-sent'].includes(s.phase))
    throw Error('Некорректный журнал эксперимента; требуется ручная сверка.');
  return s;
}
function mtsArchiveExpSave_(s){
  const props=PropertiesService.getScriptProperties();
  if(s)props.setProperty(MTS_ARCHIVE_EXP_KEY,JSON.stringify(s));else props.deleteProperty(MTS_ARCHIVE_EXP_KEY);
}
function mtsArchiveExpSame_(s,sel,eventId){
  return s&&s.bookId===sel.bookId&&s.sid===sel.sid&&s.rid===sel.rid&&s.eventId===eventId;
}
function mtsArchiveExpFresh_(sel){
  if(sel.c.get('ID записи')!==sel.rid||sel.c.get('ID сессии')!==sel.sid)throw Error('Строка изменилась после подтверждения.');
}
function mtsArchiveExpRecord_(sel){
  const date=sel.c.get('Дата записи');
  const route='records?from='+encodeURIComponent(mtsArchiveExpDay_(date,-1)+' 00:00:00')+
    '&to='+encodeURIComponent(mtsArchiveExpDay_(date,1)+' 23:59:59')+
    '&id='+encodeURIComponent(sel.rid)+'&limit=10&offset=0';
  const list=mtsRoomsItems_(mtsRoomsApi_('get',route));
  if(list.length!==1||String(list[0].id)!==sel.rid||String(list[0].eventSession?.id)!==sel.sid||
     [true,1,'true','1'].includes(list[0].isDeleted))
    throw Error('API не подтвердил существование выбранной онлайн-записи в этой сессии.');
  return list[0];
}
function mtsArchiveExpEventId_(sel,session,owner,forced){
  const direct=mtsArchiveExpId_(session.eventId||session.event?.id),saved=mtsArchiveExpId_(sel.c.get('ID мероприятия'));
  if((forced&&direct&&forced!==direct)||(direct&&saved&&direct!==saved)||(forced&&saved&&forced!==saved))
    throw Error('eventId сессии расходится с сохранённым.');
  if(forced||direct||saved)return forced||direct||saved;
  const from=mtsArchiveExpDay_(session.startsAt,-1),to=mtsArchiveExpDay_(session.startsAt,1);
  const schedule=mtsRoomsListAll_('users/'+owner+'/events/schedule?from='+encodeURIComponent(from+' 00:00:00')+
    '&to='+encodeURIComponent(to+' 23:59:59'));
  const matches=schedule.filter(e=>Array.isArray(e.eventSessions)&&
    e.eventSessions.some(x=>String(typeof x==='object'?x?.id:x)===sel.sid));
  if(matches.length!==1||!mtsArchiveExpId_(matches[0].id))throw Error('Не удалось однозначно определить eventId по расписанию владельца.');
  return String(matches[0].id);
}
function mtsArchiveExpDetails_(sel,forced,requireRecord=true){
  mtsArchiveExpFresh_(sel);
  const session=mtsRoomsApi_('get','eventsessions/'+sel.sid);
  if(String(session?.id||'')!==sel.sid||String(session.status||'').toUpperCase()!=='STOP')
    throw Error('Не подтверждена завершённая сессия со статусом STOP.');
  if(session.endsAt&&(!Number.isFinite(Date.parse(session.endsAt))||Date.parse(session.endsAt)>Date.now()))
    throw Error('Время завершения не подтверждено.');
  const ownerId=mtsArchiveExpOwner_(session);
  const eventId=mtsArchiveExpEventId_(sel,session,ownerId,forced);
  const event=mtsRoomsApi_('get','organization/events/'+eventId);
  if(String(event?.id||'')!==eventId||mtsArchiveExpOwner_(event)!==ownerId)
    throw Error('Серия и сессия не подтверждают одного владельца.');
  mtsArchiveExpSingle_(event,sel.sid);
  const nested=event.eventSessions[0];
  if(typeof nested==='object'&&nested.status&&String(nested.status).toUpperCase()!=='STOP')
    throw Error('Состояние сессии в серии не подтверждает завершение.');
  if(mtsRoomsListAll_('eventsessions/endless').some(x=>String(x.id)===sel.sid||String(x.eventId)===eventId))
    throw Error('Это постоянная встреча. Архивный перенос запрещён.');
  if([...mtsAutoIndex_().values()].some(x=>String(x.sessionId)===sel.sid||String(x.eventId)===eventId))
    throw Error('Мероприятие связано с основным листом. Архивный перенос запрещён.');
  const main=sel.book.getSheetByName(MTS_REC.sheetName);
  if(main&&mtsRecExistingIds_(main).has(sel.rid))throw Error('Запись уже в основном журнале. Архивный эксперимент запрещён.');
  const members=mtsRoomsListAll_('organization/members'),owner=mtsArchiveOwner_(members,ownerId);
  let record=null;
  if(requireRecord)record=mtsArchiveExpRecord_(sel);
  else try{record=mtsArchiveExpRecord_(sel);}catch(_){}
  const observed=record?.eventSession?.createUser||record?.eventSession?.createdByUser||{};
  return {eventId,owner,members,record,recordOwner:String(observed.id||''),recordEmail:String(observed.email||'')};
}
function mtsArchiveExpWrite_(sel,p,note){
  mtsArchiveExpFresh_(sel);
  const c=sel.c;
  if(p.eventId)c.set('ID мероприятия',p.eventId);
  if(!p.conversionOnly)c.set('Тип встречи','Разовая');
  c.set('Владелец по API',p.owner.email);
  c.set('ID владельца по API',p.owner.id);
  c.set('Источник сведений о владельце',p.conversionOnly?'GET session: текущий владелец сессии':'GET event и session: текущий владелец мероприятия');
  if(note)c.set('Комментарий',note);
  if(p.record){
    const f=mtsRecSourceFields_(p.record);
    for(const n of ['Длительность записи, с','Размер исходной записи, байт'])
      if(!(Number(c.get(n))>0)&&Number(f[n])>0)c.set(n,Number(f[n]));
  }
}
function mtsArchiveExpDescribe_(sel,p){
  return 'ID мероприятия: '+p.eventId+'\nID сессии: '+sel.sid+'\nID записи: '+sel.rid+
    '\nТекущий владелец мероприятия: '+p.owner.email+' ('+p.owner.id+')'+
    '\nСоздатель сессии в ответе /records: '+(p.recordEmail||p.recordOwner||'не указан')+
    '\nОнлайн-запись: '+(p.record?'подтверждена':'не подтверждена');
}
function mtsArchiveExpRemote_(includeCompleted=false){
  const from=new Date(Date.now()-89*86400000).toISOString().slice(0,10);
  return mtsRoomsListAll_('converted-records?from='+from+(includeCompleted?'':'&isUncompleted=true'));
}
function mtsArchiveExpActive_(x){
  const state=String(x?.state||'').toLowerCase();
  return !/^(completed|failed|error|canceled|cancelled)$/.test(state);
}
function mtsArchiveExpExact_(history,sel){
  const rows=history.filter(x=>String(x.recordFile?.id||'')===sel.rid);
  if(rows.some(x=>String(x.recordFile?.eventSession?.id||'')!==sel.sid||!mtsArchiveExpId_(x.id)))
    throw Error('Неоднозначная принадлежность конвертации.');
  return rows.sort((a,b)=>String(b.fileSystem?.createAt||b.createAt||'').localeCompare(String(a.fileSystem?.createAt||a.createAt||'')));
}
function mtsArchiveExpNoActiveSession_(history,sel){
  if(history.some(x=>mtsArchiveExpActive_(x)&&String(x.recordFile?.eventSession?.id||'')===sel.sid))
    throw Error('В этой сессии есть незавершённая конвертация; перенос пока запрещён.');
  const c=sel.c,status=c.get('Статус конвертации');
  if(/^(waiting|processing|запрос отправлен|ошибка запуска|конвертация уже выполняется)/i.test(status))
    throw Error('В архиве есть активная или неопределённая конвертация. Сначала проверьте её.');
}
function mtsArchiveExpInspect_(){
  const sel=mtsArchiveExpSelected_();
  return mtsArchiveExpLock_(()=>{
    const state=mtsArchiveExpState_(),p=mtsArchiveExpDetails_(sel,state&&state.sid===sel.sid?state.eventId:'');
    if(mtsArchiveExpSame_(state,sel,p.eventId)&&state.phase==='move-sent'&&p.owner.id===state.target){
      state.phase='moved';mtsArchiveExpSave_(state);
    }
    const exact=mtsArchiveExpExact_(mtsArchiveExpRemote_(),sel);
    mtsArchiveExpWrite_(sel,p,'Проверено API. '+(exact.length?'Найдена история конвертаций: '+exact.length:'В доступной истории конвертаций не найдено.'));
    return {text:mtsArchiveExpDescribe_(sel,p)+'\nКонвертаций в доступной истории: '+exact.length+
      (state?'\nЖурнал эксперимента: '+state.phase+'; мероприятие '+state.eventId:'')};
  });
}
function mtsArchiveExperimentInspect(){return mtsArchiveExpMenu_(()=>{const r=mtsArchiveExpInspect_();SpreadsheetApp.getUi().alert(r.text);return r;});}
function mtsArchiveExpMenu_(fn){try{return fn();}catch(e){mtsRoomsError_(e);throw e;}}
function mtsArchiveExperimentMove(){return mtsArchiveExpMenu_(()=>{
  if(typeof mtsArchiveQueueAssertIdle_==='function')mtsArchiveQueueAssertIdle_();
  const sel=mtsArchiveExpSelected_(),ui=SpreadsheetApp.getUi();
  const pre=mtsArchiveExpLock_(()=>{
    if(typeof mtsArchiveQueueAssertIdle_==='function')mtsArchiveQueueAssertIdle_();
    if(mtsArchiveExpState_())throw Error('Уже есть незавершённый эксперимент. Сначала восстановите исходного владельца.');
    const p=mtsArchiveExpDetails_(sel);
    mtsArchiveExpNoActiveSession_(mtsArchiveExpRemote_(),sel);
    return p;
  });
  const val=mtsArchivePrompt_(ui,'Новый владелец','Email или ID разрешённого аккаунта на листе «МТС Аккаунты»:');
  if(val===null)return {canceled:true};
  const target=mtsArchiveOwner_(pre.members,val);
  if(target.id===pre.owner.id)throw Error('Выберите другой аккаунт.');
  if(ui.alert('Временный перенос мероприятия',mtsArchiveExpDescribe_(sel,pre)+
    '\nНовый владелец: '+target.email+'\nПеренос затронет ВСЕ записи этого мероприятия. Возможность обратного переноса и смены лимита конвертации не гарантируется. Продолжить?',
    ui.ButtonSet.YES_NO)!==ui.Button.YES)return {canceled:true};
  const result=mtsArchiveExpLock_(()=>{
    if(typeof mtsArchiveQueueAssertIdle_==='function')mtsArchiveQueueAssertIdle_();
    if(mtsArchiveExpState_())throw Error('Уже есть незавершённый эксперимент.');
    const p=mtsArchiveExpDetails_(sel,pre.eventId);
    if(p.owner.id!==pre.owner.id)throw Error('Владелец изменился после подтверждения.');
    if(!mtsAccountsSelected_(p.members,false).some(x=>x.id===target.id&&x.email===target.email))
      throw Error('Целевой аккаунт не подтверждён как разрешённый.');
    mtsArchiveExpNoActiveSession_(mtsArchiveExpRemote_(),sel);
    const s={version:1,bookId:sel.bookId,eventId:p.eventId,sid:sel.sid,rid:sel.rid,
      original:p.owner.id,target:target.id,phase:'move-sent'};
    mtsArchiveExpSave_(s);
    sel.c.set('Комментарий','Перенос отправляется; исходный владелец '+p.owner.email+' (ID '+s.original+'); новый ID '+s.target);
    SpreadsheetApp.flush();
    mtsTransferMoveEvent_(p.eventId,target.id);
    const after=mtsArchiveExpDetails_(sel,p.eventId,false);
    if(after.owner.id!==target.id)throw Error('Новый владелец ещё не подтверждён; повторять PUT нельзя. Выполните проверку.');
    s.phase='moved';mtsArchiveExpSave_(s);
    mtsArchiveExpWrite_(sel,after,'Перенос подтверждён. Исходный ID '+s.original+'; новый ID '+s.target);
    return {text:mtsArchiveExpDescribe_(sel,after)+'\nИсходный владелец сохранён для возврата.'};
  });
  ui.alert(result.text);return result;
});}
function mtsArchiveExperimentRestore(){return mtsArchiveExpMenu_(()=>{
  if(typeof mtsArchiveQueueAssertIdle_==='function')mtsArchiveQueueAssertIdle_();
  const sel=mtsArchiveExpSelected_(),ui=SpreadsheetApp.getUi();
  const pre=mtsArchiveExpLock_(()=>{
    if(typeof mtsArchiveQueueAssertIdle_==='function')mtsArchiveQueueAssertIdle_();
    const state=mtsArchiveExpState_();
    if(!state||!mtsArchiveExpSame_(state,sel,state.eventId))throw Error('Для этой записи нет сохранённого эксперимента.');
    const p=mtsArchiveExpDetails_(sel,state.eventId,false);
    if(![state.original,state.target].includes(p.owner.id))throw Error('Владелец изменён третьей стороной.');
    mtsArchiveExpNoActiveSession_(mtsArchiveExpRemote_(),sel);
    if(p.owner.id===state.original&&state.phase==='move-sent')
      throw Error('Исход переноса пока неопределён; автоматический повтор или сброс запрещён.');
    if(p.owner.id===state.target&&state.phase==='restore-sent')
      throw Error('Исход предыдущего возврата пока неопределён; повторять PUT нельзя.');
    return {state,p,original:mtsArchiveOwner_(p.members,state.original)};
  });
  if(ui.alert('Вернуть владельца мероприятия',mtsArchiveExpDescribe_(sel,pre.p)+
    '\nИсходный владелец: '+pre.original.email+'\nПродолжить?',ui.ButtonSet.YES_NO)!==ui.Button.YES)return {canceled:true};
  const result=mtsArchiveExpLock_(()=>{
    if(typeof mtsArchiveQueueAssertIdle_==='function')mtsArchiveQueueAssertIdle_();
    const s=mtsArchiveExpState_();
    if(JSON.stringify(s)!==JSON.stringify(pre.state))throw Error('Журнал эксперимента изменился.');
    let p=mtsArchiveExpDetails_(sel,s.eventId,false);
    if(p.owner.id!==pre.p.owner.id)throw Error('Владелец изменился после подтверждения.');
    mtsArchiveExpNoActiveSession_(mtsArchiveExpRemote_(),sel);
    if(p.owner.id!==s.original){
      s.phase='restore-sent';mtsArchiveExpSave_(s);
      SpreadsheetApp.flush();
      mtsTransferMoveEvent_(s.eventId,s.original);
      p=mtsArchiveExpDetails_(sel,s.eventId,false);
      if(p.owner.id!==s.original)throw Error('Возврат ещё не подтверждён; повторять PUT нельзя.');
    }
    mtsArchiveExpWrite_(sel,p,'Исходный владелец восстановлен. '+(p.record?'Запись найдена.':'Запись не подтверждена; требуется проверка.'));
    mtsArchiveExpSave_(null);
    return {text:mtsArchiveExpDescribe_(sel,p)+'\nИсходный владелец подтверждён.'};
  });
  ui.alert(result.text);return result;
});}
function mtsArchiveExpAdopt_(sel,item){
  if(typeof mtsArchiveQueueRemember_==='function')mtsArchiveQueueRemember_(sel,String(item.id));
  sel.c.set('ID конвертации',String(item.id));
  sel.c.set('Статус конвертации',String(item.state||'waiting').toLowerCase());
  if(typeof mtsRecTimingFromRemote_==='function')mtsRecTimingFromRemote_(sel.c,item);
  const status=mtsRecRefresh_(sel.c);
  if(/^(completed|failed|error|canceled|cancelled)$/i.test(status)&&typeof mtsArchiveQueueForget_==='function')
    mtsArchiveQueueForget_(sel,String(item.id));
  return status;
}
/** Conversion does not move an Event. Validate record identity and the
 * current session owner, independently of series rule or meeting type. */
function mtsArchiveExpConversionDetails_(sel,state){
  mtsArchiveExpFresh_(sel);
  const record=mtsArchiveExpRecord_(sel);
  const session=mtsRoomsApi_('get','eventsessions/'+sel.sid);
  if(String(session?.id||'')!==sel.sid)
    throw Error('API не подтвердил ID сессии выбранной записи.');
  const ownerId=mtsArchiveExpOwner_(session);
  // Never run an archive conversion over a row managed by the main queue.
  const main=sel.book.getSheetByName(MTS_REC.sheetName);
  if(main&&mtsRecExistingIds_(main).has(sel.rid))
    throw Error('Запись уже в основном журнале. Используйте основную очередь конвертации.');
  const saved=mtsArchiveExpId_(sel.c.get('ID мероприятия'));
  const direct=mtsArchiveExpId_(session.eventId||session.event?.id);
  if(saved&&direct&&saved!==direct)throw Error('eventId сессии расходится с сохранённым.');
  const eventId=direct||saved||'';
  const members=mtsRoomsListAll_('organization/members'),owner=mtsArchiveOwner_(members,ownerId);
  if(state&&(state.sid===sel.sid||state.rid===sel.rid||(eventId&&state.eventId===eventId))){
    // A transfer in progress is still guarded by the original strict preflight.
    if(!mtsArchiveExpSame_(state,sel,state.eventId)||state.phase!=='moved')
      throw Error('Для мероприятия существует незавершённый или другой эксперимент переноса.');
    return mtsArchiveExpDetails_(sel,state.eventId);
  }
  const observed=record.eventSession?.createUser||record.eventSession?.createdByUser||{};
  return {eventId,owner,members,record,recordOwner:String(observed.id||''),
    recordEmail:String(observed.email||''),conversionOnly:true};
}
function mtsArchiveExpConvertPlan_(sel,remoteHistory){
  const s=mtsArchiveExpState_();
  const p=mtsArchiveExpConversionDetails_(sel,s);
  if(s&&s.sid===sel.sid&&(s.phase!=='moved'||p.owner.id!==s.target))
    throw Error('Перенос этой встречи не подтверждён.');
  const history=Array.isArray(remoteHistory)?remoteHistory:mtsArchiveExpRemote_(),exact=mtsArchiveExpExact_(history,sel);
  if(exact.filter(mtsArchiveExpActive_).length>1)throw Error('Найдено несколько активных MP4 одной записи; требуется проверка.');
  const existing=exact.find(x=>mtsArchiveExpActive_(x))||exact.find(x=>String(x.state).toLowerCase()==='completed');
  if(existing)return {p,existing};
  const status=sel.c.get('Статус конвертации');
  if(sel.c.get('ID конвертации')||exact.length||/запрос отправлен|ошибка запуска|waiting|processing|completed/i.test(status))
    throw Error('Есть предыдущая попытка конвертации. Сначала выполните проверку; повтор не отправляется.');
  // Existing MP4s may belong to another recording of this session.
  // Only ignore them when the API identifies every source record explicitly.
  const converted=mtsRoomsItems_(mtsRoomsApi_('get','eventsessions/'+sel.sid+'/converted-records'));
  if(converted.some(x=>!mtsArchiveExpId_(x.recordFile?.id)||String(x.recordFile.id)===sel.rid))
    throw Error('Для сессии есть MP4 без подтверждённой принадлежности другой записи. Проверьте в кабинете МТС.');
  return {p,existing:null};
}
function mtsArchiveExpSubmit_(sel,plan){
  if(typeof mtsPriorityGuard_==='function')mtsPriorityGuard_();
  mtsArchiveExpFresh_(sel);
  const c=sel.c;
  mtsArchiveExpWrite_(sel,plan.p);
  c.set('Статус конвертации','Запрос отправлен — проверить');SpreadsheetApp.flush();
  const requestedAt=new Date().toISOString();
  let result;
  try{result=mtsRoomsApi_('post','records/'+sel.rid+'/conversions',{quality:'720',view:'chat'},{retry429:false});}
  catch(e){
    const rejected=mtsRecPostRejection_(e,sel.rid);
    if(rejected.kind==='existing'){
      if(typeof mtsArchiveQueueRemember_==='function')mtsArchiveQueueRemember_(sel,rejected.id);
      c.set('ID конвертации',rejected.id);
      c.set('Статус конвертации','Конвертация уже выполняется');
      c.set('Комментарий','МТС сообщил существующую конвертацию '+rejected.id+' этой записи; требуется сверка статуса.');
      return {status:'Конвертация уже выполняется',id:rejected.id,adopted:true};
    }
    if(['busy','organization','rate'].includes(rejected.kind)){
      const note=mtsRecRejectionNote_(rejected);
      c.set('Комментарий',note);
      c.set('Статус конвертации',rejected.kind==='rate'?'Ожидает API МТС':'Ожидает лимита МТС');
      SpreadsheetApp.flush();
      return {status:c.get('Статус конвертации'),deferred:true,reason:note,kind:rejected.kind};
    }
    c.set('Статус конвертации','Ошибка запуска — проверить вручную');
    c.set('Комментарий',mtsArchiveMetaError_(e));throw e;
  }
  if(!mtsArchiveExpId_(result?.id))throw Error('API не вернул ID конвертации; запрос не повторять.');
  if(typeof mtsArchiveQueueRemember_==='function')mtsArchiveQueueRemember_(sel,String(result.id));
  c.set('ID конвертации',String(result.id));c.set('Статус конвертации','waiting');
  if(typeof mtsRecTimingStart_==='function')mtsRecTimingStart_(c,String(result.id),requestedAt);
  return {status:'waiting',id:String(result.id)};
}
function mtsArchiveExperimentConvert(){return mtsArchiveExpMenu_(()=>{
  if(typeof mtsArchiveQueueAssertIdle_==='function')mtsArchiveQueueAssertIdle_();
  const sel=mtsArchiveExpSelected_(),ui=SpreadsheetApp.getUi();
  const pre=mtsArchiveExpLock_(()=>{if(typeof mtsArchiveQueueAssertIdle_==='function')mtsArchiveQueueAssertIdle_();return mtsArchiveExpConvertPlan_(sel);});
  if(ui.alert('Конвертация архивной записи',mtsArchiveExpDescribe_(sel,pre.p)+
    (pre.existing?'\nНайдена существующая конвертация. Записать её статус?':'\nЗапустить одну конвертацию MP4 (720p, чат)?'),
    ui.ButtonSet.YES_NO)!==ui.Button.YES)return {canceled:true};
  const result=mtsArchiveExpLock_(()=>{
    if(typeof mtsArchiveQueueAssertIdle_==='function')mtsArchiveQueueAssertIdle_();
    const plan=mtsArchiveExpConvertPlan_(sel);
    if(plan.p.eventId!==pre.p.eventId||plan.p.owner.id!==pre.p.owner.id)throw Error('Мероприятие изменилось после подтверждения.');
    if(plan.existing)return {status:mtsArchiveExpAdopt_(sel,plan.existing),adopted:true};
    if(pre.existing)throw Error('Существующая конвертация исчезла; новый запрос не отправлен.');
    if(typeof mtsArchiveQueueCapacity_==='function'&&
      mtsArchiveQueueCapacity_(mtsArchiveQueueRows_(sel.sh),mtsArchiveExpRemote_())>=MTS_ARCHIVE_QUEUE.maxActive)
      throw Error('Архив уже достиг предела '+MTS_ARCHIVE_QUEUE.maxActive+' незавершённых заданий.');
    return mtsArchiveExpSubmit_(sel,plan);
  });
  ui.alert('Статус: '+result.status+(result.id?'\nID конвертации: '+result.id:''));return result;
});}
function mtsArchiveExperimentCheck(){return mtsArchiveExpMenu_(()=>{
  const sel=mtsArchiveExpSelected_();
  const result=mtsArchiveExpLock_(()=>{
    mtsArchiveExpFresh_(sel);
    const history=mtsArchiveExpExact_(mtsArchiveExpRemote_(),sel);
    const saved=sel.c.get('ID конвертации'),match=saved?history.find(x=>String(x.id)===saved):history.find(mtsArchiveExpActive_)||history.find(x=>String(x.state).toLowerCase()==='completed');
    if(!match)throw Error('В доступной истории нет подтверждённой конвертации этой записи. Проверьте кабинет; повторный POST не отправляется.');
    return {status:mtsArchiveExpAdopt_(sel,match),id:String(match.id)};
  });
  SpreadsheetApp.getUi().alert('Статус: '+result.status+'\nID: '+result.id);return result;
});}
