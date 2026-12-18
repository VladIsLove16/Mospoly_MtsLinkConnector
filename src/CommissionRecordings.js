/** Commission register: original meeting link -> confirmed session/record
 * -> metadata -> optional conversion. No owner moves, access changes or storage.
 * Older /j/alias/eventId links are resolved via the documented Event API,
 * NEVER by treating the final URL number as a record or session ID.
 */
const MTS_COMMISSION=Object.freeze({
  sheet:'Комиссионные записи',key:'MTS_COMMISSION_QUEUE_V1',
  handler:'mtsCommissionTick',maxRows:50,runMs:170000,
  pending:['','найдена, не конвертирована','ожидает лимита мтс','ожидает api мтс']
});
function mtsCommissionId_(v){const x=String(v??'');return /^[1-9]\d*$/.test(x)?x:'';}
function mtsCommissionTerminal_(v){return /^(completed|failed|error|canceled|cancelled)$/i.test(String(v||'').trim());}
function mtsCommissionSource_(c){
  const link=c.get('МТС: исходная ссылка');
  if(!/^https:\/\/(?:my\.mts-link\.ru|events\.webinar\.ru)\/(?:j\/)?[^/?#]+\/[1-9]\d*(?:\/session\/[1-9]\d*)?\/?(?:[?#].*)?$/i.test(link))
    throw Error('Нужна исходная ссылка МТС на мероприятие.');
  return link;
}
/** The URL's final legacy number can denote an Event or EventSession.
 * An alternate interpretation is allowed only with API identity evidence.
 * Multiple sessions are acceptable when only one actual recording exists.
 */
function mtsCommissionLinkKey_(v){
  const m=/^https:\/\/(?:my\.mts-link\.ru|events\.webinar\.ru)\/(?:j\/)?([^/?#]+)\/(\d+)(?:\/session\/(\d+))?\/?(?:[?#].*)?$/i.exec(String(v||'').trim());
  return m?m[1].toLowerCase()+'/'+m[2]+(m[3]?'/session/'+m[3]:''):'';
}
function mtsCommissionLookupMiss_(e){
  return [404,406].includes(Number(e?.httpCode));
}
function mtsCommissionSessionRecords_(session,event,members){
  const sid=mtsCommissionId_(session?.id);
  if(!sid||String(session.status||'').toUpperCase()!=='STOP')
    throw Error('МТС не подтвердил завершённую сессию.');
  const ownerId=mtsArchiveExpOwner_(session);
  if(event&&mtsArchiveExpOwner_(event)!==ownerId)throw Error('Владелец серии и сессии различаются.');
  const owner=mtsArchiveOwner_(members,ownerId);
  const start=mtsArchiveExpDay_(session.startsAt||event?.startsAt,-1),
    end=mtsArchiveExpDay_(session.endsAt||session.startsAt||event?.endsAt||event?.startsAt,1);
  if(Date.parse(end)-Date.parse(start)>14*86400000)throw Error('Слишком широкий период сессии; требуется ручная сверка.');
  const records=mtsArchiveSearch_(owner,start,end).filter(r=>String(r.eventSession?.id||'')===sid);
  const files=(Array.isArray(session.files)?session.files:[]).filter(f=>
    String(f.fileType||'').toLowerCase()==='record'&&![true,1,'true','1'].includes(f.isDeleted));
  if(records.length>1||files.length>1)
    throw Error('Найдено несколько записей; выбор автоматически не выполняется.');
  if(files.length===1&&(!records.length||String(files[0].id)!==String(records[0].id)))
    throw Error('ID записи в сессии и списке записей различаются.');
  if(!records.length)return null;
  const record=records[0],rid=mtsCommissionId_(record.id);
  if(!rid)throw Error('Некорректный ID исходной записи.');
  return {rid,sid,record,session,owner};
}
/** Match the exact public meeting path against the original-record URL
 * returned by GET /records. The activity segment is NOT a session ID.
 * No fuzzy title/date matches; no use of owner alias as an account ID. */
function mtsCommissionRecordLinkMatch_(link,record){
  const key=mtsCommissionLinkKey_(link);
  if(!key||key.includes('/session/'))return false;
  const m=/^https:\/\/(?:my\.mts-link\.ru|events\.webinar\.ru)\/(?:j\/)?([^/?#]+)\/(\d+)\/record-new\/(\d+)(?:\/record-file\/(\d+))?\/?(?:[?#].*)?$/i.exec(String(record?.link||'').trim());
  return !!m&&m[1].toLowerCase()+'/'+m[2]===key&&(!m[4]||m[4]===String(record.id));
}
function mtsCommissionPeriod_(folder){
  // A named destination year range is only a search window, not identity.
  const m=/\/(20\d{2})-(20\d{2})\/?$/.exec(String(folder||'').trim());
  if(!m||Number(m[2])-Number(m[1])<0||Number(m[2])-Number(m[1])>2||Number(m[2])>new Date().getFullYear())return null;
  return {from:m[1]+'-01-01',to:m[2]+'-12-31'};
}
function mtsCommissionRecordInventory_(from,to,ownerId,deadline){
  const result=[],seen=new Set(),limit=500;
  // A full, bounded scan, never accept a result from a truncated inventory.
  for(let page=0;page<20;page++){
    if(Date.now()>deadline)throw Error('Поиск записей превысил отведённое время. Уточните период или владельца.');
    const route='records?from='+encodeURIComponent(from+' 00:00:00')+
      '&to='+encodeURIComponent(to+' 23:59:59')+
      (ownerId?'&userId='+encodeURIComponent(ownerId):'')+'&limit='+limit+'&offset='+(page*limit);
    const batch=mtsRoomsItems_(mtsRoomsApi_('get',route));
    if(batch.length>limit)throw Error('API нарушил лимит страницы.');
    for(const r of batch){
      const id=mtsCommissionId_(r?.id);
      if(!id||seen.has(id))throw Error('Список записей изменился при постраничном поиске.');
      seen.add(id);
      const date=String(r.createAt||r.createdAt||'').slice(0,10);
      if(!/^\d{4}-\d{2}-\d{2}$/.test(date)||date<from||date>to)
        throw Error('API вернул запись вне подтверждённого периода.');
      if(![true,1,'true','1'].includes(r.isDeleted))result.push(r);
    }
    if(batch.length<limit)return result;
  }
  throw Error('Более 10000 записей в периоде; нельзя подтвердить единственное совпадение. Уточните владельца или период.');
}
function mtsCommissionArchiveResolve_(link,members,event,opts,reason){
  const deadline=Date.now()+45000,period=opts?.period||null;
  let ownerId='',window=null;
  if(event){
    ownerId=mtsArchiveExpOwner_(event);
    mtsArchiveOwner_(members,ownerId);
    if(event.startsAt){
      const from=mtsArchiveExpDay_(event.startsAt,-1),to=mtsArchiveExpDay_(event.endsAt||event.startsAt,1);
      if(Date.parse(to)>=Date.parse(from)&&Date.parse(to)-Date.parse(from)<=14*86400000)window={from,to};
    }
  }
  if(!window&&!period)throw Error(reason+'; для обратного поиска нужен период записи.');
  const windows=[];
  if(window)windows.push(window);
  else for(let y=Number(period.from.slice(0,4));y<=Number(period.to.slice(0,4));y++)
    windows.push({from:period.from>y+'-01-01'?period.from:y+'-01-01',to:period.to<y+'-12-31'?period.to:y+'-12-31'});
  const matches=new Map();
  for(const w of windows)for(const r of mtsCommissionRecordInventory_(w.from,w.to,ownerId,deadline)){
    if(!mtsCommissionRecordLinkMatch_(link,r))continue;
    if(matches.has(String(r.id)))throw Error('Повтор ID записи в архивном поиске.');
    matches.set(String(r.id),r);
    if(matches.size>1)throw Error('Найдено несколько онлайн-записей с исходной ссылкой; нужна ссылка на конкретную запись.');
  }
  if(matches.size!==1)throw Error(reason+'; в проверенном периоде нет точного совпадения ссылки онлайн-записи.');
  const record=[...matches.values()][0],rid=mtsCommissionId_(record.id),sid=mtsCommissionId_(record.eventSession?.id);
  if(!rid||!sid)throw Error('Архивная запись не содержит подтверждённых ID.');
  const session=mtsRoomsApi_('get','eventsessions/'+encodeURIComponent(sid));
  if(String(session?.id||'')!==sid||String(session.status||'').toUpperCase()!=='STOP')
    throw Error('МТС не подтвердил завершённую сессию архивной записи.');
  const actualOwner=mtsArchiveExpOwner_(session);
  if(ownerId&&actualOwner!==ownerId)throw Error('Владелец сессии расходится с владельцем серии.');
  const owner=mtsArchiveOwner_(members,actualOwner);
  const eventId=mtsCommissionId_(session.eventId||session.event?.id);
  if(event&&eventId&&eventId!==String(event.id))throw Error('Сессия относится к другой серии.');
  const files=(Array.isArray(session.files)?session.files:[]).filter(f=>
    String(f.fileType||'').toLowerCase()==='record'&&![true,1,'true','1'].includes(f.isDeleted));
  if(files.length>1||files.length===1&&String(files[0].id)!==rid)
    throw Error('Состав файлов сессии неоднозначен.');
  return mtsCommissionResolved_(eventId||String(event?.id||''),{rid,sid,record,session,owner},event||session);
}
/** FileReference.id identifies the attachment, NOT the online recording.
 * Docs 19640, 19641, 19612: reference.file.id and typeFile=record.
 * Verify every candidate with the exact ID in GET /records before using it.
 */
function mtsCommissionAttachedRecords_(response){
  if(!Array.isArray(response))throw Error('МТС вернул неподтверждённый формат списка прикреплённых файлов.');
  const result=new Map();
  for(const ref of response){
    const file=ref?.file;
    if(!file||[true,1,'true','1'].includes(ref.isDeleted)||[true,1,'true','1'].includes(file.isDeleted))continue;
    if(String(file.typeFile||'').toLowerCase()!=='record')continue;
    const rid=mtsCommissionId_(file.id);
    if(!rid)throw Error('Прикреплённая онлайн-запись не содержит ID файла.');
    const old=result.get(rid);
    if(old&&old.eventSession?.id!=null&&file.eventSession?.id!=null&&String(old.eventSession.id)!==String(file.eventSession.id))
      throw Error('Противоречивые данные прикреплённой записи.');
    if(!old)result.set(rid,file);
  }
  return [...result.values()];
}
function mtsCommissionAttachmentGet_(route){
  try{return mtsCommissionAttachedRecords_(mtsRoomsApi_('get',route));}
  catch(e){if(mtsCommissionLookupMiss_(e))return [];throw e;}
}
function mtsCommissionAttachmentResolve_(link,members,number,pair){
  const paths=pair?[{route:'eventsessions/'+pair.sessionId+'/files',sid:pair.sessionId}]:
    [{route:'events/'+number+'/files',sid:''},{route:'eventsessions/'+number+'/files',sid:number}];
  for(const path of paths){
    const files=mtsCommissionAttachmentGet_(path.route);
    if(!files.length)continue;
    if(files.length>1)throw Error('Прикреплено несколько онлайн-записей; нужна ссылка на конкретную запись.');
    let file=files[0];
    const rid=mtsCommissionId_(file.id);
    // Creation date limits the exact ID lookup to three days. If absent,
    // ask for the file metadata, never enumerate the entire archive here.
    if(!file.createAt&&!file.createdAt){
      const detail=mtsRoomsApi_('get','fileSystem/file/'+rid);
      if(String(detail?.id||'')!==rid||String(detail.typeFile||'').toLowerCase()!=='record')
        throw Error('МТС не подтвердил тип и ID прикреплённой онлайн-записи.');
      if([true,1,'true','1'].includes(detail.isDeleted))throw Error('Прикреплённая запись удалена.');
      if(file.eventSession?.id!=null&&detail.eventSession?.id!=null&&String(file.eventSession.id)!==String(detail.eventSession.id))
        throw Error('Сессии прикреплённого файла и его метаданных различаются.');
      file={...file,...detail};
    }
    const date=file.createAt||file.createdAt;
    const from=mtsArchiveExpDay_(date,-1),to=mtsArchiveExpDay_(date,1);
    const rows=mtsRoomsItems_(mtsRoomsApi_('get','records?from='+encodeURIComponent(from+' 00:00:00')+
      '&to='+encodeURIComponent(to+' 23:59:59')+'&id='+rid+'&limit=10&offset=0'));
    if(!rows.length)continue; // the attachment alone is not proof of a convertible online recording
    if(rows.length!==1||String(rows[0]?.id||'')!==rid)throw Error('Точный поиск прикреплённой записи вернул неоднозначные ID.');
    const record=rows[0],sid=mtsCommissionId_(record.eventSession?.id);
    if(!sid||[true,1,'true','1'].includes(record.isDeleted))throw Error('Не подтверждена исходная запись или её сессия.');
    if(file.eventSession?.id!=null&&String(file.eventSession.id)!==sid||path.sid&&path.sid!==sid)
      throw Error('Прикреплённая запись относится к другой сессии.');
    // Files can be attached from another event; verify the original URL
    // independently, not merely the fact of attachment.
    const source=pair?String(link).replace(/\/session\/\d+(?=\/?(?:[?#]|$))/i,''):link;
    if(!mtsCommissionRecordLinkMatch_(source,record))
      throw Error('Ссылка исходной онлайн-записи не совпадает с выбранным мероприятием.');
    let session;
    try{session=mtsRoomsApi_('get','eventsessions/'+sid);}
    catch(e){
      if(!mtsCommissionLookupMiss_(e))throw e;
      // Historical sessions may not have a detail object. The exact /records
      // response still confirms the online recording, session ID and owner.
      session=record.eventSession;
    }
    if(String(session?.id||'')!==sid)throw Error('МТС вернул другой ID сессии.');
    if(session.status!=null&&String(session.status).toUpperCase()!=='STOP')
      throw Error('Сессия ещё не завершена.');
    const ownerId=mtsArchiveExpOwner_(session);
    if(record.eventSession?.createUser?.id!=null&&String(record.eventSession.createUser.id)!==ownerId)
      throw Error('Владелец записи и сессии различаются.');
    const owner=mtsArchiveOwner_(members,ownerId);
    const eid=mtsCommissionId_(session.eventId||session.event?.id);
    if(pair&&eid&&eid!==pair.eventId)throw Error('Сессия относится к другой серии.');
    // Preserve the record ID and authoritative viewer URL from GET /records;
    // duration and size can come from the attachment.
    return mtsCommissionResolved_(eid||number,{rid,sid,record:{...file,...record},session,owner},session);
  }
  return null;
}
function mtsCommissionResolve_(link,members,opts){
  const pair=mtsBulkLinkIds_(link),number=pair?.eventId||mtsBulkLegacyEventId_(link);
  if(!mtsCommissionId_(number))throw Error('Не удалось определить ID мероприятия по ссылке.');
  const attached=mtsCommissionAttachmentResolve_(link,members,number,pair);
  if(attached)return attached;
  let event=null, direct=null, eid=number;
  // Legacy number is only a candidate, not an asserted session ID.
  // Never fall back on permission/authentication/rate-limit failures.
  if(!pair){
    try{
      const info=mtsRoomsApi_('get','eventsessions/'+encodeURIComponent(number));
      if(String(info?.id||'')!==number)throw Error('API вернул другой ID сессии.');
      const source=mtsCommissionLinkKey_(link),remote=mtsCommissionLinkKey_(info.link);
      if(source&&remote&&(remote===source||remote===source+'/session/'+number))direct=info;
    }catch(e){if(!mtsCommissionLookupMiss_(e))throw e;}
  }
  if(direct){
    eid=mtsCommissionId_(direct.eventId||direct.event?.id)||number;
  }else{
    try{event=mtsRoomsApi_('get','organization/events/'+encodeURIComponent(number));}
    catch(e){
      if(!mtsCommissionLookupMiss_(e))throw e;
      const reason='Серия '+number+' не найдена (HTTP '+e.httpCode+'); точная ссылка на сессию также не подтверждена.';
      if(!pair&&opts?.period)return mtsCommissionArchiveResolve_(link,members,null,opts,reason);
      throw Error(reason);
    }
    if(String(event?.id||'')!==number)throw Error('МТС не подтвердил ID мероприятия.');
    if(!Array.isArray(event.eventSessions)||!event.eventSessions.length){
      if(!pair)return mtsCommissionArchiveResolve_(link,members,event,opts,'МТС не вернул сессии мероприятия');
      throw Error('МТС не подтвердил состав сессий мероприятия.');
    }
  }
  const ids=direct?[number]:event.eventSessions.map(x=>mtsCommissionId_(typeof x==='object'?x?.id:x));
  if(ids.some(x=>!x)||new Set(ids).size!==ids.length)throw Error('API вернул неоднозначные ID сессий.');
  if(pair&&!ids.includes(pair.sessionId))throw Error('Сессия не входит в серию.');
  let candidates=pair?[pair.sessionId]:ids;
  if(!candidates.length)throw Error('МТС не вернул сессии мероприятия.');
  if(candidates.length>30)throw Error('В серии '+candidates.length+' сессий; требуется ссылка на конкретную сессию.');
  const found=[];
  for(const sid of candidates){
    const session=direct||mtsRoomsApi_('get','eventsessions/'+encodeURIComponent(sid));
    if(String(session?.id||'')!==sid)throw Error('API вернул другой ID сессии.');
    const explicitEvent=session.eventId||session.event?.id;
    if(event&&explicitEvent!=null&&String(explicitEvent)!==eid)throw Error('Сессия относится к другому мероприятию.');
    const state=String(session.status||'').toUpperCase();
    if(state!=='STOP'){
      // An explicitly not-started session is not an eligible recording.
      if(!pair&&!direct&&state==='ACTIVE'&&Date.parse(session.startsAt)>Date.now())continue;
      throw Error('Сессия '+sid+' не подтверждена как завершённая: '+(state||'неизвестно'));
    }
    const candidate=mtsCommissionSessionRecords_(session,event,members);
    if(candidate)found.push(candidate);
    if(found.length>1)throw Error('В серии несколько сессий с записями: '+found.map(x=>x.sid).join(', ')+'. Нужна конкретная ссылка на сессию.');
  }
  if(found.length!==1)throw Error('Онлайн-запись не найдена среди '+candidates.length+' сессий.');
  return mtsCommissionResolved_(eid,found[0],event||found[0].session);
}
function mtsCommissionResolved_(eid,match,event){
  const {rid,sid,record,session,owner}=match;
  const fields=mtsRecSourceFields_(record);
  // The documented file GET can supply duration and size omitted by /records.
  if(!fields['Длительность записи, с']||!fields['Размер исходной записи, байт']){
    try{
      const info=mtsRoomsApi_('get','fileSystem/file/'+rid);
      if(String(info?.id||'')===rid&&(info.eventSession?.id==null||String(info.eventSession.id)===sid)){
        const extra=mtsRecSourceFields_(info);
        for(const h of Object.keys(fields))if(!fields[h]&&extra[h])fields[h]=extra[h];
      }
    }catch(_){}
  }
  return {eid,sid,rid,owner,record,session,event,fields};
}
function mtsCommissionFill_(c,p){
  const oldRid=c.get('ID записи'),oldSid=c.get('ID сессии');
  if(oldRid&&oldRid!==p.rid||oldSid&&oldSid!==p.sid)
    throw Error('Сохранённые ID отличаются от подтверждённых; данные не изменены.');
  c.set('ID записи',p.rid);c.set('ID сессии',p.sid);
  const values={'Дисциплина':p.session.name||p.event.name,
    'Преподаватель':p.session.description??p.event.description,
    'Аккаунт':p.owner.email,'Дата записи':p.record.createAt||p.record.createdAt,
    'Название записи':p.record.name||p.session.name||p.event.name,
    ...p.fields};
  for(const [h,v] of Object.entries(values)){
    if(v==null||v==='')continue;
    if(h==='Аккаунт'||!c.get(h))c.set(h,typeof v==='string'?mtsArchiveText_(v):v);
  }
  if(c.get('Статус поиска записи')==='Требует проверки')c.set('Комментарий','');
  c.set('Статус поиска записи','Найдена');
  if(!c.get('Статус конвертации')&&!c.get('ID конвертации'))c.set('Статус конвертации','Найдена, не конвертирована');
}
function mtsCommissionBindingKey_(book,rid){return 'MTS_COMMISSION_CONVERSION_V1:'+book.getId()+':'+rid;}
function mtsCommissionBinding_(book,rid){return PropertiesService.getScriptProperties().getProperty(mtsCommissionBindingKey_(book,rid))||'';}
function mtsCommissionRemember_(book,rid,sid,id){
  const key=mtsCommissionBindingKey_(book,rid),props=PropertiesService.getScriptProperties(),value=sid+':'+id;
  const old=props.getProperty(key);
  if(old&&old!==value)throw Error('Сохранена другая конвертация; требуется сверка.');
  props.setProperty(key,value);
}
function mtsCommissionHistory_(history,rid,sid){
  const rows=history.filter(x=>String(x.recordFile?.id||'')===rid);
  if(rows.some(x=>String(x.recordFile?.eventSession?.id||'')!==sid||!mtsCommissionId_(x.id)))
    throw Error('История МТС содержит неоднозначную принадлежность конвертации.');
  const active=rows.filter(mtsArchiveExpActive_);
  if(active.length>1)throw Error('У записи несколько активных конвертаций.');
  return {rows,active};
}
/** Explicit retry authorization belongs to a specific old conversion ID.
 * Keep write-ahead evidence per record so an uncertain POST is never resent
 * when a local canceled status is subsequently refreshed. */
function mtsCommissionRetryKey_(book,rid){return 'MTS_COMMISSION_RETRY_V1:'+book.getId()+':'+rid;}
function mtsCommissionRetryState_(book,rid){
  const raw=PropertiesService.getScriptProperties().getProperty(mtsCommissionRetryKey_(book,rid));
  return raw?JSON.parse(raw):null;
}
function mtsCommissionRetrySave_(book,rid,s){
  PropertiesService.getScriptProperties().setProperty(mtsCommissionRetryKey_(book,rid),JSON.stringify(s));
}
function mtsCommissionRetryAccept_(book,c,s,id,item){
  const rid=c.get('ID записи'),sid=c.get('ID сессии');
  if(s.sid!==sid||!mtsCommissionId_(id)||id===s.oldId)throw Error('Не подтверждён новый ID конвертации.');
  const binding=mtsCommissionBinding_(book,rid);
  if(binding&&binding!==sid+':'+s.oldId&&binding!==sid+':'+id)throw Error('Изменилась сохранённая привязка конвертации.');
  s.phase='accepted';s.newId=id;mtsCommissionRetrySave_(book,rid,s);
  PropertiesService.getScriptProperties().setProperty(mtsCommissionBindingKey_(book,rid),sid+':'+id);
  c.set('ID конвертации',id);c.set('Статус конвертации','waiting');
  c.set('Прогресс конвертации, %','');
  if(s.requestedAt)mtsRecTimingStart_(c,id,s.requestedAt);
  if(item&&typeof mtsRecTimingFromRemote_==='function')mtsRecTimingFromRemote_(c,item);
  c.set('Комментарий','Повтор canceled: прежний ID '+s.oldId+'; подтверждён новый ID '+id);
  SpreadsheetApp.flush();
  return {kind:'started',id};
}
function mtsCommissionRetryReconcile_(book,c,history){
  const rid=c.get('ID записи'),sid=c.get('ID сессии'),old=c.get('ID конвертации');
  if(!old||typeof book.getId!=='function'||typeof PropertiesService==='undefined')return null;
  const s=mtsCommissionRetryState_(book,rid);
  if(!s||s.oldId!==old||!['sent','accepted'].includes(s.phase))return null;
  if(s.sid!==sid)throw Error('Сессия изменена после отправки повторного запроса.');
  if(s.phase==='accepted')return mtsCommissionRetryAccept_(book,c,s,s.newId);
  const exact=mtsCommissionHistory_(history,rid,sid);
  const live=exact.rows.filter(x=>String(x.id)!==old&&
    ['waiting','processing','completed'].includes(String(x.state).toLowerCase()));
  if(live.length===1)return mtsCommissionRetryAccept_(book,c,s,String(live[0].id),live[0]);
  c.set('Статус конвертации','Запрос отправлен — проверить');
  c.set('Комментарий',live.length?'Повтор: несколько возможных новых ID; повторный POST запрещён.':
    'Повтор: новый ID пока не подтверждён; повторный POST запрещён.');
  SpreadsheetApp.flush();
  return {kind:Date.now()-Date.parse(s.requestedAt)<20*60000?'deferred':'uncertain',reason:'uncertain'};
}
function mtsCommissionRetryCanceled_(book,c,old,history){
  const rid=mtsCommissionId_(c.get('ID записи')),sid=mtsCommissionId_(c.get('ID сессии'));
  if(!rid||!sid||!mtsCommissionId_(old)||c.get('ID конвертации')!==old)
    throw Error('Не подтверждены ID записи, сессии и отменённой конвертации.');
  const reconciled=mtsCommissionRetryReconcile_(book,c,history);
  if(reconciled)return reconciled;
  if(!/^cancell?ed$/i.test(c.get('Статус конвертации')))throw Error('Старая конвертация больше не canceled.');
  if(c.get('MP4 ссылка')||c.get('Облако Mail: путь')||c.get('Облако Mail: операция')||
     c.get('Облако Mail: ссылка')||c.get('Облако Mail: статус')==='Загружено'||
      mtsRecRetryOptional_(c,'Яндекс: путь')||mtsRecRetryOptional_(c,'Яндекс: операция')||
      mtsRecRetryOptional_(c,'Яндекс: статус')==='Загружено')
    throw Error('Есть MP4 или следы архивирования; повтор запрещён.');
  mtsRecRetryLocalUnique_(c,rid,old);
  for(const name of ['МТС Записи','МТС Архив записей']){
    const sh=book.getSheetByName(name);
    if(sh&&mtsRecExistingIds_(sh).has(rid))throw Error('Та же запись есть в '+name+'; повтор запрещён.');
  }
  if(mtsArchiveExpState_())throw Error('Есть незавершённый эксперимент переноса; повтор запрещён.');
  const exact=mtsCommissionHistory_(history,rid,sid),binding=mtsCommissionBinding_(book,rid);
  if(binding&&binding!==sid+':'+old)throw Error('Привязка старой конвертации отличается.');
  if(history.some(x=>String(x.id)===old&&(String(x.recordFile?.id)!==rid||String(x.recordFile?.eventSession?.id)!==sid)))
    throw Error('Старый ID принадлежит другой записи.');
  const prior=mtsRoomsApi_('get','records/conversions/'+old);
  if(!/^cancell?ed$/i.test(String(prior?.state||''))||
     prior.id!=null&&String(prior.id)!==old||
     prior.recordFileId!=null&&String(prior.recordFileId)!==rid||
     prior.recordFile?.id!=null&&String(prior.recordFile.id)!==rid||
     prior.recordFile?.eventSession?.id!=null&&String(prior.recordFile.eventSession.id)!==sid)
    throw Error('МТС не подтвердил canceled для старого ID.');
  if(binding!==sid+':'+old&&!exact.rows.some(x=>String(x.id)===old)&&
     String(prior.recordFileId??prior.recordFile?.id??'')!==rid)
    throw Error('Нет подтверждённой принадлежности старой конвертации; новый POST запрещён.');
  mtsRecRetryVerifySource_(c,rid,sid);
  const live=exact.rows.filter(x=>! /^(failed|error|canceled|cancelled)$/i.test(String(x.state||'')));
  const s={sid,oldId:old};
  if(live.length){
    if(live.length!==1||!['waiting','processing','completed'].includes(String(live[0].state).toLowerCase()))
      throw Error('Найдены неоднозначные действующие или готовые MP4; новый POST запрещён.');
    return mtsCommissionRetryAccept_(book,c,s,String(live[0].id),live[0]);
  }
  const mp4=mtsRoomsItems_(mtsRoomsApi_('get','eventsessions/'+sid+'/converted-records'));
  if(mp4.some(x=>!/^(failed|error|canceled|cancelled)$/i.test(String(x.state||''))&&
      (!x.recordFile?.id||String(x.recordFile.id)===rid)))
    throw Error('Есть готовый или неоднозначный MP4; новый POST запрещён.');
  s.phase='sent';s.requestedAt=new Date().toISOString();mtsCommissionRetrySave_(book,rid,s);
  c.set('Статус конвертации','Запрос отправлен — проверить');
  c.set('Комментарий','Повтор canceled: старый ID '+old+'; отправляется новый запрос.');
  SpreadsheetApp.flush();
  let result;
  try{result=mtsRoomsApi_('post','records/'+rid+'/conversions',{quality:'720',view:'chat'},{retry429:false});}
  catch(e){
    const rejected=mtsRecPostRejection_(e,rid);
    if(rejected.kind==='existing'&&rejected.id!==old&&mtsCommissionId_(rejected.id))
      return mtsCommissionRetryAccept_(book,c,s,String(rejected.id));
    if(['busy','organization','rate'].includes(rejected.kind)){
      s.phase='deferred';mtsCommissionRetrySave_(book,rid,s);
      c.set('Статус конвертации','canceled');c.set('Комментарий',mtsRecRejectionNote_(rejected));
      SpreadsheetApp.flush();return {kind:'deferred',reason:rejected.kind};
    }
    c.set('Комментарий','Исход повторного POST не подтверждён. '+mtsArchiveMetaError_(e));
    SpreadsheetApp.flush();return {kind:'deferred',reason:'uncertain'};
  }
  const id=mtsCommissionId_(result?.id);
  if(!id||id===old)return {kind:'deferred',reason:'uncertain'};
  return mtsCommissionRetryAccept_(book,c,s,id);
}

function mtsCommissionCheck_(book,c,history){
  const rid=mtsCommissionId_(c.get('ID записи')),sid=mtsCommissionId_(c.get('ID сессии')),
    saved=mtsCommissionId_(c.get('ID конвертации'));
  if(!rid||!sid)throw Error('Сначала необходимо найти запись.');
  const reconciled=mtsCommissionRetryReconcile_(book,c,history);
  if(reconciled)return reconciled;
  const exact=mtsCommissionHistory_(history,rid,sid);
  const completed=exact.rows.filter(x=>String(x.state||'').toLowerCase()==='completed');
  if(!saved&&!exact.active.length&&completed.length>1)throw Error('Найдено несколько готовых MP4; нужна ручная сверка.');
  const item=saved?exact.rows.find(x=>String(x.id)===saved):exact.active[0]||completed[0];
  if(saved&&exact.active.length&&String(exact.active[0].id)!==saved)
    throw Error('МТС показывает другую активную конвертацию; требуется сверка.');
  const id=saved||mtsCommissionId_(item?.id);
  if(!id)return {kind:'missing',exact};
  if(!item&&mtsCommissionBinding_(book,rid)!==sid+':'+id)
    throw Error('ID конвертации не подтверждён доступной историей МТС.');
  mtsCommissionRemember_(book,rid,sid,id);
  if(!saved)c.set('ID конвертации',id);
  if(item) mtsRecTimingFromRemote_(c,item);
  const status=mtsRecRefresh_(c,item?new Map([[id,item]]):undefined);
  return {kind:mtsCommissionTerminal_(status)?'terminal':'active',status,id,exact};
}
/** Select one documented endpoint BEFORE the POST. A session endpoint
 * cannot target a specific record inside a multi-record session, so only
 * use it after checking the complete owner/date inventory. Quota errors
 * never cause a second POST through another endpoint. */
function mtsCommissionConversionRoute_(p){
  const rid=mtsCommissionId_(p.rid),sid=mtsCommissionId_(p.sid);
  if(!rid||!sid)throw Error('Не подтверждены ID записи и сессии.');
  const direct={path:'records/'+rid+'/conversions',label:'recordID'};
  let session=p.session;
  // Priority mode stores IDs and owner email rather than the full session.
  if(!session&&typeof p.owner==='string'&&p.owner){
    try{session=mtsRoomsApi_('get','eventsessions/'+sid);}
    catch(e){if(mtsCommissionLookupMiss_(e))return direct;throw e;}
  }
  if(!session||session.status==null||String(session.status).toUpperCase()!=='STOP')return direct;
  if(String(session.id||'')!==sid)throw Error('ID сессии изменился перед запуском.');
  if(!session.startsAt)return direct;
  const ownerId=mtsArchiveExpOwner_(session);
  if(!mtsCommissionId_(ownerId))return direct;
  if(p.owner?.id!=null&&String(p.owner.id)!==ownerId)throw Error('Владелец сессии изменился.');
  if(typeof p.owner==='string'&&p.owner){
    const email=String(session.createUser?.email||session.createdByUser?.email||'').trim().toLowerCase();
    if(!email||email!==p.owner.trim().toLowerCase())return direct;
  }
  const from=mtsArchiveExpDay_(session.startsAt,-1),
    to=mtsArchiveExpDay_(session.endsAt||session.startsAt,1);
  if(!Number.isFinite(Date.parse(from))||!Number.isFinite(Date.parse(to))||
     Date.parse(to)<Date.parse(from)||Date.parse(to)-Date.parse(from)>14*86400000)return direct;
  const recordDay=String(p.record?.createAt||p.record?.createdAt||'').slice(0,10);
  if(recordDay&&(recordDay<from||recordDay>to))return direct;
  const records=mtsArchiveSearch_({id:ownerId},from,to)
    .filter(r=>String(r.eventSession?.id||'')===sid);
  if(records.length!==1||String(records[0].id)!==rid)return direct;
  // Check attached original record identities as an independent guard.
  // Empty or unavailable file lists do not prove a single recording.
  const files=mtsCommissionAttachmentGet_('eventsessions/'+sid+'/files');
  if(files.length!==1||String(files[0].id)!==rid)return direct;
  return {path:'eventsessions/'+sid+'/records/conversions',label:'eventsessionID'};
}
function mtsCommissionAttemptNote_(route,note){
  return String(note||'')+' | Метод: '+route.label+' | UTC: '+new Date().toISOString();
}
function mtsCommissionSubmit_(book,c,p,history){
  const checked=mtsCommissionCheck_(book,c,history);
  if(checked.kind!=='missing')return checked;
  if(checked.exact.rows.length||!MTS_COMMISSION.pending.includes(c.get('Статус конвертации').toLowerCase())||
    c.get('ID конвертации')||mtsCommissionBinding_(book,p.rid))
    throw Error('Есть предыдущая или неопределённая попытка; повтор не отправляется.');
  // Never compete with a different register for the same recording.
  for(const name of ['МТС Записи','МТС Архив записей']){
    const sh=book.getSheetByName(name);
    if(sh&&mtsRecExistingIds_(sh).has(p.rid))throw Error('Запись уже есть в '+name+'; новый запуск оттуда безопаснее.');
  }
  const transfer=mtsArchiveExpState_();
  if(transfer&&(transfer.rid===p.rid||transfer.sid===p.sid||transfer.eventId===p.eid))
    throw Error('Для записи действует эксперимент переноса; запуск запрещён.');
  // The session endpoint may return MP4s without source identities.
  // Do not guess or repeat a historical conversion.
  const converted=mtsRoomsItems_(mtsRoomsApi_('get','eventsessions/'+p.sid+'/converted-records'));
  if(converted.some(x=>!mtsCommissionId_(x.recordFile?.id)||String(x.recordFile.id)===p.rid))
    throw Error('У сессии есть MP4, принадлежность которого требует проверки.');
  const route=mtsCommissionConversionRoute_(p);
  c.set('Статус конвертации','Запрос отправлен — проверить');
  c.set('Комментарий',mtsCommissionAttemptNote_(route,'Отправка запроса на конвертацию; результат пока неизвестен.'));
  SpreadsheetApp.flush();
  const stamp=new Date().toISOString();
  let result;
  try{result=mtsRoomsApi_('post',route.path,{quality:'720',view:'chat'},{retry429:false,recordId:p.rid,sessionId:p.sid});}
  catch(e){
    const rejected=mtsRecPostRejection_(e,p.rid);
    if(rejected.kind==='existing'){
      mtsCommissionRemember_(book,p.rid,p.sid,rejected.id);
      c.set('ID конвертации',rejected.id);c.set('Статус конвертации','Конвертация уже выполняется');
      c.set('Комментарий',mtsCommissionAttemptNote_(route,'МТС подтвердил существующий ID '+rejected.id));
      SpreadsheetApp.flush();
      return {kind:'active',id:rejected.id};
    }
    if(['busy','organization','rate'].includes(rejected.kind)){
      c.set('Статус конвертации',rejected.kind==='rate'?'Ожидает API МТС':'Ожидает лимита МТС');
      c.set('Комментарий',mtsCommissionAttemptNote_(route,mtsRecRejectionNote_(rejected)));SpreadsheetApp.flush();
      return {kind:'deferred',reason:rejected.kind};
    }
    c.set('Статус конвертации','Ошибка запуска — проверить вручную');throw e;
  }
  const id=mtsCommissionId_(result?.id);
  if(!id)throw Error('МТС не вернул ID конвертации. Повтор запрещён.');
  mtsCommissionRemember_(book,p.rid,p.sid,id);
  c.set('ID конвертации',id);c.set('Статус конвертации','waiting');
  c.set('Комментарий',mtsCommissionAttemptNote_(route,'МТС принял запрос; ID '+id));
  mtsRecTimingStart_(c,id,stamp);SpreadsheetApp.flush();
  return {kind:'started',id};
}
function mtsCommissionState_(){
  const raw=PropertiesService.getScriptProperties().getProperty(MTS_COMMISSION.key);
  return raw?JSON.parse(raw):null;
}
function mtsCommissionSave_(s){PropertiesService.getScriptProperties().setProperty(MTS_COMMISSION.key,JSON.stringify(s));}
function mtsCommissionTriggers_(){return ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()===MTS_COMMISSION.handler);}
function mtsCommissionEnd_(){
  PropertiesService.getScriptProperties().deleteProperty(MTS_COMMISSION.key);
  for(const t of mtsCommissionTriggers_())ScriptApp.deleteTrigger(t);
}
function mtsCommissionPlan_(sh,scope){
  if(sh.getName()!==MTS_COMMISSION.sheet)throw Error('Откройте «Комиссионные записи».');
  const rows=[],errors=[],seen=new Set();
  for(const row of mtsBulkRows_(sh,scope)){
    if(row>sh.getLastRow())continue;
    const c=mtsRecContext_(sh,row);
    if(!c.get('МТС: исходная ссылка'))continue;
    try{
      const link=mtsCommissionSource_(c),key=mtsBulkCanonicalLink_(link);
      if(seen.has(key)){errors.push('Строка '+row+': повтор исходной ссылки');continue;}
      seen.add(key);rows.push({row,link});
    }catch(e){errors.push('Строка '+row+': '+mtsArchiveMetaError_(e));}
  }
  if(rows.length>MTS_COMMISSION.maxRows)throw Error('Выберите не более '+MTS_COMMISSION.maxRows+' строк за запуск.');
  return {rows,errors};
}
/** Preserve the original selected scope when a second manual command adds
 * records to an existing queue. Never silently replace a changed source link. */
function mtsCommissionMergeRows_(oldRows,newRows){
  const merged=new Map(),links=new Map();
  for(const item of [...oldRows,...newRows]){
    if(merged.has(item.row)&&merged.get(item.row).link!==item.link)
      throw Error('Исходная ссылка строки '+item.row+' изменилась; сначала сверить очередь.');
    const key=mtsBulkCanonicalLink_(item.link);
    if(!key||links.has(key)&&links.get(key)!==item.row)
      throw Error('Повтор исходной ссылки в очереди; требуется сверка.');
    const previous=merged.get(item.row);
    merged.set(item.row,previous?.retryCanceledId&&!item.retryCanceledId?{...item,retryCanceledId:previous.retryCanceledId}:item);links.set(key,item.row);
  }
  return [...merged.values()];
}
function mtsCommissionPass_(book,sh,rows,action,options={}){
  const history=Array.isArray(options.history)?options.history:mtsArchiveExpRemote_(true),start=Date.now();
  let members=options.members||null,block=false;
  // Spend the execution budget on known unsubmitted records before a
  // potentially expensive historical search. Existing active jobs are
  // still polled. No local active-job or owner-count gate.
  if(action==='convert'){
    rows=rows.map((item,index)=>{
      const c=mtsRecContext_(sh,item.row);
      const rank=c.get('ID конвертации')?1:c.get('ID записи')&&c.get('ID сессии')?0:2;
      return {item,index,rank};
    }).sort((a,b)=>a.rank-b.rank||a.index-b.index).map(x=>x.item);
  }
  const retry=[],errors=[],deferredReasons=[],stats={found:0,started:0,checked:0,deferred:0,terminal:0};
  for(const item of rows){
    if(Date.now()-start>MTS_COMMISSION.runMs||Date.now()>(options.deadline??Infinity)){retry.push(item);continue;}
    const c=mtsRecContext_(sh,item.row);
    try{
      if(mtsCommissionSource_(c)!==item.link)throw Error('Исходная ссылка изменилась.');
      if(typeof mtsComScheduleEndMs_==='function'&&typeof mtsRecRetryOptional_==='function'){
        const due=mtsComScheduleEndMs_(name=>mtsRecRetryOptional_(c,name));
        if(Number.isFinite(due)&&Date.now()<due){stats.deferred++;continue;}
      }
      const status=c.get('Статус конвертации').toLowerCase(),saved=c.get('ID конвертации');
      const approvedRetry=action==='convert'&&/^cancell?ed$/.test(status)&&saved&&item.retryCanceledId===saved;
      if(action==='convert'&&mtsCommissionTerminal_(status)&&!approvedRetry){stats.terminal++;continue;}
      let result;
      if(approvedRetry){
        if(block){retry.push(item);continue;}
        result=mtsCommissionRetryCanceled_(book,c,saved,history);
      }else if(action==='check'&&c.get('ID записи')&&c.get('ID сессии')||
        action==='convert'&&saved){
        result=mtsCommissionCheck_(book,c,history);stats.checked++;
      }else{
        if(!members){members=mtsRoomsListAll_('organization/members');options.members=members;}
        let p;
        try{
          const scheduled=typeof mtsComSchedulePeriod_==='function'?mtsComSchedulePeriod_(c):null;
          p=mtsCommissionResolve_(item.link,members,{period:scheduled||mtsCommissionPeriod_(c.get('Облако Mail: папка назначения'))});
          if(scheduled){
            const planned=mtsRecRetryOptional_(c,'Комиссия: плановая дата'),iso=mtsRecTimingIso_(p.session?.startsAt);
            if(iso&&Utilities.formatDate(new Date(iso),'Europe/Moscow','yyyy-MM-dd')!==planned)
              throw Error('Дата сессии МТС не совпадает с графиком защиты; требуется сверка.');
          }
          // Duplicate records in the same register must not create two jobs.
          const ridCol=mtsRecColumns_(sh)[mtsRoomsNormalize_('ID записи')];
          const other=sh.getRange(2,ridCol,sh.getLastRow()-1,1).getDisplayValues()
            .some((r,i)=>i+2!==item.row&&String(r[0]||'').trim()===p.rid);
          if(other)throw Error('ID записи уже используется другой строкой комиссионного листа.');
          mtsCommissionFill_(c,p);stats.found++;
        }catch(e){c.set('Статус поиска записи','Требует проверки');throw e;}
        if(action==='convert'&&!block)result=mtsCommissionSubmit_(book,c,p,history);
        else if(action==='convert'){result={kind:'deferred',reason:'local'};}
        else{result=mtsCommissionCheck_(book,c,history);stats.checked++;}
      }
      if(result.kind==='started')stats.started++;
      // A server-side 403/409 applies to this request. Attempt every
      // distinct eligible record once per pass even after these responses.
      // A real HTTP 429 remains a backoff signal for the entire API.
      if(result.kind==='deferred'){stats.deferred++;deferredReasons.push(result.reason);if(result.reason==='rate')block=true;}
      if(result.kind==='terminal')stats.terminal++;
      if(action==='convert'&&['started','active','deferred'].includes(result.kind))retry.push(item);
    }catch(e){
      const note=mtsArchiveMetaError_(e);
      c.set('Комментарий',mtsArchiveText_(note));
      errors.push('Строка '+item.row+': '+note);
      // Keep known active jobs on transient failures; never re-submit an
      // uncertain POST merely because a status GET was unavailable.
      const code=Number(e?.httpCode)||0;
      if(action==='convert'&&c.get('ID конвертации')&&
         (code===429||code>=500||/timeout|timed out|transport|network|временная/i.test(note)))retry.push(item);
      if(code===429)block=true;
    }
  }
  return {stats,errors,retry,deferredReasons};
}
function mtsCommissionMenu_(action,scope,retryOnly){
  if(action==='convert'&&typeof mtsPriorityGuard_==='function')mtsPriorityGuard_();
  const book=SpreadsheetApp.getActiveSpreadsheet(),sh=book.getActiveSheet(),ui=SpreadsheetApp.getUi();
  const plan=mtsCommissionPlan_(sh,scope);
  if(action==='convert'){
    plan.rows=plan.rows.map(item=>{
      const c=mtsRecContext_(sh,item.row),id=c.get('ID конвертации');
      return /^cancell?ed$/i.test(c.get('Статус конвертации'))&&mtsCommissionId_(id)?{...item,retryCanceledId:id}:item;
    });
    if(retryOnly)plan.rows=plan.rows.filter(item=>item.retryCanceledId);
  }
  if(!plan.rows.length){ui.alert('Нет подходящих строк. '+plan.errors.join('\n'));return {found:0};}
  if(action==='convert'&&ui.alert('Конвертация комиссионных записей',
    'Найти данные по '+plan.rows.length+' ссылкам и запустить недостающие MP4 (720p, чат)?\n'+
    'Отменённые выбранные записи: '+plan.rows.filter(x=>x.retryCanceledId).length+'. Повтор только после подтверждения старого ID и отсутствия другого MP4. Отказы МТС не обходятся; ожидающие лимита проверяются раз в 5 минут. Облако Mail не используется.',
    ui.ButtonSet.YES_NO)!==ui.Button.YES)return {aborted:true};
  let result;
  const lock=typeof mtsTrackedScriptLock_==='function'?mtsTrackedScriptLock_('Комиссионные записи: '+action+' / меню'):LockService.getScriptLock();
  if(!lock.tryLock(action==='convert'?1000:10000)){
    if(action==='convert'&&typeof mtsManualConversionEnqueue_==='function'){
      const queued=mtsManualConversionEnqueue_('commission',book,sh,{rows:plan.rows},plan.rows.length);
      ui.alert('Конвертация комиссионных записей',mtsManualConversionNotice_(queued),ui.ButtonSet.OK);
      return queued;
    }
    throw Error(typeof mtsTrackedLockMessage_==='function'?mtsTrackedLockMessage_():'Выполняется другая операция; запрос не выполнен.');
  }
  try{
    result=mtsCommissionRunLocked_(book,sh,plan,action);
  }finally{lock.releaseLock();}
  const allErrors=plan.errors.concat(result.errors);
  mtsBulkReport_('Комиссионные записи',{'Заполнено':result.stats.found,'Запущено':result.stats.started,
    'Проверено':result.stats.checked,'Ожидают лимита':result.stats.deferred,'Завершённые':result.stats.terminal,
    'Осталось':result.retry.length},allErrors,[]);
  return result.stats;
}
/** Called under common ScriptLock by menu or confirmed deferred worker. */
function mtsCommissionRunLocked_(book,sh,plan,action){
  let result;
    if(action==='convert'&&typeof mtsPriorityGuard_==='function')mtsPriorityGuard_();
    const s=mtsCommissionState_();
    let rows=plan.rows;
    if(action==='convert'){
      const bookId=book.getId(),sheetId=String(sh.getSheetId());
      if(s&&(s.bookId!==bookId||s.sheetId!==sheetId))throw Error('Сохранена очередь другой таблицы; требуется сверка.');
      rows=mtsCommissionMergeRows_(s?.rows||[],rows);
      const state={bookId,sheetId,rows};
      if(JSON.stringify(state).length>7500)throw Error('Слишком большой объём состояния; новые запросы не отправлены.');
      // Save selection before any POST. A stopped execution can resume
      // without losing the selected rows or resending an uncertain attempt.
      mtsCommissionSave_(state);
      if(!mtsCommissionTriggers_().length)ScriptApp.newTrigger(MTS_COMMISSION.handler).timeBased().everyMinutes(5).create();
    }
    result=mtsCommissionPass_(book,sh,rows,action);
    if(action==='convert'){
      if(result.retry.length)mtsCommissionSave_({bookId:book.getId(),sheetId:String(sh.getSheetId()),rows:result.retry});
      else mtsCommissionEnd_();
    }

  return result;
}
function mtsCommissionTick(){
  const lock=typeof mtsTrackedScriptLock_==='function'?mtsTrackedScriptLock_('Комиссионная очередь / триггер'):LockService.getScriptLock();if(!lock.tryLock(1000))return;
  try{
    if(typeof mtsPriorityActive_==='function'&&mtsPriorityActive_())return {priorityPaused:true};
    if(typeof mtsManualConversionPending_==='function'&&mtsManualConversionPending_())return {manualPriority:true};
    const s=mtsCommissionState_();if(!s)return;
    const book=SpreadsheetApp.openById(s.bookId),sh=book.getSheetByName(MTS_COMMISSION.sheet);
    if(!sh||String(sh.getSheetId())!==s.sheetId){mtsCommissionEnd_();throw Error('Лист комиссионных записей изменён.');}
    // Preserve explicitly approved canceled retries. Ordinary work is now
    // picked from the live register by the global automatic dispatcher.
    if(typeof mtsAutoDispatchOwnsSecondary_==='function'&&mtsAutoDispatchOwnsSecondary_(book,'commission')){
      s.rows=s.rows.filter(row=>row.retryCanceledId);
      if(!s.rows.length){mtsCommissionEnd_();return {handedOff:true};}
      mtsCommissionSave_(s);
    }
    const result=mtsCommissionPass_(book,sh,s.rows,'convert');
    if(result.retry.length){s.rows=result.retry;mtsCommissionSave_(s);}else mtsCommissionEnd_();
    return result.stats;
  }finally{lock.releaseLock();}
}
function mtsCommissionStop(){
  const ui=SpreadsheetApp.getUi();
  if(ui.alert('Остановить очередь комиссионных записей','Новые запуски и автоматические проверки прекратятся. Уже принятые МТС задания не отменяются.',ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
  const canceled=typeof mtsManualConversionCancel_==='function'?mtsManualConversionCancel_('commission'):0;
  const lock=LockService.getScriptLock();if(!lock.tryLock(1000))throw Error('Отложенных запросов отменено: '+canceled+'. Комиссионная очередь выполняется; повторите остановку.');
  try{
    if(typeof mtsDispatchPauseSecondary_==='function')mtsDispatchPauseSecondary_(SpreadsheetApp.getActiveSpreadsheet(),'Комиссионные');
    mtsCommissionEnd_();if(typeof MTS_COM_SCHEDULE!=='undefined')PropertiesService.getScriptProperties().setProperty(MTS_COM_SCHEDULE.paused,'true');
  }finally{lock.releaseLock();}
  ui.alert('Комиссионная очередь остановлена.');return {stopped:true};
}
