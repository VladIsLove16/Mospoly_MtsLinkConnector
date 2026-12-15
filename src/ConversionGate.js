/** One submission gate for both documented conversion endpoints.
 * A record ID, not owner, row or conversion ID, is the idempotency key.
 * All network POSTs pass this gate. DocumentLock serializes the final check
 * with the request, including legacy callers that lack the outer ScriptLock.
 * Unknown POST outcomes survive execution termination and cannot be replayed.
 */
const MTS_CONVERSION_GATE=Object.freeze({prefix:'MTS_CONVERSION_GATE_V1:',limit:10,capacityKey:'MTS_CONVERSION_CAPACITY_V1'});
function mtsConversionGateId_(value){const id=String(value??'');return /^[1-9]\d*$/.test(id)?id:'';}
function mtsConversionGateTerminal_(state){return /^(failed|error|canceled|cancelled)$/i.test(String(state||''));}
function mtsConversionGateError_(message,kind,id,rid){
  const e=Error(message);e.mtsGateKind=kind;
  if(kind==='existing'){e.httpCode=409;e.mtsConflictIds={conversionId:id,recordId:rid};}
  return e;
}
function mtsConversionGateAudit_(rid,route,status,note){
  try{
    if(typeof mtsAuditWrite_==='function')mtsAuditWrite_(new Date(),'conversion-'+Utilities.getUuid(),
      'Конвертация MP4',status,'ID записи '+rid+'; '+route+'; '+note,'Конвертация',rid,'','Единый шлюз POST');
  }catch(_){Logger.log('Журнал шлюза конвертации недоступен.');}
}
function mtsConversionGateActive_(items,rid){
  const ids=new Map();
  for(const item of items){
    const state=String(item?.state||'').toLowerCase();
    if(mtsConversionGateTerminal_(state)||state==='completed')continue;
    const id=mtsConversionGateId_(item?.id),record=mtsConversionGateId_(item?.recordFile?.id);
    if(!id||!record)throw Error('Очередь МТС содержит задание без подтверждённых ID; новый POST запрещён.');
    const sid=mtsConversionGateId_(item?.recordFile?.eventSession?.id);
    const previous=ids.get(id);
    if(previous&&(previous.rid!==record||previous.sid!==sid||previous.state!==state))
      throw Error('Список очереди изменился при чтении; новый POST запрещён.');
    const user=item.fileSystem?.user||item.user||{};
    const ownerId=mtsConversionGateId_(user.id),email=String(user.email||'').trim().toLowerCase();
    if(previous&&(previous.ownerId!==ownerId||previous.email!==email))throw Error('Аккаунт задания изменился при чтении очереди.');
    ids.set(id,{id,rid:record,sid,state,ownerId,email});
  }
  return [...ids.values()].filter(x=>rid==null||x.rid===rid);
}
// Includes operational accounts which are not permanent-meeting accounts
// (archive and commission owners). Local record IDs also count as managed.
function mtsConversionGateScope_(book){
  book=book||SpreadsheetApp.getActiveSpreadsheet();
  if(!book)throw Error('Нет таблицы для проверки общего лимита конвертаций.');
  const ids=new Set(),emails=new Set(),records=new Set();
  const read=(name,required)=>{
    const sh=book.getSheetByName(name);
    if(!sh)throw Error('Нет листа '+name+'; новый POST запрещён.');
    const h=sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0].map(x=>String(x).trim().toLowerCase());
    if(required.some(k=>!h.includes(k)))throw Error('Нет необходимых столбцов '+name+'; новый POST запрещён.');
    const n=sh.getLastRow()-1;
    if(n<=0)return;
    for(const k of ['id аккаунта','id владельца по api','id исходного аккаунта','email','аккаунт','владелец по api','исходный владелец','id записи']){
      const i=h.indexOf(k);if(i<0)continue;
      for(const [v] of sh.getRange(2,i+1,n,1).getDisplayValues()){
        if(k==='id записи'){const id=mtsConversionGateId_(v);if(id)records.add(id);}
        else if(k.startsWith('id ')){const id=mtsConversionGateId_(v);if(id)ids.add(id);}
        else {const email=String(v||'').trim().toLowerCase();if(/^[^@\s]+@[^@\s]+$/.test(email))emails.add(email);}
      }
    }
  };
  read('МТС Аккаунты',['id аккаунта','email']);
  if(!ids.size)throw Error('Список наших аккаунтов пуст; новый POST запрещён.');
  for(const name of ['МТС Записи','МТС Архив записей','Комиссионные записи'])read(name,['id записи','аккаунт']);
  return {ids,emails,records};
}
function mtsConversionGateManaged_(job,scope){
  // Unknown account is conservatively counted; do not assume it is external.
  return scope.records.has(job.rid)||scope.ids.has(job.ownerId)||scope.emails.has(job.email)||!job.ownerId;
}
function mtsConversionGateCapacity_(props,all){
  const key=MTS_CONVERSION_GATE.capacityKey,raw=props.getProperty(key),reserved=raw?JSON.parse(raw):{};
  if(!reserved||Array.isArray(reserved)||typeof reserved!=='object')throw Error('Повреждён журнал общего лимита.');
  const scope=mtsConversionGateScope_(),active=all.filter(x=>mtsConversionGateManaged_(x,scope)),activeIds=new Set(active.map(x=>x.id));
  let extra=0,released=0,uncertain=0;
  for(const [rid,r] of Object.entries(reserved)){
    if(!mtsConversionGateId_(rid)||!r||!['sent','accepted'].includes(r.phase))throw Error('Повреждён журнал резервов конвертации.');
    const found=all.filter(x=>x.rid===rid);
    // Recover a crash between persisting the exact accepted POST and updating
    // the shared capacity ledger. Never infer acceptance from an empty list.
    if(r.phase==='sent'){
      const durable=props.getProperty(MTS_CONVERSION_GATE.prefix+rid);
      const accepted=durable?JSON.parse(durable):null;
      if(accepted?.phase==='accepted'&&accepted.at===r.at&&mtsConversionGateId_(accepted.id)){
        r.phase='accepted';r.id=accepted.id;
      }else if(found.length===1){r.phase='accepted';r.id=found[0].id;}
    }
    if(r.phase==='accepted'){
      if(!mtsConversionGateId_(r.id))throw Error('Некорректный ID резерва конвертации.');
      if(activeIds.has(r.id))continue;
      if(all.some(x=>x.id===r.id)){extra++;continue;}
      // API list may lag after a successful POST. Release capacity only
      // after the exact job endpoint confirms a terminal state.
      try{
        const old=mtsRoomsApi_('get','records/conversions/'+r.id);
        // GET /records/conversions/{id} can return only state/progress.
        // The exact ID is already bound to this record by the durable POST
        // response (or the matching active list). Reject contradictory fields
        // if present, but do not require fields absent from this endpoint.
        if(old&&(old.id==null||String(old.id)===r.id)&&
          (old.recordFile?.id==null||String(old.recordFile.id)===rid)&&
          (old.recordFileId==null||String(old.recordFileId)===rid)&&
          (mtsConversionGateTerminal_(old.state)||String(old.state||'').toLowerCase()==='completed')){
          delete reserved[rid];released++;continue;
        }
      }catch(_){}
    }
    extra++;if(r.phase==='sent')uncertain++;
  }
  if(Object.keys(reserved).length)props.setProperty(key,JSON.stringify(reserved));else if(raw)props.deleteProperty(key);
  return {reserved,count:active.length+extra,visible:active.length,extra,released,uncertain};
}
function mtsConversionGateReserve_(props,reserved,rid,value){
  if(value)reserved[rid]=value;else delete reserved[rid];
  const key=MTS_CONVERSION_GATE.capacityKey;
  if(Object.keys(reserved).length)props.setProperty(key,JSON.stringify(reserved));else props.deleteProperty(key);
}
function mtsConversionGateSubmit_(path,payload,options,send){
  const direct=/^records\/(\d+)\/conversions$/.exec(path),
    session=/^eventsessions\/(\d+)\/records\/conversions$/.exec(path);
  const rid=mtsConversionGateId_(direct?direct[1]:options.recordId);
  if(!rid||(!direct&&(!session||String(options.sessionId||'')!==session[1])))
    throw Error('Нет точного ID исходной записи для запроса конвертации.');
  const lock=LockService.getDocumentLock();
  if(!lock||!lock.tryLock(1000))throw Error('Шлюз конвертации занят; новый POST не отправлен.');
  const props=PropertiesService.getScriptProperties(),key=MTS_CONVERSION_GATE.prefix+rid;
  try{
    const raw=props.getProperty(key),previous=raw?JSON.parse(raw):null;
    if(previous&&(!['sent','accepted'].includes(previous.phase)||
        previous.phase==='accepted'&&!mtsConversionGateId_(previous.id)))
      throw Error('Повреждён журнал предыдущего POST; новый запрос запрещён.');
    // Check an unfiltered organization-wide active list immediately before
    // every POST. Never use a display-sheet snapshot or owner-only inventory.
    const from=new Date(Date.now()-89*86400000).toISOString().slice(0,10);
    let all;
    try{all=mtsConversionGateActive_(mtsRoomsListAll_('converted-records?from='+from+'&isUncompleted=true'));}
    catch(e){if([408,429,500,502,503,504].includes(Number(e?.httpCode)))e.mtsGatePreflight=true;throw e;}
    const active=all.filter(x=>x.rid===rid);
    if(active.length>1){
      const ids=active.map(x=>x.id).join(', ');
      mtsConversionGateAudit_(rid,path,'критический конфликт','Активные ID: '+ids+'; POST заблокирован.');
      throw mtsConversionGateError_('У записи '+rid+' несколько активных конвертаций: '+ids+'. Новый POST запрещён.','conflict');
    }
    if(active.length===1){
      const a=active[0];
      if(session&&a.sid!==session[1])throw Error('Активная конвертация связана с другой сессией; POST запрещён.');
      if(previous?.phase==='sent'||!previous)
        props.setProperty(key,JSON.stringify({phase:'accepted',id:a.id,at:new Date().toISOString()}));
      mtsConversionGateAudit_(rid,path,'пропущено','Уже есть активная конвертация '+a.id+'.');
      throw mtsConversionGateError_('Уже выполняется конвертация '+a.id+' записи '+rid+'.','existing',a.id,rid);
    }
    if(previous?.phase==='sent')
      throw mtsConversionGateError_('Исход предыдущего POST записи '+rid+' неизвестен; автоматический повтор запрещён.','uncertain');
    if(previous?.phase==='accepted'){
      let old;
      try{old=mtsRoomsApi_('get','records/conversions/'+previous.id);}
      catch(e){if([408,429,500,502,503,504].includes(Number(e?.httpCode)))e.mtsGatePreflight=true;throw e;}
      if(old?.id!=null&&String(old.id)!==previous.id||
         old?.recordFileId!=null&&String(old.recordFileId)!==rid||
         old?.recordFile?.id!=null&&String(old.recordFile.id)!==rid)
        throw Error('Предыдущий ID не подтверждён МТС; новый POST запрещён.');
      if(!mtsConversionGateTerminal_(old?.state))
        throw mtsConversionGateError_('Предыдущее задание '+previous.id+' не подтверждено как отменённое или неудачное; новый POST запрещён.','uncertain');
    }
    // Session endpoint is allowed only for a verified single attached
    // original record; repeat the identity check at the common gate.
    if(session){
      let files;
      try{files=mtsCommissionAttachmentGet_('eventsessions/'+session[1]+'/files');}
      catch(e){if([408,429,500,502,503,504].includes(Number(e?.httpCode)))e.mtsGatePreflight=true;throw e;}
      if(files.length!==1||String(files[0].id)!==rid)
        throw Error('Сессия не подтверждена как содержащая одну исходную запись; POST запрещён.');
    }
    const capacity=mtsConversionGateCapacity_(props,all);
    if(capacity.released||capacity.count>=MTS_CONVERSION_GATE.limit)
      mtsConversionGateAudit_(rid,path,capacity.count>=MTS_CONVERSION_GATE.limit?'ожидание лимита':'сверка лимита',
        'В API '+capacity.visible+'; дополнительные резервы '+capacity.extra+' (неизвестный POST '+capacity.uncertain+'); освобождено '+capacity.released+'; всего '+capacity.count+' / '+MTS_CONVERSION_GATE.limit+'.');
    if(capacity.count>=MTS_CONVERSION_GATE.limit){
      const e=mtsConversionGateError_('Общий лимит наших аккаунтов: '+capacity.count+' / '+MTS_CONVERSION_GATE.limit+' активных заданий. Новый запрос отложен.','capacity');
      e.mtsActiveCount=capacity.count;
      throw e;
    }
    if(typeof mtsDispatchCheck_==='function'){
      try{mtsDispatchCheck_(rid,all,capacity,props);}
      catch(e){if(e?.mtsGateKind==='priority')mtsConversionGateAudit_(rid,path,'ожидание приоритета',e.message);throw e;}
    }
    const at=new Date().toISOString();
    mtsConversionGateReserve_(props,capacity.reserved,rid,{phase:'sent',at});
    props.setProperty(key,JSON.stringify({phase:'sent',at,route:path}));
    mtsConversionGateAudit_(rid,path,'отправка','Зафиксировано намерение POST.');
    try{
      const response=send({...options,retry429:false});
      const id=mtsConversionGateId_(response?.id);
      if(!id||id===previous?.id)throw Error('МТС не вернул новый подтверждённый ID; повтор запрещён.');
      props.setProperty(key,JSON.stringify({phase:'accepted',id,at}));
      mtsConversionGateReserve_(props,capacity.reserved,rid,{phase:'accepted',id,at});
      mtsConversionGateAudit_(rid,path,'принято','ID конвертации '+id);
      return response;
    }catch(e){
      const rejection=mtsRecPostRejection_(e,rid);
      if(rejection.kind==='existing'&&mtsConversionGateId_(rejection.id)){
        props.setProperty(key,JSON.stringify({phase:'accepted',id:String(rejection.id),at}));
        mtsConversionGateReserve_(props,capacity.reserved,rid,{phase:'accepted',id:String(rejection.id),at});
        mtsConversionGateAudit_(rid,path,'существует','МТС вернул ID '+rejection.id);
      }else if(['busy','organization','rate'].includes(rejection.kind)||
        (Number(e.httpCode)===403&&/Record File is not ready yet/i.test(String(e.message||'')))){
        // Only documented definite refusal allows a later new attempt.
        if(raw)props.setProperty(key,raw);else props.deleteProperty(key);
        mtsConversionGateReserve_(props,capacity.reserved,rid,null);
        mtsConversionGateAudit_(rid,path,'отказ','HTTP '+Number(e.httpCode));
      }else{
        mtsConversionGateAudit_(rid,path,'неизвестный результат','Автоповтор запрещён; HTTP '+(Number(e.httpCode)||'не получен'));
      }
      throw e;
    }
  }finally{lock.releaseLock();}
}
