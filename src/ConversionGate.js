/** One submission gate for both documented conversion endpoints.
 * A record ID, not owner, row or conversion ID, is the idempotency key.
 * All network POSTs pass this gate. DocumentLock serializes the final check
 * with the request, including legacy callers that lack the outer ScriptLock.
 * Unknown POST outcomes survive execution termination and cannot be replayed.
 */
const MTS_CONVERSION_GATE=Object.freeze({prefix:'MTS_CONVERSION_GATE_V1:'});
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
    ids.set(id,{id,rid:record,sid,state});
  }
  return [...ids.values()].filter(x=>x.rid===rid);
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
    const active=mtsConversionGateActive_(mtsRoomsListAll_('converted-records?from='+from+'&isUncompleted=true'),rid);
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
      const old=mtsRoomsApi_('get','records/conversions/'+previous.id);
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
      const files=mtsCommissionAttachmentGet_('eventsessions/'+session[1]+'/files');
      if(files.length!==1||String(files[0].id)!==rid)
        throw Error('Сессия не подтверждена как содержащая одну исходную запись; POST запрещён.');
    }
    const at=new Date().toISOString();
    props.setProperty(key,JSON.stringify({phase:'sent',at,route:path}));
    mtsConversionGateAudit_(rid,path,'отправка','Зафиксировано намерение POST.');
    try{
      const response=send({...options,retry429:false});
      const id=mtsConversionGateId_(response?.id);
      if(!id||id===previous?.id)throw Error('МТС не вернул новый подтверждённый ID; повтор запрещён.');
      props.setProperty(key,JSON.stringify({phase:'accepted',id,at}));
      mtsConversionGateAudit_(rid,path,'принято','ID конвертации '+id);
      return response;
    }catch(e){
      const rejection=mtsRecPostRejection_(e,rid);
      if(rejection.kind==='existing'&&mtsConversionGateId_(rejection.id)){
        props.setProperty(key,JSON.stringify({phase:'accepted',id:String(rejection.id),at}));
        mtsConversionGateAudit_(rid,path,'существует','МТС вернул ID '+rejection.id);
      }else if(['busy','organization','rate'].includes(rejection.kind)){
        // Only documented definite refusal allows a later new attempt.
        if(raw)props.setProperty(key,raw);else props.deleteProperty(key);
        mtsConversionGateAudit_(rid,path,'отказ','HTTP '+Number(e.httpCode));
      }else{
        mtsConversionGateAudit_(rid,path,'неизвестный результат','Автоповтор запрещён; HTTP '+(Number(e.httpCode)||'не получен'));
      }
      throw e;
    }
  }finally{lock.releaseLock();}
}
