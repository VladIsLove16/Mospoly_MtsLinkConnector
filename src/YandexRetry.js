/**
 * Bounded automatic retries of CONFIRMED failed Yandex remote uploads.
 * State lives in Script Properties per numeric recording ID. This avoids
 * rewriting existing rows and survives triggers, failures and redeployment.
 * No MP4 bytes, temporary URLs, OAuth tokens or operation response bodies
 * are stored in properties.
 */
const MTS_YD_RETRY=Object.freeze({
  prefix:'MTS_YD_RETRY_V1_',maxRetries:3,minutes:[10,30,60]
});
function mtsYdRetryKey_(c){
  const id=String(c.get('ID записи')||'');
  if(!/^\d+$/.test(id))throw Error('Автоповтор Яндекса: нет числового ID записи.');
  return MTS_YD_RETRY.prefix+(c.sh&&typeof c.sh.getName==='function'&&c.sh.getName()==='Комиссионные записи'?'COMMISSION_':'')+id;
}
function mtsYdRetryState_(c){
  const raw=PropertiesService.getScriptProperties().getProperty(mtsYdRetryKey_(c));
  if(!raw)return {retries:0,nextAt:0,failedOperation:''};
  let saved;
  try{saved=JSON.parse(raw);}catch(_){throw Error('Повреждено состояние повторов Яндекса. Автоматическая отправка остановлена.');}
  if(!saved||!Number.isInteger(saved.retries)||saved.retries<0||
      saved.retries>MTS_YD_RETRY.maxRetries||
      !Number.isFinite(saved.nextAt)||saved.nextAt<0||
      typeof saved.failedOperation!=='string')
    throw Error('Некорректное состояние повторов Яндекса. Автоматическая отправка остановлена.');
  return saved;
}
function mtsYdRetrySave_(c,state){
  PropertiesService.getScriptProperties().setProperty(mtsYdRetryKey_(c),JSON.stringify(state));
}
function mtsYdRetryClear_(c){
  PropertiesService.getScriptProperties().deleteProperty(mtsYdRetryKey_(c));
}
/** Called once for each distinct server-reported failed operation. */
function mtsYdRetryFailed_(c){
  const op=c.get('Яндекс: операция');
  if(!/^https:\/\/cloud-api\.yandex\.net\/v1\/disk\/operations\/[a-z0-9_-]+\/?$/i.test(op))
    return false;
  const state=mtsYdRetryState_(c);
  if(state.failedOperation===op)return false;
  state.failedOperation=op;
  const exhausted=state.retries>=MTS_YD_RETRY.maxRetries;
  state.nextAt=exhausted?0:Date.now()+
    MTS_YD_RETRY.minutes[state.retries]*60000;
  mtsYdRetrySave_(c,state);
  if(typeof mtsRecordingAuditEvent_==='function')
    mtsRecordingAuditEvent_('Загрузка Яндекс',c,exhausted?'повторы исчерпаны':'повтор запланирован',
      exhausted?'Исчерпаны три автоматических повтора, требуется ручная проверка.':
        'Попытка '+(state.retries+1)+' из '+MTS_YD_RETRY.maxRetries+
        ' не раньше '+new Date(state.nextAt).toISOString());
  return true;
}
/** Called using in-memory preview rows in the 10-minute sheet-only guard. */
function mtsYdRetryReady_(c,at){
  if(c.get('Яндекс: статус')!=='Ошибка загрузки'||
     c.get('Статус конвертации').toLowerCase()!=='completed'||
     !c.get('Яндекс: путь'))return false;
  if(!/^https:\/\/cloud-api\.yandex\.net\/v1\/disk\/operations\/[a-z0-9_-]+\/?$/i
      .test(c.get('Яндекс: операция')))return false;
  const state=mtsYdRetryState_(c);
  return state.retries<MTS_YD_RETRY.maxRetries&&
    (!state.nextAt||state.nextAt<=(at||Date.now()));
}
/** Never retry an unconfirmed/timeout upload, overwrite a file or reuse URL. */
function mtsYdRetryAutomatically_(c){
  if(!mtsYdRetryReady_(c))return {skipped:true};
  const previousOperation=c.get('Яндекс: операция');
  const previous=mtsYdCheck_(c); // remote GET: requires actual failed state
  if(previous==='Загружено')return {confirmed:true};
  if(previous!=='Ошибка загрузки'||!mtsYdRetryReady_(c))return {skipped:true};
  // Check again immediately before sending another remote operation.
  const existing=mtsYdGetResource_(c.get('Яндекс: путь'));
  if(existing){
    try{
      mtsYdConfirmFile_(c,existing);
      return {confirmed:true};
    }catch(e){
      // A path occupied by a wrong/incomplete file needs human review;
      // repeated POSTs must never overwrite or work around that conflict.
      const blocked=mtsYdRetryState_(c);
      blocked.retries=MTS_YD_RETRY.maxRetries;
      blocked.nextAt=0;
      mtsYdRetrySave_(c,blocked);
      if(typeof mtsRecordingAuditEvent_==='function')
        mtsRecordingAuditEvent_('Загрузка Яндекс',c,'требует проверки',
          'По пути на Яндекс Диске есть ресурс, не совпадающий с MP4 по размеру или типу. '+
          'Автоматический повтор заблокирован.');
      throw e;
    }
  }
  const state=mtsYdRetryState_(c);
  state.retries++;
  state.nextAt=0;
  mtsYdRetrySave_(c,state); // persist attempt BEFORE any network POST
  if(typeof mtsRecordingAuditEvent_==='function')
    mtsRecordingAuditEvent_('Загрузка Яндекс',c,'повтор',
      'Повторная отправка '+state.retries+'/'+MTS_YD_RETRY.maxRetries+
      ': старая операция failed, файла на Диске нет; получаем свежую MP4-ссылку');
  c.set('Яндекс: операция','');
  c.set('Яндекс: ошибка','');
  c.set('Яндекс: статус','');
  SpreadsheetApp.flush();
  try{
    mtsYdSubmit_(c,true); // reads NEW MTS URL, never overwrites existing file
    return {submitted:true,attempt:state.retries};
  }catch(e){
    // If no request was prepared, restore the confirmed failed operation and
    // safely schedule later. If status says "Запрос отправлен", the POST may
    // have reached Yandex: NEVER automatically resend that ambiguous request.
    if(!c.get('Яндекс: статус')&&!c.get('Яндекс: операция')){
      c.set('Яндекс: операция',previousOperation);
      c.set('Яндекс: статус','Ошибка загрузки');
      const retry=mtsYdRetryState_(c);
      retry.nextAt=Date.now()+
        MTS_YD_RETRY.minutes[Math.min(retry.retries,MTS_YD_RETRY.minutes.length-1)]*60000;
      mtsYdRetrySave_(c,retry);
    }
    if(typeof mtsYdSafeFailureText_==='function')
      c.set('Яндекс: ошибка',mtsYdSafeFailureText_(e.message||e));
    throw e;
  }
}
