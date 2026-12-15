

// МТС Линк | Модуль: MtsApi.gs
// Единый API-клиент, токен, постраничная загрузка, ошибки
// Версия: 2026-10-23 | Перенесено из рабочего исходника БЕЗ изменения логики.

// ===== HTTP / API =====
function mtsRoomsToken_(required = true) {
  const token = PropertiesService.getScriptProperties().getProperty('MTS_TOKEN');
  if (required && !token) throw new Error('Не задан MTS_TOKEN в Свойствах скрипта.');
  return token || '';
}
function mtsRoomsApi_(method, path, payload, options = {}) {
  // Final fail-closed barrier for any older/manual conversion entrypoint.
  if(method==='post'&&/^(?:records\/\d+\/conversions|eventsessions\/\d+\/records\/conversions|convertedrecords\/\d+\/cancel)$/.test(path)&&
    typeof mtsPriorityGuard_==='function')mtsPriorityGuard_();
  if(method==='post'&&/^(?:records\/\d+\/conversions|eventsessions\/\d+\/records\/conversions)$/.test(path)){
    if(typeof mtsConversionGateSubmit_!=='function')throw Error('Единый шлюз конвертации недоступен; POST запрещён.');
    return mtsConversionGateSubmit_(path,payload,options,next=>mtsRoomsApiRaw_(method,path,payload,next));
  }
  return mtsRoomsApiRaw_(method,path,payload,options);
}
function mtsRoomsApiRaw_(method,path,payload,options={}){
  const opts = {
    method,
    headers: { 'x-auth-token': mtsRoomsToken_() },
    contentType: 'application/x-www-form-urlencoded',
    muteHttpExceptions: true
  };
  if (method !== 'get') {
    opts.payload = Object.entries(payload || {}).map(([k, v]) =>
      encodeURIComponent(k) + '=' + encodeURIComponent(String(v))).join('&');
  }
  for (let attempt = 0; attempt < 3; attempt++) {
    Utilities.sleep(MTS_ROOMS.pauseMs);
    const response = UrlFetchApp.fetch(MTS_ROOMS.api + path, opts);
    const status = response.getResponseCode();
    const body = response.getContentText();
    if (status === 429 && attempt < 2 && options.retry429 !== false) { Utilities.sleep(2000 * (attempt + 1)); continue; }
    if (status < 200 || status >= 300) {
      const err = new Error('API HTTP ' + status + ' [' + path + ']: ' + body.slice(0, 350));
      err.httpCode = status;
      err.mtsHttpMethod = method;
      if(method==='post'&&/\/conversions$/.test(path)){
        err.mtsConflictIds=mtsRecConflictIds_(body);
        err.mtsConversionQuota=/Simultaneous conversions quantity exceeded/i.test(body);
      }
      throw err;
    }
    if (!body) return {};
    try { return JSON.parse(body); }
    catch (_) { throw new Error('Ответ API не JSON: ' + body.slice(0, 200)); }
  }
  throw new Error('Превышен лимит запросов API.');
}
function mtsRoomsItems_(response) {
  if (Array.isArray(response)) return response;
  if (response && Array.isArray(response.items)) return response.items;
  if (response && Array.isArray(response.data)) return response.data;
  if (response && response.data && Array.isArray(response.data.items)) return response.data.items;
  throw new Error('Неизвестный формат списка в ответе API.');
}
function mtsRoomsListAll_(path) {
  const result = [];
  let lastFingerprint = '';
  for (let page = 1; page <= MTS_ROOMS.maxPages; page++) {
    const sep = path.includes('?') ? '&' : '?';
    const response = mtsRoomsApi_('get', path + sep +
      'perPage=' + MTS_ROOMS.perPage + '&page=' + page);
    const items = mtsRoomsItems_(response);
    if (items.length > MTS_ROOMS.perPage) {
      throw new Error('API вернул больше элементов, чем perPage; формат изменился.');
    }
    if (items.length === MTS_ROOMS.perPage) {
      const fingerprint = JSON.stringify([items[0], items[items.length - 1]]);
      if (fingerprint === lastFingerprint) {
        throw new Error('API вернул повторно ту же страницу; постраничный обход не работает.');
      }
      lastFingerprint = fingerprint;
    }
    result.push(...items);
    if (items.length < MTS_ROOMS.perPage) return result;
  }
  throw new Error('Слишком много страниц API; не удалось проверить полный список.');
}
function mtsRoomsParticipants_(sessionId) {
  return mtsRoomsListAll_('eventsessions/' + encodeURIComponent(sessionId) + '/participations');
}
function mtsRoomsError_(error) {
  SpreadsheetApp.getUi().alert('Ошибка МТС Линк', String(error.message || error),
    SpreadsheetApp.getUi().ButtonSet.OK);
}



/** Only recognize a clear API response. Never use a generic HTTP error
 * as proof of owner quota, and never retry an uncertain POST. */
function mtsRecPostRejection_(err,rid){
  if(err?.mtsGatePreflight===true)return {kind:'rate',preflightCode:Number(err.httpCode)||0};
  if(err?.mtsGateKind==='priority')return {kind:'organization',priorityNote:String(err.message||err)};
  if(err?.mtsGateKind==='capacity')return {kind:'organization',localLimit:true,count:err.mtsActiveCount};
  const code=Number(err&&err.httpCode),msg=String(err&&err.message||err);
  const fields=err?.mtsConflictIds||mtsRecConflictIds_(msg);
  const cv=fields.conversionId,rf=fields.recordId;
  const quota=err?.mtsConversionQuota===true||/Simultaneous conversions quantity exceeded/i.test(msg);
  // Official MTS docs: HTTP 409 is an owner conflict; 403 with this exact
  // message is the organization-wide simultaneous-conversion quota.
  if(code===409||(code===403&&quota)){
    if(cv&&rf===String(rid))return {kind:'existing',id:cv,recordId:rf};
    return {kind:code===403?'organization':'busy',id:cv,recordId:rf};
  }
  if(code===429)return {kind:'rate'};
  return {kind:'unknown'};
}
/** Extract only unambiguous numeric IDs; the response body itself is not
 * attached to the exception or persisted. */
function mtsRecConflictIds_(body){
  const unique=(key)=>{
    const re=new RegExp(key+'["\\x27]?\\s*:\\s*["\\x27]?([1-9]\\d*)\\b','gi');
    const ids=[...new Set(Array.from(String(body||'').matchAll(re),m=>m[1]))];
    return ids.length===1?ids[0]:'';
  };
  return {conversionId:unique('currentConversionID'),recordId:unique('recordFileId')};
}

function mtsRecRejectionNote_(refusal){
  if(refusal.priorityNote)return refusal.priorityNote;
  if(refusal.localLimit)return 'Общий лимит наших аккаунтов: '+refusal.count+' / 10 активных заданий (waiting + processing). Запуск отложен до освобождения места.';
  if(refusal.kind==='rate')return refusal.preflightCode?'МТС HTTP '+refusal.preflightCode+' при проверке перед POST; запрос конвертации не отправлен. Повтор позднее.':'МТС HTTP 429: ограничение частоты запросов; повтор позднее.';
  const scope=refusal.kind==='organization'?'МТС HTTP 403: исчерпан общий лимит одновременных конвертаций организации.':
    'МТС HTTP 409: у владельца уже идёт конвертация.';
  return scope+(refusal.recordId?' Запись '+refusal.recordId+'.':'')+
    (refusal.id?' ID конвертации '+refusal.id+'.':'')+' Повтор при следующем проходе.';
}
