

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


