
// МТС Линк | Модуль: Recordings.gs
// Обнаружение онлайн-записей, конвертация, проверка, журнал
// Версия: 2026-10-23 | Перенесено из рабочего исходника БЕЗ изменения логики.

function mtsRecOpenRegister() {
  try {
    const sh = mtsRecSheet_();
    SpreadsheetApp.setActiveSheet(sh);
    SpreadsheetApp.getUi().alert(
      'Лист «МТС Записи» готов.\n' +
      'Здесь одна строка = одна фактическая запись занятия.'
    );
  } catch (e) { mtsRoomsError_(e); }
}

/** Из выбранной строки с дисциплиной получает записи этой постоянной встречи. */
function mtsRecDiscoverForMeeting() {
  try {
    const source = SpreadsheetApp.getActiveSheet();
    if (source.getName() === MTS_REC.sheetName) {
      throw new Error('Сначала откройте лист дисциплин и выберите строку со встречей.');
    }
    const row = mtsRoomsSelectedRow_();
    const map = mtsRoomsHeaderMap_(source);
    if (!map['ссылка'].length || !map['дисциплина'].length) {
      throw new Error('В исходном листе нужны столбцы «ссылка» и «дисциплина».');
    }
    const state = mtsRoomsReadState_(source.getRange(row, map['ссылка'][0]));
    if (!state || !state.sessionId) {
      throw new Error(
        'Не найден ID сессии в примечании ячейки «ссылка». ' +
        'Автоматическое сопоставление возможно для встреч, созданных нашим скриптом.');
    }
    const roomOwnerId = state.ownerId;
    const sourceData = mtsRoomsRow_(source, row, map);
    const from = mtsRecFromDate_(source, row, map);
    const records = mtsRecAllRecords_(from, roomOwnerId);
    const filtered = records.filter(r =>
      String(r.eventSession && r.eventSession.id) === String(state.sessionId));
    const dest = mtsRecSheet_();
    const existing = mtsRecExistingIds_(dest);
    let added = 0;
    for (const record of filtered) {
      if (record.id == null) continue;
      if (existing.has(String(record.id))) continue;
      const obj = {
        'Дисциплина': sourceData.title,
        'Преподаватель': typeof mtsRecTeacherValue_==='function'&&
          (!state.link||String(state.link).trim()===String(sourceData.link).trim())?
          mtsRecTeacherValue_(sourceData.description):'',
        'Аккаунт': state.ownerEmail || sourceData.account,
        'ID сессии': String(state.sessionId),
        'ID записи': String(record.id),
        'Дата записи': String(record.createAt || record.createdAt || ''),
        'Название записи': String(record.name || sourceData.title),
        'Статус конвертации': 'Найдена, не конвертирована',
        ...mtsRecSourceFields_(record),
        'Комментарий': record.link ? 'Онлайн-запись: ' + record.link : ''
      };
      mtsRecAppend_(dest, obj);
      existing.add(String(record.id));
      added++;
    }
    SpreadsheetApp.getUi().alert(
      'Встреча: ' + sourceData.title + '\n' +
      'Найдено записей: ' + filtered.length + '\n' +
      'Добавлено в «МТС Записи»: ' + added + '\n' +
      'Уже были в таблице: ' + (filtered.length - added) + '\n\n' +
      'Если записей нет, проверьте доступ API «Записи — чтение» ' +
      'и настройку MTS_RECORDS_FROM.'
    );
  } catch (e) { mtsRoomsError_(e); }
}

/** Поставить одну выбранную онлайн-запись на конвертацию в MP4. */
function mtsRecStartConversion() {
  try {
    if(typeof mtsPriorityGuard_==='function')mtsPriorityGuard_();
    const c = mtsRecSelected_();
    const recordId = c.get('ID записи');
    if (!/^\d+$/.test(recordId)) throw new Error('Нет корректного ID записи.');
    const savedId = c.get('ID конвертации');
    if (savedId) {
      SpreadsheetApp.getUi().alert('Конвертация уже есть: ID ' + savedId + '. Проверьте статус.');
      return;
    }
    const oldStatus = c.get('Статус конвертации');
    if (/^запрос отправлен|^ошибка запуска/i.test(oldStatus)) {
      throw new Error(
        'У этой записи уже была попытка запуска. ' +
        'Сначала проверьте конвертации в кабинете МТС Линк: ' +
        'возможно, запрос выполнился, но ответ не был сохранён.');
    }
    const source = mtsRecFillSourceInfo_(c);
    const answer = SpreadsheetApp.getUi().alert(
      'Конвертация записи №' + recordId,
      'Создать MP4 для «' + c.get('Дисциплина') + '»?\n' +
      'Длительность: ' + mtsRecDurationText_(source.duration) + '\n' +
      'Размер исходной записи: ' + mtsRecSizeText_(source.size) + '\n' +
      'Размер будущего MP4 заранее неизвестен.\n' +
      'Качество 720p, отображение чата. Запись до 24 часов.',
      SpreadsheetApp.getUi().ButtonSet.YES_NO
    );
    if (answer !== SpreadsheetApp.getUi().Button.YES) return;
    if(typeof mtsPriorityGuard_==='function')mtsPriorityGuard_();
    // Фиксируем факт отправки ДО запроса, чтобы при обрыве не запускать дубль.
    const requestedAt=new Date().toISOString();
    c.set('Статус конвертации', 'Запрос отправлен — проверить');
    SpreadsheetApp.flush();
    let result;
    try {
      result = mtsRoomsApi_('post',
        'records/' + encodeURIComponent(recordId) + '/conversions',
        {quality: '720', view: 'chat'});
    } catch (e) {
      // МТС иногда сообщает ID уже запущенной конвертации в тексте ошибки.
      // Если API подтверждает, что это именно наша запись, используем ID.
      const msg = String(e.message || e);
      const cv = /currentConversionID["']?\s*:\s*["']?(\d+)/i.exec(msg);
      const rf = /recordFileId["']?\s*:\s*["']?(\d+)/i.exec(msg);
      if (cv && rf && String(rf[1]) === recordId) {
        c.set('ID конвертации', cv[1]);
        c.set('Статус конвертации', 'Конвертация уже выполняется');
        c.set('Комментарий', 'API вернул существующую конвертацию.');
        return;
      }
      c.set('Статус конвертации', 'Ошибка запуска — проверить вручную');
      c.set('Комментарий', msg.slice(0, 450));
      if(typeof mtsRecDiagObserve_==='function')
        try{mtsRecDiagObserve_(c,null,msg);}catch(diagError){
          Logger.log('Диагностика: '+String(diagError.message||diagError));}
      throw e;
    }
    if (!result || !result.id) {
      if(typeof mtsRecDiagObserve_==='function')
        try{mtsRecDiagObserve_(c,null,'API не вернул ID конвертации');}
        catch(diagError){Logger.log('Диагностика: '+String(diagError.message||diagError));}
      throw new Error('API не вернул ID конвертации. Запрос мог выполниться; проверьте кабинет.');
    }
    c.set('ID конвертации', String(result.id));
    c.set('Статус конвертации', 'waiting');
    if(typeof mtsRecTimingStart_==='function')
      mtsRecTimingStart_(c,String(result.id),requestedAt);
    c.set('Комментарий', 'Конвертация запущена ' + new Date().toLocaleString());
    SpreadsheetApp.getUi().alert('Конвертация запущена. ID: ' + result.id);
  } catch (e) { mtsRoomsError_(e); }
}

/** Проверить одну выбранную конвертацию и получить URL готового MP4. */
function mtsRecCheckConversion() {
  try {
    const c = mtsRecSelected_();
    const progress = mtsRecProgressIndex_([c]);
    const status = mtsRecRefresh_(c, progress);
    SpreadsheetApp.getUi().alert('Статус конвертации: ' + status +
      (c.get('Прогресс конвертации, %') ? '\nПрогресс: ' + c.get('Прогресс конвертации, %') + '%' : '') +
      (c.get('MP4 ссылка') ? '\nСсылка на MP4 сохранена.' : ''));
  } catch (e) { mtsRoomsError_(e); }
}

/** Проверить до 10 записей, начиная с выбранной строки листа «МТС Записи». */
function mtsRecCheckTen() {
  try {
    const sh = mtsRecSelected_().sh;
    const start = SpreadsheetApp.getActiveRange().getRow();
    let checked = 0;
    const errors = [];
    const targets = [];
    for (let row = start; row <= sh.getLastRow() && targets.length < 10; row++) {
      const item = mtsRecContext_(sh, row);
      if (item.get('ID конвертации')) targets.push(item);
    }
    const progress = mtsRecProgressIndex_(targets);
    for (const c of targets) {
      const row = c.row;
      try { mtsRecRefresh_(c, progress); }
      catch (e) {
        c.set('Комментарий', String(e.message || e).slice(0, 450));
        errors.push('Строка ' + row + ': ' + String(e.message || e));
      }
      checked++;
    }
    SpreadsheetApp.getUi().alert('Проверено: ' + checked +
      (errors.length ? '\nОшибки:\n' + errors.join('\n').slice(0, 1500) : ''));
  } catch (e) { mtsRoomsError_(e); }
}

/** Открыть окно с кликабельной ссылкой для сохранения MP4 на компьютер. */
// ===== Внутренние функции модуля записей =====
/** Only the online-record viewer URL provided by MTS Link is accepted.
 * Never construct it from a record ID or use a temporary MP4 downloadUrl.
 */
function mtsRecViewLink_(url) {
  const value=String(url||'').trim();
  if (!/^https:\/\/(?:[a-z0-9-]+\.)*(?:webinar\.ru|mts-link\.ru)\/[^\s<>"']+$/i.test(value))
    return '';
  if (/^https:\/\/events-storage\./i.test(value) ||
      /\/api-storage\/download\//i.test(value))return '';
  return value;
}
/**
 * A permanent MTS meeting has one shared record-new landing page, so a
 * /record-new/... URL may play the latest recording instead of THIS record.
 * Only after a fresh /records response has identified the numeric record ID
 * (and, when present, the session) can we add /record-file/{record ID}.
 * Never invent record-new IDs, accept a conflicting file suffix or publish.
 */
function mtsRecSpecificViewerUrl_(record,diagnostics){
  const r=record&&typeof record==='object'?record:{},
    nested=r.record&&typeof r.record==='object'?r.record:{};
  const id=String(r.id!=null?r.id:nested.id!=null?nested.id:'').trim();
  const source=r.link||nested.link;
  const raw=mtsRecViewLink_(source);
  const explain=message=>{
    if(diagnostics&&typeof diagnostics==='object')diagnostics.reason=message;
    return '';
  };
  if(!raw)return explain(source?
    'МТС вернул ссылку с неподдерживаемым доменом или небезопасным форматом.':
    'МТС не вернул ссылку просмотра.');
  // Legacy Webinar URLs cannot safely be transformed into MTS's modern
  // /record-file/ path. Leave them untouched (and keep collision detection).
  if(!/^https:\/\/my\.mts-link\.ru\//i.test(raw))return raw;
  if(!/^\d+$/.test(id))
    return explain('Не получен числовой ID конкретной записи из API МТС.');
  const parsed=/^https:\/\/my\.mts-link\.ru\/(?:j\/)?(\d+)\/(\d+)\/record-new\/(\d+)(?:\/record-file\/(\d+))?\/?(?:[?#][^\s]*)?$/i.exec(raw);
  if(!parsed)return explain('API вернул ссылку my.mts-link.ru, но её путь не распознан. '+
    'Ожидается /[j/]ORG/ROOM/record-new/ACTIVITY[/record-file/ID].');
  // Important: the second URL segment is a room/link routing identifier,
  // NOT necessarily eventSession.id. Official GET /records responses already
  // show they can differ. The calling audit independently verifies both
  // record.id and eventSession.id against the sheet before reaching here.
  if(parsed[4]&&parsed[4]!==id)
    return explain('Ссылка API содержит /record-file/'+parsed[4]+
      ', но подтверждённый ID записи: '+id+'. Подмена запрещена.');
  return 'https://my.mts-link.ru/'+parsed[1]+'/'+parsed[2]+
    '/record-new/'+parsed[3]+'/record-file/'+id;
}
/** Source metadata is the original online recording, NOT the converted MP4. */
/** A viewer URL must never be assigned to two different online record IDs. */
function mtsRecViewerUrlCollision_(sh,recordId,url){
  const candidate=String(url||'').trim(),id=String(recordId||'').trim();
  if(!candidate||!id||!sh||typeof sh.getRange!=='function'||
     typeof sh.getLastRow!=='function')return false;
  const cols=mtsRecColumns_(sh),idCol=cols[mtsRoomsNormalize_('ID записи')],
    linkCol=cols[mtsRoomsNormalize_('МТС: просмотр записи')];
  if(!idCol||!linkCol||sh.getLastRow()<2)return false;
  const min=Math.min(idCol,linkCol),width=Math.abs(idCol-linkCol)+1;
  const data=sh.getRange(2,min,sh.getLastRow()-1,width).getDisplayValues();
  for(const row of data)
    if(String(row[linkCol-min]||'').trim()===candidate&&
       String(row[idCol-min]||'').trim()!==id)return true;
  return false;
}
function mtsRecSourceFields_(record) {
  const file = record && typeof record === 'object' ? record : {};
  const nested = file.record && typeof file.record === 'object' ? file.record : {};
  const size = Number(file.size != null ? file.size : nested.size);
  const duration = Number(file.duration != null ? file.duration : nested.duration);
  return {
    'Размер исходной записи, байт': Number.isFinite(size) && size > 0 ? Math.round(size) : '',
    'Длительность записи, с': Number.isFinite(duration) && duration > 0 ? duration : '',
    'МТС: просмотр записи': mtsRecSpecificViewerUrl_(file)
  };
}
function mtsRecDurationText_(seconds) {
  const s = Number(seconds);
  if (!Number.isFinite(s) || s <= 0) return 'нет данных';
  const total = Math.round(s);
  return [Math.floor(total / 3600), Math.floor(total % 3600 / 60), total % 60]
    .map(x => String(x).padStart(2, '0')).join(':');
}
function mtsRecSizeText_(bytes) {
  const n = Number(bytes);
  return Number.isFinite(n) && n > 0 ? (n / 1000000).toFixed(2) + ' МБ' : 'нет данных';
}
/** Optional metadata read; an unavailable file must never block a conversion. */
function mtsRecFillSourceInfo_(c) {
  let duration = Number(c.get('Длительность записи, с')) || 0;
  let size = Number(c.get('Размер исходной записи, байт')) || 0;
  const id = c.get('ID записи');
  if ((!duration || !size) && /^\d+$/.test(id)) {
    try {
      const fields = mtsRecSourceFields_(mtsRoomsApi_('get', 'fileSystem/file/' + encodeURIComponent(id)));
      if (!duration && fields['Длительность записи, с']) {
        duration = fields['Длительность записи, с'];
        c.set('Длительность записи, с', duration);
      }
      if (!size && fields['Размер исходной записи, байт']) {
        size = fields['Размер исходной записи, байт'];
        c.set('Размер исходной записи, байт', size);
      }
    } catch (_) { /* Metadata is informative, not required for conversion. */ }
  }
  return {duration, size};
}
/** Optional progress snapshot from GET /converted-records.
 * Bounded pagination and fallback: a failure never interrupts status checking.
 */
function mtsRecProgressIndex_(contexts) {
  const ids = new Set((contexts || []).map(c => String(c.get('ID конвертации') || ''))
    .filter(x => /^\d+$/.test(x)));
  const index = new Map();
  if (!ids.size) return index;
  const from = new Date(Date.now() - 90 * 86400000).toISOString().slice(0, 10);
  try {
    for (let page = 1; page <= 3; page++) {
      const response = mtsRoomsApi_('get', 'converted-records?from=' + from +
        '&isUncompleted=true&perPage=500&page=' + page);
      const items = mtsRoomsItems_(response);
      for (const item of items) {
        if (!item || !ids.has(String(item.id))) continue;
        index.set(String(item.id), item);
      }
      if (items.length < 500 || index.size === ids.size) break;
    }
  } catch (_) { /* We can still read authoritative state via /records/conversions. */ }
  return index;
}

function mtsRecRefresh_(c, progressIndex) {
  const wasCompleted=c.get('Статус конвертации').toLowerCase()==='completed';
  const id = c.get('ID конвертации');
  if (!/^\d+$/.test(id)) throw new Error('У выбранной записи нет ID конвертации.');
  const info = mtsRoomsApi_('get',
    'records/conversions/' + encodeURIComponent(id));
  const status = String(info.state || '').toLowerCase();
  if (!status) throw new Error('API не вернул статус конвертации.');
  if(info.id!=null&&String(info.id)!==String(id)||info.recordFileId!=null&&String(info.recordFileId)!==c.get('ID записи')||
     info.recordFile?.id!=null&&String(info.recordFile.id)!==c.get('ID записи')||info.recordFile?.eventSession?.id!=null&&String(info.recordFile.eventSession.id)!==c.get('ID сессии'))
    throw Error('API вернул конвертацию другой записи или сессии. Статус не изменён.');
  if(status!=='completed')c.set('Статус конвертации', status);
  const snapshot = progressIndex && progressIndex.get(String(id));
  const raw = snapshot && snapshot.progress != null ? snapshot.progress : info.progress;
  const number = Number(raw);
  if (status === 'completed') c.set('Прогресс конвертации, %', 100);
  else if (raw != null && raw !== '' && Number.isFinite(number) && number >= 0 && number <= 100)
    c.set('Прогресс конвертации, %', number);
  if (status === 'completed') {
    if(typeof mtsRecTimingCompleted_==='function')
      mtsRecTimingCompleted_(c,snapshot);
    if(!wasCompleted&&typeof mtsRecordingAuditEvent_==='function')
      mtsRecordingAuditEvent_('Конвертация MP4',c,'готово',
        'МТС подтвердил готовность MP4');
    const file = mtsRoomsApi_('get',
      'fileSystem/file/' + encodeURIComponent(id));
    mtsRecRequireHttps_(file.downloadUrl);
    c.set('MP4 ссылка', file.downloadUrl);
    if (Number(file.size) > 0) c.set('Размер MP4, байт', Number(file.size));
    c.set('Статус конвертации',status);
  }
  // Keep terminal failures visible on the same row; diagnostics must not
  // interrupt normal polling, conversion or MP4 handling.
  if(typeof mtsRecDiagObserve_==='function'){
    try{mtsRecDiagObserve_(c,info);}
    catch(e){Logger.log('Не удалось обновить диагностику конвертации: '+String(e.message||e));}
  }
  return status;
}

function mtsRecFromDate_(sh, row, map) {
  const p = PropertiesService.getScriptProperties().getProperty('MTS_RECORDS_FROM');
  if (p) {
    if (!/^\d{4}-\d{2}-\d{2}$/.test(p)) {
      throw new Error('MTS_RECORDS_FROM должен быть в формате ГГГГ-ММ-ДД.');
    }
    return p + ' 00:00:00';
  }
  const cols = map['дата создания'] || [];
  const val = cols.length ? sh.getRange(row, cols[0]).getValue() : '';
  const parsed = val instanceof Date && !isNaN(val.getTime()) ? val
    : new Date(Date.now() - 365 * 86400000);
  const start = new Date(parsed.getTime() - 2 * 86400000);
  return Utilities.formatDate(start,
    SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone(),
    'yyyy-MM-dd 00:00:00');
}

function mtsRecAllRecords_(from, ownerId) {
  const records = [];
  for (let page = 0; page < MTS_REC.maxPages; page++) {
    const query = 'records?from=' + encodeURIComponent(from) +
      '&limit=' + MTS_REC.listLimit +
      '&offset=' + (page * MTS_REC.listLimit) +
      (ownerId ? '&userId=' + encodeURIComponent(ownerId) : '');
    const data = mtsRoomsApi_('get', query);
    const batch = mtsRoomsItems_(data);
    records.push(...batch);
    if (batch.length < MTS_REC.listLimit) return records;
  }
  throw new Error('Слишком много записей в диапазоне. ' +
    'Укажите более позднюю дату в MTS_RECORDS_FROM и повторите.');
}

/** Display decimal megabytes (1 MB = 1,000,000 bytes).
 * Exact byte counters remain stored internally for strict upload verification.
 */
const MTS_REC_MB_PAIRS = Object.freeze([
  ['Размер исходной записи, байт', 'Размер исходной записи, МБ'],
  ['Размер MP4, байт', 'Размер MP4, МБ'],
  ['Яндекс: размер, байт', 'Яндекс: размер, МБ']
]);
function mtsRecMegabytes_(value) {
  const n = Number(value);
  return Number.isFinite(n) && n > 0 ? n / 1000000 : '';
}
/** One-time backfill of existing rows when an MB column is created.
 * Subsequent writes maintain the mirrored display column; no byte precision is lost.
 */
function mtsRecPrepareSizeDisplay_(sh, newColumns) {
  const cols = mtsRecColumns_(sh);
  for (const [raw,display] of MTS_REC_MB_PAIRS) {
    const rawCol = cols[mtsRoomsNormalize_(raw)];
    const mbCol = cols[mtsRoomsNormalize_(display)];
    if (!rawCol || !mbCol) continue;
    if (newColumns.has(mtsRoomsNormalize_(display))) {
      const count = sh.getLastRow() - 1;
      if (count > 0) {
        const bytes = sh.getRange(2,rawCol,count,1).getValues();
        sh.getRange(2,mbCol,count,1).setValues(bytes.map(x=>[mtsRecMegabytes_(x[0])]));
      }
      if (sh.getMaxRows() > 1)
        sh.getRange(2,mbCol,sh.getMaxRows()-1,1).setNumberFormat('0.00');
    }
    // Existing scripts and API checks still use the exact bytes in this column.
    if (typeof sh.hideColumns === 'function') sh.hideColumns(rawCol);
  }
}
/** Safe, idempotent display-only conversion. Raw seconds remain numeric.
 * HH:MM:SS is TEXT, so durations over 24 hours never wrap at midnight.
 */
function mtsRecDurationDisplay_(seconds){
  const n=Number(seconds);
  return seconds==null||String(seconds).trim()===''||
    !Number.isFinite(n)||n<=0?'':mtsRecDurationText_(n);
}
/** On the first deployment, migrate existing numeric duration rows once.
 * Future rows and metadata updates maintain the display value automatically.
 */
function mtsRecPrepareDurationDisplay_(sh,newColumns){
  const cols=mtsRecColumns_(sh);
  const raw=cols[mtsRoomsNormalize_('Длительность записи, с')],
    display=cols[mtsRoomsNormalize_('Длительность записи')];
  if(!raw||!display)return;
  // Force a textual duration before backfilling; Google Sheets time values
  // otherwise wrap after 24 hours and may suppress the leading 00.
  if(typeof sh.getMaxRows==='function'&&sh.getMaxRows()>1)
    sh.getRange(2,display,sh.getMaxRows()-1,1).setNumberFormat('@');
  if(newColumns.has(mtsRoomsNormalize_('Длительность записи'))&&
     sh.getLastRow()>1){
    const count=sh.getLastRow()-1;
    const values=sh.getRange(2,raw,count,1).getValues();
    // Avoid formulas so duration is an actual fixed value, not volatile.
    sh.getRange(2,display,count,1)
      .setValues(values.map(x=>[mtsRecDurationDisplay_(x[0])]));
  }
  // Existing hidden source still feeds precise API arithmetic.
  if(typeof sh.hideColumns==='function')sh.hideColumns(raw);
}
function mtsRecSheet_() {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  let sh = book.getSheetByName(MTS_REC.sheetName);
  const newColumns = new Set();
  if (!sh) {
    sh = book.insertSheet(MTS_REC.sheetName);
    sh.getRange(1, 1, 1, MTS_REC.headers.length).setValues([MTS_REC.headers]);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, MTS_REC.headers.length).setFontWeight('bold');
    MTS_REC.headers.forEach(name=>newColumns.add(mtsRoomsNormalize_(name)));
  } else {
    const existing = sh.getLastColumn() >= 1
      ? sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0]
      : [];
    for (const heading of MTS_REC.headers) {
      if (!existing.some(h => mtsRoomsNormalize_(h) === mtsRoomsNormalize_(heading)||
        heading==='Конвертация: начало МСК'&&['Время запроса, МСК','Дата и время запроса, МСК'].includes(h)||heading==='Время конвертации'&&h==='От запроса до MP4 (включая ожидание)')) {
        const pos = Math.max(1, sh.getLastColumn() + 1);
        if (pos > sh.getMaxColumns()) sh.insertColumnAfter(sh.getMaxColumns());
        sh.getRange(1, pos).setValue(heading);
        existing.push(heading);
        newColumns.add(mtsRoomsNormalize_(heading));
      }
    }
  }
  mtsRecPrepareSizeDisplay_(sh,newColumns);
  mtsRecPrepareDurationDisplay_(sh,newColumns);
  const elapsedCol=mtsRecColumns_(sh)[mtsRoomsNormalize_('Время конвертации')];
  if(elapsedCol&&typeof sh.getMaxRows==='function'&&sh.getMaxRows()>1)
    sh.getRange(2,elapsedCol,sh.getMaxRows()-1,1).setNumberFormat('@');
  if(newColumns.has(mtsRoomsNormalize_('Конвертация: начало МСК'))&&typeof mtsRecTimingMoscowBackfill_==='function')
    mtsRecTimingMoscowBackfill_(sh);
  // Persist ISO timestamps as TEXT; Google Sheets must never convert them
  // into locale-dependent dates or time-zone-shifted display values.
  for(const name of ['Конвертация: начало UTC','Конвертация: завершение UTC']){
    if(newColumns.has(mtsRoomsNormalize_(name))&&sh.getMaxRows()>1){
      const col=mtsRecColumns_(sh)[mtsRoomsNormalize_(name)];
      sh.getRange(2,col,sh.getMaxRows()-1,1).setNumberFormat('@');
    }
    const col=mtsRecColumns_(sh)[mtsRoomsNormalize_(name)];
    if(col&&typeof sh.hideColumns==='function')sh.hideColumns(col);
  }
  const provenance=mtsRecColumns_(sh)[mtsRoomsNormalize_('Конвертация: источник времени')];
  if(provenance&&typeof sh.hideColumns==='function')sh.hideColumns(provenance);
  if (newColumns.has(mtsRoomsNormalize_('МТС: просмотр записи')))
    mtsRecBackfillViewerLinks_(sh);
  return sh;
}
/** Backfill previously saved link values only. No network request or permission change. */
function mtsRecBackfillViewerLinks_(sh) {
  const cols=mtsRecColumns_(sh),dest=cols[mtsRoomsNormalize_('МТС: просмотр записи')];
  const notes=cols[mtsRoomsNormalize_('Комментарий')];
  const count=sh.getLastRow()-1;
  if (!dest||!notes||count<1)return;
  const data=sh.getRange(2,notes,count,1).getDisplayValues();
  const candidates=data.map(row=>{
    const found=/^Онлайн-запись:\s*(https:\/\/\S+)/i.exec(row[0]);
    return found?mtsRecViewLink_(found[1]):'';
  });
  const idCol=cols[mtsRoomsNormalize_('ID записи')];
  const ids=idCol?sh.getRange(2,idCol,count,1).getDisplayValues().map(r=>r[0]):[];
  const references=new Map();
  candidates.forEach((link,i)=>{
    if(!link)return;
    if(!references.has(link))references.set(link,new Set());
    references.get(link).add(String(ids[i]||'').trim());
  });
  // Do not revive duplicate legacy links when this column is first created.
  const values=candidates.map(link=>[
    link&&references.get(link).size===1?link:''
  ]);
  sh.getRange(2,dest,count,1).setValues(values);
}
function mtsRecColumns_(sh) {
  const headings = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0];
  const map = {};
  headings.forEach((t, i) => {map[mtsRoomsNormalize_(t)] = i + 1;});
  const old=mtsRoomsNormalize_('Конвертация: начало МСК'),current=mtsRoomsNormalize_('Время запроса, МСК');
  const full=mtsRoomsNormalize_('Дата и время запроса, МСК'),legacy=mtsRoomsNormalize_('От запроса до MP4 (включая ожидание)'),elapsed=mtsRoomsNormalize_('Время конвертации');
  if(map[full]){map[old]=map[full];map[current]=map[full];}
  if(map[legacy])map[elapsed]=map[legacy];
  if(map[current]&&!map[old])map[old]=map[current];
  if(map[old]&&!map[current])map[current]=map[old];
  return map;
}
function mtsRecContext_(sh, row) {
  const cols = mtsRecColumns_(sh);
  return {
    sh, row,
    get(name) {
      const col = cols[mtsRoomsNormalize_(name)];
      if (!col) throw new Error('Нет столбца «' + name + '».');
      return sh.getRange(row, col).getDisplayValue().trim();
    },
    set(name, val) {
      const key = mtsRoomsNormalize_(name);
      const col = cols[key];
      if (!col) throw new Error('Нет столбца «' + name + '».');
      if(key===mtsRoomsNormalize_('МТС: просмотр записи')&&val&&
         mtsRecViewerUrlCollision_(sh,this.get('ID записи'),val))
        throw Error('Одинаковая ссылка на просмотр обнаружена у разных ID записей. '+
          'Используйте «Сверить ссылки онлайн-записей — весь лист».');
      sh.getRange(row, col).setValue(val);
      const pair = MTS_REC_MB_PAIRS.find(x=>mtsRoomsNormalize_(x[0])===key);
      const mbCol = pair && cols[mtsRoomsNormalize_(pair[1])];
      if (mbCol) sh.getRange(row, mbCol).setValue(mtsRecMegabytes_(val));
      if(key===mtsRoomsNormalize_('Длительность записи, с')){
        const visible=cols[mtsRoomsNormalize_('Длительность записи')];
        if(visible)sh.getRange(row,visible).setValue(mtsRecDurationDisplay_(val));
      }
    }
  };
}
function mtsRecSelected_() {
  const sh = SpreadsheetApp.getActiveSheet();
  if (sh.getName() !== MTS_REC.sheetName) {
    throw new Error('Выберите строку на листе «МТС Записи».');
  }
  const row = mtsRoomsSelectedRow_();
  mtsRecSheet_(); // Add newly introduced journal columns in older workbooks.
  return mtsRecContext_(sh, row);
}
/** Refresh genuine online viewer links for selected records, including historical rows.
 * Read-only MTS request restricted to one numeric record ID and its recording date.
 * Never modifies sharing rights on MTS Link.
 */
function mtsRecRefreshViewerLinksSelected() {
  try {
    const sh=mtsRecSheet_();
    mtsYdEnsureColumns_(sh);
    if(SpreadsheetApp.getActiveSheet().getName()!==MTS_REC.sheetName)
      throw Error('Откройте «МТС Записи» и выделите строки записей.');
    const rows=mtsBulkRows_(sh,'selected');
    const first=rows.slice(0,10);
    const rest=rows.length-first.length;
    let filled=0;
    const issues=[];
    mtsBulkLock_(()=>{
      for(const row of first){
        const c=mtsRecContext_(sh,row);
        const r=mtsRecReconcileOne_(c);
        filled+=r.filled;
        r.errors.concat(r.missing).forEach(msg=>issues.push('Строка '+row+': '+msg));
      }
    });
    SpreadsheetApp.getUi().alert('Проверка и дозаполнение полей записей\n'+
      'Обработано строк: '+first.length+'\nЗаполнено пустых полей: '+filled+
      '\nОсталось за пределом 10 строк: '+rest+
      (issues.length?'\nТребуют внимания:\n'+issues.slice(0,12).join('\n').slice(0,1400):'')+
      '\nЗагрузка, публикация и удаление не запускались.');
  }catch(e){mtsRoomsError_(e);}
}
function mtsRecExistingIds_(sh) {
  const ids = new Set();
  const col = mtsRecColumns_(sh)[mtsRoomsNormalize_('ID записи')];
  if (sh.getLastRow() > 1) {
    for (const r of sh.getRange(2, col, sh.getLastRow() - 1).getDisplayValues()) {
      if (r[0]) ids.add(String(r[0]).trim());
    }
  }
  return ids;
}
function mtsRecAppend_(sh, record) {
  const cols = mtsRecColumns_(sh);
  const next={...record};
  const link=String(next['МТС: просмотр записи']||'').trim();
  if(link&&mtsRecViewerUrlCollision_(sh,next['ID записи'],link)){
    // Insert the record but leave its misleading viewer link empty.
    next['МТС: просмотр записи']='';
    Logger.log('ID '+String(next['ID записи'])+
      ': ссылка просмотра совпадает с URL другой записи; URL пропущен.');
  }
  const values = new Array(sh.getLastColumn()).fill('');
  for (const [heading, value] of Object.entries(next)) {
    const col = cols[mtsRoomsNormalize_(heading)];
    if (!col) throw new Error('Отсутствует столбец «' + heading + '».');
    values[col - 1] = value;
  }
  for (const [raw,display] of MTS_REC_MB_PAIRS) {
    const mbCol = cols[mtsRoomsNormalize_(display)];
    if (mbCol && Object.hasOwn(record,raw))
      values[mbCol-1] = mtsRecMegabytes_(record[raw]);
  }
  const visible=cols[mtsRoomsNormalize_('Длительность записи')];
  if(visible&&Object.hasOwn(record,'Длительность записи, с'))
    values[visible-1]=mtsRecDurationDisplay_(record['Длительность записи, с']);
  sh.appendRow(values);
}
function mtsRecRequireHttps_(url) {
  if (typeof url !== 'string' || !/^https:\/\/[^\s]+$/i.test(url)) {
    throw new Error('Нет корректной HTTPS-ссылки на готовый MP4.');
  }
}
function mtsRecHtml_(value) {
  return String(value).replace(/&/g, '&amp;').replace(/</g, '&lt;')
    .replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;');
}


