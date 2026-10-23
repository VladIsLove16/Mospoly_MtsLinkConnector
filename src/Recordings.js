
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
        'Аккаунт': state.ownerEmail || sourceData.account,
        'ID сессии': String(state.sessionId),
        'ID записи': String(record.id),
        'Дата записи': String(record.createAt || record.createdAt || ''),
        'Название записи': String(record.name || sourceData.title),
        'Статус конвертации': 'Найдена, не конвертирована',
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
    const answer = SpreadsheetApp.getUi().alert(
      'Конвертация записи №' + recordId,
      'Создать MP4 для «' + c.get('Дисциплина') + '»?\n' +
      'Качество 720p, отображение чата. Запись до 24 часов.',
      SpreadsheetApp.getUi().ButtonSet.YES_NO
    );
    if (answer !== SpreadsheetApp.getUi().Button.YES) return;
    // Фиксируем факт отправки ДО запроса, чтобы при обрыве не запускать дубль.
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
      throw e;
    }
    if (!result || !result.id) {
      throw new Error('API не вернул ID конвертации. Запрос мог выполниться; проверьте кабинет.');
    }
    c.set('ID конвертации', String(result.id));
    c.set('Статус конвертации', 'waiting');
    c.set('Комментарий', 'Конвертация запущена ' + new Date().toLocaleString());
    SpreadsheetApp.getUi().alert('Конвертация запущена. ID: ' + result.id);
  } catch (e) { mtsRoomsError_(e); }
}

/** Проверить одну выбранную конвертацию и получить URL готового MP4. */
function mtsRecCheckConversion() {
  try {
    const c = mtsRecSelected_();
    const status = mtsRecRefresh_(c);
    SpreadsheetApp.getUi().alert('Статус конвертации: ' + status +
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
    for (let row = start; row <= sh.getLastRow() && checked < 10; row++) {
      const c = mtsRecContext_(sh, row);
      if (!c.get('ID конвертации')) continue;
      try { mtsRecRefresh_(c); }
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
function mtsRecRefresh_(c) {
  const id = c.get('ID конвертации');
  if (!/^\d+$/.test(id)) throw new Error('У выбранной записи нет ID конвертации.');
  const info = mtsRoomsApi_('get',
    'records/conversions/' + encodeURIComponent(id));
  const status = String(info.state || '').toLowerCase();
  if (!status) throw new Error('API не вернул статус конвертации.');
  c.set('Статус конвертации', status);
  if (status === 'completed') {
    const file = mtsRoomsApi_('get',
      'fileSystem/file/' + encodeURIComponent(id));
    mtsRecRequireHttps_(file.downloadUrl);
    c.set('MP4 ссылка', file.downloadUrl);
    if (Number(file.size) > 0) c.set('Размер MP4, байт', Number(file.size));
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

function mtsRecSheet_() {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  let sh = book.getSheetByName(MTS_REC.sheetName);
  if (!sh) {
    sh = book.insertSheet(MTS_REC.sheetName);
    sh.getRange(1, 1, 1, MTS_REC.headers.length).setValues([MTS_REC.headers]);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, MTS_REC.headers.length).setFontWeight('bold');
  } else {
    const existing = sh.getLastColumn() >= 1
      ? sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0]
      : [];
    for (const heading of MTS_REC.headers) {
      if (!existing.some(h => mtsRoomsNormalize_(h) === mtsRoomsNormalize_(heading))) {
        const pos = Math.max(1, sh.getLastColumn() + 1);
        if (pos > sh.getMaxColumns()) sh.insertColumnAfter(sh.getMaxColumns());
        sh.getRange(1, pos).setValue(heading);
        existing.push(heading);
      }
    }
  }
  return sh;
}
function mtsRecColumns_(sh) {
  const headings = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0];
  const map = {};
  headings.forEach((t, i) => {map[mtsRoomsNormalize_(t)] = i + 1;});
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
      const col = cols[mtsRoomsNormalize_(name)];
      if (!col) throw new Error('Нет столбца «' + name + '».');
      sh.getRange(row, col).setValue(val);
    }
  };
}
function mtsRecSelected_() {
  const sh = SpreadsheetApp.getActiveSheet();
  if (sh.getName() !== MTS_REC.sheetName) {
    throw new Error('Выберите строку на листе «МТС Записи».');
  }
  const row = mtsRoomsSelectedRow_();
  return mtsRecContext_(sh, row);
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
  const values = new Array(sh.getLastColumn()).fill('');
  for (const [heading, value] of Object.entries(record)) {
    const col = cols[mtsRoomsNormalize_(heading)];
    if (!col) throw new Error('Отсутствует столбец «' + heading + '».');
    values[col - 1] = value;
  }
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


