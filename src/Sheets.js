

// МТС Линк | Модуль: Sheets.gs
// Чтение столбцов и строк, сохранение состояния в примечаниях к ссылке
// Версия: 2026-10-23 | Перенесено из рабочего исходника БЕЗ изменения логики.

// ===== Таблица =====
function mtsRoomsHeaderMap_(sh) {
  const headings = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0];
  const result = {};
  MTS_ROOMS.columns.forEach(k => { result[k] = []; });
  headings.forEach((text, index) => {
    const name = mtsRoomsNormalize_(text);
    if (Object.prototype.hasOwnProperty.call(result, name)) result[name].push(index + 1);
  });
  return result;
}
function mtsRoomsNormalize_(value) {
  return String(value == null ? '' : value).replace(/\u00a0/g, ' ')
    .replace(/ё/gi, 'е').replace(/\s+/g, ' ').trim().toLowerCase();
}
function mtsRoomsSelectedRow_() {
  const range = SpreadsheetApp.getActiveRange();
  if (!range || range.getRow() < 2) {
    throw new Error('Выберите ячейку строки с дисциплиной ниже заголовков.');
  }
  return range.getRow();
}
function mtsRoomsCell_(sh, row, column) {
  return column ? sh.getRange(row, column).getDisplayValue().trim() : '';
}
function mtsRoomsRow_(sh, row, map, displayRow) {
  const values = name => (map[name] || [])
    .map(column => displayRow?String(displayRow[column-1]??'').trim():mtsRoomsCell_(sh, row, column)).filter(Boolean);
  const extract = texts => [...new Set(
    (texts.join(' ').match(/[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}/gi) || [])
      .map(v => v.toLowerCase()))];
  const teacherEmails = extract(values('почта преподавателя'));
  const managerEmails = extract(values('почта менеджеров преподавателя'));
  return {
    row,
    title: values('дисциплина')[0] || '',
    description: [...new Set(values('преподаватель'))].join('\n'),
    teacherEmails, managerEmails,
    emails: [...new Set(teacherEmails.concat(managerEmails))],
    link: values('ссылка')[0] || '',
    account: values('аккаунт')[0] || ''
  };
}
function mtsRoomsAddColumn_(sh, name) {
  const last = sh.getLastColumn();
  if (last >= sh.getMaxColumns()) sh.insertColumnAfter(last);
  sh.getRange(1, last + 1).setValue(name);
}
function mtsRoomsColLetter_(n) {
  let str = '';
  while (n > 0) { n--; str = String.fromCharCode(65 + n % 26) + str; n = Math.floor(n / 26); }
  return str;
}

// ===== Сохранение промежуточного состояния (примечание к «ссылка») =====
function mtsRoomsReadState_(cell) {
  const note = cell.getNote();
  if (!note || !note.startsWith(MTS_ROOMS.statePrefix)) return null;
  try {
    const state = JSON.parse(note.slice(MTS_ROOMS.statePrefix.length));
    if (!state || !state.title || !state.ownerId) throw new Error();
    return state;
  } catch (_) {
    throw new Error('Повреждено примечание ячейки «ссылка»: восстановите его вручную.');
  }
}
function mtsRoomsSaveState_(cell, state) {
  cell.setNote(MTS_ROOMS.statePrefix + JSON.stringify(state));
  SpreadsheetApp.flush();
  // Editor links are auxiliary: a Sheets formatting issue must never retry
  // an already created/updated meeting in the MTS Link API.
  if(typeof mtsEditorUpdateForCell_==='function'){
    try{mtsEditorUpdateForCell_(cell,state);}
    catch(e){console.warn('Не удалось обновить ссылку редактора: '+String(e));}
  }
}

