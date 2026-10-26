/**
 * Справочник разрешённых аккаунтов МТС Линк.
 * Источник email — столбец «аккаунт» основной таблицы.
 * ID сотрудников определяются через GET /organization/members только при явном обновлении.
 * В обычных операциях используется сохранённый лист «МТС Аккаунты».
 */
const MTS_ACCOUNTS = Object.freeze({
  sheet: 'МТС Аккаунты',
  headers: ['email', 'userId', 'активен', 'обновлено', 'статус']
});

function mtsAccountsEmail_(value) {
  return String(value == null ? '' : value).trim().toLowerCase();
}
function mtsAccountsActive_(value) {
  return ['да', 'true', '1', 'yes'].includes(String(value || '').trim().toLowerCase());
}
function mtsAccountsHeader_(sh) {
  const values = sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getDisplayValues()[0];
  const map = {};
  values.forEach((value, i) => {
    const key = String(value || '').trim().toLowerCase();
    if (key) {
      if (map[key]) throw new Error('Повтор заголовка «' + value + '» на листе «МТС Аккаунты».');
      map[key] = i + 1;
    }
  });
  for (const name of MTS_ACCOUNTS.headers) {
    if (!map[name.toLowerCase()]) throw new Error('На листе «МТС Аккаунты» отсутствует заголовок «' + name + '».');
  }
  return map;
}
function mtsAccountsRows_(sh, strict = true) {
  const h = mtsAccountsHeader_(sh);
  if (sh.getLastRow() < 2) return [];
  const values = sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getDisplayValues();
  const rows = [];
  const seenEmails = new Set(), seenIds = new Map();
  values.forEach((r, i) => {
    const email = mtsAccountsEmail_(r[h.email - 1]);
    if (!email) return;
    if (seenEmails.has(email)) throw new Error('Повтор email «' + email + '» в «МТС Аккаунты».');
    seenEmails.add(email);
    const id = String(r[h.userid - 1] || '').trim();
    const active = mtsAccountsActive_(r[h['активен'] - 1]);
    if (strict && active && !/^[0-9]+$/.test(id)) {
      throw new Error('Активный аккаунт «' + email + '» не имеет корректного userId.');
    }
    if (id && seenIds.has(id) && seenIds.get(id) !== email) {
      throw new Error('Один userId назначен разным email: ' + id);
    }
    if (id) seenIds.set(id, email);
    rows.push({row: i + 2, email, id, active});
  });
  return rows;
}
/** null означает, что реестр ещё не создан: для старого кода сохраняется прежний режим комнат. */
function mtsAccountsAllowed_() {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  const sh = book.getSheetByName(MTS_ACCOUNTS.sheet);
  if (!sh) return null;
  return mtsAccountsRows_(sh).filter(r => r.active).map(r => ({
    id: r.id, email: r.email, number: null
  }));
}
function mtsAccountsMaster_() {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  const name = PropertiesService.getScriptProperties().getProperty('MTS_MASTER_SHEET');
  if (!name) throw new Error('Для справочника аккаунтов укажите MTS_MASTER_SHEET — имя основного листа.');
  const sh = book.getSheetByName(name);
  if (!sh) throw new Error('Не найден основной лист «' + name + '».');
  return sh;
}
function mtsAccountsSourceEmails_() {
  const sh = mtsAccountsMaster_();
  const headings = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0];
  const cols = headings.map((x, i) => mtsRoomsNormalize_(x) === 'аккаунт' ? i + 1 : 0).filter(Boolean);
  if (cols.length !== 1) throw new Error('Нужен ровно один столбец «аккаунт» на основном листе.');
  if (sh.getLastRow() < 2) return [];
  const values = sh.getRange(2, cols[0], sh.getLastRow() - 1, 1).getDisplayValues();
  const emails = new Set();
  values.forEach((r, i) => {
    const email = mtsAccountsEmail_(r[0]);
    if (!email) return;
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
      throw new Error('Некорректный email в столбце «аккаунт», строка ' + (i + 2) + ': ' + email);
    }
    emails.add(email);
  });
  return [...emails].sort();
}
function mtsAccountsMembersByEmail_(members) {
  const found = new Map(), usedIds = new Map();
  members.forEach(member => {
    if (member.id == null || !member.email) return;
    const email = mtsAccountsEmail_(member.email);
    const id = String(member.id);
    if (found.has(email) && found.get(email) !== id) {
      throw new Error('API вернул разные userId для одного email: ' + email);
    }
    if (usedIds.has(id) && usedIds.get(id) !== email) {
      throw new Error('API вернул один userId для разных email: ' + id);
    }
    found.set(email, id);
    usedIds.set(id, email);
  });
  return found;
}
/** Явная команда: один запрос сотрудников, сопоставление и сохранение в лист. */
function mtsAccountsRefresh() {
  try {
    const emails = mtsAccountsSourceEmails_();
    if (!emails.length) throw new Error('В основном столбце «аккаунт» нет email для импорта.');
    const members = mtsAccountsMembersByEmail_(mtsRoomsListAll_('organization/members'));
    const book = SpreadsheetApp.getActiveSpreadsheet();
    let sh = book.getSheetByName(MTS_ACCOUNTS.sheet);
    const old = sh ? mtsAccountsRows_(sh, false) : [];
    const byEmail = new Map(old.map(x => [x.email, x]));
    const proposed = [];
    let unresolved = 0, added = 0;
    emails.forEach(email => {
      const id = members.get(email) || '';
      const prior = byEmail.get(email);
      if (prior && prior.id && prior.id !== id) {
        throw new Error('Конфликт userId для «' + email + '»: сохранён ' + prior.id +
          ', API возвращает ' + (id || 'ничего') + '. Ничего не изменено.');
      }
      if (!id) unresolved++;
      if (!prior) added++;
      proposed.push({email, id, prior});
    });
    const ui = SpreadsheetApp.getUi();
    if (ui.alert('Обновление аккаунтов',
      'Email из основного листа: ' + emails.length + '\nНовых в справочнике: ' + added +
      '\nНе найдены через API: ' + unresolved +
      '\n\nСуществующие настройки «активен» сохранятся. Создать/обновить справочник?',
      ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
    const lock = LockService.getDocumentLock() || LockService.getScriptLock();
    if (!lock.tryLock(30000)) throw new Error('Другая операция уже выполняется.');
    try {
      if (!sh) {
        sh = book.insertSheet(MTS_ACCOUNTS.sheet);
        sh.getRange(1, 1, 1, MTS_ACCOUNTS.headers.length).setValues([MTS_ACCOUNTS.headers]);
        sh.setFrozenRows(1);
      }
      const h = mtsAccountsHeader_(sh);
      const when = new Date();
      proposed.forEach(p => {
        if (p.prior) {
          sh.getRange(p.prior.row, h.userid).setValue(p.id);
          sh.getRange(p.prior.row, h['обновлено']).setValue(when);
          sh.getRange(p.prior.row, h['статус']).setValue(p.id ? 'OK' : 'Не найден в организации');
        } else {
          const row = sh.getLastRow() + 1;
          sh.getRange(row, h.email).setValue(p.email);
          sh.getRange(row, h.userid).setValue(p.id);
          sh.getRange(row, h['активен']).setValue(p.id ? 'да' : 'нет');
          sh.getRange(row, h['обновлено']).setValue(when);
          sh.getRange(row, h['статус']).setValue(p.id ? 'OK' : 'Не найден в организации');
        }
      });
      SpreadsheetApp.flush();
    } finally { lock.releaseLock(); }
    ui.alert('Справочник аккаунтов обновлён. Активных: ' +
      mtsAccountsAllowed_().length + '. Не найдены через API: ' + unresolved + '.');
  } catch (e) { mtsRoomsError_(e); }
}
function mtsAccountsPreview() {
  try {
    const rows = mtsAccountsAllowed_();
    if (rows === null) throw new Error('Лист «МТС Аккаунты» не создан. Запустите обновление по email.');
    if (!rows.length) throw new Error('В справочнике нет активных аккаунтов с userId.');
    const lines = rows.map(x => x.email + ' → ' + x.id);
    console.log(lines.join('\n'));
    SpreadsheetApp.getUi().alert('Активные аккаунты: ' + rows.length,
      lines.slice(0, 60).join('\n') + (lines.length > 60 ? '\n… Полный список в журнале.' : ''),
      SpreadsheetApp.getUi().ButtonSet.OK);
  } catch (e) { mtsRoomsError_(e); }
}
/** Единственная логика выбора владельца для создания одной или пакетной встречи. */
function mtsAccountsChooseOwner_(snapshot, data, state) {
  const expectedEmail = mtsAccountsEmail_(data.account);
  if (state && state.ownerId) {
    const owner = snapshot.rooms.find(r => String(r.id) === String(state.ownerId));
    if (!owner) throw new Error('Владелец незавершённой встречи отсутствует в разрешённых аккаунтах.');
    if (snapshot.registry && expectedEmail && expectedEmail !== owner.email) {
      throw new Error('Аккаунт в строке отличается от владельца незавершённой встречи.');
    }
    return owner;
  }
  if (snapshot.registry && expectedEmail) {
    const owner = snapshot.rooms.find(r => r.email === expectedEmail);
    if (!owner) throw new Error('Аккаунт «' + expectedEmail + '» отсутствует в разрешённом справочнике.');
    if ((snapshot.counts.get(String(owner.id)) || 0) >= MTS_ROOMS.standardLimit) {
      throw new Error('Аккаунт «' + expectedEmail + '» достиг лимита постоянных встреч.');
    }
    return owner;
  }
  return snapshot.rooms.find(r =>
    (snapshot.counts.get(String(r.id)) || 0) < MTS_ROOMS.standardLimit) || null;
}

/** Guard before editing existing meetings: stored owner and row email must be approved. */
function mtsAccountsAssertOwner_(ownerId, rowEmail, allowed) {
  if (allowed === null) return; // migration: legacy behavior until registry exists
  const owner = allowed.find(x => String(x.id) === String(ownerId));
  if (!owner) throw new Error('Владелец встречи ID ' + ownerId + ' отсутствует в разрешённых аккаунтах.');
  const email = mtsAccountsEmail_(rowEmail);
  if (!email || email !== owner.email) {
    throw new Error('Email аккаунта в строке не совпадает с разрешённым владельцем ID ' + ownerId + '.');
  }
}
