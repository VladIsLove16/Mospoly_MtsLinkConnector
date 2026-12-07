
// МТС Линк | Модуль: Meetings.gs
// Проверка комнат с номерами от 1, создание одной/десяти встреч, роли ADMIN
// Версия: 2026-10-23 | Перенесено из рабочего исходника БЕЗ изменения логики.

// ===== Команды =====
function mtsRoomsPreviewSelected() {
  try {
    const sh = SpreadsheetApp.getActiveSheet();
    const row = mtsRoomsSelectedRow_();
    const map = mtsRoomsHeaderMap_(sh);
    const d = mtsRoomsRow_(sh, row, map);
    const lines = MTS_ROOMS.columns.map(name => {
      const a = map[name];
      return (a.length ? '✓ ' : '✗ ') + name + ': ' +
        (a.length ? a.map(mtsRoomsColLetter_).join(', ') : 'не найден');
    });
    SpreadsheetApp.getUi().alert(
      'Проверка строки ' + row,
      lines.join('\n') +
      '\n\nНазвание: ' + (d.title || 'НЕ ЗАДАНО') +
      '\nПреподаватель(и): ' + (d.description || 'НЕ ЗАДАНО') +
      '\nПочты преподавателей: ' + (d.teacherEmails.join(', ') || 'НЕТ') +
      '\nПочты менеджеров: ' + (d.managerEmails.join(', ') || 'НЕТ') +
      '\nАдминистраторов всего: ' + d.emails.length +
      '\nСсылка: ' + (d.link || 'пока нет') +
      '\nАккаунт в строке: ' + (d.account || 'пока нет') +
      '\nAPI-ключ: ' + (mtsRoomsToken_(false) ? 'задан' : 'НЕ ЗАДАН'),
      SpreadsheetApp.getUi().ButtonSet.OK
    );
  } catch (e) { mtsRoomsError_(e); }
}

function mtsRoomsTestApi() {
  try {
    mtsRoomsToken_();
    const employees = mtsRoomsListAll_('organization/members');
    const endless = mtsRoomsListAll_('eventsessions/endless');
    const indexed = mtsRoomsFindMembers_(employees);
    const conflicts=typeof mtsAccountsRecordNameConflicts_==='function'?mtsAccountsRecordNameConflicts_(employees):[];
    SpreadsheetApp.getUi().alert(
      'Проверка МТС Линк',
      'API работает.\n' +
      'Сотрудников в доступном списке: ' + employees.length + '\n' +
      'Найдено аккаунтов с номерами комнат: ' + indexed.length + '\n' +
      'Неоднозначных номеров: '+conflicts.length+' (не блокируют подтверждённые email).\n'+
      (conflicts.length?conflicts.slice(0,5).map(x=>'Комната '+x.number+': '+x.detail).join('\n')+'\n':'')+
      'Постоянных встреч во всём доступном списке: ' + endless.length + '\n\n' +
      'Это ещё НЕ подтверждает разрешение создавать встречи с ownerId. ' +
      'Проверьте командой создания одной встречи.',
      SpreadsheetApp.getUi().ButtonSet.OK
    );
  } catch (e) { mtsRoomsError_(e); }
}

function mtsRoomsCheckCapacity() {
  try {
    const snapshot = mtsRoomsSnapshot_();
    const lines = snapshot.rooms.map(r => {
      const count = snapshot.counts.get(String(r.id)) || 0;
      const free = Math.max(0, MTS_ROOMS.standardLimit - count);
      return (r.number?'Комната '+r.number:r.email) + ': ' + count + '/' +
        MTS_ROOMS.standardLimit + ', свободно ' + free + ' — ' + r.email;
    });
    const capacity = snapshot.rooms.reduce((sum, r) => sum +
      Math.max(0, MTS_ROOMS.standardLimit - (snapshot.counts.get(String(r.id)) || 0)), 0);
    const text = 'Разрешено аккаунтов на листе «МТС Аккаунты»: ' + snapshot.rooms.length +
      '\nСвободных мест по стандартному лимиту: ' + capacity +
      '\n\n' + (lines.join('\n') || 'Нет подходящих комнат');
    // alert имеет ограниченную удобочитаемость; всё выведено также в журнал.
    console.log(text);
    SpreadsheetApp.getUi().alert('Лимиты постоянных встреч',
      text.slice(0, 13000) + (text.length > 13000 ? '\n… Полный список в журнале Apps Script' : ''),
      SpreadsheetApp.getUi().ButtonSet.OK);
  } catch (e) { mtsRoomsError_(e); }
}

function mtsRoomsCreateOne() { mtsRoomsRun_(1); }
// Legacy entry point: continue from the selected row without a count cap.
function mtsRoomsCreateTen() { return mtsBulkCreate_('fromRow'); }

// ===== Подготовка пакета и безопасное выполнение =====
function mtsRoomsRun_(maxCount) {
  if(maxCount!==1)return mtsBulkCreate_('fromRow');
  const ui = SpreadsheetApp.getUi();
  let lock = null;
  let message = '';
  try {
    const sh = SpreadsheetApp.getActiveSheet();
    const startRow = mtsRoomsSelectedRow_();
    mtsRoomsToken_();
    let map = mtsRoomsHeaderMap_(sh);
    // Manager-email column is optional; still map it when present.
    const missing = MTS_ROOMS.columns.filter(x =>
      x!=='почта менеджеров преподавателя'&&map[x].length===0);

    if (missing.length) {
      const reply = ui.alert('Не найдены столбцы',
        'Отсутствуют: ' + missing.join(', ') + '.\n\n' +
        'Продолжить? Отсутствующие выходные столбцы «ссылка», «дата создания», «аккаунт» ' +
        'будут добавлены. Отсутствующие поля преподавателей/почт останутся пустыми.\n\n' +
        'ВНИМАНИЕ: если «ссылка» есть в другом столбце под иным названием, ' +
        'новый столбец не покажет старые ссылки — возможны дубликаты.',
        ui.ButtonSet.YES_NO);
      if (reply !== ui.Button.YES) return;
    }
    if (!map['дисциплина'].length) {
      throw new Error('Без столбца «дисциплина» создание невозможно.');
    }
    for (const name of MTS_ROOMS.outputColumns) {
      if (!map[name].length) mtsRoomsAddColumn_(sh, name);
    }
    map = mtsRoomsHeaderMap_(sh);

    // Выбираем только незавершённые строки с дисциплиной.
    const selected = [];
    const end = maxCount === 1 ? startRow : sh.getLastRow();
    for (let row = startRow; row <= end && selected.length < maxCount; row++) {
      const d = mtsRoomsRow_(sh, row, map);
      if (d.title && !d.link) selected.push(d);
    }
    if (!selected.length) {
      ui.alert('Не найдено строк для создания (пустая дисциплина или ссылка уже заполнена).');
      return;
    }
    const incomplete = selected.filter(d =>
      !d.description || !d.teacherEmails.length);
    if (incomplete.length) {
      const reply = ui.alert('Не хватает данных в строках',
        'Строки: ' + incomplete.map(d => d.row).join(', ') + '.\n' +
        'У некоторых нет преподавателя или почты преподавателя.\n' +
        'Продолжить и добавить администраторами только имеющиеся email?',
        ui.ButtonSet.YES_NO);
      if (reply !== ui.Button.YES) return;
    }
    const reply = ui.alert('Подтвердите создание',
      'Будет обработано до ' + selected.length + ' строк, начиная с ' + startRow + '.\n' +
      'Кандидаты: ' + selected.map(d => d.row + ': ' + d.title).join('\n').slice(0, 2500) +
      '\n\nВладельцы выбираются только из «МТС Аккаунты» с «Использовать» = Да.\n' +
      'При ошибке пакет остановится. Продолжить?',
      ui.ButtonSet.YES_NO);
    if (reply !== ui.Button.YES) return;

    lock = LockService.getScriptLock();
    if (!lock.tryLock(30000)) throw new Error('Другой запуск ещё работает с этой таблицей.');

    const snapshot = mtsRoomsSnapshot_({allowNew:true}); // если 403 — ничего не создаём

    const startedAt = Date.now();
    let completed = 0;
    let failure = '';
    for (const d of selected) {
      if (Date.now() - startedAt > MTS_ROOMS.maxRunMs) {
        failure = 'Остановлено по времени выполнения. Запустите снова с незавершённой строки.';
        break;
      }
      try {
        // Проверяем повторно уже после блокировки.
        if (mtsRoomsCell_(sh, d.row, map['ссылка'][0])) continue;
        const linkCell = sh.getRange(d.row, map['ссылка'][0]);
        const state = mtsRoomsReadState_(linkCell);
        const room = mtsRoomsChooseOwner_(snapshot, d, state);
        if (!room) {
          failure = state
            ? 'Владелец незавершённой встречи в строке ' + d.row +
              ' отсутствует в доступном списке комнат.'
            : 'Все найденные комнаты достигли лимита ' + MTS_ROOMS.standardLimit + '.';
          break;
        }
        const newlyCreatedSession = mtsRoomsCreateRow_(sh, d, map, room, state);
        // Учёт нового места уже после создания EventSession (даже если приглашение
        // не удалось, следующий запуск перечитает реальный список API).
        if (newlyCreatedSession) {
          snapshot.counts.set(String(room.id),
            (snapshot.counts.get(String(room.id)) || 0) + 1);
        }
        completed++;
      } catch (e) {
        failure = 'Строка ' + d.row + ': ' + String(e.message || e);
        break;
      }
    }
    message = 'Успешно завершено встреч: ' + completed + '\n' +
      (failure ? 'Остановлено: ' + failure : 'Обработка завершена.') +
      '\n\nПовторный запуск пропустит строки с готовой ссылкой.';
  } catch (e) { message = 'Ошибка: ' + String(e.message || e); }
  finally { if (lock && lock.hasLock()) lock.releaseLock(); }
  if (message) ui.alert('Результат МТС Линк', message, ui.ButtonSet.OK);
}

/** Создаёт одну встречу или продолжает незавершённую. */
function mtsRoomsCreateRow_(sh, d, map, room, previousState) {
  const linkCell = sh.getRange(d.row, map['ссылка'][0]);
  const existing = previousState || mtsRoomsReadState_(linkCell);
  if (existing && (existing.title !== d.title ||
      String(existing.ownerId) !== String(room.id))) {
    throw new Error('Есть сохранённая незавершённая встреча с другим названием/владельцем. ' +
      'Не удаляйте примечание — сначала разберитесь с созданной встречей.');
  }
  const s = existing || {
    title: d.title, ownerId: String(room.id), ownerEmail: room.email,
    room: room.number, eventId: '', sessionId: '', link: '',
    eventPostStarted: false, sessionPostStarted: false
  };

  // Этап 1: Event. Записываем намерение ДО API-запроса: при сетевом сбое
  // неизвестно, создался ли объект; не рискуем создать дубликат.
  if (!s.eventId) {
    if (s.eventPostStarted) {
      throw new Error('Ранее был отправлен POST /events без подтверждённого ID. ' +
        'Проверьте созданные встречи в кабинете МТС Линк вручную.');
    }
    s.eventPostStarted = true;
    mtsRoomsSaveState_(linkCell, s);
    const event = mtsRoomsApi_('post', 'events', {
      name: d.title,
      description: d.description,
      type: 'meeting',
      isEndless: '1',
      ownerId: room.id,
      'accessSettings[isPasswordRequired]': '0',
      'accessSettings[isRegistrationRequired]': '1',
      'accessSettings[isModerationRequired]': '0'
    });
    if (!event.eventId) throw new Error('POST /events не вернул eventId.');
    s.eventId = String(event.eventId);
    s.link = event.link || '';
    mtsRoomsSaveState_(linkCell, s);
  }

  // Этап 2: EventSession.
  let newSession = false;
  if (!s.sessionId) {
    if (s.sessionPostStarted) {
      throw new Error('Ранее был отправлен POST /sessions без подтверждённого ID. ' +
        'Проверьте встречу вручную, чтобы не создавать дубликат.');
    }
    s.sessionPostStarted = true;
    mtsRoomsSaveState_(linkCell, s);
    const session = mtsRoomsApi_('post',
      'events/' + encodeURIComponent(s.eventId) + '/sessions',
      { name: d.title, description: d.description, startType: 'manual' });
    if (!session.eventSessionId) throw new Error('POST /sessions не вернул eventSessionId.');
    s.sessionId = String(session.eventSessionId);
    s.link = session.link || s.link;
    mtsRoomsSaveState_(linkCell, s);
    newSession = true;
  }
  if (!/^https:\/\//i.test(s.link)) {
    throw new Error('API не вернул корректную HTTPS-ссылку. ID сохранены в примечании.');
  }

  // Подтверждаем фактического владельца: в списке постоянных встреч API поле
  // createdByUser описывает владельца. Иногда новая встреча появляется не сразу.
  const verifiedMeetings=mtsRoomsVerifyOwner_(s.sessionId, room.id);
  // The actual session already exists even if a later ADMIN operation fails.
  // Reuse the exact inventory that proved the owner; do not make a second
  // list request or increment a potentially stale spreadsheet cell.
  if(typeof mtsAccountsRefreshCreatedOwner_==='function'){
    try{mtsAccountsRefreshCreatedOwner_(room,verifiedMeetings);}
    catch(e){
      Logger.log('Встреча создана, но счётчик «МТС Аккаунты» не обновлён: '+String(e.message||e));
      if(typeof mtsMeetingCreateAudit_==='function')
        mtsMeetingCreateAudit_(sh,d.row,'предупреждение','Встреча создана, но счётчик аккаунта не обновился: '+String(e.message||e),'Создание постоянной встречи');
    }
  }

  // Этап 3: добавить/обновить роль администратора и проверить результат.
  mtsRoomsEnsureAdmins_(s.sessionId, d.emails);

  // Записи настраиваются отдельно ПОСЛЕ их появления.
  // Создание постоянной встречи не обращается к API /records.
  s.teacherEmails = d.teacherEmails.slice();
  s.managerEmails = d.managerEmails.slice();
  s.description = d.description;
  s.title = d.title;

  // Фиксируем видимые ячейки только после успешного создания и проверки ролей.
  sh.getRange(d.row, map['аккаунт'][0]).setValue(room.email);
  sh.getRange(d.row, map['дата создания'][0])
    .setValue(new Date()).setNumberFormat('dd.MM.yyyy');
  linkCell.setValue(s.link);
  mtsRoomsSaveState_(linkCell, s);
  SpreadsheetApp.flush();
  // Link delivery is independent of the completed MTS API creation.
  // A partner-sheet error must never cause a second meeting to be created.
  if(typeof mtsPartnerPushLinkForRow_==='function'){
    try{
      if(!mtsPartnerPushLinkForRow_(sh,d.row))
        console.log('Строка '+d.row+
          ': ссылка сохранена в основном листе; внешняя передача не предусмотрена или партнёр не указан.');
    }
    catch(e){console.warn('Встреча создана, но ссылка не передана партнёру (строка '+
      d.row+'): '+String(e.message||e)+'. Выполните проверку записей без ссылок.');}
  }
  return newSession;
}

function mtsRoomsVerifyOwner_(sessionId, expectedOwnerId) {
  for (let attempt = 0; attempt < 3; attempt++) {
    const meetings = mtsRoomsListAll_('eventsessions/endless');
    const found = meetings.find(m => String(m.id) === String(sessionId));
    if (found) {
      const ownerId = found.createdByUser && found.createdByUser.id;
      if (ownerId == null) {
        throw new Error('API не сообщил владельца созданной встречи. ID сохранён.');
      }
      if (String(ownerId) !== String(expectedOwnerId)) {
        throw new Error('Встреча создана, но владелец ID=' + ownerId +
          ', ожидался ID=' + expectedOwnerId + '. Проверьте ownerId и права ключа.');
      }
      return meetings;
    }
    Utilities.sleep(1200);
  }
  throw new Error('Созданная встреча пока не видна в списке постоянных встреч. ' +
    'ID сохранён, повторите запуск позже — дубликат не создастся.');
}

function mtsRoomsEnsureAdmins_(sessionId, emails) {
  if (!emails.length) return;
  for (const email of emails) {
    const all = mtsRoomsParticipants_(sessionId);
    const found = all.find(p => String(p.email || '').trim().toLowerCase() === email);
    if (!found) {
      try {
        mtsRoomsApi_('post', 'eventsessions/' + encodeURIComponent(sessionId) + '/register',
          { email, role: 'ADMIN', sendEmail: 'true' });
      } catch (e) {
        if (e.httpCode !== 409) throw e;
      }
    } else if (String(found.role).toUpperCase() !== 'ADMIN') {
      if (!found.id) throw new Error('Отсутствует ID участия для ' + email);
      mtsRoomsApi_('put', 'participations/update',
        { 'participationIds[0]': found.id, role: 'ADMIN' });
    }
  }
  // Проверка всех email после изменения ролей.
  for (let retry = 0; retry < 3; retry++) {
    const all = mtsRoomsParticipants_(sessionId);
    const byEmail = new Map(all.filter(x => x.email).map(p =>
      [String(p.email).trim().toLowerCase(), p]));
    const pending = [];
    for (const email of emails) {
      const p = byEmail.get(email);
      if (!p) { pending.push(email + ' (не найден)'); continue; }
      if (String(p.role).toUpperCase() !== 'ADMIN') {
        if (p.id) {
          mtsRoomsApi_('put', 'participations/update',
            { 'participationIds[0]': p.id, role: 'ADMIN' });
        }
        pending.push(email + ' (роль ещё не ADMIN)');
      }
    }
    if (!pending.length) return;
    Utilities.sleep(1100);
    if (retry === 2) throw new Error('Не подтверждены администраторы: ' + pending.join('; '));
  }
}

// ===== Сотрудники и места =====
function mtsRoomsSnapshot_(options) {
  options=options||{};
  const master=PropertiesService.getScriptProperties().getProperty('MTS_MASTER_SHEET');
  const allowNew=options.allowNew===true&&!!master&&master!=='МТС Тест';
  if(allowNew)mtsAccountsEnsureSheet_();
  const members = mtsRoomsListAll_('organization/members');
  if(typeof mtsAccountsRecordNameConflicts_==='function')mtsAccountsRecordNameConflicts_(members);
  // Selection is determined exclusively by the visible account register.
  // A copied test workbook cannot create meetings with an unlisted owner.
  const rooms=mtsAccountsSelected_(members,allowNew);
  const meetings = mtsRoomsListAll_('eventsessions/endless');
  const counts=mtsAccountsCount_(meetings);
  return { rooms, counts, total: meetings.length, members, allowNew };
}

/** Account is optional. When filled, it is a required owner, not just a note. */
function mtsRoomsChooseOwner_(snapshot,d,state){
  const requested=mtsRoomsNormalize_(d.account);
  const exactEmail=requested?snapshot.rooms.filter(r=>mtsRoomsNormalize_(r.email)===requested):[];
  const matches=requested?(exactEmail.length?exactEmail:snapshot.rooms.filter(r=>
    (Array.isArray(r.labels)&&r.labels.includes(requested))||
    (r.number!=null&&
      (requested==='комната '+r.number||requested==='комната №'+r.number)))):snapshot.rooms;
  if(requested&&matches.length!==1)
    throw Error('Строка '+d.row+': аккаунт «'+d.account+
      '» не найден однозначно среди разрешённых. '+(matches.length?'Совпадения: '+matches.slice(0,8).map(r=>r.email+' (ID '+r.id+')').join('; ')+'. ':'')+'Укажите точный email.');
  let room=state&&state.ownerId
    ?matches.find(r=>String(r.id)===String(state.ownerId))
    :matches.find(r=>(snapshot.counts.get(String(r.id))||0)<MTS_ROOMS.standardLimit);
  if(!room&&!requested&&!state&&snapshot.allowNew){
    // The account pool is expanded only when the current allowed pool has no capacity.
    room=mtsAccountsAppendFirstFree_(snapshot.members,snapshot.counts);
    if(room)snapshot.rooms.push(room);
  }
  if(!room)throw Error('Строка '+d.row+': нет свободного разрешённого аккаунта'+
    (state?' либо сохранённый владелец не совпадает с указанным.':'.'));
  return room;
}

/** Number is only a display label, never an identity. */
function mtsRoomsNumbers_(member){
  const first=String(member.name||'').trim(),last=String(member.secondName||'').trim();
  const result=new Set();
  for(const label of [member.nickname,member.name,member.secondName,first+' '+last,last+' '+first]){
    const match=/^комната\s*№?\s*(\d+)$/i.exec(mtsRoomsNormalize_(label).replace(/\s+/g,' '));
    if(match){const n=Number(match[1]);if(Number.isSafeInteger(n)&&n>=1)result.add(n);}
  }
  return [...result].sort((a,b)=>a-b);
}
function mtsRoomsFindMembers_(members) {
  const byIdentity=new Map();
  for(const p of members){
    const id=String(p.id??'').trim(),email=String(p.email||'').trim().toLowerCase();
    if(!id||!email)continue;
    for(const number of mtsRoomsNumbers_(p)){
      const key=number+':'+id;
      if(!byIdentity.has(key))byIdentity.set(key,{number,id:p.id,email});
    }
  }
  return [...byIdentity.values()].sort((a,b)=>a.number-b.number||a.email.localeCompare(b.email)||String(a.id).localeCompare(String(b.id)));
}
