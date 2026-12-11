/**
 * МТС Линк — массовые операции по выделенным строкам.
 * Кандидат на внедрение: 2026-10-23. Нет автоматического удаления или публикации.
 * Нужны Config, Sheets, MtsApi, Meetings, Recordings и StorageYandex.
 * Работает и с несколькими несмежными выделенными диапазонами.
 */
const MTS_BULK = Object.freeze({
  maxRunMs: 3 * 60 * 1000,
  maxMatch: 150,
  maxConvert: 8,
  maxCheck: 25,
  maxUpload: 5
});

/**
 * One source of truth for the operation's input rows.
 * "selected" honours multi-range selection; "all" means every data row of
 * the active sheet, regardless of the current selection.
 */
function mtsBulkRows_(sh, scope) {
  if (scope === 'all') {
    const count = Math.max(0, sh.getLastRow() - 1);
    return Array.from({length:count}, (_, i) => i + 2);
  }
  if (scope !== undefined && scope !== 'selected')
    throw new Error('Неизвестный режим строк: ' + scope);
  const rangeList = SpreadsheetApp.getActiveRangeList();
  const ranges = rangeList ? rangeList.getRanges() : [SpreadsheetApp.getActiveRange()];
  if (!ranges || !ranges.length || !ranges[0]) throw new Error('Выделите строки с данными.');
  const found = new Set();
  ranges.forEach(r => {
    for (let i = Math.max(2, r.getRow()); i <= r.getLastRow(); i++) found.add(i);
  });
  if (!found.size) throw new Error('Выделите строки ниже заголовков.');
  return [...found].sort((a, b) => a - b);
}
function mtsBulkUi_(caption, text) {
  SpreadsheetApp.getUi().alert(caption, String(text).slice(0, 12000),
    SpreadsheetApp.getUi().ButtonSet.OK);
}
function mtsBulkConfirm_(caption, text) {
  return SpreadsheetApp.getUi().alert(caption, text,
    SpreadsheetApp.getUi().ButtonSet.YES_NO) === SpreadsheetApp.getUi().Button.YES;
}
function mtsBulkLock_(fn) {
  const lock = typeof mtsTrackedScriptLock_==='function'?mtsTrackedScriptLock_('Массовая операция / меню'):LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw new Error(typeof mtsTrackedLockMessage_==='function'?mtsTrackedLockMessage_():'Другая массовая операция выполняется.');
  try { return fn(); } finally { lock.releaseLock(); }
}
function mtsBulkReport_(label, stats, errors, skipped) {
  const pieces = Object.keys(stats).map(k => k + ': ' + stats[k]);
  if (skipped && skipped.length)
    pieces.push('Причины пропуска:\n' + skipped.slice(0, 20).join('\n'));
  if (skipped && skipped.length > 20)
    pieces.push('Остальных пропущенных строк: ' + (skipped.length - 20));
  if (errors.length) pieces.push('Требуют внимания:\n' + errors.slice(0, 20).join('\n'));
  if (errors.length > 20) pieces.push('Остальных проблем: ' + (errors.length - 20));
  mtsBulkUi_(label, pieces.join('\n'));
}
function mtsBulkError_(e) { mtsRoomsError_(e); }
function mtsBulkSource_(scope) {
  const sh = SpreadsheetApp.getActiveSheet();
  if (sh.getName() === MTS_REC.sheetName) {
    throw new Error('Нужен лист с дисциплинами, а не «МТС Записи».');
  }
  const map = mtsRoomsHeaderMap_(sh);
  if (!map['дисциплина'].length || !map['ссылка'].length) {
    throw new Error('Нужны столбцы «дисциплина» и «ссылка».');
  }
  return {sh, map, rows: mtsBulkRows_(sh, scope)};
}
function mtsBulkSelectedSessions_(scope) {
  const {sh, map, rows} = mtsBulkSource_(scope);
  const sessions = new Set();
  const issues = [];
  rows.forEach(row => {
    const url = mtsRoomsCell_(sh, row, map['ссылка'][0]);
    if (!url) return;
    const state = mtsRoomsReadState_(sh.getRange(row, map['ссылка'][0]));
    if (!state || !state.sessionId || !state.link ||
        mtsBulkCanonicalLink_(state.link) !== mtsBulkCanonicalLink_(url)) {
      issues.push('Строка ' + row + ': ссылка не привязана к ID встречи; запустите «Привязать ссылки».');
      return;
    }
    sessions.add(String(state.sessionId));
  });
  return {sessions, issues, selectedCount: rows.length};
}
/** Канонизация ТОЛЬКО для точного сравнения. Не сопоставляем по названию. */
function mtsBulkCanonicalLink_(link) {
  const m = /^https:\/\/([^\/?#]+)(\/[^?#]*)?(?:[?#].*)?$/i.exec(String(link || '').trim());
  if (!m) return '';
  return m[1].toLowerCase() + (m[2] || '/').replace(/\/+$/, '').toLowerCase();
}
/** Both known MTS Link formats contain /{eventId}/session/{sessionId}.
 * The optional /j/ prefix, organiser alias and host are NOT identifiers.
 * The complete numeric ID pair must later match the organisation API.
 */
function mtsBulkLinkIds_(link) {
  const canonical = mtsBulkCanonicalLink_(link);
  const host = canonical.split('/')[0];
  if (!/(?:^|[.])(?:mts-link[.]ru|webinar[.]ru)$/.test(host)) return null;
  const m = /\/(?:j\/)?[^/]+\/(\d+)\/session\/(\d+)$/.exec(canonical);
  return m ? {eventId: m[1], sessionId: m[2]} : null;
}
/** Older MTS Link invitations have only /j/{alias}/{eventId}, no session ID.
 * The event ID can identify an API session ONLY when that event has exactly
 * one permanent session. The organiser alias is not treated as an owner ID.
 */
function mtsBulkLegacyEventId_(link) {
  const canonical = mtsBulkCanonicalLink_(link);
  const host = canonical.split('/')[0];
  if (!/(?:^|[.])(?:mts-link[.]ru|webinar[.]ru)$/.test(host)) return null;
  const m = /\/(?:j\/)?[^/]+\/(\d+)$/.exec(canonical);
  return m ? m[1] : null;
}
function mtsBulkMeetingIndex_(meetings) {
  const byLink = new Map();
  const byId = new Map();
  const byEvent = new Map();
  meetings.forEach(meeting => {
    if (meeting.id == null) return;
    const id = String(meeting.id);
    if (byId.has(id)) throw new Error('API вернул повторяющийся ID сессии ' + id);
    byId.set(id, meeting);
    if (meeting.eventId != null) {
      const eventId = String(meeting.eventId);
      if (!byEvent.has(eventId)) byEvent.set(eventId, []);
      byEvent.get(eventId).push(meeting);
    }
    const link = mtsBulkCanonicalLink_(meeting.link);
    if (link) {
      if (byLink.has(link)) throw new Error('В API одинаковые ссылки двух встреч: ' + id);
      byLink.set(link, meeting);
    }
  });
  return {byLink, byId, byEvent};
}
/**
 * Verify IDs first: session links can move between events.webinar.ru and
 * my.mts-link.ru or have different aliases. For links without numeric IDs,
 * retain strict URL matching. Never guess using title or account alias.
 */
function mtsBulkMatchMeeting_(link, index) {
  const url = mtsBulkCanonicalLink_(link);
  if (!url) return {meeting:null,reason:'в ячейке нет корректной HTTPS-ссылки'};
  const ids = mtsBulkLinkIds_(link);
  if (ids) {
    const meeting = index.byId.get(ids.sessionId);
    if (!meeting) return {meeting:null,reason:'sessionId '+ids.sessionId+' отсутствует в списке постоянных встреч API'};
    // The number before /session/ may differ from API eventId; trust the verified session ID.
    const byLink = index.byLink.get(url);
    if (byLink && String(byLink.id) !== ids.sessionId)
      return {meeting:null,reason:'точная ссылка в API относится к другому sessionId'};
    return {meeting,reason:''};
  }
  const exact = index.byLink.get(url);
  if (exact) return {meeting:exact,reason:''};
  const legacyId = mtsBulkLegacyEventId_(link);
  if (legacyId) {
    const candidates = index.byEvent.get(legacyId) || [];
    if (candidates.length === 1) return {meeting:candidates[0],reason:''};
    return {meeting:null,reason:candidates.length ?
      'для мероприятия '+legacyId+' API вернул несколько сессий — нужна ручная проверка' :
      'мероприятие '+legacyId+' не найдено в списке постоянных встреч API'};
  }
  return {meeting:null,reason:'точная ссылка не найдена в API и по ней нельзя однозначно определить мероприятие'};
}
function mtsBulkFindMeeting_(link, index) {
  return mtsBulkMatchMeeting_(link, index).meeting;
}

/** Привязка ручных встреч: точная ссылка ИЛИ пара eventId + eventSessionId. */
function mtsBulkBindSelected() { return mtsBulkBind_('selected'); }
function mtsBulkBindAll() { return mtsBulkBind_('all'); }
function mtsBulkBind_(scope) {
  try {
    const {sh, map, rows} = mtsBulkSource_(scope);
    if (!rows.length) { mtsBulkUi_('Привязка ссылок','В листе нет строк с данными.'); return; }
    if (!mtsBulkConfirm_('Привязка ручных ссылок',
      'Проверить ' + rows.length + ' строк (' +
      (scope==='all'?'весь активный лист':'выделенные строки') +
      ') и записать ID найденных встреч в примечания?\n' +
      'Сами ссылки и созданные встречи НЕ изменяются.')) return;
    const meetings = mtsRoomsListAll_('eventsessions/endless');
    const index = mtsBulkMeetingIndex_(meetings);
    let members = [], memberError = '';
    try { members = mtsRoomsListAll_('organization/members'); }
    catch (e) {
      memberError = String(e.message || e).slice(0,160);
      console.warn('Нельзя проверить почту владельца через organization/members: '+memberError);
    }
    const byMemberId = new Map(members.filter(x => x.id != null && x.email)
      .map(x => [String(x.id), String(x.email).trim().toLowerCase()]));
    const stats = {'Привязано':0,'Обновлено':0,'Уже привязано':0,'Не найдено':0,'Пропущено':0};
    const issues = [];
    const seenSessions = new Map();
    const props = PropertiesService.getScriptProperties();
    const book = SpreadsheetApp.getActiveSpreadsheet();
    const cursorKey = 'MTS_BULK_BIND_CURSOR_' + book.getId() + '_' + sh.getSheetId() + '_' + scope;
    const fingerprint = Utilities.base64EncodeWebSafe(Utilities.computeDigest(
      Utilities.DigestAlgorithm.SHA_256, rows.join(',')));
    let next = 0;
    const started = Date.now();
    mtsBulkLock_(() => {
      try {
        const saved = JSON.parse(props.getProperty(cursorKey) || 'null');
        if (saved && saved.fingerprint === fingerprint &&
            Number.isInteger(saved.next) && saved.next >= 0 && saved.next < rows.length) {
          next = saved.next;
        }
      } catch (_) { /* Invalid cursor means a fresh pass. */ }
      const start = next;
      for (let i = start; i < rows.length; i++) {
        if (i-start >= MTS_BULK.maxMatch ||
            Date.now()-started > MTS_BULK.maxRunMs-20000) break;
        const row = rows[i];
        next = i+1;
        const cell = sh.getRange(row, map['ссылка'][0]);
        const link = cell.getDisplayValue().trim();
        if (!link) { stats['Пропущено']++; continue; }
        const match = mtsBulkMatchMeeting_(link, index);
        const found = match.meeting;
        if (!found) {
          stats['Не найдено']++;
          issues.push('Строка '+row+': '+match.reason+'.');
          continue;
        }
        const ownerId = found.createdByUser && found.createdByUser.id;
        if (ownerId == null || found.eventId == null) {
          issues.push('Строка '+row+': API не сообщил ownerId или eventId.');
          continue;
        }
        const d = mtsRoomsRow_(sh, row, map);
        const expectedEmail = String(d.account || '').trim().toLowerCase();
        if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(expectedEmail)) {
          issues.push('Строка '+row+': в колонке «аккаунт» нужен полный email владельца.');
          continue;
        }
        const apiEmail = byMemberId.get(String(ownerId)) ||
          String(found.createdByUser.email || '').trim().toLowerCase();
        // An alias or title cannot prove ownership. Fail safely if an account
        // is supplied but the owner email cannot be verified via the API.
        if (expectedEmail && !apiEmail) {
          issues.push('Строка '+row+': владелец ID '+ownerId+
            ' найден, но его email не подтверждён API'+
            (memberError?' (organization/members: '+memberError+')':'')+'.');
          continue;
        }
        if (expectedEmail && expectedEmail !== apiEmail) {
          issues.push('Строка '+row+': аккаунт в таблице ('+expectedEmail+
            ') не совпадает с email владельца API ('+apiEmail+'); ID '+ownerId+'.');
          continue;
        }
        if (seenSessions.has(String(found.id))) {
          issues.push('Строка '+row+': sessionId уже сопоставлена со строкой '+seenSessions.get(String(found.id))+'; дубликат пропущен.');
          continue;
        }
        const old = mtsRoomsReadState_(cell);
        if (old && old.sessionId) {
          if (String(old.sessionId) !== String(found.id) ||
              String(old.ownerId) !== String(ownerId) ||
              (old.eventId && String(old.eventId) !== String(found.eventId))) {
            issues.push('Строка '+row+': примечание конфликтует с API — ничего не изменено.');
            continue;
          }
          // A verified link may have changed its host/alias after creation.
          // Bring ONLY the stored link into sync, retaining the history of teachers.
          if (mtsBulkCanonicalLink_(old.link) !== mtsBulkCanonicalLink_(link) ||
              !old.eventId) {
            old.link = link;
            old.eventId = String(found.eventId);
            if (apiEmail) old.ownerEmail = apiEmail;
            mtsRoomsSaveState_(cell, old);
            stats['Обновлено']++;
          } else stats['Уже привязано']++;
          seenSessions.set(String(found.id), row);
          continue;
        }
        if (old && (old.eventPostStarted || old.sessionPostStarted)) {
          issues.push('Строка '+row+': незавершённое создание — проверьте вручную.');
          continue;
        }
        const state = {
          title: d.title || String(found.name || ''),
          ownerId: String(ownerId),
          ownerEmail: apiEmail || '',
          eventId: String(found.eventId), sessionId: String(found.id),
          link, eventPostStarted: false, sessionPostStarted: false,
          imported: true
        };
        if (!state.title) {
          issues.push('Строка ' + row + ': отсутствует название дисциплины.');
          continue;
        }
        mtsRoomsSaveState_(cell, state);
        seenSessions.set(String(found.id), row);
        stats['Привязано']++;
      }
      if (next < rows.length) {
        props.setProperty(cursorKey, JSON.stringify({fingerprint,next}));
      } else {
        props.deleteProperty(cursorKey);
      }
    });
    if (next < rows.length) {
      issues.push('Обработано строк: '+next+' из '+rows.length+
        '. Повторите ту же команду — продолжим с сохранённой позиции.');
    }
    mtsBulkReport_('Привязка ссылок', stats, issues);
  } catch(e) { mtsBulkError_(e); }
}

/** Manual meeting creation: exact confirmed selection, durable checkpoint and
 * one-shot continuation. Remote writes still use the existing write-ahead
 * notes and identity verification; an ambiguous API error stops the job. */
const MTS_BULK_CREATE=Object.freeze({
  key:'MTS_BULK_CREATE_JOB_V1',pauseKey:'MTS_BULK_CREATE_PAUSED',
  handler:'mtsBulkCreateContinue',delayMs:60000,watchdogMs:360000
});
function mtsBulkCreateProps_(){return PropertiesService.getScriptProperties();}
function mtsBulkCreateRead_(){
  const raw=mtsBulkCreateProps_().getProperty(MTS_BULK_CREATE.key);
  if(!raw)return null;
  const job=JSON.parse(raw);
  if(!job||!job.id||!job.bookId||!Number.isInteger(job.sheetId)||
    !['selected','all','fromRow'].includes(job.scope)||!['pending','error','complete'].includes(job.status)||
    typeof job.rows!=='string'||!Number.isInteger(job.cursor)||job.cursor<0||
    !job.stats||!job.fingerprint)throw Error('Повреждено состояние создания встреч. Автоматический сброс запрещён.');
  return job;
}
function mtsBulkCreateSave_(job){
  job.updatedAt=new Date().toISOString();
  mtsBulkCreateProps_().setProperty(MTS_BULK_CREATE.key,JSON.stringify(job));
}
function mtsBulkCreateEncode_(rows){
  const spans=[];
  for(const row of rows){
    const last=spans[spans.length-1];
    if(last&&row===last[1]+1)last[1]=row;else spans.push([row,row]);
  }
  return spans.map(([a,b])=>a===b?String(a):a+'-'+b).join(',');
}
function mtsBulkCreateDecode_(encoded){
  const result=[];
  for(const span of encoded?encoded.split(','):[]){
    if(!/^[1-9]\d*(?:-[1-9]\d*)?$/.test(span))throw Error('Некорректный диапазон создания встреч.');
    const [a,b=a]=span.split('-').map(Number);
    if(!Number.isSafeInteger(a)||!Number.isSafeInteger(b)||a<2||b<a||
       result.length&&a<=result[result.length-1])throw Error('Некорректные строки создания встреч.');
    for(let i=a;i<=b;i++)result.push(i);
  }
  return result;
}
function mtsBulkCreatePaused_(){
  const p=mtsBulkCreateProps_();
  return p.getProperty('MTS_CYCLE_PAUSED')==='true'||p.getProperty(MTS_BULK_CREATE.pauseKey)==='true';
}
function mtsBulkCreatePause_(){
  mtsBulkCreateProps_().setProperty(MTS_BULK_CREATE.pauseKey,'true');
  mtsBulkAllCheckClearTrigger_(MTS_BULK_CREATE.handler);
}
function mtsBulkCreateResume_(){
  mtsBulkCreateProps_().deleteProperty(MTS_BULK_CREATE.pauseKey);
  const job=mtsBulkCreateRead_();
  if(job&&job.status==='pending'&&!mtsBulkCreatePaused_())
    mtsBulkAllCheckSchedule_(MTS_BULK_CREATE.handler,MTS_BULK_CREATE.delayMs);
}
/** Batch reads reduce per-cell Apps Script overhead; 500 is a read block,
 * not a creation cap. Include the partner and all input identity fields.
 * Exclude link/account/date outputs that the same job may populate. */
function mtsBulkCreateInputs_(sh,map,rows){
  const result=new Map(),width=sh.getLastColumn();
  const headings=sh.getRange(1,1,1,width).getDisplayValues()[0];
  const partner=headings.findIndex(x=>mtsRoomsNormalize_(x)==='партнер');
  for(let i=0;i<rows.length;){
    const a=rows[i];let j=i+1;
    while(j<rows.length&&rows[j]-a<500)j++;
    const b=rows[j-1],values=sh.getRange(a,1,b-a+1,width).getDisplayValues();
    for(let k=i;k<j;k++){
      const row=rows[k],v=values[row-a];
      if(!v)throw Error('Не удалось прочитать строку '+row+'.');
      const d=mtsRoomsRow_(sh,row,map,v);
      result.set(row,{d,partner,identity:[row,d.title,d.description,d.teacherEmails,d.managerEmails,partner<0?'':String(v[partner]||'').trim()]});
    }
    i=j;
  }
  return result;
}
function mtsBulkCreateFingerprint_(sh,rows,inputs){
  const data=JSON.stringify([sh.getSheetId(),rows.map(row=>inputs.get(row).identity)]);
  return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,data));
}
function mtsBulkCreateTarget_(job){
  const book=SpreadsheetApp.openById(job.bookId);
  const sh=book.getSheets().find(s=>s.getSheetId()===job.sheetId);
  if(!sh)throw Error('Исходный лист создания встреч удалён или недоступен.');
  return sh;
}
function mtsBulkCreateAuditJob_(job,sh,status,detail){
  try{mtsMeetingCreateAudit_(sh,0,status,detail,'Продолжение создания встреч',job.id);}
  catch(e){Logger.log('Создание встреч: '+String(e.message||e));}
}
function mtsBulkCreateRun_(job,sh,map,deadline){
  const stats={'Создано':0,'Пропущено из-за неполных данных':0,'Уже со ссылкой / пустые':0};
  const errors=[],skipped=[];let snapshot=null;
  try{
    const rows=mtsBulkCreateDecode_(job.rows);
    if(job.cursor>rows.length||rows.some(r=>r>sh.getLastRow()))
      throw Error('Строки исходного задания изменились. Подтвердите новый запуск.');
    for(const col of MTS_ROOMS.outputColumns)
      if(!map[col]||map[col].length!==1)throw Error('Нужен ровно один столбец «'+col+'».');
    const inputs=mtsBulkCreateInputs_(sh,map,rows);
    if(mtsBulkCreateFingerprint_(sh,rows,inputs)!==job.fingerprint)
      throw Error('Состав или порядок исходных строк изменился. Подтвердите новое задание, чтобы не создать встречу для другой строки.');
    delete job.lastError;
    job.status='pending';
    mtsBulkCreateSave_(job);
    // Keep a single watchdog in case Apps Script terminates before the soft
    // budget checkpoint. An uncertain POST is still blocked by the row note.
    mtsBulkAllCheckClearTrigger_(MTS_BULK_CREATE.handler);
    if(!mtsBulkCreatePaused_())
      mtsBulkAllCheckSchedule_(MTS_BULK_CREATE.handler,MTS_BULK_CREATE.watchdogMs);
    while(job.cursor<rows.length&&Date.now()<deadline&&!mtsBulkCreatePaused_()){
      const row=rows[job.cursor];
      // Re-read live values and identity before each remote write, not just
      // the initial selection snapshot. Existing links always skip safely.
      const raw=sh.getRange(row,1,1,sh.getLastColumn()).getDisplayValues()[0];
      const d=mtsRoomsRow_(sh,row,map,raw),before=inputs.get(row);
      const identity=[row,d.title,d.description,d.teacherEmails,d.managerEmails,before.partner<0?'':String(raw[before.partner]||'').trim()];
      if(JSON.stringify(identity)!==JSON.stringify(before.identity)||!d.link&&d.account!==before.d.account)
        throw Error('Строка '+row+' изменена во время создания. Подтвердите новое задание.');
      let kind,reason;
      if(d.link||!d.title&&!d.description&&!d.teacherEmails.length&&!d.managerEmails.length){
        kind='Уже со ссылкой / пустые';
      }else{
        const missing=mtsMeetingCreateMissing_(d);
        if(missing.length){
          kind='Пропущено из-за неполных данных';
          reason='отсутствует '+missing.join(', ')+'; встреча не создана.';
          if(skipped.length<30)skipped.push('Строка '+row+': '+reason);
        }else{
          try{
            if(!snapshot)snapshot=mtsRoomsSnapshot_({allowNew:true});
            const cell=sh.getRange(row,map['ссылка'][0]);
            const state=mtsRoomsReadState_(cell);
            const room=mtsRoomsChooseOwner_(snapshot,d,state);
            const isNew=mtsRoomsCreateRow_(sh,d,map,room,state);
            if(isNew)snapshot.counts.set(String(room.id),(snapshot.counts.get(String(room.id))||0)+1);
            kind='Создано';reason='постоянная ссылка сохранена';
          }catch(e){
            const detail=String(e.message||e);
            try{mtsMeetingCreateAudit_(sh,row,'ошибка',detail,'Ручное создание',job.id);}catch(_){}
            throw Error('Строка '+row+': '+detail);
          }
        }
      }
      stats[kind]++;job.stats[kind]=(job.stats[kind]||0)+1;
      job.cursor++;
      mtsBulkCreateSave_(job); // durable checkpoint before any optional audit
      if(reason)try{mtsMeetingCreateAudit_(sh,row,kind==='Создано'?'создано':'пропущено',
        reason,'Ручное создание',job.id);}catch(_){}
    }
    job.status=job.cursor===rows.length?'complete':'pending';
    mtsBulkCreateSave_(job);
    mtsBulkAllCheckClearTrigger_(MTS_BULK_CREATE.handler);
    if(job.status==='pending'&&!mtsBulkCreatePaused_())
      mtsBulkAllCheckSchedule_(MTS_BULK_CREATE.handler,MTS_BULK_CREATE.delayMs);
    if(job.status==='pending')mtsBulkCreateAuditJob_(job,sh,
      mtsBulkCreatePaused_()?'приостановлено':'продолжение',
      'Обработано '+job.cursor+' из '+rows.length+'; осталось '+(rows.length-job.cursor)+
      (mtsBulkCreatePaused_()?'. Продолжения на паузе.':'. Следующий запуск запланирован.'));
    else mtsBulkCreateAuditJob_(job,sh,'завершено',
      'Обработано '+rows.length+'; создано '+job.stats['Создано']+
      '; неполные данные '+job.stats['Пропущено из-за неполных данных']+'.');
  }catch(e){
    job.status='error';job.lastError=String(e.message||e).slice(0,500);
    mtsBulkCreateSave_(job);
    try{mtsBulkAllCheckClearTrigger_(MTS_BULK_CREATE.handler);}catch(_){}
    errors.push(job.lastError);
    mtsBulkCreateAuditJob_(job,sh,'ошибка',job.lastError);
  }
  const remaining=Math.max(0,mtsBulkCreateDecode_(job.rows).length-job.cursor);
  const report={...job.stats,'Осталось обработать':remaining};
  if(job.status==='pending')report['Автопродолжение']=mtsBulkCreatePaused_()?'на паузе':'запланировано';
  if(job.status==='error')errors.push('Автопродолжение остановлено; исправьте причину и повторите команду. Осталось строк: '+remaining+'.');
  return {job,stats:report,errors,skipped,processed:stats['Создано']+stats['Пропущено из-за неполных данных']+stats['Уже со ссылкой / пустые']};
}
function mtsBulkCreateSelected(){return mtsBulkCreate_('selected');}
function mtsBulkCreateAll(){return mtsBulkCreate_('all');}
function mtsBulkCreate_(scope){
  try{
    const {sh,map,rows:sourceRows}=mtsBulkSource_(scope==='fromRow'?'all':scope),book=SpreadsheetApp.getActiveSpreadsheet();
    const rows=scope==='fromRow'?sourceRows.filter(row=>row>=mtsRoomsSelectedRow_()):sourceRows;
    const previous=mtsBulkCreateRead_(),active=previous&&previous.status!=='complete';
    const inputs=mtsBulkCreateInputs_(sh,map,rows);
    const candidates=rows.filter(row=>{
      const d=inputs.get(row).d;
      return !d.link&&(d.title||d.description||d.teacherEmails.length||d.managerEmails.length);
    });
    let resume=false;
    if(active&&previous.bookId===book.getId()&&previous.sheetId===sh.getSheetId()&&previous.scope===scope){
      const selected=new Set(rows),original=mtsBulkCreateDecode_(previous.rows);
      resume=original.every(row=>selected.has(row))&&
        mtsBulkCreateFingerprint_(sh,original,inputs)===previous.fingerprint;
    }
    if(active&&!resume&&previous.status==='pending'&&!mtsBulkCreatePaused_()){
      mtsBulkUi_('Создание встреч','Уже выполняется задание '+previous.sheetName+
        '. Дождитесь его завершения или приостановите продолжения перед выбором другого диапазона.');
      return;
    }
    if(!resume&&!candidates.length){
      mtsBulkUi_('Создание','Нет строк для создания: ссылки уже заполнены либо строки пустые.');return;
    }
    const message=resume?
      'Продолжить ранее подтверждённое задание: '+previous.sheetName+', осталось '+(mtsBulkCreateDecode_(previous.rows).length-previous.cursor)+' строк?':
      (active?'Заменить прежнее незавершённое задание новым подтверждённым выбором? Уже созданные встречи не удаляются.\n':'')+
      'Обработать '+candidates.length+' строк без ссылки ('+(scope==='all'?'весь активный лист':scope==='fromRow'?'от выбранной строки до конца листа':'выделенные строки')+')?';
    if(!mtsBulkConfirm_('Создание встреч',message+
      '\nБез ограничения количества за запуск. При достижении лимита времени продолжение запланируется автоматически.\nПричины пропусков и ошибки — в «МТС Журнал».'))return;
    const result=mtsBulkLock_(()=>{
      const now=mtsBulkCreateRead_();
      if((now?.id||'')!==(previous?.id||'')||now&&previous&&
        (now.cursor!==previous.cursor||now.status!==previous.status))
        throw Error('Задание изменилось после подтверждения. Повторите команду.');
      const job=resume?now:{id:Utilities.getUuid(),bookId:book.getId(),sheetId:sh.getSheetId(),sheetName:sh.getName(),scope,
        rows:mtsBulkCreateEncode_(candidates),cursor:0,
        fingerprint:mtsBulkCreateFingerprint_(sh,candidates,inputs),status:'pending',
        stats:{'Создано':0,'Пропущено из-за неполных данных':0,'Уже со ссылкой / пустые':rows.length-candidates.length}};
      // Explicitly confirmed manual invocation can resume a locally paused
      // job, but the shared "pause continuations" switch still takes priority.
      mtsBulkCreateProps_().deleteProperty(MTS_BULK_CREATE.pauseKey);
      mtsBulkCreateSave_(job);
      return mtsBulkCreateRun_(job,sh,mtsRoomsHeaderMap_(sh),Date.now()+MTS_BULK.maxRunMs);
    });
    mtsBulkReport_('Создание встреч',result.stats,result.errors,result.skipped);
    return result;
  }catch(e){mtsBulkError_(e);}
}
function mtsBulkCreateContinue(){
  mtsBulkAllCheckClearTrigger_(MTS_BULK_CREATE.handler);
  if(mtsBulkCreatePaused_())return {skipped:true};
  try{
    return mtsBulkLock_(()=>{
      const job=mtsBulkCreateRead_();
      if(!job||job.status!=='pending'||mtsBulkCreatePaused_())return {skipped:true};
      try{
        const deadline=Date.now()+MTS_BULK.maxRunMs,sh=mtsBulkCreateTarget_(job);
        return mtsBulkCreateRun_(job,sh,mtsRoomsHeaderMap_(sh),deadline);
      }catch(e){
        job.status='error';job.lastError=String(e.message||e).slice(0,500);mtsBulkCreateSave_(job);
        mtsBulkCreateAuditJob_(job,null,'ошибка',job.lastError);
        return {job,errors:[job.lastError]};
      }
    });
  }catch(e){
    // Lock contention is not a failed remote POST. Retry the persisted job;
    // a completed/errored/paused job is never rescheduled.
    const job=mtsBulkCreateRead_();
    if(job&&job.status==='pending'&&!mtsBulkCreatePaused_())
      mtsBulkAllCheckSchedule_(MTS_BULK_CREATE.handler,MTS_BULK_CREATE.delayMs);
    Logger.log('Продолжение создания встреч: '+String(e.message||e));
    return {busy:true};
  }
}
function mtsBulkCreateStatus_(){
  const job=mtsBulkCreateRead_();
  if(!job)return null;
  const total=mtsBulkCreateDecode_(job.rows).length;
  return {job,total,remaining:Math.max(0,total-job.cursor),paused:mtsBulkCreatePaused_(),
    scheduled:ScriptApp.getProjectTriggers().some(t=>t.getHandlerFunction()===MTS_BULK_CREATE.handler)};
}

/** Stable selection identity: resuming a different set of rows must never skip data. */
function mtsBulkDiscoverFingerprint_(sh, candidates, scope) {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  const data = book.getId() + '/' + sh.getSheetId() + '/' + scope + '/' +
    candidates.map(item => item.d.row + ':' + item.state.sessionId + ':' +
      item.state.ownerId + ':' + item.from).join('|');
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, data);
  return Utilities.base64EncodeWebSafe(digest);
}

/**
 * Manual discovery for all requested rows. There is no row-count ceiling.
 * MTS API is queried once per owner; a time-bounded run resumes from the
 * next owner on the same selection. recordId deduplication makes retries safe.
 */
function mtsBulkDiscoverSelected() { return mtsBulkDiscover_('selected'); }
function mtsBulkDiscoverAll() { return mtsBulkDiscover_('all'); }
function mtsBulkDiscover_(scope) {
  try {
    // "All meetings" always means the configured main sheet, never the
    // currently active tab. Selected mode still honors the active selection.
    const source=scope==='all'?
      {sh:mtsAutoMaster_()}:mtsBulkSource_(scope);
    const sh=source.sh;
    const map=scope==='all'?mtsRoomsHeaderMap_(sh):source.map;
    if(scope==='all'&&(!map['дисциплина']||!map['дисциплина'].length||
       !map['ссылка']||!map['ссылка'].length))
      throw Error('Основной лист встреч: нужны столбцы «дисциплина» и «ссылка».');
    const rows=scope==='all'?mtsBulkRows_(sh,'all'):source.rows;
    const candidates = [];
    const errors = [];
    for (const row of rows) {
      const d = mtsRoomsRow_(sh,row,map);
      if (!d.link) continue;
      const state = mtsRoomsReadState_(sh.getRange(row,map['ссылка'][0]));
      if (!state || !state.sessionId || !state.ownerId ||
          mtsBulkCanonicalLink_(state.link) !== mtsBulkCanonicalLink_(d.link)) {
        errors.push('Строка '+row+': сначала привяжите встречу к ID.'); continue;
      }
      candidates.push({d, state, from:mtsRecFromDate_(sh,row,map)});
    }
    if (!candidates.length) {
      mtsBulkReport_('Поиск записей',{
        [scope==='all'?'Всего строк в листе':'Выделено строк']:rows.length,
        'Встреч с проверенным ID':0
      },errors);
      return;
    }
    const groups = new Map();
    candidates.forEach(item => {
      const key=String(item.state.ownerId);
      if (!groups.has(key)) groups.set(key,{from:item.from, items:[]});
      const group=groups.get(key);
      if (item.from < group.from) group.from=item.from;
      group.items.push(item);
    });
    const owners=[...groups.entries()];
    const book=SpreadsheetApp.getActiveSpreadsheet();
    const cursorKey='MTS_BULK_DISCOVER_CURSOR_'+book.getId()+'_'+sh.getSheetId()+'_'+scope;
    const fingerprint=mtsBulkDiscoverFingerprint_(sh,candidates,scope);
    const props=PropertiesService.getScriptProperties();
    let progress={fingerprint,next:0,done:0};
    try {
      const saved=JSON.parse(props.getProperty(cursorKey)||'null');
      if (saved && saved.fingerprint===fingerprint &&
          Number.isInteger(saved.next) && saved.next>=0 && saved.next<owners.length &&
          Number.isInteger(saved.done) && saved.done>=0) progress=saved;
    } catch (_) { /* Stale/invalid progress starts from the first owner. */ }
    if (!mtsBulkConfirm_('Поиск записей',
      (scope==='all'?'Основной лист «'+sh.getName()+'». Всего строк в листе: ':'Выделено строк: ')+rows.length+
      '. Подтверждено встреч: '+candidates.length+
      ' ('+owners.length+' владельцев).\n' +
      (progress.next ? 'Продолжить с владельца '+(progress.next+1)+' из '+owners.length+
        ', уже просмотрено встреч: '+progress.done+'.\n' : '')+
      'Поиск будет продолжаться порциями до конца выделения. Новые записи попадут в «МТС Записи».\n' +
      'Записи не конвертируются и не удаляются.')) return;
    const dest=mtsRecSheet_();
    const stats={[scope==='all'?'Всего строк в листе':'Выделено строк']:rows.length,
      'Встреч с проверенным ID':candidates.length,
      'Проверено встреч за запуск':0,'Найдено записей':0,'Добавлено в журнал':0};
    const began=Date.now();
    mtsBulkLock_(() => {
      // Re-read progress and existing record IDs under the lock to avoid duplicate
      // appends when two people launch the same batch at nearly the same time.
      progress={fingerprint,next:0,done:0};
      try {
        const latest=JSON.parse(props.getProperty(cursorKey)||'null');
        if (latest && latest.fingerprint===fingerprint &&
            Number.isInteger(latest.next) && latest.next>=0 && latest.next<owners.length &&
            Number.isInteger(latest.done) && latest.done>=0) progress=latest;
      } catch (_) { /* Begin a new pass. */ }
      const existing=mtsRecExistingIds_(dest);
      for (let i=progress.next;i<owners.length;i++) {
        // Leave time to persist the cursor and show a result before Apps Script times out.
        if (Date.now()-began > MTS_BULK.maxRunMs-20000) break;
        const [ownerId,group]=owners[i];
        try {
          const records=mtsRecAllRecords_(group.from,ownerId);
          const bySession=new Map();
          group.items.forEach(item => {
            const id=String(item.state.sessionId);
            if (!bySession.has(id)) bySession.set(id,[]);
            bySession.get(id).push(item);
          });
          stats['Проверено встреч за запуск']+=group.items.length;
          for (const record of records) {
            if (record.id == null || !record.eventSession || record.eventSession.id == null) continue;
            const matching=bySession.get(String(record.eventSession.id));
            if (!matching) continue;
            stats['Найдено записей']++;
            if (existing.has(String(record.id))) continue;
            const {d,state}=matching[0];
            mtsRecAppend_(dest,{
              'Дисциплина':d.title,
              'Преподаватель':typeof mtsRecTeacherValue_==='function'?
                mtsRecTeacherValue_(d.description):'',
              'Аккаунт':state.ownerEmail||d.account,
              'ID сессии':String(state.sessionId),'ID записи':String(record.id),
              'Дата записи':String(record.createAt||record.createdAt||''),
              'Название записи':String(record.name||d.title),
              'Статус конвертации':'Найдена, не конвертирована',
              ...mtsRecSourceFields_(record),
              'Комментарий':record.link?'Онлайн-запись: '+record.link:''
            });
            existing.add(String(record.id)); stats['Добавлено в журнал']++;
          }
        } catch(e) {
          errors.push('Владелец '+ownerId+': '+String(e.message||e));
        }
        // Advance only after the entire owner group has been attempted.
        progress.next=i+1;
        progress.done+=group.items.length;
        props.setProperty(cursorKey,JSON.stringify(progress));
      }
      if (progress.next>=owners.length) props.deleteProperty(cursorKey);
    });
    stats['Обработано встреч всего']=progress.done+' из '+candidates.length;
    if (progress.next<owners.length) {
      errors.push('Лимит времени: осталось владельцев '+(owners.length-progress.next)+
        '. Повторите эту команду с тем же выделением — поиск продолжится с сохранённой позиции.');
    }
    mtsBulkReport_('Поиск записей',stats,errors);
  } catch(e) { mtsBulkError_(e); }
}

/** На листе дисциплин применяет выборку по ID сессий; в журнале — по строкам. */
function mtsBulkRecordingRows_(scope) {
  const current=SpreadsheetApp.getActiveSheet();
  const target=mtsRecSheet_();
  if (current.getName() === MTS_REC.sheetName)
    return {sh:target,rows:mtsBulkRows_(target,scope), issues:[]};
  const selection=mtsBulkSelectedSessions_(scope);
  const sessionCol=mtsRecColumns_(target)[mtsRoomsNormalize_('ID сессии')];
  const all=target.getLastRow()>1
    ?target.getRange(2,sessionCol,target.getLastRow()-1,1).getDisplayValues():[];
  const rows=[];
  all.forEach((v,i) => {if(selection.sessions.has(String(v[0]).trim())) rows.push(i+2);});
  return {sh:target,rows,issues:selection.issues};
}

/** Получить известные МТС конвертации, чтобы не создавать повторно MP4. */
function mtsBulkRemoteConversions_(selected, owners) {
  const entries=selected.rows.map(row=>mtsRecContext_(selected.sh,row));
  const dates=entries.map(c=>Date.parse(c.get('Дата записи'))).filter(Number.isFinite);
  const fallback=Date.now()-365*86400000;
  const minDate=dates.length?Math.min(...dates):fallback;
  const from=new Date(Math.max(0,minDate-2*86400000)).toISOString().slice(0,10);
  const remote=mtsRoomsListAll_('converted-records?from='+encodeURIComponent(from));
  const conversions=new Map();
  const busy=new Set();
  for (const item of remote) {
    const recordId=item.recordFile && item.recordFile.id;
    if(recordId!=null) {
      const key=String(recordId);
      if(!conversions.has(key)) conversions.set(key,item);
    }
    const sessionId=item.recordFile && item.recordFile.eventSession && item.recordFile.eventSession.id;
    const owner=sessionId!=null?owners.get(String(sessionId)):null;
    const state=String(item.state||'').toLowerCase();
    if(owner && state && !/^(completed|failed|error|canceled|cancelled)$/.test(state)) busy.add(owner);
  }
  return {conversions,busy,history:remote};
}

/** Self-explanatory statuses do not need a line-by-line skip explanation.
 * Keep them in the total skipped count; never suppress ambiguous/unknown
 * request states or an actionable API/owner error.
 */
function mtsBulkConvertSkipIsClear_(status){
  const state=String(status||'').trim().toLowerCase();
  return ['completed','waiting','processing','конвертация уже выполняется',
    'canceled','cancelled','failed','error'].includes(state);
}
function mtsBulkConvertSelected() { return mtsBulkConvert_('selected'); }
function mtsBulkConvertAll() { return mtsBulkConvert_('all'); }
function mtsBulkConvert_(scope) {
  try {
    if(typeof mtsPriorityGuard_==='function')mtsPriorityGuard_();
    const selected=mtsBulkRecordingRows_(scope);
    const stats={'Новых запусков':0, 'Пропущено':0};
    const issues=[...selected.issues],skipped=[];
    if (!selected.rows.length) {mtsBulkReport_('Очередь конвертации',stats,issues,skipped);return;}
    const payload=typeof mtsManualConversionMainPayload_==='function'?mtsManualConversionMainPayload_(selected):null;
    const sizes=selected.rows.map(row=>mtsRecContext_(selected.sh,row))
      .map(c=>Number(c.get('Размер исходной записи, байт'))).filter(n=>Number.isFinite(n)&&n>0);
    const knownBytes=sizes.reduce((sum,n)=>sum+n,0);
    if (!mtsBulkConfirm_('Запустить массовую конвертацию',
      'Проверить '+selected.rows.length+' записей и запустить не более '+MTS_BULK.maxConvert+' новых конвертаций?\n'+
      'Исходный размер известен для '+sizes.length+' записей: '+mtsRecSizeText_(knownBytes)+' суммарно.\n'+
      'Размер MP4 будет известен после обработки.\n'+
      'Не более одной новой конвертации на владельца за запуск.\n'+
      'Статус «Повтор конвертации» проверяется отдельно по старому ID.')) return;
    // The 10-minute poll holds the SAME global ScriptLock as manual work,
    // regardless of owner/account. Never query MTS outside that lock: the
    // scheduler may submit a conversion between a remote preflight and POST.
    const lock=typeof mtsTrackedScriptLock_==='function'?mtsTrackedScriptLock_('Ручная конвертация / меню'):LockService.getScriptLock();
    if(!lock.tryLock(1000)){
      if(typeof mtsManualConversionEnqueue_==='function'){
        const result=mtsManualConversionEnqueue_('main',SpreadsheetApp.getActiveSpreadsheet(),selected.sh,
          payload,selected.rows.length);
        mtsBulkUi_('Конвертация — запрос принят',mtsManualConversionNotice_(result));return result;
      }
      mtsBulkUi_('Конвертация — очередь занята',
        'Ручной запуск НЕ выполнен: сейчас работает автопроверка или другая '+
        'операция GAS. Новых запросов к МТС не отправлено; выбранные строки '+
        'этой командой не изменялись.\n'+
        'Автопроверка продолжит подходящие записи, если она включена. '+
        'Для повторного ручного запуска вернитесь через несколько минут.\n'+
        'Выбрано строк: '+selected.rows.length+'.');
      return {busy:true,started:0,selected:selected.rows.length};
    }
    try{
      const result=mtsBulkConvertLocked_(payload?mtsManualConversionMainSelection_(selected.sh,payload):selected);
      stats['Новых запусков']=result.started;stats['Пропущено']=result.skipped;
      issues.push(...result.issues);skipped.push(...result.reasons);
    }finally{
      lock.releaseLock();
    }
    mtsBulkReport_('Очередь конвертации',stats,issues,skipped);
    return {busy:false,started:stats['Новых запусков'],skipped:stats['Пропущено']};
  } catch(e) {mtsBulkError_(e);}
}

/** Called only while holding the common ScriptLock. No UI or active selection. */
function mtsBulkConvertLocked_(selected){
  const stats={'Новых запусков':0,'Пропущено':0},issues=[],skipped=[];
      if(typeof mtsPriorityGuard_==='function')mtsPriorityGuard_();
      const endless=mtsRoomsListAll_('eventsessions/endless');
      const owners=new Map(endless.filter(x=>x.id!=null&&x.createdByUser&&x.createdByUser.id!=null)
        .map(x=>[String(x.id),String(x.createdByUser.id)]));
      // The remote conversion inventory must be read under the same lock
      // as the later POST; otherwise the preflight can be instantly stale.
      const remote=mtsBulkRemoteConversions_(selected,owners);
      const busyOwners=remote.busy;
      const usedOwners=new Set();
      const began=Date.now();
      // Не запускаем новую задачу, если у владельца в журнале есть активная.
      for(let row=2;row<=selected.sh.getLastRow();row++) {
        const c=mtsRecContext_(selected.sh,row);
        const owner=owners.get(c.get('ID сессии'));
        if (owner && c.get('ID конвертации') &&
            !/^(completed|failed|error|canceled|cancelled|повтор конвертации)$/i.test(
              c.get('Статус конвертации'))) busyOwners.add(owner);
      }
      for (const row of selected.rows) {
        if(stats['Новых запусков']>=MTS_BULK.maxConvert||Date.now()-began>MTS_BULK.maxRunMs) break;
        const c=mtsRecContext_(selected.sh,row);
        const recordId=c.get('ID записи');
        const owner=owners.get(c.get('ID сессии'));
        const status=c.get('Статус конвертации');
        const skip=(reason,needsExplanation=true)=>{
          stats['Пропущено']++;
          if(needsExplanation)
            skipped.push('Строка '+row+', запись '+(recordId||'?')+': '+reason);
        };
        // A canceled conversion keeps its old ID until the API confirms that
        // it belongs to the same record, is still canceled and has no other
        // active job. The generic "new MP4" path must NEVER silently skip or
        // re-adopt that old canceled ID.
        if(typeof mtsRecRetryPending_==='function'&&mtsRecRetryPending_(status)){
          if(!/^\d+$/.test(recordId)||!owner){
            skip('для повтора нужны числовой ID записи и подтверждённый владелец встречи.');
            continue;
          }
          if(busyOwners.has(owner)||usedOwners.has(owner)){
            skip('у владельца уже выполняется или ожидает подтверждения другая конвертация.');
            continue;
          }
          let checked;
          try{
            checked=mtsRecRetryCheckCanceled_(c,
              {history:Array.isArray(remote.history)?remote.history:undefined});
          }catch(e){
            skip('повтор пока заблокирован проверкой МТС: '+
              String(e&&e.message||e).slice(0,240));
            continue;
          }
          try{
            const result=mtsRecRetrySubmit_(c,checked);
            if(result.started){
              stats['Новых запусков']++;
              busyOwners.add(owner);usedOwners.add(owner);
            }else if(result.adopted){
              // The row is now explicitly marked as already running.
              skip('',false);
              busyOwners.add(owner);usedOwners.add(owner);
            }else if(result.deferred){skip(result.reason||'Ожидает освобождения места');break;}
          }catch(e){
            // The helper already wrote the unknown-POST marker. Never resubmit
            // an ambiguous request from a manual run or a later poll.
            issues.push('Строка '+row+', запись '+recordId+': '+
              String(e&&e.message||e).slice(0,240));
          }
          continue;
        }
        // Never overwrite a waiting job or an unknown-POST safety marker
        // with an older remote conversion discovered in the history listing.
        if(!/^(Найдена, не конвертирована|Ожидает лимита МТС|Ожидает API МТС)$/i.test(status)){
          skip('статус «'+status+'» не разрешает новый запуск; '+
            'существующий/неподтверждённый запрос не перезаписывается.',
            !mtsBulkConvertSkipIsClear_(status));
          continue;
        }
        if(c.get('ID конвертации')){
          skip('у записи уже сохранён ID конвертации '+c.get('ID конвертации')+
            '; сначала проверьте её статус.');
          continue;
        }
        const prior=remote.conversions.get(recordId);
        if(prior && prior.id!=null) {
          c.set('ID конвертации',String(prior.id));
          c.set('Статус конвертации',String(prior.state||'waiting').toLowerCase());
          const progress=Number(prior.progress);
          if(prior.progress!=null&&prior.progress!==''&&Number.isFinite(progress)&&progress>=0&&progress<=100)
            c.set('Прогресс конвертации, %',progress);
          c.set('Комментарий','Конвертация обнаружена в МТС Линк; повтор не запускался.');
          if(String(prior.state||'').toLowerCase()==='completed'&&
             typeof mtsRecTimingFromRemote_==='function')
            mtsRecTimingFromRemote_(c,prior);
          skip('МТС уже знает конвертацию '+prior.id+
            ' (статус '+String(prior.state||'неизвестен')+'); новый запрос не отправлен.',
            !['completed','waiting','processing','конвертация уже выполняется']
              .includes(String(prior.state||'').trim().toLowerCase()));
          continue;
        }
        if(!/^\d+$/.test(recordId)){skip('нет числового ID записи.');continue;}
        if(!owner){skip('не удалось подтвердить владельца ID сессии '+c.get('ID сессии')+'.');continue;}
        if(busyOwners.has(owner)||usedOwners.has(owner)){
          skip('у владельца есть незавершённая конвертация; один MP4 на владельца.');
          continue;
        }
        mtsRecFillSourceInfo_(c); // Best effort: original bytes/duration before conversion.
        c.set('Статус конвертации','Запрос отправлен — проверить');
        SpreadsheetApp.flush();
        const requestedAt=new Date().toISOString();
        try {
          const result=mtsRoomsApi_('post','records/'+encodeURIComponent(recordId)+'/conversions',
            {quality:'720',view:'chat'});
          if(!result||!result.id) throw new Error('API не вернул ID конвертации; проверьте вручную.');
          c.set('ID конвертации',String(result.id));
          c.set('Статус конвертации','waiting');
          if(typeof mtsRecTimingStart_==='function')
            mtsRecTimingStart_(c,String(result.id),requestedAt);
          c.set('Комментарий','Пакетный запуск: '+new Date().toISOString());
          stats['Новых запусков']++;busyOwners.add(owner);usedOwners.add(owner);
        } catch(e) {
          if(e?.mtsGateKind==='capacity'){
            c.set('Статус конвертации','Ожидает лимита МТС');
            c.set('Комментарий',String(e.message));
            skip(String(e.message));SpreadsheetApp.flush();
            break;
          }
          const msg=String(e.message||e);
          const cv=/currentConversionID["']?\s*:\s*["']?(\d+)/i.exec(msg);
          const rf=/recordFileId["']?\s*:\s*["']?(\d+)/i.exec(msg);
          if(cv&&rf&&String(rf[1])===recordId) {
            c.set('ID конвертации',cv[1]);c.set('Статус конвертации','Конвертация уже выполняется');
            busyOwners.add(owner);
          } else {
            c.set('Статус конвертации','Ошибка запуска — проверить вручную');
            c.set('Комментарий',msg.slice(0,450));
            if(typeof mtsRecDiagObserve_==='function')
              try{mtsRecDiagObserve_(c,null,msg);}
              catch(diagError){Logger.log('Диагностика: '+String(diagError.message||diagError));}
            issues.push('Запись '+recordId+': '+msg.slice(0,100));
          }
        }
      }

  return {started:stats['Новых запусков'],skipped:stats['Пропущено'],issues,reasons:skipped};
}

/** Counts existing row states without remote API requests.
 * These are journal counts, not a fresh assertion about external storage.
 * Read only the two status columns, so a wide sheet stays inexpensive.
 */
function mtsBulkRecordingStatusTotals_(selected) {
  const totals={completed:0,uploaded:0,unconverted:0};
  const sh=selected.sh;
  const n=sh.getLastRow()-1;
  if(n<1||!selected.rows.length)return totals;
  const map=mtsRecColumns_(sh);
  const statusCol=map[mtsRoomsNormalize_('Статус конвертации')];
  const yandexCol=map[mtsRoomsNormalize_('Яндекс: статус')];
  if(!statusCol||!yandexCol)
    throw new Error('В журнале отсутствуют столбцы статусов конвертации или Яндекс Диска.');
  const conversions=sh.getRange(2,statusCol,n,1).getDisplayValues();
  const uploads=sh.getRange(2,yandexCol,n,1).getDisplayValues();
  for(const row of selected.rows){
    const i=row-2;
    if(i<0||i>=n)continue;
    const state=String(conversions[i][0]||'').trim().toLowerCase();
    const yd=String(uploads[i][0]||'').trim().toLowerCase();
    if(state==='completed')totals.completed++;
    if(state==='найдена, не конвертирована')totals.unconverted++;
    if(yd==='загружено')totals.uploaded++;
  }
  return totals;
}

/**
 * Entire-sheet checks are a durable queue, not a permanently fixed first ten
 * rows. Each Apps Script execution processes a safe API budget and schedules
 * exactly one follow-up. The cursor is saved before scheduling, so any
 * interruption cannot silently discard remaining rows.
 * Selected-row commands retain their existing one-shot ten-row semantics.
 */
function mtsBulkAllCheckConfig_(kind){
  if(kind==='conversion')return {
    key:'MTS_BULK_ALL_CONVERSION_NEXT_ROW',
    handler:'mtsBulkCheckAllContinue',
    title:'Проверка конвертаций — весь лист'};
  if(kind==='yandex')return {
    key:'MTS_BULK_ALL_YANDEX_NEXT_ROW',
    handler:'mtsBulkCheckYandexAllContinue',
    title:'Проверка Яндекс Диска — весь лист'};
  throw Error('Неизвестный вид проверки журнала.');
}
function mtsBulkAllCheckClearTrigger_(handler){
  for(const t of ScriptApp.getProjectTriggers())
    if(t.getHandlerFunction()===handler)ScriptApp.deleteTrigger(t);
}
function mtsBulkAllCheckSchedule_(handler,delayMs=60000){
  if(ScriptApp.getProjectTriggers().some(t=>t.getHandlerFunction()===handler))return;
  ScriptApp.newTrigger(handler).timeBased().after(delayMs).create();
}
function mtsBulkAllCheck_(kind,continued){
  const config=mtsBulkAllCheckConfig_(kind);
  const props=PropertiesService.getScriptProperties();
  if(continued){
    mtsBulkAllCheckClearTrigger_(config.handler);
    if(!props.getProperty(config.key))return {skipped:true};
  }
  try{
    const sh=mtsRecSheet_();
    mtsYdEnsureColumns_(sh);
    const last=sh.getLastRow();
    let next=Math.max(2,Number(props.getProperty(config.key)||2));
    if(!Number.isSafeInteger(next))throw Error('Неверный курсор полной проверки.');
    if(next>last){
      props.deleteProperty(config.key);
      return {complete:true,processed:0};
    }
    const started=Date.now();
    const stats={'Обработано строк за порцию':0,
      'Дозаполнено полей':0,'Новых готовых MP4':0,
      'Новых подтверждений загрузки':0,
      'Проверено неудачных загрузок':0};
    const issues=[];
    mtsBulkLock_(()=>{
      const limit=Math.min(last,next+MTS_BULK.maxCheck-1);
      const contexts=[];
      if(kind==='conversion'){
        for(let row=next;row<=limit;row++){
          const c=mtsRecContext_(sh,row);
          if(c.get('ID конвертации')&&!/^completed$/i.test(c.get('Статус конвертации')))
            contexts.push(c);
        }
      }
      const progress=kind==='conversion'?mtsRecProgressIndex_(contexts):null;
      while(next<=last&&stats['Обработано строк за порцию']<MTS_BULK.maxCheck&&
            Date.now()-started<MTS_BULK.maxRunMs){
        const row=next,c=mtsRecContext_(sh,row);
        if(kind==='conversion'&&c.get('ID конвертации')&&
           !/^completed$/i.test(c.get('Статус конвертации'))){
          try{
            if(mtsRecRefresh_(c,progress)==='completed')
              stats['Новых готовых MP4']++;
          }catch(e){
            issues.push('Строка '+row+': конвертация: '+String(e.message||e).slice(0,100));
          }
        }
        const oldYandex=c.get('Яндекс: статус');
        // Reconciliation deliberately skips terminal failed uploads; a
        // manually initiated Yandex check must still diagnose those rows.
        if(kind==='yandex'&&oldYandex==='Ошибка загрузки'&&
           c.get('Яндекс: путь')&&typeof mtsYdCheck_==='function'){
          stats['Проверено неудачных загрузок']++;
          try{
            mtsYdCheck_(c);
            if(c.get('Яндекс: статус')==='Ошибка загрузки')
              issues.push('Строка '+row+': '+c.get('Яндекс: ошибка'));
          }catch(e){issues.push('Строка '+row+': ошибка Яндекс: '+String(e.message||e).slice(0,160));}
        }
        try{
          const repaired=mtsRecReconcileOne_(c);
          stats['Дозаполнено полей']+=repaired.filled;
          repaired.errors.concat(repaired.missing).forEach(msg=>
            issues.push('Строка '+row+': '+msg));
        }catch(e){
          issues.push('Строка '+row+': проверка: '+String(e.message||e).slice(0,100));
        }
        if(kind==='yandex'&&oldYandex!=='Загружено'&&
           c.get('Яндекс: статус')==='Загружено')
          stats['Новых подтверждений загрузки']++;
        stats['Обработано строк за порцию']++;
        next++;
      }
    });
    const complete=next>last;
    if(complete){
      props.deleteProperty(config.key);
      mtsBulkAllCheckClearTrigger_(config.handler);
    }else{
      props.setProperty(config.key,String(next));
      mtsBulkAllCheckSchedule_(config.handler);
    }
    stats['Осталось строк до конца листа']=complete?0:last-next+1;
    if(continued){
      Logger.log(JSON.stringify({check:kind,...stats,issues:issues.slice(0,15)}));
    }else{
      mtsBulkReport_(config.title,stats,issues);
    }
    return {complete,processed:stats['Обработано строк за порцию'],next};
  }catch(e){
    if(continued){Logger.log(config.title+': '+String(e.message||e));throw e;}
    mtsBulkError_(e);
  }
}
function mtsBulkCheckAllContinue(){return mtsBulkAllCheck_('conversion',true);}
function mtsBulkCheckYandexAllContinue(){return mtsBulkAllCheck_('yandex',true);}

function mtsBulkCheckSelected() { return mtsBulkCheck_('selected'); }
function mtsBulkCheckAll() { return mtsBulkCheck_('all'); }
function mtsBulkCheck_(scope) {
  if(scope==='all')return mtsBulkAllCheck_('conversion',false);
  try {
    const selected=mtsBulkRecordingRows_(scope);
    mtsYdEnsureColumns_(selected.sh);
    const rows=selected.rows.slice(0,10);
    const stats={'Обработано строк':0,'Проверено незавершённых':0,
      'Новых готовых MP4':0,'Дозаполнено полей':0,
      'Осталось за пределом 10 строк':selected.rows.length-rows.length};
    const issues=[...selected.issues],began=Date.now();
    mtsBulkLock_(()=>{
      const contexts=rows.map(row=>mtsRecContext_(selected.sh,row)).filter(c=>
        c.get('ID конвертации')&&!/^completed$/i.test(c.get('Статус конвертации')));
      const progress=mtsRecProgressIndex_(contexts);
      for(const row of rows){
        if(Date.now()-began>MTS_BULK.maxRunMs)break;
        const c=mtsRecContext_(selected.sh,row);
        stats['Обработано строк']++;
        if(c.get('ID конвертации')&&!/^completed$/i.test(c.get('Статус конвертации'))){
          try{
            const st=mtsRecRefresh_(c,progress);
            stats['Проверено незавершённых']++;
            if(st==='completed')stats['Новых готовых MP4']++;
          }catch(e){issues.push('Строка '+row+': конвертация: '+String(e.message||e).slice(0,110));}
        }
        const repaired=mtsRecReconcileOne_(c);
        stats['Дозаполнено полей']+=repaired.filled;
        repaired.errors.concat(repaired.missing).forEach(msg=>issues.push('Строка '+row+': '+msg));
      }
    });
    stats['Осталось за пределом 10 строк']+=rows.length-stats['Обработано строк'];
    const totals=mtsBulkRecordingStatusTotals_(selected);
    stats['Всего готовых MP4 в выборке (по таблице)']=totals.completed;
    stats['Ожидают конвертации в выборке (по таблице)']=totals.unconverted;
    mtsBulkReport_('Проверка конвертации и полей',stats,issues);
  }catch(e){mtsBulkError_(e);}
}

/** Diagnostic only. Never print OAuth data, temporary MP4 URL or Yandex operation ID. */
function mtsBulkYandexSkipReason_(c) {
  if (!/^completed$/i.test(c.get('Статус конвертации')))
    return 'конвертация ещё не завершена (нужен completed)';
  if (c.get('Яндекс: операция'))
    return 'уже сохранён ID операции Яндекс Диска; используйте «Проверить загрузку»';
  const state=c.get('Яндекс: статус');
  if (state) {
    if (state==='Загружено') return 'файл уже помечен как загруженный; повторная отправка не нужна';
    if (state==='В процессе'||/^Запрос отправлен/i.test(state))
      return 'загрузка ранее начата; используйте «Проверить загрузку»';
    if (state==='Ошибка загрузки')
      return 'предыдущая загрузка не удалась; требуется безопасная проверка перед повтором';
    return 'поле «Яндекс: статус» заполнено; нужна проверка перед повторной отправкой';
  }
  if (c.get('Яндекс: ссылка'))
    return 'уже сохранена ссылка Яндекс Диска; проверьте существование файла';
  return '';
}
function mtsBulkUploadSelected() { return mtsBulkUpload_('selected'); }
function mtsBulkUploadAll() { return mtsBulkUpload_('all'); }
function mtsBulkUpload_(scope) {
  try {
    const selected=mtsBulkRecordingRows_(scope);
    const stats={'Отправлено на Диск':0,'Пропущено':0};
    const issues=[...selected.issues];
    const skipped=[];
    if(!selected.rows.length){mtsBulkReport_('Яндекс Диск',stats,issues);return;}
    if(!mtsBulkConfirm_('Отправка на Яндекс Диск',
      'Запустить до '+MTS_BULK.maxUpload+' передач MP4 для выбранных записей?\n'+
      'Файлы останутся закрытыми. Публичные ссылки не создаются.'))return;
    mtsYdEnsureColumns_(selected.sh);
    const began=Date.now();
    mtsBulkLock_(() => {
      for (const row of selected.rows) {
        if (stats['Отправлено на Диск']>=MTS_BULK.maxUpload || Date.now()-began>MTS_BULK.maxRunMs) break;
        const c=mtsRecContext_(selected.sh,row);
        const skip=mtsBulkYandexSkipReason_(c);
        if(skip){
          stats['Пропущено']++;
          const recordId=c.get('ID записи');
          skipped.push('Строка '+row+', запись '+(/^[0-9]+$/.test(recordId)?recordId:'без ID')+': '+skip);
          continue;
        }
        try {
          mtsYdSubmit_(c, true);
          stats['Отправлено на Диск']++;
        }catch(e){issues.push('Запись '+c.get('ID записи')+': '+String(e.message||e).slice(0,130));}
      }
    });
    mtsBulkReport_('Загрузка MP4',stats,issues,skipped);
  } catch(e) {mtsBulkError_(e);}
}

function mtsBulkCheckYandexSelected() { return mtsBulkCheckYandex_('selected'); }
function mtsBulkCheckYandexAll() { return mtsBulkCheckYandex_('all'); }
function mtsBulkCheckYandex_(scope) {
  if(scope==='all')return mtsBulkAllCheck_('yandex',false);
  try {
    const selected=mtsBulkRecordingRows_(scope);
    mtsYdEnsureColumns_(selected.sh);
    const rows=selected.rows.slice(0,10);
    const stats={'Обработано строк':0,'Проверено незавершённых загрузок':0,
      'Проверено неудачных загрузок':0,
      'Новых подтверждений загрузки':0,'Дозаполнено полей':0,
      'Осталось за пределом 10 строк':selected.rows.length-rows.length};
    const issues=[...selected.issues],began=Date.now();
    mtsBulkLock_(()=>{
      for(const row of rows){
        if(Date.now()-began>MTS_BULK.maxRunMs)break;
        const c=mtsRecContext_(selected.sh,row);
        const oldStatus=c.get('Яндекс: статус');
        const hadPath=!!c.get('Яндекс: путь');
        const repaired=mtsRecReconcileOne_(c);
        if(oldStatus==='Ошибка загрузки'&&hadPath&&
           typeof mtsYdCheck_==='function'){
          stats['Проверено неудачных загрузок']++;
          try{
            mtsYdCheck_(c);
            if(c.get('Яндекс: статус')==='Ошибка загрузки'){
              // Explicit user-selected check only: HEAD never downloads MP4.
              if(typeof mtsYdProbeFailedSource_==='function')
                mtsYdProbeFailedSource_(c);
              issues.push('Строка '+row+': '+c.get('Яндекс: ошибка'));
            }
          }catch(e){
            issues.push('Строка '+row+': проверка ошибки Яндекса: '+
              String(e.message||e).slice(0,140));
          }
        }
        stats['Обработано строк']++;
        stats['Дозаполнено полей']+=repaired.filled;
        if(hadPath&&oldStatus!=='Загружено'&&oldStatus!=='Ошибка загрузки')
          stats['Проверено незавершённых загрузок']++;
        if(oldStatus!=='Загружено'&&c.get('Яндекс: статус')==='Загружено')
          stats['Новых подтверждений загрузки']++;
        repaired.errors.concat(repaired.missing).forEach(msg=>issues.push('Строка '+row+': '+msg));
      }
    });
    stats['Осталось за пределом 10 строк']+=rows.length-stats['Обработано строк'];
    const totals=mtsBulkRecordingStatusTotals_(selected);
    stats['Всего загружено на Яндекс в выборке (по таблице)']=totals.uploaded;
    stats['Всего готовых MP4 в выборке (по таблице)']=totals.completed;
    mtsBulkReport_('Проверка Яндекс Диска и полей',stats,issues);
  }catch(e){mtsBulkError_(e);}
}
