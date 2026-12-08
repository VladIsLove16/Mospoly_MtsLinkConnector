// МТС Линк | Модуль: StorageYandex.gs
// Отправка MP4 по URL из МТС Линк на Яндекс Диск.
// Версия: 2026-10-23 | Требует существующие Config.gs, Recordings.gs и MtsApi.gs.
// Большие файлы НЕ проходят через память Google Apps Script.
// Ни один файл не публикуется и не удаляется автоматически.

const MTS_YD = Object.freeze({
  api: 'https://cloud-api.yandex.net/v1/disk',
  folderDefault: 'disk:/MTS-Link-Recordings',
  maxBatchChecks: 10,
  columns: [
    'Яндекс: статус',
    'Яндекс: путь',
    'Яндекс: операция',
    'Яндекс: размер, байт',
    'Яндекс: размер, МБ',
    'Яндекс: открыть файл',
    'Яндекс: ссылка',
    'Яндекс: ошибка'
  ]
});

/** Проверка OAuth и свободного места. Ничего не загружает. */
function mtsYdTestConnection() {
  try {
    const disk = mtsYdRequest_('get', '/');
    const total = Number(disk.total_space || 0);
    const used = Number(disk.used_space || 0);
    const fmt = bytes => bytes ? (bytes / 1073741824).toFixed(2) + ' ГБ' : 'нет данных';
    SpreadsheetApp.getUi().alert(
      'Яндекс Диск: подключение работает\n' +
      'Всего места: ' + fmt(total) + '\n' +
      'Использовано: ' + fmt(used) + '\n' +
      'Папка: ' + mtsYdFolder_()
    );
  } catch (e) { mtsRoomsError_(e); }
}

/** Передать выбранный MP4 в Яндекс Диск. Файл получает сервер Яндекса. */
function mtsYdStartSelected() {
  try {
    // Подтверждение ДО блокировки: диалог Apps Script приостанавливает исполнение.
    const preview = mtsYdContext_();
    const id = preview.get('ID записи');
    if (!/^\d+$/.test(id)) throw new Error('В строке нет корректного ID записи.');
    const answer = SpreadsheetApp.getUi().alert(
      'Отправка MP4 на Яндекс Диск',
      'Запись: ' + preview.get('Дисциплина') + '\n' +
      'ID записи: ' + id + '\n\n' +
      'Передать MP4 напрямую из МТС Линк на закрытый Яндекс Диск?\n' +
      'Файл не будет опубликован для других пользователей.',
      SpreadsheetApp.getUi().ButtonSet.YES_NO
    );
    if (answer !== SpreadsheetApp.getUi().Button.YES) return;
    mtsYdWithLock_(() => {
      const c = mtsYdContext_();
      if (c.get('ID записи') !== id) throw new Error('Выбрана другая запись. Повторите команду.');
      if (c.get('Яндекс: ссылка') || c.get('Яндекс: статус') === 'Загружено') {
        throw new Error('Эта запись уже отмечена как загруженная.');
      }
      if (c.get('Яндекс: операция')) {
        throw new Error('Операция загрузки уже отправлена. Используйте «Проверить загрузку».');
      }
      if (/^Запрос отправлен/i.test(c.get('Яндекс: статус'))) {
        throw new Error('Запрос ранее отправлен, но ID операции неизвестен. ' +
          'Сначала проверьте статус и путь. Повторный запрос без проверки может создать дубль.');
      }
      if (c.get('Яндекс: статус') === 'Ошибка загрузки') {
        throw new Error('Была ошибка загрузки. Используйте команду «Повторить неудачную загрузку».');
      }
      mtsYdSubmit_(c);
    });
  } catch (e) { mtsRoomsError_(e); }
}

/** Проверка завершения загрузки выбранной записи. */
function mtsYdCheckSelected() {
  try {
    const c = mtsYdContext_();
    const status = mtsYdCheck_(c);
    SpreadsheetApp.getUi().alert('Загрузка в Яндекс Диск: ' + status +
      '\nПуть: ' + (c.get('Яндекс: путь') || 'пока не задан')+
      (status==='Ошибка загрузки'?'\nПричина: '+c.get('Яндекс: ошибка'):''));

  } catch (e) { mtsRoomsError_(e); }
}

/** Проверяет не более 10 ранее отправленных загрузок. */
function mtsYdCheckNextTen() {
  try {
    const c = mtsYdContext_();
    const sh = c.sh;
    const start = c.row;
    let total = 0;
    const errors = [];
    for (let row = start; row <= sh.getLastRow() && total < MTS_YD.maxBatchChecks; row++) {
      const item = mtsRecContext_(sh, row);
      if (!item.get('Яндекс: путь') || item.get('Яндекс: статус') === 'Загружено') continue;
      total++;
      try { mtsYdCheck_(item); }
      catch (e) {
        const msg = String(e.message || e);
        item.set('Яндекс: ошибка', msg.slice(0, 400));
        errors.push('Строка ' + row + ': ' + msg.slice(0, 120));
      }
      Utilities.sleep(250);
    }
    SpreadsheetApp.getUi().alert('Проверено записей: ' + total +
      (errors.length ? '\nОшибки:\n' + errors.join('\n').slice(0, 1600) : ''));
  } catch (e) { mtsRoomsError_(e); }
}

/** Повторный запуск ТОЛЬКО после подтверждённого сбоя операции. */
function mtsYdRetryFailedSelected() {
  try {
    const preview = mtsYdContext_();
    const id = preview.get('ID записи');
    if (preview.get('Яндекс: статус') !== 'Ошибка загрузки') {
      throw new Error('Повтор допустим только при статусе «Ошибка загрузки».');
    }
    const answer = SpreadsheetApp.getUi().alert(
      'Повторить загрузку',
      'Предыдущая операция завершилась ошибкой. ' +
      'Отправить MP4 в Яндекс Диск повторно? Перезапись существующих файлов запрещена.',
      SpreadsheetApp.getUi().ButtonSet.YES_NO
    );
    if (answer !== SpreadsheetApp.getUi().Button.YES) return;
    mtsYdWithLock_(() => {
      const c = mtsYdContext_();
      if (c.get('ID записи') !== id || c.get('Яндекс: статус') !== 'Ошибка загрузки') {
        throw new Error('Строка или её статус изменились — повторите проверку.');
      }
      const path = c.get('Яндекс: путь');
      if (!path) throw new Error('У записи отсутствует путь назначения.');
      const resource = mtsYdGetResource_(path);
      if (resource) {
        mtsYdConfirmFile_(c, resource);
        SpreadsheetApp.getUi().alert('Файл уже существует на Диске, повтор не нужен.');
        return;
      }
      if(typeof mtsYdRetryClear_==='function')mtsYdRetryClear_(c);
      c.set('Яндекс: операция', '');
      c.set('Яндекс: ошибка', '');
      c.set('Яндекс: статус', '');
      mtsYdSubmit_(c);
    });
  } catch (e) { mtsRoomsError_(e); }
}

/**
 * Сделать файл доступным любому обладателю ссылки.
 * ТОЛЬКО вручную и ТОЛЬКО после согласования с владельцем данных.
 */
function mtsYdPublishSelected() {
  try {
    const c = mtsYdContext_();
    if (c.get('Яндекс: статус') !== 'Загружено') {
      throw new Error('Публикация разрешена только после подтверждённой загрузки файла.');
    }
    const path = c.get('Яндекс: путь');
    if (!path) throw new Error('Не найден путь файла на Яндекс Диске.');
    const answer = SpreadsheetApp.getUi().alert(
      'Внимание: публичная ссылка!',
      'Публичная ссылка позволяет ЛЮБОМУ, у кого она есть, просматривать или скачивать файл.\n\n' +
      'Вы подтвердили, что университет разрешает такой доступ к записи?',
      SpreadsheetApp.getUi().ButtonSet.YES_NO
    );
    if (answer !== SpreadsheetApp.getUi().Button.YES) return;
    mtsYdRequest_('put', '/resources/publish', {path});
    const file = mtsYdGetResource_(path);
    if (!file || !/^https:\/\//i.test(String(file.public_url || ''))) {
      throw new Error('Файл опубликован, но API не вернул public_url. Проверьте настройки Диска.');
    }
    c.set('Яндекс: ссылка', file.public_url);
    SpreadsheetApp.getUi().alert('Публичная ссылка сохранена в журнал «МТС Записи».');
  } catch (e) { mtsRoomsError_(e); }
}

// ---------- Внутренние функции. Не запускать напрямую ----------

function mtsYdContext_() {
  const sh = SpreadsheetApp.getActiveSheet();
  if (sh.getName() !== MTS_REC.sheetName) {
    throw new Error('Перейдите на лист «МТС Записи» и выберите строку с MP4.');
  }
  mtsYdEnsureColumns_(sh);
  return mtsRecSelected_();
}

/** Authenticated web interface deep-link to a private file.
 * This does NOT publish anything. Only the signed-in owner can open it.
 * Kept separate from «Яндекс: ссылка», which is reserved for PUBLIC sharing.
 */
function mtsYdPrivateLink_(path) {
  const value=String(path||'').trim();
  if (!/^disk:\/[^?#\x00-\x1F]+$/.test(value)||value.includes('//')||
      value.split('/').some(x=>x==='.'||x==='..'))return '';
  const pieces=value.slice('disk:/'.length).split('/');
  if (!pieces.length||pieces.some(x=>!x))return '';
  return 'https://disk.yandex.ru/client/disk/'+pieces.map(encodeURIComponent).join('/');
}
function mtsYdBackfillPrivateLinks_(sh) {
  const cols=mtsRecColumns_(sh);
  const col=heading=>cols[mtsRoomsNormalize_(heading)];
  const count=sh.getLastRow()-1;
  if (count<1||!col('Яндекс: открыть файл')||
      !col('Яндекс: статус')||!col('Яндекс: путь'))return;
  const rows=sh.getRange(2,1,count,sh.getLastColumn()).getDisplayValues();
  const links=rows.map(row=>{
    const status=String(row[col('Яндекс: статус')-1]||'');
    const path=String(row[col('Яндекс: путь')-1]||'');
    return [status==='Загружено'?mtsYdPrivateLink_(path):''];
  });
  sh.getRange(2,col('Яндекс: открыть файл'),count,1).setValues(links);
}
function mtsYdEnsureColumns_(sh) {
  const old = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0];
  const normalized = new Set(old.map(mtsRoomsNormalize_));
  const newColumns = new Set();
  for (const title of MTS_YD.columns) {
    const key = mtsRoomsNormalize_(title);
    if (normalized.has(key)) continue;
    const col = sh.getLastColumn() + 1;
    if (col > sh.getMaxColumns()) sh.insertColumnAfter(sh.getMaxColumns());
    sh.getRange(1, col).setValue(title).setFontWeight('bold');
    normalized.add(key);
    newColumns.add(key);
  }
  mtsRecPrepareSizeDisplay_(sh,newColumns);
  if(newColumns.has(mtsRoomsNormalize_('Яндекс: открыть файл')))
    mtsYdBackfillPrivateLinks_(sh);
}

function mtsYdWithLock_(fn) {
  const lock = LockService.getDocumentLock() || LockService.getScriptLock();
  if (!lock.tryLock(15000)) throw new Error('Другая операция уже выполняется.');
  try { return fn(); } finally { lock.releaseLock(); }
}

function mtsYdToken_() {
  const token = PropertiesService.getScriptProperties().getProperty('MTS_YANDEX_TOKEN');
  if (!token) throw new Error('Добавьте MTS_YANDEX_TOKEN в Свойства скрипта.');
  return token;
}

function mtsYdFolder_() {
  const value = (PropertiesService.getScriptProperties().getProperty('MTS_YANDEX_FOLDER') ||
    MTS_YD.folderDefault).replace(/\/$/, '');
  if (!/^disk:\/[^?#]+$/.test(value) || value.includes('..') || value.includes('//')) {
    throw new Error('MTS_YANDEX_FOLDER должен иметь вид disk:/MTS-Link-Recordings');
  }
  return value;
}

function mtsYdRequest_(method, endpoint, params = {}, accepted = [200, 201, 202, 204]) {
  if (!/^\/(?:resources(?:\/[a-z-]+)?|operations\/[^/?#]+)?(?:\/?|$)/.test(endpoint)) {
    throw new Error('Недопустимый путь API Яндекс Диска.');
  }
  const query = Object.keys(params).map(k =>
    encodeURIComponent(k) + '=' + encodeURIComponent(String(params[k]))).join('&');
  const url = MTS_YD.api + endpoint + (query ? '?' + query : '');
  const response = UrlFetchApp.fetch(url, {
    method,
    headers: {'Authorization': 'OAuth ' + mtsYdToken_()},
    muteHttpExceptions: true,
    followRedirects: false
  });
  const status = response.getResponseCode();
  if (!accepted.includes(status)) {
    // Не записываем полный запрос или URL источника (он может содержать временную подпись).
    let reason = '';
    try {
      const body = JSON.parse(response.getContentText());
      reason = String(body.error || body.message || '').slice(0, 130)
        .replace(/https?:\/\/\S+/gi, '[URL скрыт]');
    } catch (_) {}
    const err = new Error('Яндекс API HTTP ' + status + (reason ? ': ' + reason : ''));
    err.httpCode = status;
    throw err;
  }
  const body = response.getContentText();
  return body ? JSON.parse(body) : {};
}

function mtsYdGetResource_(path) {
  try {
    return mtsYdRequest_('get', '/resources', {path});
  } catch (e) {
    if (e.httpCode === 404) return null;
    throw e;
  }
}

function mtsYdEnsureFolder_(folder) {
  const names = folder.slice('disk:/'.length).split('/');
  let prefix = 'disk:';
  for (const name of names) {
    prefix += '/' + name;
    const existing = mtsYdGetResource_(prefix);
    if (existing) {
      if (existing.type !== 'dir') throw new Error('На Диске путь папки занят файлом.');
      continue;
    }
    try { mtsYdRequest_('put', '/resources', {path: prefix}); }
    catch (e) {
      if (e.httpCode !== 409) throw e;
      const after = mtsYdGetResource_(prefix);
      if (!after || after.type !== 'dir') throw e;
    }
  }
}

function mtsYdArchiveContext_(c) {
  return c&&c.sh&&typeof c.sh.getName==='function'&&c.sh.getName()==='МТС Архив записей';
}
function mtsYdCommissionContext_(c){return c&&c.sh&&typeof c.sh.getName==='function'&&c.sh.getName()==='Комиссионные записи';}
function mtsYdContextFolder_(c) {
  if(mtsYdCommissionContext_(c))return mtsCommissionYdFolder_();
  return mtsYdArchiveContext_(c)?mtsArchiveYdConfig_().folder:mtsYdFolder_();
}
function mtsYdAssertContextPath_(c,path) {
  const folder=mtsYdContextFolder_(c);
  if(!String(path||'').startsWith(folder+'/')||
     String(path).slice(folder.length+1).split('/').some(x=>!x||x==='.'||x==='..')||
     /[?#\x00-\x1f]/.test(String(path)))
    throw Error('Существующий путь записи не совпадает с настроенной папкой Яндекс Диска.');
  return folder;
}
function mtsYdDestination_(c) {
  const id = c.get('ID записи');
  if (!/^\d+$/.test(id)) throw new Error('Отсутствует ID записи.');
  const title = (c.get('Дисциплина') || 'Запись')
    .replace(/[\\/:*?"<>|\x00-\x1F]/g, '_')
    .replace(/\s+/g, ' ').trim().replace(/[. ]+$/, '').slice(0, 90) || 'Запись';
  return mtsYdContextFolder_(c) + '/' + title + '_' + id + '.mp4';
}

function mtsYdSource_(c) {
  const conversionId = c.get('ID конвертации');
  if (!/^\d+$/.test(conversionId)) throw new Error('Сначала конвертируйте запись в MP4.');
  const status = c.get('Статус конвертации').toLowerCase();
  if (status !== 'completed') {
    const state = mtsRecRefresh_(c);
    if (state !== 'completed') throw new Error('MP4 ещё не готов: ' + state);
  }
  // Берём СВЕЖИЙ downloadUrl: ссылки МТС Линк могут быть временными.
  const info = mtsRoomsApi_('get', 'fileSystem/file/' + encodeURIComponent(conversionId));
  mtsRecRequireHttps_(info.downloadUrl);
  if (Number(info.size) > 0) c.set('Размер MP4, байт', Number(info.size));
  return info.downloadUrl;
}

function mtsYdSubmit_(c, quiet) {
  const dest = c.get('Яндекс: путь') || mtsYdDestination_(c);
  const folder=mtsYdAssertContextPath_(c,dest);
  let commissionSource='';
  if(mtsYdCommissionContext_(c)){
    const root=mtsYdGetResource_(mtsYdFolder_());
    if(!root||root.type!=='dir')throw Error('Настроенная основная папка Яндекса недоступна.');
    commissionSource=mtsYdSource_(c);
    if(!(Number(c.get('Размер MP4, байт'))>0))throw Error('МТС не подтвердил размер MP4.');
  }
  if(mtsYdArchiveContext_(c)){
    // Archive directory must already exist and be readable; never create a
    // new folder or fall back to the main folder. Verify exact source size.
    mtsArchiveYdCheck_();
    if(!(Number(c.get('Размер MP4, байт'))>0))mtsYdSource_(c);
    if(!(Number(c.get('Размер MP4, байт'))>0))throw Error('МТС не подтвердил размер MP4.');
  }else mtsYdEnsureFolder_(folder);
  c.set('Яндекс: путь', dest);
  const existing = mtsYdGetResource_(dest);
  if (existing) {
    mtsYdConfirmFile_(c, existing);
    if (!quiet) SpreadsheetApp.getUi().alert('Файл уже найден на Яндекс Диске. Новая загрузка не отправлялась.');
    return;
  }
  const sourceUrl = commissionSource||mtsYdSource_(c);
  c.set('Яндекс: статус', 'Запрос отправлен — проверить');
  c.set('Яндекс: ошибка', '');
  SpreadsheetApp.flush();
  let operation;
  try {
    operation = mtsYdRequest_('post', '/resources/upload', {
      path: dest, url: sourceUrl, disable_redirects: 'false'
    }, [201, 202]);
  } catch (e) {
    // Таймауты не позволяют узнать, принят ли запрос. Поэтому не сбрасываем статус.
    c.set('Яндекс: ошибка', String(e.message || e).slice(0, 400));
    throw e;
  }
  const href = String(operation.href || '');
  if (href) {
    if (!/^https:\/\/cloud-api\.yandex\.net\/v1\/disk\/operations\/[a-z0-9_-]+\/?$/i.test(href)) {
      throw new Error('API вернул неожиданный адрес операции. Статус сохранился: требуется проверка.');
    }
    c.set('Яндекс: операция', href);
    c.set('Яндекс: статус', 'В процессе');
  } else {
    // Иногда API отвечает 201 без операции; проверим существование позднее.
    c.set('Яндекс: статус', 'Запрос отправлен — проверить');
  }
  if(typeof mtsRecordingAuditEvent_==='function')
    mtsRecordingAuditEvent_('Загрузка Яндекс',c,'отправлено',
      'Запрос передачи MP4 принят Яндекс Диском');
  if (!quiet) SpreadsheetApp.getUi().alert('Передача MP4 запущена на стороне Яндекс Диска.\n' +
    'Позже выполните «Проверить загрузку».');
}

/**
 * Preserve only the allowlisted operation error fields. MTS file URLs are
 * temporary signed secrets, so never persist whole API objects or URLs.
 */
function mtsYdSafeFailureText_(value){
  return String(value==null?'':value).slice(0,1000)
    .replace(/https?:\/\/[^\s"'<>]+/gi,'[URL скрыт]')
    .replace(/\b(?:OAuth|Bearer)\s+[a-z0-9._~+\/-]+/gi,'[токен скрыт]')
    .replace(/\b(?:access_token|token|signature|sig|key|secret)\s*[:=]\s*[^\s;,&]+/gi,'[секрет скрыт]')
    .replace(/\b[a-f0-9]{64,}\b/gi,'[значение скрыто]')
    .replace(/[\r\n\t]+/g,' ').trim().slice(0,180);
}
function mtsYdOperationFailure_(result){
  const raw=result&&result.error;
  const object=raw&&typeof raw==='object'?raw:null;
  const code=object?(object.code||object.error||result.error_code):
    (typeof raw==='string'?raw:(result&&result.error_code));
  const message=object?(object.message||object.description||result.message):
    (result&&(result.message||result.error_description));
  const parts=[];
  const safeCode=mtsYdSafeFailureText_(code);
  const safeMessage=mtsYdSafeFailureText_(message);
  if(safeCode)parts.push('код: '+safeCode);
  if(safeMessage&&safeMessage!==safeCode)parts.push('сообщение: '+safeMessage);
  return {hasDetails:parts.length>0,
    text:'Операция Яндекс Диска завершилась с ошибкой (failed)'+
      (parts.length?'; '+parts.join('; '):
        '; API не сообщил код и причину. Возможна недоступность MP4-ссылки с серверов Яндекса.')
  };
}
/** Read-only HTTP HEAD probe; never downloads the MP4 and never saves its URL. */
function mtsYdProbeFailedSource_(c){
  if(c.get('Яндекс: статус')!=='Ошибка загрузки')return '';
  let detail='';
  try{
    const freshUrl=mtsYdSource_(c);
    const response=UrlFetchApp.fetch(freshUrl,{
      method:'head',followRedirects:true,muteHttpExceptions:true
    });
    const code=response.getResponseCode();
    detail='HEAD HTTP '+code+' для свежей ссылки MP4 из Google Apps Script'+
      (code===200||code===206?
        ' (ссылка доступна здесь, но это не гарантирует доступ с серверов Яндекса)':
        ' (HEAD может отличаться от GET; проверьте срок действия и доступность ссылки)');
  }catch(e){
    detail='не удалось проверить свежую ссылку MP4: '+
      mtsYdSafeFailureText_(e.message||e);
  }
  const prior=c.get('Яндекс: ошибка').split(' | Проверка источника:')[0];
  c.set('Яндекс: ошибка',(prior+' | Проверка источника: '+detail).slice(0,400));
  return detail;
}

function mtsYdCheck_(c) {
  const path = c.get('Яндекс: путь');
  if (!path) throw new Error('Нет пути Яндекс Диска для этой записи.');
  if(mtsYdArchiveContext_(c)||mtsYdCommissionContext_(c))mtsYdAssertContextPath_(c,path);
  const status = c.get('Яндекс: статус');
  if (status === 'Загружено') return status;
  const operation = c.get('Яндекс: операция');
  if (operation) {
    const id = /^https:\/\/cloud-api\.yandex\.net\/v1\/disk\/operations\/([a-z0-9_-]+)\/?$/i.exec(operation);
    if (!id) throw new Error('Неверный формат сохранённого ID операции Яндекс Диска.');
    const result = mtsYdRequest_('get', '/operations/' + id[1]);
    const state = String(result.status || '').toLowerCase();
    if (state === 'failed') {
      // An asynchronous operation may fail after the file already appeared.
      // Verify the remote file and exact MP4 size before claiming failure.
      const failure=mtsYdOperationFailure_(result);
      let note=failure.text;
      try{
        const existing=mtsYdGetResource_(path);
        if(existing){
          try{
            mtsYdConfirmFile_(c,existing);
            return 'Загружено';
          }catch(e){
            note+='; ресурс найден, но не подтверждён: '+
              mtsYdSafeFailureText_(e.message||e);
          }
        }
      }catch(e){
        note+='; проверка файла недоступна: '+mtsYdSafeFailureText_(e.message||e);
      }
      const previousStatus=status,previousError=c.get('Яндекс: ошибка');
      // Do not erase a previously collected manual source diagnosis with
      // a generic response that contains no Yandex error details.
      if(!failure.hasDetails&&previousStatus==='Ошибка загрузки'&&
          previousError&&!previousError.startsWith('Операция Яндекс Диска завершилась с ошибкой.'))
        note=previousError;
      c.set('Яндекс: статус', 'Ошибка загрузки');
      c.set('Яндекс: ошибка', note.slice(0,400));
      // Persist a bounded future retry only for a server-confirmed failure.
      // Broken retry metadata must never erase the observed Yandex failure.
      if(!mtsYdArchiveContext_(c)&&typeof mtsYdRetryFailed_==='function'){
        try{mtsYdRetryFailed_(c);}
        catch(e){Logger.log('Не удалось запланировать безопасный повтор Яндекса: '+
          mtsYdSafeFailureText_(e.message||e));}
      }
      if(typeof mtsRecordingAuditEvent_==='function'&&
          (previousStatus!=='Ошибка загрузки'||
           (failure.hasDetails&&previousError==='Операция Яндекс Диска завершилась с ошибкой.')))
        mtsRecordingAuditEvent_('Загрузка Яндекс',c,'ошибка',note);
      return 'Ошибка загрузки';
    }
    if (state === 'in-progress' || state === 'waiting') {
      c.set('Яндекс: статус', 'В процессе');
      return 'В процессе';
    }
    if (state !== 'success') throw new Error('Неизвестный статус операции: ' + state);
  }
  const file = mtsYdGetResource_(path);
  if (!file) return 'Файл ещё не найден; попробуйте позже';
  mtsYdConfirmFile_(c, file);
  return 'Загружено';
}

function mtsYdConfirmFile_(c, resource) {
  const wasUploaded=c.get('Яндекс: статус')==='Загружено';
  if (resource.type !== 'file') throw new Error('Вместо файла на Диске найден другой ресурс.');
  const actual = Number(resource.size);
  if (!Number.isFinite(actual) || actual <= 0) {
    throw new Error('Яндекс Диск ещё не подтвердил ненулевой размер файла.');
  }
  const expected = Number(c.get('Размер MP4, байт'));
  if(mtsYdCommissionContext_(c)&&!(expected>0))throw Error('Нет подтверждённого размера комиссионного MP4.');
  if (Number.isFinite(expected) && expected > 0 && actual !== expected) {
    throw new Error('Несовпадение размера MP4: МТС Линк ' + expected +
      ' байт, Яндекс Диск ' + actual + ' байт. Нужна ручная проверка.');
  }
  c.set('Яндекс: размер, байт', actual);
  c.set('Яндекс: статус', 'Загружено');
  c.set('Яндекс: открыть файл', mtsYdPrivateLink_(c.get('Яндекс: путь')));
  c.set('Яндекс: ошибка', '');
  if(!mtsYdArchiveContext_(c)&&typeof mtsYdRetryClear_==='function'){
    try{mtsYdRetryClear_(c);}
    catch(e){Logger.log('Не удалось очистить состояние повторов Яндекса: '+String(e.message||e));}
  }
  if(!wasUploaded&&typeof mtsRecordingAuditEvent_==='function')
    mtsRecordingAuditEvent_('Загрузка Яндекс',c,'подтверждено',
      'Файл найден на Яндекс Диске, размер проверен');
}
