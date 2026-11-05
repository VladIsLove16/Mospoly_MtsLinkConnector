/**
 * Read-only Yandex archive inventory after switching Yandex Disk accounts.
 * Scans MTS Записи in bounded batches; never writes to the recording sheet,
 * creates an upload, changes sharing, or alters any existing operation state.
 * Only the dedicated Script Properties cursor and MTS Журнал are written.
 */
const MTS_YD_ARCHIVE_VERIFY=Object.freeze({
  stateKey:'MTS_YD_ARCHIVE_VERIFY_V1',
  handler:'mtsYdArchiveVerifyContinue',
  batch:25,
  maxMs:145000
});

function mtsYdArchiveVerifyFingerprint_(){
  // Persist an opaque account-credential fingerprint, never the OAuth secret.
  const bytes=Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,mtsYdToken_());
  return bytes.slice(0,16).map(b=>((b+256)%256).toString(16).padStart(2,'0')).join('');
}

function mtsYdArchiveVerifySize_(raw){
  const cleaned=String(raw==null?'':raw).replace(/[\s\u00a0]/g,'');
  if(!/^\d+$/.test(cleaned))return null;
  const value=Number(cleaned);
  return Number.isSafeInteger(value)&&value>0?value:null;
}

function mtsYdArchiveVerifyOne_(get,folder){
  const status=get('Яндекс: статус');
  if(status!=='Загружено')return {kind:'skipped',detail:'Ещё не помечено загруженным'};
  const path=String(get('Яндекс: путь')||'').trim();
  if(!path)return {kind:'invalid',detail:'Нет сохранённого пути файла'};
  if(!path.startsWith(folder+'/'))
    return {kind:'outside',detail:'Сохранённый путь не входит в настроенную папку нового Диска'};
  // Never infer success from status alone; require an independent size source.
  const original=get('Размер MP4, байт'),stored=get('Яндекс: размер, байт');
  const expected=mtsYdArchiveVerifySize_(original||stored);
  if(!expected)return {kind:'invalid',detail:'Нет корректного положительного размера MP4 в таблице'};
  let file;
  try{file=mtsYdGetResource_(path);}
  catch(e){
    const httpCode=Number(e&&e.httpCode)||0;
    return {kind:'error',httpCode,
      detail:'Не удалось запросить файл на новом Диске'+
        (httpCode?' (HTTP '+httpCode+')':'')};
  }
  if(!file)return {kind:'missing',detail:'Файл отсутствует на новом Диске'};
  if(file.type!=='file')
    return {kind:'mismatch',detail:'По сохранённому пути найден не файл MP4'};
  const actual=mtsYdArchiveVerifySize_(file.size);
  if(!actual)
    return {kind:'mismatch',detail:'Яндекс вернул нулевой или некорректный размер файла'};
  if(actual!==expected)
    return {kind:'mismatch',detail:'Размер отличается: ожидалось '+expected+
      ' байт, на Диске '+actual+' байт'};
  return {kind:'verified',detail:'Размер '+actual+' байт совпадает'+
    (!original?' (с ранее сохранённым размером Яндекса)':'')};
}

function mtsYdArchiveVerifyAudit_(state,status,message,recordId){
  if(typeof mtsAuditWrite_!=='function')return false;
  try{
    return mtsAuditWrite_(new Date(),state.runId,'архив Яндекс',status,
      String(message||'').slice(0,650),'Проверка архива Яндекс',
      recordId||'','','миграция Яндекс Диска');
  }catch(e){
    Logger.log('Не удалось записать сверку архива в журнал: '+String(e.message||e));
    return false;
  }
}
function mtsYdArchiveVerifyRemoveTrigger_(){
  for(const t of ScriptApp.getProjectTriggers())
    if(t.getHandlerFunction()===MTS_YD_ARCHIVE_VERIFY.handler)
      ScriptApp.deleteTrigger(t);
}
function mtsYdArchiveVerifySchedule_(){
  if(ScriptApp.getProjectTriggers().some(t=>
    t.getHandlerFunction()===MTS_YD_ARCHIVE_VERIFY.handler))return;
  ScriptApp.newTrigger(MTS_YD_ARCHIVE_VERIFY.handler).timeBased().after(60000).create();
}
function mtsYdArchiveVerifyState_(){
  const raw=PropertiesService.getScriptProperties()
    .getProperty(MTS_YD_ARCHIVE_VERIFY.stateKey);
  if(!raw)return null;
  let state;
  try{state=JSON.parse(raw);}catch(_){throw Error('Повреждён курсор сверки архива; требуется ручная проверка.');}
  if(!state||!Number.isSafeInteger(state.next)||state.next<2||
      !Number.isSafeInteger(state.lastRow)||state.lastRow<1||
      !state.runId||typeof state.folder!=='string'||
      typeof state.fingerprint!=='string'||!state.totals)
    throw Error('Некорректный курсор сверки архива; автоматическая проверка остановлена.');
  return state;
}
function mtsYdArchiveVerifyTotals_(){
  return {scanned:0,uploaded:0,verified:0,missing:0,mismatch:0,
    invalid:0,outside:0,error:0,skipped:0};
}
function mtsYdArchiveVerifySummary_(state){
  const t=state.totals;
  return 'Строк проверено: '+t.scanned+
    '; помечены загруженными: '+t.uploaded+
    '; подтверждено на новом Диске: '+t.verified+
    '; отсутствует: '+t.missing+
    '; размер/тип не совпадает: '+t.mismatch+
    '; недостоверные поля: '+t.invalid+
    '; другой путь: '+t.outside+
    '; ошибок API: '+t.error+
    '; остальные статусы: '+t.skipped;
}

/** Run once for manual start or once per dedicated continuation trigger. */
function mtsYdArchiveVerifyRun_(continued){
  const props=PropertiesService.getScriptProperties();
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(20000))throw Error('Проверка архива: другой запуск уже выполняется.');
  let state=null;
  try{
    if(continued)mtsYdArchiveVerifyRemoveTrigger_();
    state=mtsYdArchiveVerifyState_();
    if(!state){if(continued)return {skipped:true};throw Error('Нет начатой проверки архива.');}
    if(state.folder!==mtsYdFolder_()||
       state.fingerprint!==mtsYdArchiveVerifyFingerprint_())
      throw Error('Изменился Яндекс-токен или папка с начала сверки. Продолжение заблокировано.');
    const sh=mtsRecSheet_(),col=mtsRecColumns_(sh),width=sh.getLastColumn();
    const fields=['ID записи','Яндекс: статус','Яндекс: путь',
      'Размер MP4, байт','Яндекс: размер, байт'];
    for(const field of fields)
      if(!col[mtsRoomsNormalize_(field)])
        throw Error('В «МТС Записи» нет столбца «'+field+'».');
    // GET "/" only: validate that the new OAuth account is accessible.
    mtsYdRequest_('get','/');
    const stop=Date.now()+MTS_YD_ARCHIVE_VERIFY.maxMs;
    const limit=Math.min(state.lastRow,state.next+MTS_YD_ARCHIVE_VERIFY.batch-1);
    const values=state.next<=limit?
      sh.getRange(state.next,1,limit-state.next+1,width).getDisplayValues():[];
    let blocked=false;
    for(let i=0;i<values.length&&Date.now()<stop;i++){
      const row=state.next,record=values[i];
      const get=name=>String(record[col[mtsRoomsNormalize_(name)]-1]||'').trim();
      const result=mtsYdArchiveVerifyOne_(get,state.folder);
      const id=get('ID записи');
      if(result.kind==='error'&&[401,403,429].includes(result.httpCode)){
        blocked=true;
        mtsYdArchiveVerifyAudit_(state,'ошибка',
          'Строка '+row+'; чтение архива остановлено: '+result.detail,id);
        break; // Do not repeatedly hit Yandex with a broken OAuth/rate limit.
      }
      const t=state.totals;
      t.scanned++;
      if(result.kind!=='skipped')t.uploaded++;
      t[result.kind]++;
      if(!['skipped','verified'].includes(result.kind)){
        const message='Строка '+row+'; ID записи '+(id||'не указан')+
          '; '+result.detail;
        if(state.examples.length<12)state.examples.push(message.slice(0,210));
        mtsYdArchiveVerifyAudit_(state,'требует проверки',message,id);
      }
      state.next++;
      // Save cursor after each checked row, without changing MTS Записи.
      props.setProperty(MTS_YD_ARCHIVE_VERIFY.stateKey,JSON.stringify(state));
    }
    const complete=state.next>state.lastRow;
    const status=blocked?'ошибка':complete?'завершено':'продолжение';
    const summary=mtsYdArchiveVerifySummary_(state)+
      (blocked?'; остановлено из-за API; повторите команду после исправления доступа':
        complete?'; сверка завершена':
          '; продолжение с строки '+state.next);
    mtsYdArchiveVerifyAudit_(state,status,summary);
    if(complete){
      props.deleteProperty(MTS_YD_ARCHIVE_VERIFY.stateKey);
      mtsYdArchiveVerifyRemoveTrigger_();
    }else if(!blocked){
      try{mtsYdArchiveVerifySchedule_();}
      catch(e){
        mtsYdArchiveVerifyAudit_(state,'ошибка',
          'Не удалось запланировать продолжение: '+String(e.message||e).slice(0,140));
        throw e;
      }
    }
    if(!continued){
      SpreadsheetApp.getUi().alert('Сверка архива Яндекс Диска',
        summary+'\n'+(state.examples.length?
          'Проблемные строки:\n'+state.examples.slice(0,8).join('\n')+'\n':'')+
        (complete?'Готово.':blocked?
          'Продолжение не запущено; устраните ошибку доступа и повторите команду.':
          'Продолжение запланировано автоматически. Итоги будут в «МТС Журнал».'),
        SpreadsheetApp.getUi().ButtonSet.OK);
    }
    return {complete,blocked,next:state.next,totals:state.totals};
  }catch(e){
    if(state)mtsYdArchiveVerifyAudit_(state,'ошибка',
      'Сверка архива прервана: '+String(e.message||e).slice(0,200));
    if(!continued){
      SpreadsheetApp.getUi().alert('Сверка архива не выполнена: '+
        String(e.message||e).slice(0,220));
      return {error:true};
    }
    throw e;
  }finally{lock.releaseLock();}
}
/**
 * Selects all rows whose Yandex status was marked uploaded. The check is a
 * read-only independent audit, not the regular status reconciling command.
 */
function mtsYdArchiveVerifyFromMenu(){
  const ui=SpreadsheetApp.getUi();
  const props=PropertiesService.getScriptProperties();
  const existing=mtsYdArchiveVerifyState_();
  const sh=mtsRecSheet_();
  const lastRow=sh.getLastRow();
  if(!existing&&lastRow<2){ui.alert('В «МТС Записи» нет строк для проверки.');return;}
  const folder=mtsYdFolder_(),fingerprint=mtsYdArchiveVerifyFingerprint_();
  const reset=!!existing&&(existing.folder!==folder||
    existing.fingerprint!==fingerprint);
  const question=reset?
    'Аккаунт или папка Яндекс Диска изменились после начала прошлой проверки. '+
    'Сбросить ТОЛЬКО курсор сверки и проверить новый Диск с первой строки?':
    existing?
      'Продолжить сверку с строки '+existing.next+'? Прогресс предыдущих порций сохранён.':
      'Проверить сохранённые файлы на текущем Яндекс Диске (папка '+folder+
      ') по всем строкам «МТС Записи»?';
  if(ui.alert('Сверка архива (только чтение)',
    question+'\nПроверяются наличие, тип и точный размер MP4. '+
    'Скрипт НЕ изменяет строки, статусы, ссылки или файлы; '+
    'НЕ запускает новые загрузки и НЕ публикует записи. '+
    'При большом архиве продолжение будет выполняться автоматически.',
    ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
  // Write/update only the dedicated verification cursor. Existing recording
  // fields and Yandex file operations are never changed.
  if(!existing||reset){
    const lock=LockService.getScriptLock();
    if(!lock.tryLock(20000))throw Error('Сверка архива уже запущена.');
    try{
      mtsYdArchiveVerifyRemoveTrigger_();
      const state={runId:'archive-'+Utilities.getUuid(),next:2,lastRow,
        folder,fingerprint,
        startedAt:new Date().toISOString(),totals:mtsYdArchiveVerifyTotals_(),examples:[]};
      props.setProperty(MTS_YD_ARCHIVE_VERIFY.stateKey,JSON.stringify(state));
    }finally{lock.releaseLock();}
  }
  return mtsYdArchiveVerifyRun_(false);
}
function mtsYdArchiveVerifyContinue(){return mtsYdArchiveVerifyRun_(true);}
