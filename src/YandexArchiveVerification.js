/**
 * Read-only reconciliation of manually moved MP4 files against ONE target
 * folder. Verification uses basename + numeric MTS record ID + exact bytes,
 * never assumes that saved source paths already belong to the destination.
 *
 * Only Script Properties checkpoints and MTS Журнал are written.
 * No recording cells, file contents, permissions or upload jobs are changed.
 */
const MTS_YD_ARCHIVE_VERIFY=Object.freeze({
  stateKey:'MTS_YD_ARCHIVE_VERIFY_V2',
  reportKey:'MTS_YD_ARCHIVE_VERIFIED_V2',
  legacyKey:'MTS_YD_ARCHIVE_VERIFY_V1',
  handler:'mtsYdArchiveVerifyContinue',
  readChunk:100,
  maxMs:210000,
  marginMs:15000
});

function mtsYdArchiveVerifyFingerprint_(){
  // An opaque fingerprint detects a changed account/credential without
  // persisting OAuth secrets.
  const bytes=Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,mtsYdToken_());
  return bytes.slice(0,16).map(b=>((b+256)%256).toString(16).padStart(2,'0')).join('');
}
function mtsYdArchiveVerifySize_(raw){
  const cleaned=String(raw==null?'':raw).replace(/[\s\u00a0]/g,'');
  if(!/^\d+$/.test(cleaned))return null;
  const value=Number(cleaned);
  return Number.isSafeInteger(value)&&value>0?value:null;
}

/**
 * Resolve a target using the original *filename*, not the original folder.
 * Require an exact _<MTS record ID>.mp4 suffix: filename/size alone do not
 * establish record identity. No fuzzy matching or arbitrary folder walking.
 */
function mtsYdArchiveTarget_(get,folder){
  const recordId=String(get('ID записи')||'').trim();
  const oldPath=String(get('Яндекс: путь')||'').trim();
  if(!/^\d+$/.test(recordId))return {kind:'invalid',detail:'Нет числового ID записи'};
  if(!/^disk:\/[^?#\x00-\x1f]+$/.test(oldPath)||oldPath.includes('//'))
    return {kind:'invalid',detail:'Нет корректного исходного пути файла'};
  const filename=oldPath.slice(oldPath.lastIndexOf('/')+1);
  if(!filename||filename==='.'||filename==='..'||
     !filename.toLowerCase().endsWith('_'+recordId+'.mp4'))
    return {kind:'invalid',detail:'Имя MP4 не заканчивается на _'+recordId+
      '.mp4; автоматическое сопоставление запрещено'};
  const path=folder+'/'+filename;
  if(path.length>1024)return {kind:'invalid',detail:'Слишком длинный путь файла'};
  return {kind:'candidate',oldPath,path,recordId,filename};
}
function mtsYdArchiveVerifyOne_(get,folder){
  if(get('Яндекс: статус')!=='Загружено')
    return {kind:'skipped',detail:'Загрузка не подтверждена или ещё выполняется'};
  const target=mtsYdArchiveTarget_(get,folder);
  if(target.kind!=='candidate')return target;
  // Trust the independent MTS MP4 size first; historic Yandex size is fallback.
  const expected=mtsYdArchiveVerifySize_(get('Размер MP4, байт'))||
    mtsYdArchiveVerifySize_(get('Яндекс: размер, байт'));
  if(!expected)return {kind:'invalid',detail:'Нет подтверждённого размера MP4'};
  let file;
  try{file=mtsYdGetResource_(target.path);}
  catch(e){
    const httpCode=Number(e&&e.httpCode)||0;
    return {...target,kind:'error',httpCode,
      detail:'Яндекс API недоступен'+(httpCode?' (HTTP '+httpCode+')':'')};
  }
  if(!file)return {...target,kind:'missing',detail:'В новой папке отсутствует '+target.filename};
  if(file.type!=='file')
    return {...target,kind:'mismatch',detail:'По ожидаемому пути находится не файл'};
  const actual=mtsYdArchiveVerifySize_(file.size);
  if(!actual)return {...target,kind:'mismatch',detail:'Размер файла на Диске отсутствует или равен нулю'};
  if(actual!==expected)return {...target,kind:'mismatch',
    detail:'Размер не совпадает: ожидается '+expected+', найден '+actual+' байт'};
  return {...target,kind:'verified',detail:'Файл и размер '+actual+' байт подтверждены',
    bytes:actual};
}
function mtsYdArchiveVerifyFolder_(){
  mtsYdRequest_('get','/'); // Validate OAuth; no mutation.
  const folder=mtsYdFolder_();
  const resource=mtsYdGetResource_(folder);
  if(!resource||resource.type!=='dir')
    throw Error('Папка '+folder+' не найдена через Яндекс API под текущим токеном. '+
      'Проверьте точный путь и доступ к общей папке; запись не изменена.');
  return folder;
}
function mtsYdArchiveVerifyAudit_(state,status,message,recordId){
  if(typeof mtsAuditWrite_!=='function')return false;
  try{return !!mtsAuditWrite_(new Date(),state.runId,'архив Яндекс',status,
      String(message||'').slice(0,650),'Проверка архива Яндекс',
      recordId||'','','миграция Яндекс Диска');}
  catch(e){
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
  const raw=PropertiesService.getScriptProperties().getProperty(MTS_YD_ARCHIVE_VERIFY.stateKey);
  if(!raw)return null;
  let state;
  try{state=JSON.parse(raw);}
  catch(_){throw Error('Повреждён курсор сверки архива, нужен ручной разбор.');}
  if(!state||state.version!==2||!Number.isSafeInteger(state.next)||state.next<2||
     !Number.isSafeInteger(state.lastRow)||state.lastRow<1||
     !state.runId||typeof state.folder!=='string'||
     typeof state.fingerprint!=='string'||!state.totals)
    throw Error('Некорректный курсор сверки архива; продолжение остановлено.');
  return state;
}
function mtsYdArchiveVerifyTotals_(){
  return {scanned:0,uploaded:0,verified:0,missing:0,mismatch:0,
    invalid:0,error:0,skipped:0};
}
function mtsYdArchiveVerifySummary_(state){
  const t=state.totals,total=Math.max(0,state.lastRow-1);
  return 'Пройдено строк: '+t.scanned+' из '+total+
    '; помечены загруженными: '+t.uploaded+
    '; подтверждено в целевой папке: '+t.verified+
    '; отсутствует: '+t.missing+
    '; размер/тип не совпадает: '+t.mismatch+
    '; некорректные данные: '+t.invalid+
    '; ошибки API: '+t.error+
    '; незавершённые/другие статусы: '+t.skipped;
}
function mtsYdArchiveVerifyRead_(sh,col,row,end){
  const width=sh.getLastColumn(),values=
    sh.getRange(row,1,end-row+1,width).getDisplayValues();
  const fields=['ID записи','Яндекс: статус','Яндекс: путь',
    'Размер MP4, байт','Яндекс: размер, байт'];
  for(const field of fields)
    if(!col[mtsRoomsNormalize_(field)])throw Error('Нет столбца «'+field+'»');
  return values;
}
function mtsYdArchiveVerifyRun_(continued){
  const props=PropertiesService.getScriptProperties();
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(20000))throw Error('Сверка архива: выполняется другая операция.');
  let state=null;
  try{
    if(continued)mtsYdArchiveVerifyRemoveTrigger_();
    state=mtsYdArchiveVerifyState_();
    if(!state)return {skipped:true};
    if(state.folder!==mtsYdFolder_()||
       state.fingerprint!==mtsYdArchiveVerifyFingerprint_())
      throw Error('Токен или папка изменились во время сверки. Запустите проверку заново.');
    mtsYdArchiveVerifyFolder_();
    const sh=mtsRecSheet_(),col=mtsRecColumns_(sh),stop=Date.now()+
      MTS_YD_ARCHIVE_VERIFY.maxMs;
    let blocked=false,processed=0;
    while(state.next<=state.lastRow&&state.next<=sh.getLastRow()&&
          Date.now()<stop-MTS_YD_ARCHIVE_VERIFY.marginMs&&!blocked){
      const end=Math.min(state.lastRow,sh.getLastRow(),
        state.next+MTS_YD_ARCHIVE_VERIFY.readChunk-1);
      const values=mtsYdArchiveVerifyRead_(sh,col,state.next,end);
      for(const valuesRow of values){
        if(Date.now()>=stop-MTS_YD_ARCHIVE_VERIFY.marginMs)break;
        const row=state.next,record=valuesRow;
        const get=name=>String(record[col[mtsRoomsNormalize_(name)]-1]||'').trim();
        const result=mtsYdArchiveVerifyOne_(get,state.folder),id=get('ID записи');
        if(result.kind==='error'&&[401,403,429].includes(result.httpCode)){
          blocked=true;
          mtsYdArchiveVerifyAudit_(state,'ошибка','Строка '+row+': '+result.detail,id);
          break;
        }
        state.totals.scanned++;
        if(result.kind!=='skipped')state.totals.uploaded++;
        if(!Object.hasOwn(state.totals,result.kind))
          throw Error('Неожиданный результат проверки: '+result.kind);
        state.totals[result.kind]++;
        if(!['verified','skipped'].includes(result.kind)){
          const message='Строка '+row+'; ID '+(id||'нет')+'; '+result.detail;
          if(state.examples.length<12)state.examples.push(message.slice(0,220));
          mtsYdArchiveVerifyAudit_(state,'требует проверки',message,id);
        }
        state.next++;processed++;
        props.setProperty(MTS_YD_ARCHIVE_VERIFY.stateKey,JSON.stringify(state));
      }
    }
    // Rows deleted during a scan are not silently counted as verified.
    if(state.next>sh.getLastRow()&&state.next<=state.lastRow){
      throw Error('Во время сверки основной лист сократился. '+
        'Запустите новую проверку; незаписанные строки не считаются проверенными.');
    }
    const complete=state.next>state.lastRow;
    const status=blocked?'ошибка':complete?'завершено':'продолжение';
    const summary=mtsYdArchiveVerifySummary_(state)+
      (blocked?'; остановлено из-за API; повторите команду':
        complete?'; сверка всего листа завершена':
          '; следующий запуск продолжит со строки '+state.next);
    mtsYdArchiveVerifyAudit_(state,status,summary);
    if(complete){
      // Small durable approval marker, not a potentially oversized list of rows.
      // The APPLY worker independently revalidates every file before writing.
      const marker={version:2,runId:state.runId,folder:state.folder,
        fingerprint:state.fingerprint,lastRow:state.lastRow,
        totals:state.totals,finishedAt:new Date().toISOString()};
      props.setProperty(MTS_YD_ARCHIVE_VERIFY.reportKey,JSON.stringify(marker));
      props.deleteProperty(MTS_YD_ARCHIVE_VERIFY.stateKey);
      mtsYdArchiveVerifyRemoveTrigger_();
    }else if(!blocked){
      try{mtsYdArchiveVerifySchedule_();}
      catch(e){
        mtsYdArchiveVerifyAudit_(state,'ошибка','Невозможно создать продолжение: '+String(e.message||e));
        throw e;
      }
    }
    if(!continued){
      SpreadsheetApp.getUi().alert('Сверка файлов в настроенной папке',
        summary+'\n'+(state.examples.length?
          'Требуют внимания:\n'+state.examples.slice(0,8).join('\n')+'\n':'')+
        (complete?'Сверка завершена. Путь в таблице НЕ изменён. '+
          'После проверки итогов можно отдельно применить подтверждённые пути.':
          blocked?'Исправьте ошибку доступа и повторите команду.':
            'Продолжение запланировано автоматически. Итоги будут в «МТС Журнал».'),
        SpreadsheetApp.getUi().ButtonSet.OK);
    }
    return {complete,blocked,processed,next:state.next,totals:state.totals};
  }catch(e){
    if(state)mtsYdArchiveVerifyAudit_(state,'ошибка',
      'Сверка остановлена: '+String(e.message||e).slice(0,260));
    if(continued)throw e;
    SpreadsheetApp.getUi().alert('Сверка не выполнена: '+String(e.message||e).slice(0,300));
    return {error:true};
  }finally{lock.releaseLock();}
}
function mtsYdArchiveVerifyFromMenu(){
  const ui=SpreadsheetApp.getUi(),props=PropertiesService.getScriptProperties();
  // A fresh audit would invalidate the approval token of an active apply job.
  if(props.getProperty('MTS_YD_ARCHIVE_APPLY_V1')){
    ui.alert('Применение путей архива ещё выполняется. '+
      'Дождитесь завершения в «МТС Журнал», затем запускайте новую сверку.');
    return {error:true};
  }
  const existing=mtsYdArchiveVerifyState_(),sh=mtsRecSheet_(),lastRow=sh.getLastRow();
  if(!existing&&lastRow<2){ui.alert('На листе «МТС Записи» нет строк.');return;}
  const folder=mtsYdFolder_(),fingerprint=mtsYdArchiveVerifyFingerprint_();
  const reset=!!existing&&(existing.folder!==folder||existing.fingerprint!==fingerprint);
  const question=reset?
    'Настройки Диска изменились. Сбросить только курсор старой сверки и начать сначала?':
    existing?'Продолжить сверку с строки '+existing.next+'?':
      'Проверить все записи со статусом «Загружено» в папке '+folder+
      ' по имени MP4, ID и размеру?';
  if(ui.alert('Сверка целевой папки (только чтение)',
     question+'\nИсходные пути могут отличаться от текущей папки — это нормально.'+
     '\nНикакие записи, статусы, ссылки и файлы не изменяются.'+
     '\nОбрабатывается ВЕСЬ лист с автоматическим продолжением по времени.',
     ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
  if(!existing||reset){
    const lock=LockService.getScriptLock();
    if(!lock.tryLock(20000))throw Error('Сверка архива уже выполняется.');
    try{
      mtsYdArchiveVerifyRemoveTrigger_();
      const state={version:2,runId:'archive-'+Utilities.getUuid(),
        next:2,lastRow,folder,fingerprint,startedAt:new Date().toISOString(),
        totals:mtsYdArchiveVerifyTotals_(),examples:[]};
      props.deleteProperty(MTS_YD_ARCHIVE_VERIFY.reportKey);
      props.deleteProperty(MTS_YD_ARCHIVE_VERIFY.legacyKey);
      props.setProperty(MTS_YD_ARCHIVE_VERIFY.stateKey,JSON.stringify(state));
    }finally{lock.releaseLock();}
  }
  return mtsYdArchiveVerifyRun_(false);
}
function mtsYdArchiveVerifyContinue(){return mtsYdArchiveVerifyRun_(true);}
