/**
 * Explicit, audited phase 2 of a manual Yandex folder migration.
 * Applies ONLY newly and independently confirmed paths after a completed
 * read-only verification. No file copy, upload, publish or delete.
 *
 * For every changed cell the original path is journaled BEFORE mutation.
 * Active operations and public links are never silently repointed.
 */
const MTS_YD_ARCHIVE_APPLY=Object.freeze({
  key:'MTS_YD_ARCHIVE_APPLY_V1',
  handler:'mtsYdArchiveApplyContinue',
  readChunk:100,
  maxMs:210000,
  marginMs:15000
});
function mtsYdArchiveApplyAudit_(state,status,message,recordId){
  if(typeof mtsAuditWrite_!=='function')return false;
  try{return !!mtsAuditWrite_(new Date(),state.runId,'миграция Яндекс',status,
    String(message||'').slice(0,650),'Миграция архива Яндекс',
    recordId||'','','перенос папки Яндекс');}
  catch(e){
    Logger.log('Журнал миграции недоступен: '+String(e.message||e));
    return false;
  }
}
function mtsYdArchiveApplyClearTrigger_(){
  for(const t of ScriptApp.getProjectTriggers())
    if(t.getHandlerFunction()===MTS_YD_ARCHIVE_APPLY.handler)
      ScriptApp.deleteTrigger(t);
}
function mtsYdArchiveApplySchedule_(){
  if(ScriptApp.getProjectTriggers().some(t=>
    t.getHandlerFunction()===MTS_YD_ARCHIVE_APPLY.handler))return;
  ScriptApp.newTrigger(MTS_YD_ARCHIVE_APPLY.handler)
    .timeBased().after(60000).create();
}
function mtsYdArchiveApplyState_(){
  const raw=PropertiesService.getScriptProperties().getProperty(MTS_YD_ARCHIVE_APPLY.key);
  if(!raw)return null;
  let state;
  try{state=JSON.parse(raw);}catch(_){throw Error('Повреждён курсор применения путей.');}
  if(!state||state.version!==1||!Number.isSafeInteger(state.next)||state.next<2||
     !Number.isSafeInteger(state.lastRow)||state.lastRow<1||
     !state.runId||!state.verificationRunId||!state.folder||
     !state.fingerprint||!state.totals)
    throw Error('Некорректный курсор применения путей.');
  return state;
}
function mtsYdArchiveApplyReport_(){
  const raw=PropertiesService.getScriptProperties()
    .getProperty(MTS_YD_ARCHIVE_VERIFY.reportKey);
  if(!raw)return null;
  let report;
  try{report=JSON.parse(raw);}catch(_){throw Error('Повреждён результат сверки архива.');}
  if(!report||report.version!==2||!report.runId||!report.folder||
     !report.fingerprint||!report.finishedAt||
     !Number.isSafeInteger(report.lastRow)||!report.totals)
    throw Error('Недостоверный результат сверки. Запустите её заново.');
  return report;
}
function mtsYdArchiveApplyPreflight_(){
  const props=PropertiesService.getScriptProperties();
  for(const key of ['MTS_AUTO_ENABLED','MTS_RECORD_SCHEDULE_ENABLED',
    'MTS_CYCLE_SCHEDULE_ENABLED']){
    if(props.getProperty(key)==='true')
      throw Error('Перед изменением путей отключите автоматизацию через меню. '+
        'Активное свойство: '+key);
  }
  const continuation=ScriptApp.getProjectTriggers().some(t=>
    t.getHandlerFunction()==='mtsCycleContinue');
  if(continuation)
    throw Error('Есть активное продолжение полного цикла. '+
      'Приостановите продолжения перед изменением путей.');
  let lease=null;
  try{lease=JSON.parse(props.getProperty('MTS_CYCLE_LEASE_V1')||'null');}catch(_){}
  if(lease&&Number(lease.until)>Date.now())
    throw Error('Полный цикл ещё выполняется. Применение путей запрещено.');
  if(mtsYdArchiveVerifyState_())
    throw Error('Сверка архива ещё выполняется. Сначала дождитесь её завершения.');
  const report=mtsYdArchiveApplyReport_();
  if(!report)throw Error('Сначала запустите «Сверить файлы в настроенной папке».');
  if(report.folder!==mtsYdFolder_()||
     report.fingerprint!==mtsYdArchiveVerifyFingerprint_())
    throw Error('Токен или папка изменились после сверки. Сверьте архив заново.');
  return report;
}
function mtsYdArchiveApplyTotals_(){
  return {scanned:0,applied:0,unchanged:0,skipped:0,public:0,
    missing:0,mismatch:0,invalid:0,error:0};
}
function mtsYdArchiveApplySummary_(state){
  const t=state.totals,total=Math.max(0,state.lastRow-1);
  return 'Пройдено строк: '+t.scanned+' из '+total+
    '; пути обновлены: '+t.applied+
    '; путь уже правильный: '+t.unchanged+
    '; незавершённые загрузки/другие статусы: '+t.skipped+
    '; публичные ссылки (без изменения): '+t.public+
    '; отсутствуют: '+t.missing+
    '; размер/тип отличается: '+t.mismatch+
    '; неполные данные: '+t.invalid+
    '; ошибки: '+t.error;
}

/**
 * A single row can be applied only after an independent current API
 * verification. Return a kind; never mutate existing public sharing.
 */
function mtsYdArchiveApplyOne_(sh,col,row,record,folder,state){
  const get=name=>{
    const idx=col[mtsRoomsNormalize_(name)];
    return idx?String(record[idx-1]||'').trim():'';
  };
  const id=get('ID записи');
  const r=mtsYdArchiveVerifyOne_(get,folder);
  if(r.kind!=='verified')return {kind:r.kind,detail:r.detail,id,httpCode:r.httpCode||0};
  if(get('Яндекс: ссылка'))
    return {kind:'public',id,
      detail:'Есть публичная ссылка старого ресурса; требуется отдельная проверка'};
  const pathCol=col[mtsRoomsNormalize_('Яндекс: путь')];
  const privateCol=col[mtsRoomsNormalize_('Яндекс: открыть файл')];
  const privateLink=typeof mtsYdPrivateLink_==='function'?mtsYdPrivateLink_(r.path):'';
  const needsPath=r.oldPath!==r.path;
  const needsPrivate=!!privateCol&&!!privateLink&&
    get('Яндекс: открыть файл')!==privateLink;
  if(!needsPath&&!needsPrivate)
    return {kind:'unchanged',id,detail:'Путь и внутренняя ссылка уже актуальны'};
  const actual=sh.getRange(row,pathCol).getDisplayValue().trim();
  if(actual!==r.oldPath)
    return {kind:'invalid',id,detail:'Путь строки изменён после чтения; пропущено'};
  const message='Строка '+row+'; ID '+id+
    '; старый путь: '+r.oldPath+'; новый путь: '+r.path+
    '; размер MP4: '+r.bytes+' байт';
  // The entire old path MUST survive in the audit; refuse truncated backups.
  if(message.length>620)
    return {kind:'invalid',id,detail:'Пути слишком длинные для журнала; ничего не менялось'};
  if(!mtsYdArchiveApplyAudit_(state,'подготовлено',message,id))
    return {kind:'error',id,detail:'Не удалось сохранить старый путь в журнал; запись не изменена'};
  if(needsPath)sh.getRange(row,pathCol).setValue(r.path);
  // Internal authenticated link; never generate or replace a public URL.
  // Also repair a stale private link left by an interrupted previous write.
  if(needsPrivate)sh.getRange(row,privateCol).setValue(privateLink);
  mtsYdArchiveApplyAudit_(state,'применено',message,id);
  return {kind:'applied',id,detail:'Новый путь подтверждён'};
}
function mtsYdArchiveApplyRun_(continued){
  const props=PropertiesService.getScriptProperties(),lock=LockService.getScriptLock();
  if(!lock.tryLock(20000))throw Error('Миграция: другая операция выполняется.');
  let state=null;
  try{
    if(continued)mtsYdArchiveApplyClearTrigger_();
    state=mtsYdArchiveApplyState_();
    if(!state)return {skipped:true};
    const report=mtsYdArchiveApplyPreflight_();
    if(report.runId!==state.verificationRunId||
       report.folder!==state.folder||report.fingerprint!==state.fingerprint)
      throw Error('Результат сверки изменился. Начните новое применение после проверки.');
    mtsYdArchiveVerifyFolder_();
    const sh=mtsRecSheet_(),col=mtsRecColumns_(sh),stop=Date.now()+
      MTS_YD_ARCHIVE_APPLY.maxMs;
    for(const name of ['ID записи','Яндекс: статус','Яндекс: путь',
      'Размер MP4, байт','Яндекс: размер, байт'])
      if(!col[mtsRoomsNormalize_(name)])throw Error('В листе отсутствует «'+name+'»');
    let processed=0,blocked=false;
    while(state.next<=state.lastRow&&Date.now()<stop-MTS_YD_ARCHIVE_APPLY.marginMs&&
      !blocked){
      if(state.next>sh.getLastRow())
        throw Error('Строки таблицы удалены во время миграции; нужны новая сверка и применение.');
      const end=Math.min(sh.getLastRow(),state.lastRow,
        state.next+MTS_YD_ARCHIVE_APPLY.readChunk-1);
      const data=sh.getRange(state.next,1,end-state.next+1,sh.getLastColumn())
        .getDisplayValues();
      for(const record of data){
        if(Date.now()>=stop-MTS_YD_ARCHIVE_APPLY.marginMs)break;
        const row=state.next;
        let result;
        try{result=mtsYdArchiveApplyOne_(sh,col,row,record,state.folder,state);}
        catch(e){result={kind:'error',
          detail:'Ошибка применения строки; проверьте таблицу и журнал: '+
            String(e.message||e).slice(0,140)};}
        if(result.kind==='error'&&[401,403,429].includes(result.httpCode)){
          blocked=true;
          mtsYdArchiveApplyAudit_(state,'ошибка',
            'Строка '+row+': '+result.detail,result.id);
          break;
        }
        const kind=Object.hasOwn(state.totals,result.kind)?result.kind:'error';
        state.totals[kind]++;state.totals.scanned++;state.next++;processed++;
        if(!['applied','unchanged','skipped'].includes(kind)){
          const note='Строка '+row+'; ID '+(result.id||'нет')+'; '+result.detail;
          if(state.examples.length<10)state.examples.push(note.slice(0,230));
          mtsYdArchiveApplyAudit_(state,'требует проверки',note,result.id);
        }
        props.setProperty(MTS_YD_ARCHIVE_APPLY.key,JSON.stringify(state));
      }
    }
    const complete=state.next>state.lastRow;
    const summary=mtsYdArchiveApplySummary_(state)+
      (complete?'; готово':blocked?'; ошибка доступа, повторите команду':
        '; продолжение запланировано со строки '+state.next);
    mtsYdArchiveApplyAudit_(state,complete?'завершено':
      blocked?'ошибка':'продолжение',summary);
    if(complete){
      props.deleteProperty(MTS_YD_ARCHIVE_APPLY.key);
      mtsYdArchiveApplyClearTrigger_();
    }else if(!blocked)mtsYdArchiveApplySchedule_();
    if(!continued){
      SpreadsheetApp.getUi().alert('Применение подтверждённых путей',
        summary+'\n'+(state.examples.length?'Требуют внимания:\n'+
          state.examples.slice(0,6).join('\n')+'\n':'')+
        'Исходные пути сохранены в «МТС Журнал». '+
        'Файлы не перемещались, не удалялись и не публиковались.',
        SpreadsheetApp.getUi().ButtonSet.OK);
    }
    return {complete,blocked,processed,next:state.next,totals:state.totals};
  }catch(e){
    if(state)mtsYdArchiveApplyAudit_(state,'ошибка',
      'Применение остановлено: '+String(e.message||e).slice(0,250));
    if(continued)throw e;
    SpreadsheetApp.getUi().alert('Миграция путей не выполнена: '+
      String(e.message||e).slice(0,290));
    return {error:true};
  }finally{lock.releaseLock();}
}
function mtsYdArchiveApplyFromMenu(){
  const ui=SpreadsheetApp.getUi(),props=PropertiesService.getScriptProperties();
  let report;
  try{report=mtsYdArchiveApplyPreflight_();}
  catch(e){ui.alert('Миграция не готова: '+String(e.message||e));return {error:true};}
  const existing=mtsYdArchiveApplyState_();
  if(existing&&(existing.verificationRunId!==report.runId||
     existing.folder!==report.folder||existing.fingerprint!==report.fingerprint)){
    ui.alert('Есть незавершённое применение для другой сверки. '+
      'Пути не изменены; нужна ручная проверка очереди.');
    return {error:true};
  }
  const question=existing?
    'Продолжить со строки '+existing.next+'?':
    'Сверка проверила '+report.totals.scanned+' строк; подтверждены '+report.totals.verified+
    ' MP4. Обновить в таблице ТОЛЬКО пути файлов, которые повторно подтвердятся '+
    'в папке '+report.folder+'?';
  if(ui.alert('Подтверждение обновления путей Яндекс Диска',
    question+'\nТокен и папка должны оставаться прежними. Другие статусы, '+
    'незавершённые загрузки и публичные ссылки НЕ меняются.'+
    '\nСтарые и новые пути записываются в «МТС Журнал» до изменения строки.'+
    '\nОбрабатывается весь лист с автоматическим продолжением по времени.',
    ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
  if(!existing){
    const lock=LockService.getScriptLock();
    if(!lock.tryLock(20000))throw Error('Другая миграция выполняется.');
    try{
      if(mtsYdArchiveApplyState_())throw Error('Применение уже запущено.');
      const state={version:1,runId:'archive-apply-'+Utilities.getUuid(),
        verificationRunId:report.runId,folder:report.folder,
        fingerprint:report.fingerprint,next:2,lastRow:report.lastRow,
        startedAt:new Date().toISOString(),
        totals:mtsYdArchiveApplyTotals_(),examples:[]};
      props.setProperty(MTS_YD_ARCHIVE_APPLY.key,JSON.stringify(state));
    }finally{lock.releaseLock();}
  }
  return mtsYdArchiveApplyRun_(false);
}
function mtsYdArchiveApplyContinue(){return mtsYdArchiveApplyRun_(true);}
