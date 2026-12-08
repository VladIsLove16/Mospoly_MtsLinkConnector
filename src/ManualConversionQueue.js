/** Deferred operator-approved conversion commands.
 * DocumentLock protects only queue metadata, ScriptLock remains the sole
 * authority for MTS preflight/POST. Never retry a claimed, interrupted job:
 * existing row-level write-ahead protection must reconcile any uncertain POST.
 */
const MTS_MANUAL_CONVERSION=Object.freeze({
  prefix:'MTS_MANUAL_CONVERSION_V1:',handler:'mtsManualConversionTick'
});
function mtsManualConversionProps_(){return PropertiesService.getScriptProperties();}
function mtsManualConversionMeta_(fn){
  const lock=LockService.getDocumentLock();
  if(!lock||!lock.tryLock(10000))throw Error('Не удалось сохранить ручной запрос: очередь занята. Запрос не принят.');
  try{return fn();}finally{lock.releaseLock();}
}
function mtsManualConversionJobs_(){
  const p=mtsManualConversionProps_().getProperties(),out=[];
  for(const key of Object.keys(p)){
    if(!key.startsWith(MTS_MANUAL_CONVERSION.prefix))continue;
    const job=JSON.parse(p[key]);
    if(!job||!['pending','running','error'].includes(job.status)||!job.bookId||!job.sheetId||!job.kind)
      throw Error('Повреждён журнал отложенной конвертации. Требуется сверка.');
    out.push({...job,key});
  }
  return out.sort((a,b)=>a.createdAt-b.createdAt||a.key.localeCompare(b.key));
}
function mtsManualConversionPending_(){
  return mtsManualConversionJobs_().some(j=>j.status==='pending');
}
function mtsManualConversionSave_(job){
  const {key,...data}=job;
  const raw=JSON.stringify(data);
  if(raw.length>7500)throw Error('Выбранный запрос не помещается в журнал. Уменьшите диапазон; запрос не принят.');
  mtsManualConversionProps_().setProperty(key,raw);
}
function mtsManualConversionDigest_(value){
  return Utilities.base64EncodeWebSafe(Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,JSON.stringify(value)));
}
function mtsManualConversionTriggers_(){
  return ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()===MTS_MANUAL_CONVERSION.handler);
}
function mtsManualConversionEnsureTrigger_(){
  if(!mtsManualConversionTriggers_().length)
    ScriptApp.newTrigger(MTS_MANUAL_CONVERSION.handler).timeBased().everyMinutes(1).create();
}
function mtsManualConversionClean_(){
  if(!mtsManualConversionJobs_().some(j=>j.status==='pending'||j.status==='running'))
    for(const t of mtsManualConversionTriggers_())ScriptApp.deleteTrigger(t);
}
function mtsManualConversionAudit_(job,status,detail){
  try{
    if(typeof mtsAuditWrite_==='function')mtsAuditWrite_(new Date(),job.id,'ручная конвертация',status,
      (job.sheetName+'; выбрано '+job.count+'; '+String(detail||'')).replace(/https?:\/\/\S+/gi,'[URL скрыт]').slice(0,600),
      'Конвертация','','','Отложенный ручной запрос');
  }catch(e){Logger.log('Журнал ручной конвертации недоступен.');}
}
function mtsManualConversionEnqueue_(kind,book,sh,payload,count){
  const bookId=book.getId(),sheetId=String(sh.getSheetId());
  const key=MTS_MANUAL_CONVERSION.prefix+mtsManualConversionDigest_([kind,bookId,sheetId,payload]);
  let duplicate=false;
  const job=mtsManualConversionMeta_(()=>{
    const p=mtsManualConversionProps_(),raw=p.getProperty(key);
    if(raw){
      const old=JSON.parse(raw);
      if(old.status==='pending'||old.status==='running'){
        duplicate=true;mtsManualConversionEnsureTrigger_();return {...old,key};
      }
    }
    const next={key,id:'manual-'+Utilities.getUuid(),kind,bookId,sheetId,
      sheetName:sh.getName(),payload,count,status:'pending',createdAt:Date.now()};
    // Install first, then persist. The document lock prevents an early
    // worker from deleting the new trigger before the state is committed.
    mtsManualConversionEnsureTrigger_();
    mtsManualConversionSave_(next);
    return next;
  });
  if(!duplicate)mtsManualConversionAudit_(job,'принято','Запрос сохранён; ожидает освобождения общей блокировки. POST не отправлен.');
  return {busy:true,queued:true,duplicate,id:job.id,selected:count,started:0};
}
function mtsManualConversionNotice_(result){
  return (result.duplicate?'Запрос уже сохранён.':'Запрос сохранён в очереди.')+
    '\nВыбрано записей: '+result.selected+
    '\nПри освобождении блокировки команда выполнится автоматически. Повторно нажимать не нужно.'+
    '\nСтатус: «МТС Контроль» / «МТС Журнал».';
}
/** Compact original scope + exact record/session identity, not current selection. */
function mtsManualConversionMainPayload_(selected){
  const rows=[...new Set(selected.rows)].sort((a,b)=>a-b);
  const identity=rows.map(row=>{
    const c=mtsRecContext_(selected.sh,row);
    return [row,c.get('ID записи'),c.get('ID сессии')];
  });
  return {rows:mtsBulkCreateEncode_(rows),fingerprint:mtsManualConversionDigest_(identity)};
}
function mtsManualConversionMainSelection_(sh,payload){
  const rows=mtsBulkCreateDecode_(payload.rows);
  if(rows.some(row=>row>sh.getLastRow()))throw Error('Исходные строки удалены; подтверждение недействительно.');
  const selected={sh,rows,issues:[]};
  if(mtsManualConversionMainPayload_(selected).fingerprint!==payload.fingerprint)
    throw Error('ID или порядок исходных записей изменился; подтвердите новый запрос.');
  return selected;
}
function mtsManualConversionRetryPayload_(sh,rows){
  const ordered=[...new Set(rows)].sort((a,b)=>a-b);
  const identity=ordered.map(row=>{
    const c=mtsRecContext_(sh,row);
    return [row,c.get('ID записи'),c.get('ID сессии'),c.get('ID конвертации')];
  });
  return {rows:mtsBulkCreateEncode_(ordered),fingerprint:mtsManualConversionDigest_(identity)};
}
function mtsManualConversionRetryRows_(sh){
  const col=mtsRecColumns_(sh)[mtsRoomsNormalize_('Статус конвертации')];
  if(!col)throw Error('Нет столбца статуса конвертации.');
  const n=sh.getLastRow()-1;
  return n>0?sh.getRange(2,col,n,1).getDisplayValues().flatMap((v,i)=>
    /^cancell?ed$/i.test(String(v[0]).trim())?[i+2]:[]):[];
}
function mtsManualConversionRetryLocked_(sh,payload){
  const rows=mtsBulkCreateDecode_(payload.rows);
  if(rows.some(row=>row>sh.getLastRow())||
     mtsManualConversionRetryPayload_(sh,rows).fingerprint!==payload.fingerprint)
    throw Error('Записи или ID прежних конвертаций изменились; подтвердите повтор заново.');
  if(typeof mtsRecRetryAllRetireLegacy_==='function')mtsRecRetryAllRetireLegacy_();
  const idCol=mtsRecColumns_(sh)[mtsRoomsNormalize_('ID записи')],n=sh.getLastRow()-1;
  if(!idCol)throw Error('Нет столбца ID записи.');
  const frequencies=new Map();
  if(n>0)for(const v of sh.getRange(2,idCol,n,1).getDisplayValues()){
    const id=String(v[0]||'').trim();frequencies.set(id,(frequencies.get(id)||0)+1);
  }
  let marked=0,skipped=0;const warnings=[];
  for(const row of rows){
    const c=mtsRecContext_(sh,row);
    if(!/^cancell?ed$/i.test(c.get('Статус конвертации'))){skipped++;continue;}
    try{
      if(frequencies.get(c.get('ID записи'))!==1)throw Error('ID записи не уникален.');
      mtsRecRetryMark_(c);marked++;
    }catch(e){warnings.push('Строка '+row+': '+String(e.message||e));}
  }
  if(marked)SpreadsheetApp.flush();
  return {marked,skipped,warnings,detail:'Разрешено повторов: '+marked+'; уже изменили статус: '+skipped+'; замечаний: '+warnings.length};
}

function mtsManualConversionDispatch_(job){
  const book=SpreadsheetApp.openById(job.bookId);
  const sh=book.getSheets().find(s=>String(s.getSheetId())===job.sheetId);
  if(!sh||sh.getName()!==job.sheetName)throw Error('Исходный лист изменился или недоступен.');
  if(typeof mtsPriorityGuard_==='function')mtsPriorityGuard_();
  if(job.kind==='main'){
    if(sh.getName()!==MTS_REC.sheetName)throw Error('Неверный реестр.');
    const result=mtsBulkConvertLocked_(mtsManualConversionMainSelection_(sh,job.payload));
    return {detail:'Новых запусков: '+result.started+'; пропущено: '+result.skipped,
      warnings:[...(result.issues||[]),...(result.reasons||[])]};
  }
  if(job.kind==='retry'){
    if(sh.getName()!==MTS_REC.sheetName)throw Error('Неверный реестр.');
    return mtsManualConversionRetryLocked_(sh,job.payload);
  }
  if(job.kind==='commission'){
    if(sh.getName()!==MTS_COMMISSION.sheet)throw Error('Неверный комиссионный реестр.');
    // Check ALL confirmed source links before changing the commission queue.
    for(const item of job.payload.rows){
      if(item.row>sh.getLastRow()||mtsCommissionSource_(mtsRecContext_(sh,item.row))!==item.link)
        throw Error('Исходная ссылка строки '+item.row+' изменилась.');
      if(item.retryCanceledId){
        const c=mtsRecContext_(sh,item.row);
        if(c.get('ID конвертации')!==item.retryCanceledId||!/^cancell?ed$/i.test(c.get('Статус конвертации')))
          throw Error('Отменённая конвертация строки '+item.row+' изменилась; подтвердите новый запрос.');
      }
    }
    const result=mtsCommissionRunLocked_(book,sh,{rows:job.payload.rows,errors:[]},'convert');
    return {detail:'Новых запусков: '+result.stats.started+'; продолжение очереди: '+result.retry.length,
      warnings:result.errors||[]};
  }
  if(job.kind==='archive'){
    if(sh.getName()!=='МТС Архив записей')throw Error('Неверный архивный реестр.');
    const state=mtsArchiveQueueRegisterLocked_(book,sh,job.payload);
    return {detail:'Архивная очередь запущена; ID '+state.id,warnings:[]};
  }
  throw Error('Неизвестный вид ручного запроса.');
}
function mtsManualConversionTick(){
  const lock=typeof mtsTrackedScriptLock_==='function'?mtsTrackedScriptLock_('Отложенная ручная конвертация'):LockService.getScriptLock();
  if(!lock.tryLock(1000))return {busy:true};
  let job=null;
  try{
    job=mtsManualConversionMeta_(()=>{
      const jobs=mtsManualConversionJobs_();
      // A running marker under a freshly acquired ScriptLock means the
      // previous worker ended without reporting its result. Do not replay.
      for(const old of jobs.filter(j=>j.status==='running')){
        old.status='error';old.detail='Предыдущий запуск прерван; проверьте фактический статус в МТС. Автоповтор запрещён.';
        mtsManualConversionSave_(old);mtsManualConversionAudit_(old,'требует проверки',old.detail);
      }
      const next=jobs.find(j=>j.status==='pending');
      if(!next){mtsManualConversionClean_();return null;}
      next.status='running';next.startedAt=Date.now();mtsManualConversionSave_(next);return next;
    });
    if(!job)return {skipped:true};
    mtsManualConversionAudit_(job,'выполняется','Блокировка получена.');
    let result;
    try{result=mtsManualConversionDispatch_(job);}
    catch(e){
      job.status='error';job.detail=String(e.message||e).replace(/https?:\/\/\S+/gi,'[URL скрыт]').slice(0,500);
      mtsManualConversionMeta_(()=>{mtsManualConversionSave_(job);mtsManualConversionClean_();});
      mtsManualConversionAudit_(job,'ошибка',job.detail);
      return {error:true,id:job.id};
    }
    mtsManualConversionAudit_(job,result.warnings.length?'с замечаниями':'обработано',
      result.detail+(result.warnings.length?'; '+result.warnings.slice(0,3).join('; '):''));
    mtsManualConversionMeta_(()=>{mtsManualConversionProps_().deleteProperty(job.key);mtsManualConversionClean_();});
    return {complete:true,id:job.id,...result};
  }finally{lock.releaseLock();}
}
/** Cancel only queued, not executing or already submitted commands. */
function mtsManualConversionCancel_(kind){
  return mtsManualConversionMeta_(()=>{
    let count=0;
    for(const job of mtsManualConversionJobs_()){
      if(kind&&job.kind!==kind||job.status!=='pending')continue;
      mtsManualConversionProps_().deleteProperty(job.key);count++;
      mtsManualConversionAudit_(job,'отменено','Ручной запрос отменён до выполнения.');
    }
    mtsManualConversionClean_();return count;
  });
}

function mtsManualConversionCancelFromMenu(){
  const ui=SpreadsheetApp.getUi(),jobs=mtsManualConversionJobs_().filter(j=>j.status==='pending');
  if(!jobs.length){ui.alert('Нет отложенных ручных запросов.');return {canceled:0};}
  if(ui.alert('Отменить отложенные запросы',
    'Отменить '+jobs.length+' ожидающих ручных запросов? Уже начатые операции и MP4 в МТС не отменяются.',
    ui.ButtonSet.YES_NO)!==ui.Button.YES)return {aborted:true};
  const count=mtsManualConversionCancel_();
  ui.alert('Отменено отложенных запросов: '+count+'.');return {canceled:count};
}
