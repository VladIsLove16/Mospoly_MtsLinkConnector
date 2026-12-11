/**
 * One-time operator approval, NOT a second conversion worker.
 *
 * "Повторить все canceled" marks approved canceled rows as
 * "Повтор конвертации" while preserving their old conversion IDs.
 * The existing mtsAutoConvert_ worker performs all verified GET/POST work.
 * Legacy retry continuation triggers/state are retired without executing POST.
 */
const MTS_REC_RETRY_ALL=Object.freeze({
  key:'MTS_REC_RETRY_CANCELED_ALL_V1',
  handler:'mtsRecRetryCanceledAllContinue'
});
function mtsRecRetryAllProps_(){return PropertiesService.getScriptProperties();}
function mtsRecRetryAllCandidates_(sh){
  const cols=mtsRecColumns_(sh);
  const col=cols[mtsRoomsNormalize_('Статус конвертации')];
  if(!col)throw Error('Нет столбца «Статус конвертации».');
  const n=sh.getLastRow()-1;
  return n>0?sh.getRange(2,col,n,1).getDisplayValues()
    .filter(r=>['canceled','cancelled'].includes(mtsRecRetryStatus_(r[0]))).length:0;
}
/** Must run under ScriptLock; old approved queues never dispatch more POSTs. */
function mtsRecRetryAllRetireLegacy_(){
  const props=mtsRecRetryAllProps_();
  const hadState=!!props.getProperty(MTS_REC_RETRY_ALL.key);
  if(hadState)props.deleteProperty(MTS_REC_RETRY_ALL.key);
  for(const trigger of ScriptApp.getProjectTriggers())
    if(trigger.getHandlerFunction()===MTS_REC_RETRY_ALL.handler)
      ScriptApp.deleteTrigger(trigger);
  return hadState;
}
function mtsRecRetryAllLog_(status,note,recordId){
  if(typeof mtsAuditWrite_!=='function')return;
  try{mtsAuditWrite_(new Date(),'retry-mark-'+Utilities.getUuid(),
    'повтор canceled',status,String(note||'').slice(0,420),
    'Конвертация',String(recordId||''),'','подтверждено пользователем');}
  catch(e){Logger.log('Журнал разрешения повтора недоступен.');}
}
function mtsRecRetryCanceledAll(){
  if(typeof mtsCommissionMenu_==='function'&&typeof SpreadsheetApp.getActiveSheet==='function'&&SpreadsheetApp.getActiveSheet().getName()==='Комиссионные записи')
    return mtsCommissionMenu_('convert','all',true);
  try{
    const ui=SpreadsheetApp.getUi(),sh=mtsRecSheet_();
    if(sh.getLastRow()<2){ui.alert('На листе «МТС Записи» нет записей.');return;}
    const rows=typeof mtsManualConversionRetryRows_==='function'?mtsManualConversionRetryRows_(sh):null;
    const payload=rows?mtsManualConversionRetryPayload_(sh,rows):null;
    const count=rows?rows.length:mtsRecRetryAllCandidates_(sh);
    if(!count){ui.alert('Новых canceled/cancelled для повтора нет. '+
      'Уже разрешённые повторы остаются в обычной автоматизации.');return;}
    if(ui.alert('Повторить все canceled — весь лист',
      'Найдено '+count+' отменённых конвертаций.\n'+
      'Отметить их статусом «Повтор конвертации», сохранив старый ID '+
      'и отмену в истории?\n'+
      'Новые POST-запросы сейчас НЕ отправляются. Обычная автоматизация '+
      'проверит каждого кандидата через МТС Линк перед повтором.\n'+
      'Если проверка не подтвердит безопасность, запись останется в ожидании '+
      'с причиной в «МТС Контроль».',
      ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
    const lock=typeof mtsTrackedScriptLock_==='function'?mtsTrackedScriptLock_("Повтор canceled / запуск"):LockService.getScriptLock();
    if(!lock.tryLock(payload?1000:30000)){
      if(payload){
        const result=mtsManualConversionEnqueue_('retry',SpreadsheetApp.getActiveSpreadsheet(),sh,payload,count);
        ui.alert('Повтор конвертации',mtsManualConversionNotice_(result),ui.ButtonSet.OK);return result;
      }
      throw Error('Другая операция уже выполняется.');
    }
    try{
      if(payload){
        const result=mtsManualConversionRetryLocked_(sh,payload);
        ui.alert('Повтор конвертации',result.detail+(result.warnings.length?'\n'+result.warnings.slice(0,8).join('\n'):''),ui.ButtonSet.OK);
        return result;
      }
      mtsRecRetryAllRetireLegacy_();
      const cols=mtsRecColumns_(sh),idCol=cols[mtsRoomsNormalize_('ID записи')],
        statusCol=cols[mtsRoomsNormalize_('Статус конвертации')];
      if(!idCol||!statusCol)throw Error('В реестре отсутствуют ID записи или статус.');
      const n=sh.getLastRow()-1,width=sh.getLastColumn();
      const values=sh.getRange(2,1,n,width).getDisplayValues();
      const frequencies=new Map();
      values.forEach(row=>{
        const id=String(row[idCol-1]||'').trim();
        if(id)frequencies.set(id,(frequencies.get(id)||0)+1);
      });
      const summary={found:0,marked:0,blocked:0,already:0,reasons:[]};
      for(let i=0;i<values.length;i++){
        const row=values[i],status=mtsRecRetryStatus_(row[statusCol-1]);
        if(mtsRecRetryPending_(status)){summary.already++;continue;}
        if(!['canceled','cancelled'].includes(status))continue;
        summary.found++;
        const id=String(row[idCol-1]||'').trim();
        if(frequencies.get(id)>1){
          summary.blocked++;summary.reasons.push('Строка '+(i+2)+': дублируется ID записи '+id);
          continue;
        }
        try{
          const c=mtsRecContext_(sh,i+2);
          // Check the status AGAIN after confirmation, not just the snapshot.
          if(!['canceled','cancelled'].includes(
              mtsRecRetryStatus_(c.get('Статус конвертации'))))continue;
          mtsRecRetryMark_(c);
          summary.marked++;
        }catch(e){
          summary.blocked++;
          const reason='Строка '+(i+2)+' / ID '+id+': '+
            String(e&&e.message||e).slice(0,160);
          summary.reasons.push(reason);
          mtsRecRetryAllLog_('требует внимания',reason,id);
        }
      }
      if(summary.marked)SpreadsheetApp.flush();
      mtsRecRetryAllLog_('разрешено',
        'Переведено в «Повтор конвертации»: '+summary.marked+
        '; недостаточно данных или конфликт: '+summary.blocked+
        '; ранее ожидали: '+summary.already);
      ui.alert('Повтор конвертации',
        'Найдено canceled: '+summary.found+
        '\nПередано обычной автоматизации: '+summary.marked+
        '\nНе удалось разрешить: '+summary.blocked+
        '\nУже ожидали повтора: '+summary.already+
        (summary.reasons.length?'\nПричины:\n'+
          summary.reasons.slice(0,8).join('\n').slice(0,1150):'')+
        '\nНовые MP4 запустит текущий планировщик в разрешённое время.',
        ui.ButtonSet.OK);
      return summary;
    }finally{lock.releaseLock();}
  }catch(e){mtsRoomsError_(e);}
}
/** Old one-shot triggers from pre-migration must never send more POSTs. */
function mtsRecRetryCanceledAllContinue(){
  const lock=typeof mtsTrackedScriptLock_==='function'?mtsTrackedScriptLock_("Повтор canceled / продолжение"):LockService.getScriptLock();
  if(!lock.tryLock(20000))return {skipped:true,reason:'Другой процесс работает'};
  try{
    const migrated=mtsRecRetryAllRetireLegacy_();
    if(migrated)mtsRecRetryAllLog_('остановлено',
      'Старый самостоятельный механизм повтора отключён после обновления.');
    return {skipped:true,legacyStopped:migrated};
  }finally{lock.releaseLock();}
}
/** Cancel only not-yet-submitted pending retries, never POST/active MP4. */
function mtsRecRetryCanceledAllStop(){
  try{
    const ui=SpreadsheetApp.getUi(),sh=mtsRecSheet_();
    const cols=mtsRecColumns_(sh),statusCol=cols[mtsRoomsNormalize_('Статус конвертации')];
    if(!statusCol)throw Error('Нет столбца статуса конвертации.');
    const n=sh.getLastRow()-1;
    const statuses=n>0?sh.getRange(2,statusCol,n,1).getDisplayValues():[];
    const pending=statuses.filter(r=>mtsRecRetryPending_(r[0])).length;
    if(!pending){
      const lock=typeof mtsTrackedScriptLock_==='function'?mtsTrackedScriptLock_("Повтор canceled / остановка"):LockService.getScriptLock();
      if(!lock.tryLock(10000))throw Error('Другая операция уже выполняется.');
      try{mtsRecRetryAllRetireLegacy_();}finally{lock.releaseLock();}
      ui.alert('Нет ожидающих повторов.');return;
    }
    if(ui.alert('Отменить ожидающие повторы',
      'Вернуть '+pending+' ещё не запущенных записей в canceled?\n'+
      'Новые/уже запущенные конвертации не затрагиваются.',
      ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
    const lock=typeof mtsTrackedScriptLock_==='function'?mtsTrackedScriptLock_("Повтор canceled / остановка"):LockService.getScriptLock();
    if(!lock.tryLock(30000))throw Error('Другая операция уже выполняется.');
    try{
      mtsRecRetryAllRetireLegacy_();
      let changed=0;
      for(let row=2;row<=sh.getLastRow();row++){
        const c=mtsRecContext_(sh,row);
        if(!mtsRecRetryPending_(c.get('Статус конвертации')))continue;
        c.set('Статус конвертации','canceled');
        c.set('Комментарий','Повтор отменён пользователем до нового POST. '+
          'Предыдущий ID конвертации: '+c.get('ID конвертации'));
        if(typeof mtsRecDiagObserve_==='function')
          try{mtsRecDiagObserve_(c,null);}catch(_){}
        changed++;
      }
      mtsRecRetryAllLog_('остановлено','Разрешение повтора отменено для '+changed+' записей.');
      ui.alert('Отменено ожидание повтора для '+changed+' записей. '+
        'Уже запущенные конвертации продолжаются.');
      return {changed};
    }finally{lock.releaseLock();}
  }catch(e){mtsRoomsError_(e);}
}
