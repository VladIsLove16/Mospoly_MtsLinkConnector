/**
 * One-click retry queue for all canceled/cancelled MTS conversions.
 * The user approves one bounded job; a single owner never receives concurrent
 * conversion requests. Unknown POST outcomes are NEVER submitted twice.
 * Uses the same checked submission as the one-row command.
 */
const MTS_REC_RETRY_ALL=Object.freeze({
  key:'MTS_REC_RETRY_CANCELED_ALL_V1',
  handler:'mtsRecRetryCanceledAllContinue',
  maxRunMs:160000, reserveMs:25000,
  maxChecked:10,maxStarted:3,
  nextMs:60000, busyMs:10*60000,
  maxAgeMs:7*86400000
});
function mtsRecRetryAllProps_(){return PropertiesService.getScriptProperties();}
function mtsRecRetryAllSignature_(sh){
  const map=mtsRecColumns_(sh),id=map[mtsRoomsNormalize_('ID записи')];
  if(!id)throw Error('Отсутствует столбец «ID записи».');
  const size=sh.getLastRow()-1,ids=size>0?
    sh.getRange(2,id,size,1).getDisplayValues().map(r=>String(r[0]||'')):[];
  const raw=JSON.stringify({sheetId:sh.getSheetId(),ids});
  return Utilities.base64EncodeWebSafe(Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,raw));
}
function mtsRecRetryAllCandidates_(sh){
  const cols=mtsRecColumns_(sh);
  const status=cols[mtsRoomsNormalize_('Статус конвертации')];
  if(!status)throw Error('Отсутствует столбец «Статус конвертации».');
  const size=sh.getLastRow()-1;
  if(size<=0)return 0;
  return sh.getRange(2,status,size,1).getDisplayValues()
    .filter(r=>['canceled','cancelled'].includes(mtsRecRetryStatus_(r[0]))).length;
}
function mtsRecRetryAllRead_(){
  const raw=mtsRecRetryAllProps_().getProperty(MTS_REC_RETRY_ALL.key);
  if(!raw)return null;
  let s;try{s=JSON.parse(raw);}catch(_){throw Error('Повреждено состояние массового повтора.');}
  if(!s||s.version!==1||!s.runId||!s.fingerprint||
     !Number.isSafeInteger(s.next)||s.next<2||
     !Number.isSafeInteger(s.lastRow)||s.lastRow<1||
     !Number.isSafeInteger(s.sheetId)||!Number.isSafeInteger(s.passes)||
     !Array.isArray(s.blocked)||!s.stats||!Number.isFinite(s.startedAt))
    throw Error('Некорректное состояние массового повтора.');
  return s;
}
function mtsRecRetryAllSave_(state){
  const value=JSON.stringify(state);
  if(value.length>8500)throw Error('Состояние очереди слишком велико; обратитесь к журналу.');
  mtsRecRetryAllProps_().setProperty(MTS_REC_RETRY_ALL.key,value);
}
function mtsRecRetryAllClearTriggers_(){
  for(const t of ScriptApp.getProjectTriggers()){
    if(t.getHandlerFunction()===MTS_REC_RETRY_ALL.handler)ScriptApp.deleteTrigger(t);
  }
}
function mtsRecRetryAllSchedule_(ms){
  if(ScriptApp.getProjectTriggers().some(t=>
      t.getHandlerFunction()===MTS_REC_RETRY_ALL.handler))return;
  ScriptApp.newTrigger(MTS_REC_RETRY_ALL.handler).timeBased().after(ms).create();
}
function mtsRecRetryAllSafeText_(e){
  const message=String(e&&e.message||e);
  return typeof mtsRecDiagSanitize_==='function'?
    mtsRecDiagSanitize_(message,180):message
      .replace(/https?:\/\/\S+/gi,'[URL]').replace(/bearer\s+\S+/gi,'[секрет]').slice(0,180);
}
function mtsRecRetryAllSummary_(s){
  return 'Найдено canceled при запуске: '+s.stats.initial+
    '; проверено попыток: '+s.stats.checked+
    '; отправлено новых MP4: '+s.stats.started+
    '; найдены уже активные: '+s.stats.adopted+
    '; требуют внимания: '+s.stats.blocked+
    '; ожидают освобождения владельца: '+s.deferred+
    '; проходов: '+s.passes+
    '; следующая строка: '+s.next;
}
function mtsRecRetryAllAudit_(s,status,note){
  if(typeof mtsAuditWrite_!=='function')return;
  try{
    mtsAuditWrite_(new Date(),s.runId,'повтор canceled',status,
      String(note||'').slice(0,420),'Конвертация','','','массовая очередь');
  }catch(e){Logger.log('Журнал массового повтора: '+mtsRecRetryAllSafeText_(e));}
}
function mtsRecRetryAllBusy_(text){
  return /[уУ] владельца есть другая незавершённая конвертация|у этого владельца есть незавершённый|у этого владельца есть незавершённый или/i.test(text);
}
function mtsRecRetryAllRun_(interactive){
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(20000)){
    // Time-trigger invocations are one-shot; do not abandon the queue
    // if a concurrent full cycle or diagnostic operation holds ScriptLock.
    if(mtsRecRetryAllRead_()){
      mtsRecRetryAllClearTriggers_();
      mtsRecRetryAllSchedule_(MTS_REC_RETRY_ALL.busyMs);
    }
    if(interactive)SpreadsheetApp.getUi().alert(
      'Очередь создана, но сейчас идёт другая операция. '+
      'Автоматическая обработка начнётся при следующем срабатывании.');
    return {queued:true,reason:'Другая операция выполняется'};
  }
  try{
    let state=mtsRecRetryAllRead_();
    if(!state)return {skipped:true,reason:'Очередь отсутствует'};
    const sh=mtsRecSheet_();
    if(sh.getSheetId()!==state.sheetId||sh.getLastRow()!==state.lastRow||
       mtsRecRetryAllSignature_(sh)!==state.fingerprint){
      mtsRecRetryAllClearTriggers_();
      mtsRecRetryAllAudit_(state,'остановлено',
        'Состав/порядок ID записей изменился. Нужен новый запуск очереди.');
      throw Error('Состав или порядок строк «МТС Записи» изменился. '+
        'Очередь остановлена; запустите команду заново.');
    }
    if(Date.now()-state.startedAt>MTS_REC_RETRY_ALL.maxAgeMs){
      mtsRecRetryAllClearTriggers_();
      mtsRecRetryAllProps_().deleteProperty(MTS_REC_RETRY_ALL.key);
      mtsRecRetryAllAudit_(state,'остановлено',
        'Истёк 7-дневный предел автоматических проверок занятого владельца.');
      return {complete:false,expired:true,stats:state.stats};
    }
    // Remove only our own continuation trigger while holding the shared lock.
    mtsRecRetryAllClearTriggers_();
    const blocked=new Set(state.blocked),deadline=Date.now()+MTS_REC_RETRY_ALL.maxRunMs;
    let checked=0,started=0;
    while(state.next<=state.lastRow&&checked<MTS_REC_RETRY_ALL.maxChecked&&
          started<MTS_REC_RETRY_ALL.maxStarted&&
          Date.now()<deadline-MTS_REC_RETRY_ALL.reserveMs){
      const row=state.next++;
      if(blocked.has(row)){mtsRecRetryAllSave_(state);continue;}
      const c=mtsRecContext_(sh,row);
      if(!['canceled','cancelled'].includes(mtsRecRetryStatus_(
          c.get('Статус конвертации')))){
        mtsRecRetryAllSave_(state);continue;
      }
      checked++;state.stats.checked++;
      try{
        // Full remote verification and local owner checks are done
        // immediately before any POST. Not a spreadsheet status reset.
        const verified=mtsRecRetryCheckCanceled_(c);
        const result=mtsRecRetrySubmit_(c,verified);
        if(result.adopted)state.stats.adopted++;
        else if(result.started){state.stats.started++;started++;}
        state.lastSuccessAt=Date.now();
      }catch(e){
        const message=mtsRecRetryAllSafeText_(e);
        const originalStatus=mtsRecRetryStatus_(c.get('Статус конвертации'));
        const code=Number(e&&e.httpCode)||0;
        if(['canceled','cancelled'].includes(originalStatus)&&
           (code===401||code===403||code===429)){
          state.next=row; // Do not forget the current candidate.
          mtsRecRetryAllSave_(state);
          mtsRecRetryAllAudit_(state,'остановлено',
            'HTTP '+code+' при проверке строки '+row+
            '. Автопродолжение отключено; требуется ручной запуск.');
          if(interactive)SpreadsheetApp.getUi().alert(
            'Очередь приостановлена: HTTP '+code+
            '. Проверьте доступ к API, затем повторно выберите команду.');
          return {paused:true,reason:'HTTP '+code,stats:state.stats};
        }
        if(['canceled','cancelled'].includes(originalStatus)&&
           mtsRecRetryAllBusy_(message)){
          state.deferred++;
        }else{
          // Once the POST has an ambiguous outcome, the one-row worker has
          // already marked the row as non-canceled. Never silently retry it.
          blocked.add(row);state.blocked=[...blocked];
          state.stats.blocked++;
          if(typeof mtsRecordingAuditEvent_==='function'){
            try{mtsRecordingAuditEvent_('Массовый повтор canceled',c,
              'пропущено',message);}catch(auditError){Logger.log(
                'Журнал: '+mtsRecRetryAllSafeText_(auditError));}
          }
        }
      }
      mtsRecRetryAllSave_(state); // Persist after EACH checked candidate.
    }
    let complete=false,wait=false;
    if(state.next>state.lastRow){
      if(state.deferred){
        state.next=2;state.passes++;state.deferred=0;
        wait=true;
      }else complete=true;
    }
    if(complete){
      mtsRecRetryAllProps_().deleteProperty(MTS_REC_RETRY_ALL.key);
      mtsRecRetryAllClearTriggers_();
      mtsRecRetryAllAudit_(state,'завершено',mtsRecRetryAllSummary_(state));
    }else{
      mtsRecRetryAllSave_(state);
      mtsRecRetryAllSchedule_(wait?MTS_REC_RETRY_ALL.busyMs:MTS_REC_RETRY_ALL.nextMs);
      mtsRecRetryAllAudit_(state,'продолжение',mtsRecRetryAllSummary_(state));
    }
    if(interactive){
      SpreadsheetApp.getUi().alert('Массовый повтор canceled',
        mtsRecRetryAllSummary_(state)+(complete?'\nОбработка завершена.':
          '\nОчередь продолжится автоматически без новых подтверждений.'),
        SpreadsheetApp.getUi().ButtonSet.OK);
    }
    return {complete,stats:state.stats,next:state.next,passes:state.passes};
  }finally{lock.releaseLock();}
}
function mtsRecRetryCanceledAll(){
  try{
    const ui=SpreadsheetApp.getUi(),sh=mtsRecSheet_(),p=mtsRecRetryAllProps_();
    if(sh.getLastRow()<2){ui.alert('На листе «МТС Записи» нет записей.');return;}
    const count=mtsRecRetryAllCandidates_(sh);
    const existing=mtsRecRetryAllRead_();
    const prompt=existing?
      'Очередь уже существует. Продолжить с текущей позиции? '+
        mtsRecRetryAllSummary_(existing):
      'Найдено '+count+' отменённых конвертаций во всём листе «МТС Записи».\n'+
        'Проверять каждую через API и запускать новые MP4 при отсутствии конфликтов?\n'+
        'Одна команда запускает автоматическую очередь до завершения.'+
        '\nАктивные конвертации владельцев будут ожидаться, неоднозначные случаи пропускаются.'+
        '\nИсходные записи не удаляются.';
    if(!existing&&!count){ui.alert('Конвертаций canceled/cancelled не найдено.');return;}
    if(ui.alert('Повторить все canceled — весь лист',
      prompt,ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
    if(!existing){
      const lock=LockService.getScriptLock();
      if(!lock.tryLock(20000))throw Error('Другая операция выполняется.');
      try{
        if(mtsRecRetryAllRead_())
          throw Error('Очередь уже запущена другим пользователем. Откройте команду ещё раз.');
        // Recount and record exact stable sheet identity while locked.
        const s={version:1,runId:'retry-all-'+Utilities.getUuid(),
          sheetId:sh.getSheetId(),lastRow:sh.getLastRow(),
          fingerprint:mtsRecRetryAllSignature_(sh),
          next:2,passes:1,deferred:0,blocked:[],
          startedAt:Date.now(),stats:{initial:mtsRecRetryAllCandidates_(sh),
            checked:0,started:0,adopted:0,blocked:0}};
        mtsRecRetryAllSave_(s);
        mtsRecRetryAllAudit_(s,'начат',
          'Пользователь подтвердил массовый повтор '+s.stats.initial+' canceled');
      }finally{lock.releaseLock();}
    }
    return mtsRecRetryAllRun_(true);
  }catch(e){mtsRoomsError_(e);}
}
function mtsRecRetryCanceledAllContinue(){
  try{
    return mtsRecRetryAllRun_(false);
  }catch(e){
    Logger.log('Очередь повторов canceled: '+mtsRecRetryAllSafeText_(e));
    throw e;
  }
}
function mtsRecRetryCanceledAllStop(){
  try{
    const ui=SpreadsheetApp.getUi();
    const s=mtsRecRetryAllRead_();
    if(!s){ui.alert('Нет активной очереди повторов canceled.');return;}
    if(ui.alert('Остановить очередь canceled',
      'Остановить только будущие повторные запуски?\n'+
      'Уже отправленные запросы на конвертацию продолжат работу в МТС.',
      ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
    const lock=LockService.getScriptLock();
    if(!lock.tryLock(20000))throw Error('Сейчас выполняется другая операция.');
    try{
      const current=mtsRecRetryAllRead_();
      if(current){
        mtsRecRetryAllProps_().deleteProperty(MTS_REC_RETRY_ALL.key);
        mtsRecRetryAllClearTriggers_();
        mtsRecRetryAllAudit_(current,'остановлено','Остановлено пользователем.');
      }
    }finally{lock.releaseLock();}
    ui.alert('Очередь остановлена. Уже принятые МТС конвертации не отменены.');
  }catch(e){mtsRoomsError_(e);}
}
