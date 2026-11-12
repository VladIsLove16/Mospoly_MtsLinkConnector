/**
 * Inline, safe diagnosis of MTS conversion failures on "МТС Записи".
 *
 * The existing conversion status is authoritative for queue eligibility.
 * Diagnostic columns are EXPLANATORY ONLY, never an invitation to
 * automatically repeat canceled/failed or unknown-outcome POST requests.
 *
 * No diagnostic worksheets; historical changes are journaled in "МТС Журнал".
 */
const MTS_REC_DIAG=Object.freeze({
  key:'MTS_REC_DIAGNOSTICS_V1',
  handler:'mtsRecDiagContinue',
  maxMs:210000,
  reserveMs:18000,
  chunk:80
});
function mtsRecDiagProblem_(value){
  const s=String(value||'').trim().toLowerCase();
  return /^(?:failed|canceled|cancelled|error)$/.test(s)||
    /^ошибка запуска/i.test(s)||/^запрос отправлен/i.test(s);
}
function mtsRecDiagSanitize_(value,max){
  return String(value==null?'':value)
    .replace(/https?:\/\/\S+/gi,'[URL]')
    .replace(/(?:token|authorization|secret)\s*[:=]\s*\S+/gi,'[скрыто]')
    .replace(/bearer\s+[a-z0-9._~-]+/gi,'Bearer [скрыто]')
    .replace(/\s+/g,' ').slice(0,max||170).trim();
}
function mtsRecDiagSafeReason_(info){
  if(!info||typeof info!=='object')return '';
  const raw=[info.errorMessage,info.reason,info.message,
    typeof info.error==='string'?info.error:'']
    .find(v=>typeof v==='string'&&v.trim());
  if(!raw)return '';
  return mtsRecDiagSanitize_(raw);
}
function mtsRecDiagClassify_(local,remote,reason){
  const status=String(local||'').trim().toLowerCase(),
    current=String(remote||'').trim().toLowerCase(),
    extra=reason?'; сообщение API: '+reason:'';
  if(current&&status!==current){
    return {
      message:'Расхождение статусов: таблица «'+(local||'не указан')+
        '», МТС Линк «'+current+'»'+extra,
      action:'Проверить конвертацию',kind:'mismatch'
    };
  }
  if(status==='canceled'||status==='cancelled'){
    return {message:'Конвертация отменена (canceled). '+
      (reason?'Сообщение МТС: '+reason:'Причина отмены не подтверждена API.'),
      action:'Проверить вручную',kind:'manual'};
  }
  if(status==='failed'||status==='error'){
    return {message:'Конвертация завершилась ошибкой ('+status+'). '+
      (reason?'Сообщение МТС: '+reason:'Причина не указана в API.'),
      action:'Проверить вручную',kind:'manual'};
  }
  if(/^ошибка запуска/i.test(status))
    return {message:'Ошибка отправки запроса на конвертацию. '+
      (reason||'Не исключено, что МТС принял запрос без ответа.'),
      action:'Проверить запуск в МТС',kind:'manual'};
  if(/^запрос отправлен/i.test(status))
    return {message:'Неизвестен результат отправки запроса. '+
      'Нельзя безопасно создавать вторую конвертацию без проверки.',
      action:'Проверить запуск в МТС',kind:'manual'};
  if(status==='completed')
    return {message:'',action:'',kind:'resolved'};
  return {message:'',action:'',kind:'none'};
}
function mtsRecDiagColumns_(sh){
  const map=mtsRecColumns_(sh),out={};
  for(const name of ['ID записи','ID конвертации','Статус конвертации',
    'МТС: диагностика','МТС: действие','МТС: проверено']){
    out[name]=map[mtsRoomsNormalize_(name)]||0;
    if(!out[name])throw Error('Для диагностики отсутствует столбец «'+name+'».');
  }
  return out;
}
function mtsRecDiagDate_(){
  return Utilities.formatDate(new Date(),'Europe/Moscow','yyyy-MM-dd HH:mm:ss');
}
function mtsRecDiagLog_(c,status,reason){
  if(typeof mtsRecordingAuditEvent_==='function'){
    try{mtsRecordingAuditEvent_('Диагностика конвертации',c,status,
      String(reason||'').slice(0,350));}
    catch(e){Logger.log('Не удалось записать диагностику в журнал: '+
      String(e.message||e).slice(0,120));}
  }
}
/** Write only diagnostic fields. Manual source values are never altered. */
function mtsRecDiagWrite_(c,diagnosis,forceTimestamp){
  const oldText=c.get('МТС: диагностика'),oldAction=c.get('МТС: действие');
  const message=String(diagnosis.message||'').slice(0,500),
    action=String(diagnosis.action||'').slice(0,90);
  const different=oldText!==message||oldAction!==action;
  if(!different&&!forceTimestamp)return false;
  const cols=mtsRecDiagColumns_(c.sh);
  for(const colName of ['МТС: диагностика','МТС: действие','МТС: проверено']){
    const cell=c.sh.getRange(c.row,cols[colName]);
    if(typeof cell.getFormula==='function'&&cell.getFormula())
      throw Error('Диагностический столбец «'+colName+
        '» содержит формулу в строке '+c.row+'; значения не изменялись.');
  }
  if(oldText!==message)c.set('МТС: диагностика',message);
  if(oldAction!==action)c.set('МТС: действие',action);
  c.set('МТС: проверено',mtsRecDiagDate_());
  if(different&&message)mtsRecDiagLog_(c,
    diagnosis.kind==='mismatch'?'расхождение':'требует внимания',message);
  else if(different&&oldText)mtsRecDiagLog_(c,'устранено',
    'Прежняя диагностическая ошибка больше не актуальна');
  return different;
}
/**
 * Called when a normal explicit or scheduled conversion check reports
 * a new state. No extra MTS network requests are issued.
 */
function mtsRecDiagObserve_(c,info,details){
  const status=c.get('Статус конвертации');
  const problem=mtsRecDiagProblem_(status);
  const previous=!!c.get('МТС: диагностика')||!!c.get('МТС: действие');
  if(!problem&&!previous)return {skipped:true};
  const reason=mtsRecDiagSafeReason_(info)||
    (problem&&/^ошибка запуска/i.test(status)?
      mtsRecDiagSanitize_(details):'');
  const diagnosis=mtsRecDiagClassify_(status,'',reason);
  // Clear stale diagnostic text after a successful operation. A fresh
  // read of the authoritative source will follow the ordinary scheduler.
  return {updated:mtsRecDiagWrite_(c,diagnosis,false),
    kind:diagnosis.kind};
}
/**
 * Manual exact GET by conversion ID. Never POST or change conversion
 * status; remote/local disagreement remains visible for investigation.
 */
function mtsRecDiagCheck_(c){
  const local=c.get('Статус конвертации');
  if(!mtsRecDiagProblem_(local)){
    if(c.get('МТС: диагностика')||c.get('МТС: действие')){
      const result=mtsRecDiagClassify_(local,'','');
      return {...result,api:false};
    }
    return {kind:'skip',message:'',action:'',api:false};
  }
  const id=c.get('ID конвертации'),recordId=c.get('ID записи');
  if(!/^\d+$/.test(id)){
    const result=mtsRecDiagClassify_(local,'','');
    return {...result,
      message:result.message+' Нет числового ID конвертации для запроса API.',
      api:false};
  }
  let info;
  try{
    info=mtsRoomsApi_('get','records/conversions/'+encodeURIComponent(id));
  }catch(e){
    const code=Number(e&&e.httpCode)||0;
    if([401,403,429].includes(code))return {
      kind:'blocked',api:true,httpCode:code,
      message:'Проверка API остановлена: HTTP '+code,
      action:'Проверить доступ к API'};
    const hint=mtsRecDiagSanitize_(e&&e.message||e,150);
    return {kind:'apiError',api:true,
      message:'Не удалось проверить ID конвертации '+id+': '+hint,
      action:'Повторить диагностику'};
  }
  const returnedId=info&&info.id!=null?String(info.id):'';
  const returnedRecord=info&&info.recordFileId!=null?String(info.recordFileId):'';
  if((returnedId&&returnedId!==id)||
     (returnedRecord&&/^\d+$/.test(recordId)&&returnedRecord!==recordId))
    return {kind:'mismatch',api:true,
      message:'API вернул конвертацию, не совпадающую с ID записи/конвертации в таблице.',
      action:'Проверить вручную'};
  const remote=String(info&&info.state||'').trim().toLowerCase();
  if(!remote)return {kind:'apiError',api:true,
    message:'МТС API не сообщил состояние конвертации '+id+'.',
    action:'Повторить диагностику'};
  return {...mtsRecDiagClassify_(local,remote,mtsRecDiagSafeReason_(info)),
    api:true,remote};
}
function mtsRecDiagFingerprint_(sh,lastRow){
  const cols=mtsRecDiagColumns_(sh),min=Math.min(
    cols['ID записи'],cols['ID конвертации']),
    max=Math.max(cols['ID записи'],cols['ID конвертации']);
  const rows=lastRow<2?[]:sh.getRange(2,min,lastRow-1,max-min+1)
    .getDisplayValues();
  const keys=rows.map(row=>[
    String(row[cols['ID записи']-min]||''),
    String(row[cols['ID конвертации']-min]||'')
  ]);
  return Utilities.base64EncodeWebSafe(Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,JSON.stringify(keys)));
}
function mtsRecDiagProps_(){return PropertiesService.getScriptProperties();}
function mtsRecDiagState_(){
  const raw=mtsRecDiagProps_().getProperty(MTS_REC_DIAG.key);
  if(!raw)return null;
  let s;
  try{s=JSON.parse(raw);}catch(_){throw Error('Повреждён курсор диагностики.');}
  if(!s||s.version!==1||!s.runId||!s.fingerprint||
     !Number.isSafeInteger(s.next)||s.next<2||
     !Number.isSafeInteger(s.lastRow)||s.lastRow<1||
     !Number.isSafeInteger(s.sheetId)||!s.stats)
    throw Error('Неверный курсор диагностики конвертаций.');
  return s;
}
function mtsRecDiagClearTrigger_(){
  for(const t of ScriptApp.getProjectTriggers())
    if(t.getHandlerFunction()===MTS_REC_DIAG.handler)ScriptApp.deleteTrigger(t);
}
function mtsRecDiagSchedule_(){
  if(ScriptApp.getProjectTriggers().some(t=>
      t.getHandlerFunction()===MTS_REC_DIAG.handler))return;
  ScriptApp.newTrigger(MTS_REC_DIAG.handler).timeBased().after(60000).create();
}
function mtsRecDiagSummary_(s){
  const t=s.stats;
  return 'Просмотрено строк: '+t.scanned+' из '+Math.max(0,s.lastRow-1)+
    '; проблемных: '+t.problems+'; подтверждено в API: '+t.apiChecked+
    '; требуют ручной проверки: '+t.manual+
    '; расхождений статусов: '+t.mismatch+
    '; ошибок API: '+t.apiError+
    '; обновлено диагностик: '+t.updated;
}
function mtsRecDiagRun_(continued){
  const p=mtsRecDiagProps_(),lock=LockService.getScriptLock();
  if(!lock.tryLock(20000))throw Error('Диагностика: выполняется другой процесс.');
  let state=null;
  try{
    if(continued)mtsRecDiagClearTrigger_();
    state=mtsRecDiagState_();
    if(!state)return {skipped:true};
    const sh=mtsRecSheet_(),cols=mtsRecDiagColumns_(sh);
    if(sh.getSheetId()!==state.sheetId||sh.getLastRow()!==state.lastRow||
       mtsRecDiagFingerprint_(sh,state.lastRow)!==state.fingerprint)
      throw Error('Состав или ID записей изменился. Для безопасности '+
        'запустите диагностику заново.');
    let processed=0,blocked=false;
    const stop=Date.now()+MTS_REC_DIAG.maxMs;
    while(state.next<=state.lastRow&&Date.now()<stop-MTS_REC_DIAG.reserveMs){
      const end=Math.min(state.lastRow,state.next+MTS_REC_DIAG.chunk-1);
      const raw=sh.getRange(state.next,1,end-state.next+1,sh.getLastColumn())
        .getDisplayValues();
      for(const values of raw){
        if(Date.now()>=stop-MTS_REC_DIAG.reserveMs)break;
        const row=state.next,
          status=String(values[cols['Статус конвертации']-1]||''),
          oldDiag=String(values[cols['МТС: диагностика']-1]||''),
          oldAction=String(values[cols['МТС: действие']-1]||'');
        if(mtsRecDiagProblem_(status)||oldDiag||oldAction){
          const c=mtsRecContext_(sh,row);
          const result=mtsRecDiagCheck_(c);
          if(result.kind==='blocked'){
            blocked=true;state.stats.apiError++;
            break; // no automatic retries against HTTP 401/403/429
          }
          if(result.kind!=='skip'){
            if(mtsRecDiagProblem_(status))state.stats.problems++;
            if(result.api){
              if(result.kind==='apiError')state.stats.apiError++;
              else state.stats.apiChecked++;
            }
            if(result.kind==='manual')state.stats.manual++;
            if(result.kind==='mismatch')state.stats.mismatch++;
            if(mtsRecDiagWrite_(c,result,true))state.stats.updated++;
          }
        }
        state.next++;processed++;state.stats.scanned++;
        p.setProperty(MTS_REC_DIAG.key,JSON.stringify(state));
      }
      if(blocked)break;
    }
    const complete=state.next>state.lastRow;
    const summary=mtsRecDiagSummary_(state)+
      (complete?'; проверка завершена':blocked?
        '; остановлено из-за доступа/лимита API':
        '; продолжение со строки '+state.next);
    if(typeof mtsAuditWrite_==='function')
      try{mtsAuditWrite_(new Date(),state.runId,'диагностика конвертаций',
        complete?'завершено':blocked?'ошибка':'продолжение',summary,
        'Диагностика конвертаций','','','ручной полный лист');}
      catch(e){Logger.log('Диагностика: не удалось записать итог в журнал.');}
    if(complete){
      p.deleteProperty(MTS_REC_DIAG.key);
      mtsRecDiagClearTrigger_();
    }else if(!blocked)mtsRecDiagSchedule_();
    if(!continued)SpreadsheetApp.getUi().alert('Диагностика конвертаций',
      summary+'\nПоля «Статус конвертации», ID, MP4 и Яндекс не менялись.'+
      (blocked?'\nПроверьте API и повторите команду для продолжения.':
        complete?'':'\nПродолжение запланировано автоматически.'),
      SpreadsheetApp.getUi().ButtonSet.OK);
    return {complete,blocked,next:state.next,processed,stats:state.stats};
  }catch(e){
    if(continued)throw e;
    SpreadsheetApp.getUi().alert('Диагностика остановлена: '+String(e.message||e));
    return {error:true};
  }finally{lock.releaseLock();}
}
function mtsRecDiagFromMenu(){
  const ui=SpreadsheetApp.getUi();
  let state,sh;
  try{sh=mtsRecSheet_();state=mtsRecDiagState_();}
  catch(e){ui.alert('Диагностика недоступна: '+String(e.message||e));return {error:true};}
  if(sh.getLastRow()<2){ui.alert('На листе «МТС Записи» нет записей.');return;}
  const current=mtsRecDiagFingerprint_(sh,sh.getLastRow());
  const reset=!!state&&(state.sheetId!==sh.getSheetId()||
    state.lastRow!==sh.getLastRow()||state.fingerprint!==current);
  const prompt=reset?'Состав записей изменился. Начать проверку заново?':
    state?'Продолжить диагностику со строки '+state.next+'?':
      'Проверить ошибки конвертации во всех '+(sh.getLastRow()-1)+
      ' строках листа «МТС Записи»?\n'+
      'Для canceled, failed и неоднозначных запусков будет запрошен статус в API.';
  if(ui.alert('Диагностика конвертаций — весь лист',
    prompt+'\nБудут обновлены только столбцы диагностики и «МТС Журнал».'+
    '\nКонвертация, повторные запросы, Яндекс и удаление НЕ запускаются.',
    ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
  if(!state||reset){
    const lock=LockService.getScriptLock();
    if(!lock.tryLock(20000))throw Error('Другой процесс уже выполняется.');
    try{
      mtsRecDiagClearTrigger_();
      state={version:1,runId:'diag-'+Utilities.getUuid(),
        sheetId:sh.getSheetId(),lastRow:sh.getLastRow(),next:2,
        fingerprint:current,stats:{scanned:0,problems:0,apiChecked:0,
          manual:0,mismatch:0,apiError:0,updated:0}};
      mtsRecDiagProps_().setProperty(MTS_REC_DIAG.key,JSON.stringify(state));
    }finally{lock.releaseLock();}
  }
  return mtsRecDiagRun_(false);
}
function mtsRecDiagContinue(){return mtsRecDiagRun_(true);}
