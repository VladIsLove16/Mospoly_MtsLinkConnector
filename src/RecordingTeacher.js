/**
 * Attribution of an original MTS recording to a teacher.
 *
 * A DISCIPLINE is not an identity: a single subject can have several
 * teachers. Only the exact permanent meeting sessionId stored with each
 * record can connect it to the master sheet. One unique name -> fill;
 * multiple names -> leave blank for human confirmation.
 *
 * No attempt is made to equate the room OWNER / event creator with teacher.
 */
const MTS_REC_TEACHER=Object.freeze({
  key:'MTS_RECORD_TEACHER_BACKFILL_V1',
  handler:'mtsRecTeacherBackfillContinue',
  maxMs:210000,
  marginMs:15000,
  chunk:100
});
function mtsRecTeacherUnique_(input){
  const candidates=(Array.isArray(input)?input:[input])
    .map(x=>String(x==null?'':x).trim()).filter(Boolean);
  if(!candidates.length)return '';
  // One cell with multiple persons is NOT proof of which teacher led a
  // particular recording. Be deliberately conservative.
  if(candidates.some(x=>/[\r\n;,\/]|(?:\s+(?:и|and|&)\s+)/i.test(x)))
    return '';
  const seen=new Set(),distinct=[];
  for(const item of candidates){
    const key=item.replace(/\s+/g,' ').trim().toLowerCase();
    if(!seen.has(key)){seen.add(key);distinct.push(item.replace(/\s+/g,' '));}
  }
  return distinct.length===1?distinct[0]:'';
}
function mtsRecTeacherCandidates_(input){
  const candidates=(Array.isArray(input)?input:[input])
    .map(x=>String(x==null?'':x).trim()).filter(Boolean);
  if(!candidates.length)return {kind:'missing',value:''};
  const only=mtsRecTeacherUnique_(candidates);
  return only?{kind:'unique',value:only}:{kind:'ambiguous',value:''};
}
/**
 * Snapshot of verified permanent session IDs and teacher cells.
 * Never join by discipline text, email of account owner, or record filename.
 */
function mtsRecTeacherIndex_(){
  const sh=mtsAutoMaster_(),h=mtsRoomsHeaderMap_(sh);
  const linkCol=(h['ссылка']||[])[0],teacherCols=h['преподаватель']||[];
  if(!linkCol)throw Error('В основном листе нет столбца «ссылка».');
  const index=new Map(),n=sh.getLastRow()-1;
  if(n<=0)return index;
  const notes=sh.getRange(2,linkCol,n,1).getNotes();
  const rows=sh.getRange(2,1,n,sh.getLastColumn()).getDisplayValues();
  for(let i=0;i<n;i++){
    const note=String(notes[i][0]||'');
    if(!note.startsWith(MTS_ROOMS.statePrefix))continue;
    let state;
    try{state=JSON.parse(note.slice(MTS_ROOMS.statePrefix.length));}catch(_){continue;}
    const sid=String(state&&state.sessionId||'');
    if(!/^\d+$/.test(sid))continue;
    const storedLink=String(state.link||'').trim(),
      liveLink=String(rows[i][linkCol-1]||'').trim();
    if(!liveLink||(storedLink&&storedLink!==liveLink))continue;
    const teacher=mtsRecTeacherCandidates_(teacherCols.map(c=>rows[i][c-1]));
    if(index.has(sid)){
      // Duplicate session IDs or conflicting main-sheet rows must never
      // be resolved by arbitrary row order.
      index.set(sid,{kind:'ambiguous',value:''});
    }else index.set(sid,teacher);
  }
  return index;
}
function mtsRecTeacherFingerprint_(index){
  const data=JSON.stringify([...index].sort((a,b)=>a[0].localeCompare(b[0]))
    .map(([sid,t])=>[sid,t.kind,t.value]));
  const digest=Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,data);
  return Utilities.base64EncodeWebSafe(digest);
}
function mtsRecTeacherState_(){
  const raw=PropertiesService.getScriptProperties().getProperty(MTS_REC_TEACHER.key);
  if(!raw)return null;
  let state;
  try{state=JSON.parse(raw);}catch(_){throw Error('Повреждён курсор преподавателей.');}
  if(!state||state.version!==1||!state.runId||!state.signature||
     !Number.isSafeInteger(state.next)||state.next<2||
     !Number.isSafeInteger(state.lastRow)||state.lastRow<1||
     !Number.isSafeInteger(state.sheetId)||!state.totals)
    throw Error('Неверный курсор дозаполнения преподавателей.');
  return state;
}
function mtsRecTeacherAudit_(state,status,detail){
  if(typeof mtsAuditWrite_!=='function')return;
  try{mtsAuditWrite_(new Date(),state.runId,'преподаватели записей',status,
    String(detail||'').slice(0,650),'Преподаватели записей','','',
    'дозаполнение метаданных');}
  catch(e){Logger.log('Не удалось записать отчёт преподавателей: '+String(e.message||e));}
}
function mtsRecTeacherRemoveTrigger_(){
  for(const t of ScriptApp.getProjectTriggers())
    if(t.getHandlerFunction()===MTS_REC_TEACHER.handler)
      ScriptApp.deleteTrigger(t);
}
function mtsRecTeacherSchedule_(){
  if(ScriptApp.getProjectTriggers().some(t=>
    t.getHandlerFunction()===MTS_REC_TEACHER.handler))return;
  ScriptApp.newTrigger(MTS_REC_TEACHER.handler).timeBased().after(60000).create();
}
function mtsRecTeacherSummary_(state){
  const t=state.totals,total=Math.max(0,state.lastRow-1);
  return 'Обработано строк: '+t.scanned+' из '+total+
    '; заполнено преподавателей: '+t.filled+
    '; уже заполнено: '+t.existing+
    '; несколько кандидатов: '+t.ambiguous+
    '; преподаватель не указан: '+t.missing+
    '; сессия не найдена: '+t.unmatched;
}
function mtsRecTeacherBackfillRun_(continued){
  const props=PropertiesService.getScriptProperties(),lock=LockService.getScriptLock();
  if(!lock.tryLock(20000))throw Error('Дозаполнение преподавателей уже выполняется.');
  let state=null;
  try{
    if(continued)mtsRecTeacherRemoveTrigger_();
    state=mtsRecTeacherState_();
    if(!state)return {skipped:true};
    const index=mtsRecTeacherIndex_();
    if(mtsRecTeacherFingerprint_(index)!==state.signature)
      throw Error('Список встреч или преподавателей изменился со старта. '+
        'Автопродолжение остановлено. Повторите команду после проверки.');
    const sh=mtsRecSheet_();
    if(sh.getSheetId()!==state.sheetId)
      throw Error('Изменился лист «МТС Записи». Дозаполнение остановлено.');
    const cols=mtsRecColumns_(sh),idCol=cols[mtsRoomsNormalize_('ID сессии')],
      teacherCol=cols[mtsRoomsNormalize_('Преподаватель')];
    if(!idCol||!teacherCol)
      throw Error('Не найдены столбцы «ID сессии» или «Преподаватель».');
    const stop=Date.now()+MTS_REC_TEACHER.maxMs;
    let processed=0;
    while(state.next<=state.lastRow&&
          Date.now()<stop-MTS_REC_TEACHER.marginMs){
      if(sh.getLastRow()<state.next)
        throw Error('Изменились строки листа во время дозаполнения. '+
          'Нужна повторная проверка.');
      const end=Math.min(state.lastRow,sh.getLastRow(),
        state.next+MTS_REC_TEACHER.chunk-1);
      // Read one contiguous block for efficient Apps Script/Sheets calls.
      const values=sh.getRange(state.next,1,end-state.next+1,
        sh.getLastColumn()).getDisplayValues();
      for(const row of values){
        if(Date.now()>=stop-MTS_REC_TEACHER.marginMs)break;
        const existing=String(row[teacherCol-1]||'').trim();
        const sid=String(row[idCol-1]||'').trim();
        const item=index.get(sid);
        if(existing)state.totals.existing++;
        else if(!item)state.totals.unmatched++;
        else if(item.kind==='ambiguous')state.totals.ambiguous++;
        else if(item.kind==='missing')state.totals.missing++;
        else if(item.kind==='unique'){
          // Re-read the cell immediately before a write. A manually set
          // value must never be overwritten by background continuation.
          const cell=sh.getRange(state.next,teacherCol);
          const formula=typeof cell.getFormula==='function'?
            String(cell.getFormula()||''):'';
          if(!cell.getDisplayValue().trim()&&!formula){
            cell.setValue(item.value);
            state.totals.filled++;
          }else state.totals.existing++;
        }
        state.totals.scanned++;state.next++;processed++;
        props.setProperty(MTS_REC_TEACHER.key,JSON.stringify(state));
      }
    }
    const complete=state.next>state.lastRow;
    const summary=mtsRecTeacherSummary_(state)+(complete?
      '; готово':'; продолжение со строки '+state.next);
    mtsRecTeacherAudit_(state,complete?'завершено':'продолжение',summary);
    if(complete){
      props.deleteProperty(MTS_REC_TEACHER.key);
      mtsRecTeacherRemoveTrigger_();
    }else mtsRecTeacherSchedule_();
    if(!continued)
      SpreadsheetApp.getUi().alert('Дозаполнение преподавателей',
        summary+'\nНезаполненные и неоднозначные записи нужно проверить вручную. '+
        'Никакие существующие имена не заменены.'+
        (complete?'':'\nПродолжение запланировано автоматически.'),
        SpreadsheetApp.getUi().ButtonSet.OK);
    return {complete,processed,next:state.next,totals:state.totals};
  }catch(e){
    if(state)mtsRecTeacherAudit_(state,'ошибка',String(e.message||e));
    if(continued)throw e;
    SpreadsheetApp.getUi().alert('Дозаполнение преподавателей остановлено: '+
      String(e.message||e));
    return {error:true};
  }finally{lock.releaseLock();}
}
function mtsRecTeacherBackfillFromMenu(){
  const ui=SpreadsheetApp.getUi();
  let index,sh,existing;
  try{
    index=mtsRecTeacherIndex_();
    sh=mtsRecSheet_();
    existing=mtsRecTeacherState_();
  }catch(e){ui.alert('Дозаполнение не подготовлено: '+String(e.message||e));return {error:true};}
  if(sh.getLastRow()<2&&!existing){ui.alert('Нет записей для дозаполнения.');return;}
  const signature=mtsRecTeacherFingerprint_(index);
  const reset=!!existing&&(existing.signature!==signature||
    existing.sheetId!==sh.getSheetId());
  const question=reset?
    'Основной лист или список преподавателей изменился. '+
    'Начать проверку заново, сохраняя уже заполненные значения?':
    existing?'Продолжить со строки '+existing.next+'?':
      'Дозаполнить пустой столбец «Преподаватель» по ID постоянной встречи?';
  if(ui.alert('Дозаполнение преподавателей — весь лист',
    question+'\nЕсли у встречи указано несколько преподавателей, '+
    'имя не выбирается наугад. Все уже заполненные значения сохраняются.'+
    '\nМТС API, конвертация и Яндекс Диск не вызываются.',
    ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
  if(!existing||reset){
    const lock=LockService.getScriptLock();
    if(!lock.tryLock(20000))throw Error('Дозаполнение уже выполняется.');
    try{
      mtsRecTeacherRemoveTrigger_();
      const state={version:1,runId:'teachers-'+Utilities.getUuid(),
        sheetId:sh.getSheetId(),signature,next:2,lastRow:sh.getLastRow(),
        totals:{scanned:0,filled:0,existing:0,ambiguous:0,missing:0,unmatched:0}};
      PropertiesService.getScriptProperties().setProperty(MTS_REC_TEACHER.key,
        JSON.stringify(state));
    }finally{lock.releaseLock();}
  }
  return mtsRecTeacherBackfillRun_(false);
}
function mtsRecTeacherBackfillContinue(){return mtsRecTeacherBackfillRun_(true);}
