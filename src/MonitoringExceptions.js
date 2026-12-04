/**
 * Operator-managed exceptions for the disposable "МТС Контроль" view.
 *
 * Never changes partner rows, MTS recording states, MP4/Yandex operations or
 * automatic safety gates. History is append-only in "МТС Исключения".
 * Only partner reconciliation findings may be acknowledged/temporarily hidden.
 */
const MTS_EXCEPTIONS=Object.freeze({
  sheet:'МТС Исключения',
  headers:['Время','Код проблемы','Решение','Причина','До даты',
    'Кто','Этап','Источник','Объект','Описание'],
  allowed:'Допустимо',
  permanent:'Допустимо постоянно',
  waiting:'Ожидает',
  open:'Открыто',
  resolved:'Решено',
  review:'Пересмотреть',
  allowedDays:30,
  maxDays:90,
  maxReconcileEvents:20
});
function mtsExceptionKey_(row){
  // Do not include generated timestamp, row order or display-only action.
  // Any change in source, record ID, state or diagnostic content invalidates
  // the old acknowledgement. Store full compound key (no hash collisions).
  return JSON.stringify([row[1],row[2],row[3],row[4],row[5],row[6],row[9]]);
}
function mtsExceptionSheet_(book,create){
  let sh=book.getSheetByName(MTS_EXCEPTIONS.sheet);
  if(!sh){
    if(!create)return null;
    sh=book.insertSheet(MTS_EXCEPTIONS.sheet);
    sh.getRange(1,1,1,MTS_EXCEPTIONS.headers.length)
      .setValues([MTS_EXCEPTIONS.headers]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }else{
    const actual=sh.getRange(1,1,1,MTS_EXCEPTIONS.headers.length)
      .getDisplayValues()[0];
    if(actual.some((v,i)=>v!==MTS_EXCEPTIONS.headers[i]))
      throw Error('На листе «МТС Исключения» изменены заголовки. '+
        'История не затронута; восстановите исходные заголовки.');
  }
  return sh;
}
function mtsExceptionLatest_(book){
  const sh=mtsExceptionSheet_(book,false),result=new Map();
  if(!sh||sh.getLastRow()<2)return result;
  const data=sh.getRange(2,1,sh.getLastRow()-1,
    MTS_EXCEPTIONS.headers.length).getDisplayValues();
  data.forEach((row,i)=>{
    const key=String(row[1]||'').trim();
    if(!key)return;
    result.set(key,{key,row:i+2,status:String(row[2]||'').trim(),
      until:String(row[4]||'').trim(),stage:String(row[6]||'').trim(),
      source:String(row[7]||'').trim(),ref:String(row[8]||'').trim()});
  });
  return result;
}
function mtsExceptionToday_(){
  return Utilities.formatDate(new Date(),'Europe/Moscow','yyyy-MM-dd');
}
function mtsExceptionValidDate_(value){
  const match=/^(\d{4})-(\d{2})-(\d{2})$/.exec(String(value||'').trim());
  if(!match)throw Error('Укажите дату в формате ГГГГ-ММ-ДД.');
  const [year,month,day]=match.slice(1).map(Number);
  const date=new Date(Date.UTC(year,month-1,day));
  if(date.getUTCFullYear()!==year||date.getUTCMonth()+1!==month||
     date.getUTCDate()!==day)throw Error('Некорректная календарная дата.');
  const today=mtsExceptionToday_();
  if(value<=today)throw Error('Дата пересмотра должна быть позже сегодняшней.');
  const limit=new Date(Date.parse(today+'T00:00:00Z')+
    MTS_EXCEPTIONS.maxDays*86400000).toISOString().slice(0,10);
  if(value>limit)
    throw Error('Срок пересмотра не должен превышать '+MTS_EXCEPTIONS.maxDays+' дней.');
  return value;
}
function mtsExceptionDefaultReview_(){
  return new Date(Date.parse(mtsExceptionToday_()+'T00:00:00Z')+
    MTS_EXCEPTIONS.allowedDays*86400000).toISOString().slice(0,10);
}
function mtsExceptionActor_(){
  try{
    return Session.getEffectiveUser().getEmail()||
      Session.getActiveUser().getEmail()||'не указан';
  }catch(_){return 'не указан';}
}
/** Caller owns ScriptLock. History events are append-only, never update rows. */
function mtsExceptionAppend_(book,row,status,reason,until,actor){
  const sh=mtsExceptionSheet_(book,true);
  const key=mtsExceptionKey_(row),at=new Date();
  const event=[at,key,status,String(reason||'').slice(0,500),
    until||'',String(actor||'система').slice(0,150),
    String(row[1]||''),String(row[2]||''),
    String(row[3]||'')+' / '+String(row[4]||''),
    String(row[5]||'')+': '+String(row[6]||'')];
  sh.appendRow(event);
  if(typeof mtsAuditWrite_==='function'){
    try{
      mtsAuditWrite_(at,'','исключения',status,
        String(row[3]||'')+'; '+String(reason||'').slice(0,180),
        'Мониторинг','',String(actor||''),'МТС Контроль');
    }catch(e){Logger.log('Не удалось записать аудит исключения.');}
  }
  return {key,status,until};
}
function mtsExceptionRowFromKey_(key){
  let v;
  try{v=JSON.parse(key);}catch(_){throw Error('Повреждён код исключения.');}
  if(!Array.isArray(v)||v.length!==7||v.some(x=>typeof x!=='string'))
    throw Error('Некорректный код исключения.');
  return ['Проблема',v[0],v[1],v[2],v[3],v[4],v[5],'','',v[6]];
}
function mtsExceptionFilter_(book,summary){
  const latest=mtsExceptionLatest_(book),now=mtsExceptionToday_();
  const visible=summary.rows.filter(row=>{
    if(row[0]!=='Проблема')return true;
    const entry=latest.get(mtsExceptionKey_(row));
    return !(entry&&
      [MTS_EXCEPTIONS.allowed,MTS_EXCEPTIONS.waiting,MTS_EXCEPTIONS.permanent].includes(entry.status)&&
      (entry.status===MTS_EXCEPTIONS.permanent||entry.until>now));
  });
  return {...summary,rows:visible,
    problems:visible.filter(row=>row[0]==='Проблема').length,
    active:visible.filter(row=>row[0]==='В работе').length,
    hidden:summary.rows.length-visible.length};
}
/**
 * Scheduled reconciliation only closes issues after reliable full evidence.
 * Partner snapshot is truncated to maxConflicts/maxWarnings in memory, so
 * missing items from an incomplete or stale scan prove NOTHING.
 * All events are preserved and write only to the exception ledger.
 */
function mtsExceptionReconcile_(book,rows){
  const latest=mtsExceptionLatest_(book);
  if(!latest.size)return {resolved:0,review:0};
  const keys=new Set(rows.filter(r=>r[0]==='Проблема')
    .map(mtsExceptionKey_));
  const now=mtsExceptionToday_();
  const recordings=book.getSheetByName(MTS_REC.sheetName);
  const snapshot=mtsMonitorPartnerRead_();
  const goodPartner=!!(snapshot&&snapshot.status==='checked'&&
    Number.isFinite(Date.parse(snapshot.at))&&
    Date.now()-Date.parse(snapshot.at)<=36*3600000&&
    Date.now()>=Date.parse(snapshot.at)-60000&&
    // A completed-looking partial page is NOT a full partner reconciliation.
    // The sync planner may return scanned < total with no visible conflicts.
    Number.isFinite(Number(snapshot.checked))&&
    Number.isFinite(Number(snapshot.total))&&
    Number(snapshot.checked)===Number(snapshot.total)&&
    snapshot.conflictCount===snapshot.conflicts.length&&
    snapshot.warningCount===snapshot.warnings.length);
  let resolved=0,review=0;
  for(const entry of latest.values()){
    // Bound sheet writes during a short 10-minute monitoring tick.
    // Remaining cases will be reconciled by subsequent invocations.
    if(resolved+review>=MTS_EXCEPTIONS.maxReconcileEvents)break;
    if(![MTS_EXCEPTIONS.allowed,MTS_EXCEPTIONS.waiting,MTS_EXCEPTIONS.permanent,
      MTS_EXCEPTIONS.open].includes(entry.status))continue;
    if(!keys.has(entry.key)){
      if(entry.stage==='Сверка партнёров'&&!goodPartner)continue;
      if((entry.stage==='Конвертация'||entry.stage==='Архивирование')&&
         !recordings)continue;
      if(entry.stage==='Автоматизация')continue;
      // Avoid guessing about unrecognized monitor producers.
      if(!['Сверка партнёров','Конвертация','Архивирование'].includes(entry.stage))
        continue;
      mtsExceptionAppend_(book,mtsExceptionRowFromKey_(entry.key),
        MTS_EXCEPTIONS.resolved,'Больше не обнаружено при полной сверке',
        '', 'система');
      resolved++;
    }else if([MTS_EXCEPTIONS.allowed,MTS_EXCEPTIONS.waiting,MTS_EXCEPTIONS.permanent]
        .includes(entry.status)&&entry.status!==MTS_EXCEPTIONS.permanent&&entry.until<=now){
      mtsExceptionAppend_(book,mtsExceptionRowFromKey_(entry.key),
        MTS_EXCEPTIONS.review,'Истёк срок согласованного исключения',
        '', 'система');
      review++;
    }
  }
  return {resolved,review};
}
function mtsExceptionLock_(fn){
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(5000))throw Error('Мониторинг занят другой операцией. Повторите позже.');
  try{return fn();}finally{lock.releaseLock();}
}
function mtsExceptionSelectedControl_(book){
  const sh=SpreadsheetApp.getActiveSheet();
  if(sh.getName()!==MTS_MONITOR.sheet)
    throw Error('Выделите проблему на листе «МТС Контроль».');
  const range=SpreadsheetApp.getActiveRange();
  if(!range||range.getRow()<5)
    throw Error('Выделите строку с проблемой ниже заголовка.');
  if(range.getNumRows()>1)
    throw Error('Выберите одну строку проблемы, а не диапазон.');
  const row=sh.getRange(range.getRow(),1,1,MTS_MONITOR.header.length)
    .getDisplayValues()[0];
  if(row[0]!=='Проблема')
    throw Error('Выберите строку со статусом «Проблема».');
  if(row[1]!=='Сверка партнёров')
    throw Error('На первом этапе согласовываются только замечания партнёров. '+
      'Ошибки МТС/Яндекса должны оставаться в контроле.');
  const key=mtsExceptionKey_(row);
  const current=mtsMonitorCollect_(book).rows.find(r=>
    r[0]==='Проблема'&&mtsExceptionKey_(r)===key);
  if(!current)throw Error('Проблема изменилась после обновления. '+
    'Обновите «МТС Контроль» и выберите актуальную строку.');
  const active=mtsExceptionLatest_(book).get(key);
  if(active&&[MTS_EXCEPTIONS.allowed,MTS_EXCEPTIONS.waiting,MTS_EXCEPTIONS.permanent].includes(active.status)&&
     (active.status===MTS_EXCEPTIONS.permanent||active.until>mtsExceptionToday_()))
    throw Error('Для этой проблемы уже есть действующее решение.');
  return current;
}
function mtsExceptionPromptReason_(ui,mode){
  const answer=ui.prompt(mode,'Почему ситуация допустима или ожидается? '+
    'Причина будет сохранена в истории.',ui.ButtonSet.OK_CANCEL);
  if(answer.getSelectedButton()!==ui.Button.OK)return null;
  const reason=String(answer.getResponseText()||'').trim()
    .replace(/[\r\n\t]+/g,' ');
  // Google Sheets may interpret a leading '=' as a formula on appendRow.
  // Operator comments are always data, never executable sheet formulas.
  if(/^[=+@]/.test(reason))
    throw Error('Причина не должна начинаться с символов =, + или @.');
  if(reason.length<6||reason.length>500)
    throw Error('Укажите содержательную причину длиной от 6 до 500 символов.');
  return reason;
}
function mtsExceptionFromControl_(status){
  try{
    const ui=SpreadsheetApp.getUi();
    if(![MTS_EXCEPTIONS.allowed,MTS_EXCEPTIONS.waiting,MTS_EXCEPTIONS.permanent].includes(status))
      throw Error('Неизвестное действие с исключением.');
    const book=SpreadsheetApp.getActiveSpreadsheet();
    // Interactive dialogs BEFORE lock: avoid holding long Apps Script locks
    // while an operator is typing or deciding what to do.
    const sh=SpreadsheetApp.getActiveSheet(),range=SpreadsheetApp.getActiveRange();
    if(sh.getName()!==MTS_MONITOR.sheet||!range||range.getRow()<5||
       range.getNumRows()>1)throw Error('Выделите одну проблему на листе «МТС Контроль».');
    const original=sh.getRange(range.getRow(),1,1,MTS_MONITOR.header.length)
      .getDisplayValues()[0];
    if(original[0]!=='Проблема'||original[1]!=='Сверка партнёров')
      throw Error('Действие доступно только для замечаний партнёров.');
    if(status===MTS_EXCEPTIONS.permanent&&!mtsExceptionPermanentEligible_(original))
      throw Error('Постоянное исключение только для ожидаемых пустых данных партнёра с актуальным кодом строки. Сначала обновите сверку.');
    const reason=mtsExceptionPromptReason_(ui,status);
    if(reason===null)return {canceled:true};
    let until=status===MTS_EXCEPTIONS.permanent?'':mtsExceptionDefaultReview_();
    if(status===MTS_EXCEPTIONS.waiting){
      const date=ui.prompt('Дата пересмотра (ГГГГ-ММ-ДД)',
        'Когда вернуть проблему на проверку? Не позднее '+
          MTS_EXCEPTIONS.maxDays+' дней от сегодня.',
        ui.ButtonSet.OK_CANCEL);
      if(date.getSelectedButton()!==ui.Button.OK)return {canceled:true};
      until=mtsExceptionValidDate_(String(date.getResponseText()||'').trim());
    }
    if(ui.alert('Подтвердить решение',
      'Проблема: '+String(original[6]||'').slice(0,180)+'\n'+
      'Решение: '+status+'\nПричина: '+reason+
      '\nПересмотр: '+(until||'при изменении данных или вручную')+'\n'+
      'Исходные таблицы и проверки безопасности не изменятся.',
      ui.ButtonSet.YES_NO)!==ui.Button.YES)return {canceled:true};
    const event=mtsExceptionLock_(()=>{
      // Recheck after dialogs. Never approve a different row after re-sort.
      const currentSheet=SpreadsheetApp.getActiveSheet();
      const currentRange=SpreadsheetApp.getActiveRange();
      if(currentSheet.getName()!==MTS_MONITOR.sheet||
         !currentRange||currentRange.getRow()!==range.getRow())
        throw Error('Выделение изменилось. Повторите команду.');
      const latestRow=currentSheet.getRange(range.getRow(),1,1,
        MTS_MONITOR.header.length).getDisplayValues()[0];
      if(mtsExceptionKey_(latestRow)!==mtsExceptionKey_(original))
        throw Error('Строка мониторинга изменилась. Повторите команду.');
      const verified=mtsExceptionSelectedControl_(book);
      const saved=mtsExceptionAppend_(book,verified,status,reason,until,
        mtsExceptionActor_());
      if(typeof mtsMonitorRefreshUnlocked_==='function')
        mtsMonitorRefreshUnlocked_(book);
      return saved;
    });
    // Never hold the global ScriptLock across a modal UI dialog.
    ui.alert('Решение сохранено в «МТС Исключения». '+
      'Проблема убрана из активного списка '+(until?'до '+until:'до изменения данных или ручного возврата')+'.');
    return event;
  }catch(e){mtsRoomsError_(e);}
}
function mtsExceptionAllowSelectedFromMenu(){
  return mtsExceptionFromControl_(MTS_EXCEPTIONS.allowed);
}
function mtsExceptionWaitSelectedFromMenu(){
  return mtsExceptionFromControl_(MTS_EXCEPTIONS.waiting);
}
function mtsExceptionOpenFromMenu(){
  try{
    const book=SpreadsheetApp.getActiveSpreadsheet();
    const sh=mtsExceptionSheet_(book,true);
    SpreadsheetApp.setActiveSheet(sh);
    return sh;
  }catch(e){mtsRoomsError_(e);}
}
function mtsExceptionReopenSelectedFromMenu(){
  try{
    const ui=SpreadsheetApp.getUi();
    const book=SpreadsheetApp.getActiveSpreadsheet(),sh=SpreadsheetApp.getActiveSheet();
    if(sh.getName()!==MTS_EXCEPTIONS.sheet)
      throw Error('Выделите последнее решение на листе «МТС Исключения».');
    const range=SpreadsheetApp.getActiveRange();
    if(!range||range.getRow()<2||range.getNumRows()>1)
      throw Error('Выделите одну строку решения.');
    const row=sh.getRange(range.getRow(),1,1,MTS_EXCEPTIONS.headers.length)
      .getDisplayValues()[0],key=String(row[1]||'');
    const latest=mtsExceptionLatest_(book).get(key);
    if(!latest||latest.row!==range.getRow()||
       ![MTS_EXCEPTIONS.allowed,MTS_EXCEPTIONS.waiting,MTS_EXCEPTIONS.permanent].includes(latest.status))
      throw Error('Выберите последнюю действующую запись исключения.');
    if(ui.alert('Вернуть проблему в контроль',
      'Отменить согласованное исключение? Решение сохранится в истории; '+
      'если проблема существует, она снова появится в «МТС Контроль».',
      ui.ButtonSet.YES_NO)!==ui.Button.YES)return {canceled:true};
    const event=mtsExceptionLock_(()=>{
      const fresh=mtsExceptionLatest_(book).get(key);
      if(!fresh||fresh.row!==range.getRow())
        throw Error('История исключений изменилась. Обновите лист.');
      const saved=mtsExceptionAppend_(book,mtsExceptionRowFromKey_(key),
        MTS_EXCEPTIONS.open,'Решение отменено пользователем','',
        mtsExceptionActor_());
      if(typeof mtsMonitorRefreshUnlocked_==='function')
        mtsMonitorRefreshUnlocked_(book);
      return saved;
    });
    ui.alert('Исключение отозвано. История сохранена.');
    return event;
  }catch(e){mtsRoomsError_(e);}
}

function mtsExceptionPermanentEligible_(row){
  const detail=String(row[6]||'');
  return row[0]==='Проблема'&&row[1]==='Сверка партнёров'&&row[4]==='Проверка данных'&&
    /\[код строки: [a-f0-9]{32}\]/.test(detail)&&
    /(?:у партнёра нет ссылки|email преподавателя не найден|преподаватель не указан)/i.test(detail);
}
function mtsExceptionPermanentSelectedFromMenu(){
  return mtsExceptionFromControl_(MTS_EXCEPTIONS.permanent);
}
