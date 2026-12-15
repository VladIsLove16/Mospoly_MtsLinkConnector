/**
 * Approved retry of a canceled MTS recording uses the EXISTING conversion
 * worker. The operator marks canceled -> "Повтор конвертации" once. The old
 * conversion ID stays intact until fresh source checks and a write-ahead POST.
 * No extra queue, trigger, or automatic approval of canceled records.
 */
const MTS_REC_RETRY_PENDING='Повтор конвертации';
function mtsRecRetryStatus_(value){
  return String(value||'').trim().toLowerCase();
}
function mtsRecRetryPending_(status){
  return mtsRecRetryStatus_(status)===mtsRecRetryStatus_(MTS_REC_RETRY_PENDING);
}
/** Local preflight only: approving retry does NOT call MTS or issue a POST. */
function mtsRecRetryMark_(c){
  if(!['canceled','cancelled'].includes(mtsRecRetryStatus_(c.get('Статус конвертации'))))
    throw Error('Пометить на повтор можно только canceled/cancelled.');
  const id=c.get('ID записи'),old=c.get('ID конвертации'),
    session=c.get('ID сессии');
  if(!/^\d+$/.test(id)||!/^\d+$/.test(old)||!/^\d+$/.test(session))
    throw Error('Нужны числовые ID записи, прежней конвертации и сессии.');
  if(c.get('MP4 ссылка')||mtsRecRetryOptional_(c,'Яндекс: путь')||
     mtsRecRetryOptional_(c,'Яндекс: операция')||
     mtsRecRetryOptional_(c,'Яндекс: статус')==='Загружено')
    throw Error('У записи уже есть MP4 или следы загрузки на Яндекс.');
  const before=c.get('Статус конвертации');
  const note='Повтор конвертации разрешён пользователем; прежний статус '+
    before+', старый ID конвертации '+old+'. Ожидает проверки МТС.';
  // The old ID is NOT cleared; the normal conversion-status checker must skip
  // pending retries so it cannot restore stale "canceled" from that old ID.
  c.set('Комментарий',note);
  c.set('Статус конвертации',MTS_REC_RETRY_PENDING);
  if(typeof mtsRecDiagObserve_==='function'){
    try{mtsRecDiagObserve_(c,null);}catch(e){Logger.log('Диагностика повтора недоступна.');}
  }
  if(typeof mtsRecordingAuditEvent_==='function')
    try{mtsRecordingAuditEvent_('Повтор canceled',c,'ожидает',
      'Подтверждён переход '+before+' -> '+MTS_REC_RETRY_PENDING+
      '; прежняя конвертация '+old+'; запись '+id);}
    catch(e){Logger.log('Журнал разрешения повтора недоступен.');}
  return {recordId:id,oldId:old,sessionId:session};
}
function mtsRecRetryOptional_(c,name){
  const cols=mtsRecColumns_(c.sh);
  return cols[mtsRoomsNormalize_(name)]?c.get(name):'';
}
function mtsRecRetryRecordDate_(value){
  const text=String(value||'').trim();
  const ru=/^(\d{2})\.(\d{2})\.(\d{4})/.exec(text);
  const date=ru?Date.UTC(Number(ru[3]),Number(ru[2])-1,Number(ru[1])):
    Date.parse(text);
  if(!Number.isFinite(date))return Date.now()-365*86400000;
  return date;
}
/**
 * The documented GET /records/conversions/{id} response contains state only.
 * For old canceled conversions omitted by converted-records, use the already
 * recorded, explicit operator approval as LOCAL provenance of the old ID pair.
 * Never treat an editable "Повтор конвертации" cell by itself as approval.
 *
 * A missing/unreadable journal is fail-closed; no extra storage/queue is made.
 */
function mtsRecRetryApprovedInJournal_(recordId,oldId){
  const book=SpreadsheetApp.getActiveSpreadsheet();
  const sh=book&&book.getSheetByName('МТС Журнал');
  if(!sh||sh.getLastRow()<2)return false;
  const headings=sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0];
  const col=name=>headings.indexOf(name)+1;
  const opCol=col('Тип операции'),idCol=col('ID записи'),
    statusCol=col('Результат'),noteCol=col('Сообщение');
  if(!opCol||!idCol||!statusCol||!noteCol)return false;
  // mtsRecRetryMark_ actually journals «; прежняя конвертация ID; запись ID».
  // Match the exact delimited pair, not an ID prefix or a similar record.
  // Retain «старая» only for compatibility with historic approval text.
  const expected=[
    '; прежняя конвертация '+oldId+'; запись '+recordId,
    '; старая конвертация '+oldId+'; запись '+recordId
  ];
  const width=Math.max(opCol,idCol,statusCol,noteCol);
  // Newest approvals first; do not guess from order or a similar record ID.
  for(let end=sh.getLastRow();end>=2;){
    const start=Math.max(2,end-299);
    const values=sh.getRange(start,1,end-start+1,width).getDisplayValues();
    for(let i=values.length-1;i>=0;i--){
      const row=values[i];
      if(String(row[opCol-1]).trim()!=='Повтор canceled'||
         String(row[idCol-1]).trim()!==recordId||
         String(row[statusCol-1]).trim()!=='ожидает')continue;
      const note=String(row[noteCol-1]||'');
      if(expected.some(pair=>note.includes(pair))&&
         /Подтверждён переход (?:canceled|cancelled) -> Повтор конвертации/.test(note))
        return true;
    }
    end=start-1;
  }
  return false;
}
/** Secondary live proof of the TARGET recording, not the old conversion.
 * MTS documents the 'id' filter for GET /records, with required 'from'.
 */
function mtsRecRetryVerifySource_(c,recordId,sessionId){
  const stamp=String(c.get('Дата записи')||'').trim();
  if(!stamp)throw Error('Нет даты исходной записи для сверки с МТС.');
  const iso=/^(\d{4})-(\d{2})-(\d{2})(?:[ T].*)?$/.exec(stamp);
  const ru=/^(\d{2})\.(\d{2})\.(\d{4})(?:[ T].*)?$/.exec(stamp);
  if(!iso&&!ru)
    throw Error('Дата записи не в подтверждаемом формате; повтор заблокирован.');
  const year=Number(iso?iso[1]:ru[3]),
    month=Number(iso?iso[2]:ru[2]),day=Number(iso?iso[3]:ru[1]);
  const ms=Date.UTC(year,month-1,day),date=new Date(ms);
  if(!Number.isFinite(ms)||date.getUTCFullYear()!==year||
     date.getUTCMonth()+1!==month||date.getUTCDate()!==day||
     ms>Date.now()+86400000)
    throw Error('Некорректная дата исходной записи для сверки с МТС.');
  const from=new Date(Math.max(0,ms-2*86400000))
    .toISOString().slice(0,10)+' 00:00:00';
  const response=mtsRoomsApi_('get','records?from='+encodeURIComponent(from)+
    '&id='+encodeURIComponent(recordId)+'&limit=100&offset=0');
  const records=mtsRoomsItems_(response);
  const found=records.filter(item=>item&&String(item.id||'')===recordId);
  if(found.length!==1)
    throw Error('МТС не подтвердил исходную онлайн-запись '+recordId+
      ' по точному ID (совпадений: '+found.length+').');
  const remoteSession=String(found[0].eventSession&&found[0].eventSession.id||'');
  if(remoteSession!==sessionId)
    throw Error('МТС не подтвердил сессию исходной записи '+recordId+
      ': ожидалась '+sessionId+', получена '+(remoteSession||'не указана')+'.');
  if(found[0].isDeleted===true)
    throw Error('Исходная онлайн-запись удалена в МТС.');
  return true;
}
function mtsRecRetryLocalUnique_(c,recordId,oldId){
  const sh=c.sh,n=sh.getLastRow()-1,cols=mtsRecColumns_(sh);
  const recCol=cols[mtsRoomsNormalize_('ID записи')],
    conversionCol=cols[mtsRoomsNormalize_('ID конвертации')];
  if(!recCol||!conversionCol)throw Error('Нет колонок ID записи/конвертации.');
  if(n<1)return;
  const recs=sh.getRange(2,recCol,n,1).getDisplayValues();
  const conversions=sh.getRange(2,conversionCol,n,1).getDisplayValues();
  for(let i=0;i<n;i++){
    if(i+2===c.row)continue;
    if(String(recs[i][0]||'').trim()===recordId)
      throw Error('Исходная запись '+recordId+' дублируется в строке '+(i+2)+'.');
    if(String(conversions[i][0]||'').trim()===oldId)
      throw Error('Старый ID конвертации '+oldId+' также указан в строке '+(i+2)+'.');
  }
}
/**
 * All checks are read-only; a failed check leaves the sheet unchanged.
 * Old conversion must be canceled both locally and at the source.
 */
function mtsRecRetryCheckCanceled_(c,opts){
  opts=opts||{};
  const status=mtsRecRetryStatus_(c.get('Статус конвертации'));
  const recordId=c.get('ID записи'),oldId=c.get('ID конвертации');
  const sessionId=c.get('ID сессии');
  if(!['canceled','cancelled',mtsRecRetryStatus_(MTS_REC_RETRY_PENDING)].includes(status))
    throw Error('Повтор не разрешён. Текущий статус: '+status);
  if(!/^\d+$/.test(recordId)||!/^\d+$/.test(oldId)||!/^\d+$/.test(sessionId))
    throw Error('Нужны числовые ID записи, отменённой конвертации и сессии.');
  if(c.get('MP4 ссылка')||mtsRecRetryOptional_(c,'Яндекс: путь')||
     mtsRecRetryOptional_(c,'Яндекс: операция')||
     mtsRecRetryOptional_(c,'Яндекс: статус')==='Загружено')
    throw Error('У записи уже есть MP4 или следы загрузки на Яндекс; требуется ручная сверка.');

  const old=mtsRoomsApi_('get','records/conversions/'+encodeURIComponent(oldId));
  const remoteStatus=mtsRecRetryStatus_(old&&old.state);
  if(old&&old.id!=null&&String(old.id)!==oldId)
    throw Error('МТС вернул другой ID конвертации.');
  const remoteRecord=old&&(old.recordFileId!=null?old.recordFileId:
    old.recordFile&&old.recordFile.id);
  if(remoteRecord!=null&&String(remoteRecord)!==recordId)
    throw Error('МТС вернул конвертацию другой записи.');
  const remoteSession=old&&old.recordFile&&old.recordFile.eventSession&&
    old.recordFile.eventSession.id;
  if(remoteSession!=null&&String(remoteSession)!==sessionId)
    throw Error('МТС вернул конвертацию другой сессии.');
  if(!['canceled','cancelled'].includes(remoteStatus))
    throw Error('МТС больше не подтверждает canceled: '+(remoteStatus||'статус неизвестен'));

  const meetings=mtsRoomsListAll_('eventsessions/endless');
  const owners=new Map(meetings.filter(x=>x&&x.id!=null&&x.createdByUser&&x.createdByUser.id!=null)
    .map(x=>[String(x.id),String(x.createdByUser.id)]));
  const owner=owners.get(sessionId);
  if(!owner)throw Error('Не удалось проверить владельца встречи; повтор заблокирован.');

  const from=new Date(Math.max(0,mtsRecRetryRecordDate_(c.get('Дата записи'))-2*86400000))
    .toISOString().slice(0,10);
  const history=Array.isArray(opts.history)?opts.history:
    mtsRoomsListAll_('converted-records?from='+encodeURIComponent(from));
  const same=history.filter(item=>item&&item.recordFile&&
    String(item.recordFile.id)===recordId);
  // If the exact old conversion appears in history, its ID must never
  // contradict the chosen record or session, regardless of local approval.
  for(const item of history){
    if(!item||String(item.id||'')!==oldId)continue;
    const id=item.recordFile&&item.recordFile.id;
    const sess=item.recordFile&&item.recordFile.eventSession&&
      item.recordFile.eventSession.id;
    if(id!=null&&String(id)!==recordId)
      throw Error('Старая конвертация в списке МТС относится к другой записи.');
    if(sess!=null&&String(sess)!==sessionId)
      throw Error('Старая конвертация в списке МТС относится к другой сессии.');
  }
  // The official conversion-status GET is state-only. A canceled job can
  // disappear from the converted-records listing, so don't require fields
  // that MTS never promised. The fallback is permitted ONLY with an earlier
  // exact operator approval in the protected journal and a fresh exact GET
  // of the online recording. A forged status cell is not sufficient.
  if(remoteRecord==null&&!same.some(item=>String(item.id)===oldId)){
    if(!mtsRecRetryApprovedInJournal_(recordId,oldId))
      throw Error('Статус старой конвертации canceled подтверждён, но её ID записи '+
        'недоступен в API. В «МТС Журнал» не найдено подтверждённое разрешение '+
        'повтора именно этой пары ID; повтор заблокирован.');
    mtsRecRetryLocalUnique_(c,recordId,oldId);
    mtsRecRetryVerifySource_(c,recordId,sessionId);
  }

  // Another conversion of this record may already exist. Failure/cancelation
  // of older attempts is acceptable, a completed or active/unknown state is not.
  const terminal=new Set(['failed','error','canceled','cancelled']);
  for(const item of same){
    const state=mtsRecRetryStatus_(item.state);
    if(!terminal.has(state))
      throw Error('Для записи уже есть конвертация '+item.id+
        ' со статусом '+(state||'неизвестен')+'. Повтор заблокирован.');
  }
  for(const item of history){
    if(!item||!item.recordFile)continue;
    const session=item.recordFile.eventSession&&item.recordFile.eventSession.id;
    const remoteOwner=owners.get(String(session||''));
    if(remoteOwner!==owner)continue;
    const state=mtsRecRetryStatus_(item.state);
    if(!['completed','failed','error','canceled','cancelled'].includes(state))
      throw Error('У владельца есть другая незавершённая конвертация '+item.id+
        '; повторите после её завершения.');
  }

  // Also protect the short interval between writing the pre-POST marker and
  // the conversion becoming visible in MTS's remote list.
  const sh=c.sh,n=sh.getLastRow()-1,cols=mtsRecColumns_(sh);
  const sessionCol=cols[mtsRoomsNormalize_('ID сессии')];
  const statusCol=cols[mtsRoomsNormalize_('Статус конвертации')];
  if(n>0){
    const sessions=sh.getRange(2,sessionCol,n,1).getDisplayValues();
    const statuses=sh.getRange(2,statusCol,n,1).getDisplayValues();
    for(let i=0;i<n;i++){
      if(i+2===c.row||owners.get(String(sessions[i][0]||'').trim())!==owner)continue;
      const state=mtsRecRetryStatus_(statuses[i][0]);
      if(['waiting','processing','конвертация уже выполняется'].includes(state)||
         /^запрос отправлен|^ошибка запуска/i.test(state))
        throw Error('На строке '+(i+2)+' у этого владельца есть незавершённый или '+
          'неподтверждённый запрос конвертации.');
    }
  }
  return {recordId,oldId,sessionId};
}

function mtsRecRetryCanceledSelected(){
  try{
    if(typeof mtsCommissionMenu_==='function'&&typeof SpreadsheetApp.getActiveSheet==='function'&&SpreadsheetApp.getActiveSheet().getName()==='Комиссионные записи')
      return mtsCommissionMenu_('convert','selected',true);
    const ui=SpreadsheetApp.getUi(),first=mtsRecSelected_();
    const recordId=first.get('ID записи'),oldId=first.get('ID конвертации');
    const payload=typeof mtsManualConversionRetryPayload_==='function'?mtsManualConversionRetryPayload_(first.sh,[first.row]):null;
    if(!['canceled','cancelled'].includes(
        mtsRecRetryStatus_(first.get('Статус конвертации'))))
      throw Error('Выделите строку со статусом canceled на листе «МТС Записи».');
    if(ui.alert('Разрешить повторную конвертацию',
      'Запись '+recordId+', старая конвертация '+oldId+'.\n'+
      'Перевести запись в «Повтор конвертации»? Обычная автоматизация '+
      'проверит МТС и запустит новый MP4, когда это будет безопасно.\n'+
      'Прежний ID остаётся до подтверждённого запуска.',
      ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
    const lock=LockService.getScriptLock();
    if(!lock.tryLock(payload?1000:30000)){
      if(payload){
        const result=mtsManualConversionEnqueue_('retry',SpreadsheetApp.getActiveSpreadsheet(),first.sh,payload,1);
        ui.alert('Повтор конвертации',mtsManualConversionNotice_(result),ui.ButtonSet.OK);return result;
      }
      throw Error('Другая операция уже выполняется.');
    }
    try{
      const c=mtsRecContext_(first.sh,first.row);
      if(c.get('ID записи')!==recordId||c.get('ID конвертации')!==oldId)
        throw Error('Строка изменилась после подтверждения; повтор отменён.');
      mtsRecRetryMark_(c);
      ui.alert('Запись '+recordId+' ожидает повторной конвертации. '+
        'Новый запрос отправит обычная автоматизация после проверки МТС.');
    }finally{lock.releaseLock();}
  }catch(e){mtsRoomsError_(e);}
}

/**
 * Shared write-ahead submit with idempotency protections.
 * Caller holds Script Lock, and must have verified the current canceled row.
 */
function mtsRecRetrySubmit_(c,checked){
      if(typeof mtsPriorityGuard_==='function')mtsPriorityGuard_();
      // Persist an ambiguous-send marker BEFORE POST, same as the normal flow.
      c.set('Комментарий','Повтор canceled: предыдущая конвертация '+checked.oldId+
        '. Новый запрос готовится; при отсутствии ID проверьте МТС вручную.');
      c.set('ID конвертации','');
      c.set('Статус конвертации','Запрос отправлен — проверить');
      c.set('Прогресс конвертации, %','');
      SpreadsheetApp.flush();
      if(typeof mtsRecordingAuditEvent_==='function')
        mtsRecordingAuditEvent_('Повтор canceled',c,'отправка',
          'Предыдущий ID '+checked.oldId+'; запрос на новый MP4');
      const requestedAt=new Date().toISOString();
      let result;
      try{
        result=mtsRoomsApi_('post',
          'records/'+encodeURIComponent(checked.recordId)+'/conversions',
          {quality:'720',view:'chat'});
        if(!result||!/^\d+$/.test(String(result.id||''))||
           String(result.id)===String(checked.oldId))
          throw Error('API не подтвердил новый уникальный ID конвертации.');
      }catch(e){
        if(['capacity','priority'].includes(e?.mtsGateKind)){
          c.set('ID конвертации',String(checked.oldId));
          c.set('Статус конвертации',MTS_REC_RETRY_PENDING);
          c.set('Комментарий',String(e.message));
          SpreadsheetApp.flush();
          return {deferred:true,reason:String(e.message),oldId:checked.oldId};
        }
        const msg=String(e.message||e);
        const cv=/currentConversionID["']?\s*:\s*["']?(\d+)/i.exec(msg);
        const rf=/recordFileId["']?\s*:\s*["']?(\d+)/i.exec(msg);
        if(cv&&rf&&rf[1]===checked.recordId&&cv[1]!==checked.oldId){
          c.set('ID конвертации',cv[1]);
          c.set('Статус конвертации','Конвертация уже выполняется');
          c.set('Комментарий','МТС подтвердил существующую конвертацию '+cv[1]+
            '; прежняя canceled: '+checked.oldId);
          return {adopted:true,newId:cv[1],oldId:checked.oldId};
        }
        c.set('Статус конвертации','Ошибка запуска — проверить вручную');
        c.set('Комментарий','Предыдущая canceled: '+checked.oldId+
          '; исход нового POST неизвестен: '+
          (typeof mtsRecDiagSanitize_==='function'?mtsRecDiagSanitize_(msg,190):
            msg.slice(0,190)));
        if(typeof mtsRecDiagObserve_==='function')mtsRecDiagObserve_(c,null,msg);
        if(typeof mtsRecordingAuditEvent_==='function')
          mtsRecordingAuditEvent_('Повтор canceled',c,'не подтверждено',
            'Результат нового POST неизвестен; запрещён автоматический повтор');
        throw Error('Новый запрос не подтверждён. Не повторяйте вручную до проверки МТС.');
      }
      c.set('ID конвертации',String(result.id));
      c.set('Статус конвертации','waiting');
      if(typeof mtsRecTimingStart_==='function')
        mtsRecTimingStart_(c,String(result.id),requestedAt);
      c.set('Комментарий','Повтор canceled: старый ID '+checked.oldId+
        ', новый ID '+result.id+' ('+new Date().toISOString()+')');
      if(typeof mtsRecDiagObserve_==='function')mtsRecDiagObserve_(c,null);
      if(typeof mtsRecordingAuditEvent_==='function')
        mtsRecordingAuditEvent_('Повтор canceled',c,'запущено',
          'Старая конвертация '+checked.oldId+', новая '+result.id);
      return {started:true,newId:String(result.id),oldId:checked.oldId};
}
