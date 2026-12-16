/**
 * RecordingAutomation.js
 * Unattended, bounded pipeline. NEVER deletes MTS records; public links require separate opt-in.
 * Reads /records only for verified owner IDs in master; never scans the whole organisation.
 * Script properties: MTS_MASTER_SHEET, MTS_AUTO_ENABLED=true, optional
 * MTS_AUTO_FROM (yyyy-MM-dd), MTS_AUTO_RECORDINGS=true,
 * MTS_AUTO_PARTNER_LINKS=true.
 */
const MTS_AUTO=Object.freeze({discover:80,convert:10,check:20,upload:3,uploadCheck:20,minutes:4});
function mtsAutoProps_(){return PropertiesService.getScriptProperties();}
function mtsAutoMaster_(){
  const name=mtsAutoProps_().getProperty('MTS_MASTER_SHEET');
  if(!name)throw Error('MTS_MASTER_SHEET не настроен.');
  const sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if(!sh)throw Error('Основной лист '+name+' не найден.');
  return sh;
}
function mtsAutoIndex_(onDuplicate){
  const sh=mtsAutoMaster_(),h=mtsRoomsHeaderMap_(sh);
  const linkCol=(h['ссылка']||[])[0];
  if(!linkCol)throw Error('Нет столбца «ссылка».');
  const n=sh.getLastRow()-1,bySession=new Map(),duplicates=new Map();
  if(n<1)return bySession;
  const notes=sh.getRange(2,linkCol,n,1).getNotes();
  const rows=sh.getRange(2,1,n,sh.getLastColumn()).getDisplayValues();
  const partnerCol=mtsPartnerHeader_(sh)[mtsPartnerNorm_('Партнёр')];
  for(let i=0;i<n;i++){
    const note=notes[i][0];
    if(!note||!note.startsWith(MTS_ROOMS.statePrefix))continue;
    let state;try{state=JSON.parse(note.slice(MTS_ROOMS.statePrefix.length));}catch(_){continue;}
    if(!state.sessionId||!state.eventId)continue;
    const matchesLink=!state.link||
      String(state.link).trim()===String(rows[i][linkCol-1]||'').trim();
    const teacher=matchesLink&&typeof mtsRecTeacherValue_==='function'?
      mtsRecTeacherValue_((h['преподаватель']||[]).map(col=>rows[i][col-1])):'';
    const d={row:i+2,sessionId:String(state.sessionId),eventId:String(state.eventId),
      ownerId:String(state.ownerId||''),account:String(state.ownerEmail||''),
      teacher,title:rows[i][(h['дисциплина']||[])[0]-1]||'',
      link:rows[i][linkCol-1]||'',
      partnerName:partnerCol?rows[i][partnerCol-1]||'':''};
    if(!d.link||!d.title)continue;
    if(bySession.has(d.sessionId)||duplicates.has(d.sessionId)){
      if(typeof onDuplicate!=='function')
        throw Error('ID сессии '+d.sessionId+' сопоставлен нескольким строкам.');
      const first=duplicates.get(d.sessionId)||bySession.get(d.sessionId);
      duplicates.set(d.sessionId,first);
      bySession.delete(d.sessionId);
      onDuplicate(first,d);
      continue;
    }
    bySession.set(d.sessionId,d);
  }
  return bySession;
}
function mtsAutoDiscover_(ctx){
  const now=new Date();
  const defaultFrom=Utilities.formatDate(new Date(now.getTime()-8*86400000),'Europe/Moscow','yyyy-MM-dd');
  const date=mtsAutoProps_().getProperty('MTS_AUTO_FROM')||defaultFrom;
  if(!/^\d{4}-\d{2}-\d{2}$/.test(date))throw Error('MTS_AUTO_FROM: нужен формат yyyy-MM-dd.');
  const index=ctx.index, groups=new Map();
  for(const meeting of index.values()){
    if(!meeting.ownerId)throw Error('Для сессии '+meeting.sessionId+' не сохранён ID аккаунта. Сначала привяжите встречу.');
    const owner=String(meeting.ownerId);
    if(!groups.has(owner))groups.set(owner,new Map());
    groups.get(owner).set(meeting.sessionId,meeting);
  }
  const owners=[...groups.keys()].sort();
  if(!owners.length)return {owners:0,remote:0,matched:0,added:0,complete:true};
  const prop=mtsAutoProps_(),key='MTS_AUTO_DISCOVER_CURSOR';
  const inventory=owners.map(owner=>owner+':'+
    [...groups.get(owner).keys()].sort().join(',')).join('|');
  const signature=Utilities.base64EncodeWebSafe(
    Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,inventory));
  let previous=null;
  try{previous=JSON.parse(prop.getProperty(key)||'null');}catch(_){}
  let start=previous&&previous.signature===signature&&
    Number.isInteger(previous.next)&&previous.next>=0&&previous.next<owners.length?
    previous.next:0;
  const sh=mtsRecSheet_(),seen=mtsRecExistingIds_(sh);
  let matched=0,added=0,remote=0,checked=0,next=start;
  for(let i=start;i<owners.length;i++){
    if(Date.now()>ctx.deadline-10000||added>=MTS_AUTO.discover)break;
    const owner=owners[i],sessions=groups.get(owner);
    // Always apply userId; record ownership is checked again by session ID.
    const records=mtsRecAllRecords_(date+' 00:00:00',owner);
    remote+=records.length;
    let exhausted=true;
    for(const item of records){
      if(Date.now()>ctx.deadline-10000||added>=MTS_AUTO.discover){exhausted=false;break;}
      const sessionId=String(item.eventSession&&item.eventSession.id||'');
      const row=sessions.get(sessionId),id=String(item.id||'');
      if(!row||!id)continue;
      matched++;
      if(seen.has(id))continue;
      mtsRecAppend_(sh,{
        'Дисциплина':row.title,'Преподаватель':row.teacher||'',
        'Аккаунт':row.account,'ID сессии':sessionId,
        'ID записи':id,'Дата записи':String(item.createAt||item.createdAt||''),
        'Название записи':String(item.name||row.title),
        'Статус конвертации':'Найдена, не конвертирована',
        ...mtsRecSourceFields_(item)
      });
      seen.add(id);added++;
    }
    if(!exhausted){next=i;prop.setProperty(key,JSON.stringify({signature,next:i}));break;}
    checked++;
    next=i+1;
    if(next<owners.length)prop.setProperty(key,JSON.stringify({signature,next}));
    else prop.deleteProperty(key);
  }
  if(next<owners.length)prop.setProperty(key,JSON.stringify({signature,next}));
  return {owners:owners.length,checked,remote,matched,added,complete:next>=owners.length};
}
function mtsAutoRecordRows_(sh,filter,max,cursorKey,previewOnly=false){
  const result=[],n=sh.getLastRow()-1;
  if(n<1)return result;
  const cols=mtsRecColumns_(sh);
  // Read the entire journal ONCE instead of one remote Sheets call per cell/row.
  const values=sh.getRange(2,1,n,sh.getLastColumn()).getDisplayValues();
  const prop=mtsAutoProps_();
  const start=cursorKey?Math.max(0,Math.min(n-1,Number(prop.getProperty(cursorKey)||0))):0;
  let examined=0;
  for(;examined<n&&result.length<max;examined++){
    const idx=(start+examined)%n;
    const vals=values[idx];
    const preview={row:idx+2,get(name){
      const col=cols[mtsRoomsNormalize_(name)];
      if(!col)throw Error('Нет столбца '+name);
      return String(vals[col-1]||'').trim();
    }};
    if(filter(preview))result.push(previewOnly?preview:mtsRecContext_(sh,idx+2));
  }
  if(cursorKey)prop.setProperty(cursorKey,String((start+examined)%n));
  return result;
}
function mtsAutoConvert_(ctx){
  if(typeof mtsPriorityActive_==='function'&&mtsPriorityActive_())return {started:0,existing:0,priorityPaused:true};
  const sh=mtsRecSheet_();
  const recovery=typeof mtsRecoveryRun_==='function'?mtsRecoveryRun_(sh,ctx):null;
  const owners=new Map([...ctx.index.values()].filter(x=>x.ownerId).map(x=>[x.sessionId,String(x.ownerId)]));
  // Permanent-meeting accounts have the usual one-active-job limit.
  // Keep fairness across owners, independently of the archive queue.
  const seenOwners=new Set();
  const ranks=ctx.dispatchRanks||(typeof mtsDispatchRead_==='function'?mtsDispatchRead_(SpreadsheetApp.getActiveSpreadsheet()):null);
  const rankOf=c=>ranks?ranks.get(mtsDispatchCategory_(ctx.index.get(c.get('ID сессии'))?.partnerName)):null;
  const allCandidates=mtsAutoRecordRows_(sh,c=>{
    const owner=owners.get(c.get('ID сессии'));
    if(!owner||(ctx.dispatchRank!=null&&rankOf(c)!==ctx.dispatchRank)||
       !['Найдена, не конвертирована','Повтор конвертации','Ожидает лимита МТС','Ожидает API МТС']
         .includes(c.get('Статус конвертации'))||
       (c.get('Статус конвертации')!=='Повтор конвертации'&&c.get('ID конвертации'))||
       !/^\d+$/.test(c.get('ID записи')))return false;
    return true;
  },Math.max(1,sh.getLastRow()-1),'MTS_AUTO_CONVERT_CURSOR',true);
  // Rotate by the original scan order; within each configured rank retain
  // that order. Pick the best-ranked candidate for each owner.
  if(ranks)allCandidates.sort((a,b)=>rankOf(a)-rankOf(b));
  const candidates=allCandidates.filter(c=>{
    const owner=owners.get(c.get('ID сессии'));
    if(seenOwners.has(owner))return false;
    seenOwners.add(owner);return true;
  }).map(c=>mtsRecContext_(sh,c.row));
  if(!candidates.length)return {started:recovery?.started||0,existing:recovery?.adopted||0,recovery};
  // Advance fairness even when a complete scan returns to the same cursor.
  // Otherwise a blocked owner's earliest recording can monopolize future passes.
  const n=Math.max(1,sh.getLastRow()-1);
  mtsAutoProps_().setProperty('MTS_AUTO_CONVERT_CURSOR',String((candidates[0].row-1)%n));
  const selected={sh,rows:candidates.map(c=>c.row)};
  // Any error accessing remote conversions aborts to prevent duplicate jobs.
  const remote=mtsBulkRemoteConversions_(selected,owners);
  let started=recovery?.started||0,existing=recovery?.adopted||0;const usedOwners=new Set();
  for(const c of candidates){
    if(started>=Math.min(MTS_AUTO.convert,ctx.dispatchLimit??MTS_AUTO.convert)||Date.now()>ctx.deadline)break;
    const id=c.get('ID записи'),owner=owners.get(c.get('ID сессии'));
    const retry=c.get('Статус конвертации')==='Повтор конвертации';
    // The old conversion ID is deliberately retained for a retry. Do not
    // re-adopt its canceled remote status and undo the operator's approval.
    if(retry){
      if(!owner||remote.busy.has(owner)||usedOwners.has(owner))continue;
      let checked;
      try{
        checked=mtsRecRetryCheckCanceled_(c,
          {history:Array.isArray(remote.history)?remote.history:undefined});
      }catch(e){
        const code=Number(e&&e.httpCode)||0;
        const msg=typeof mtsRecRetryAllSafeText_==='function'?
          mtsRecRetryAllSafeText_(e):
          String(e&&e.message||e).replace(/https?:\/\/\S+/gi,'[URL]').slice(0,180);
        const note='Повтор конвертации: пока не запущено. Прежний ID '+
          c.get('ID конвертации')+'. Причина: '+msg;
        if(c.get('Комментарий')!==note){
          c.set('Комментарий',note);
          if(typeof mtsRecordingAuditEvent_==='function')
            try{mtsRecordingAuditEvent_('Повтор canceled',c,'ожидает проверки',msg);}
            catch(_){}
        }
        // Permission/rate limit errors must not hammer other record IDs in
        // this invocation; future scheduled checks may resume safely.
        if([401,403,429].includes(code))break;
        if(typeof mtsAutoDispatchExclude_==='function')mtsAutoDispatchExclude_(id);
        continue;
      }
      try{
        const result=mtsRecRetrySubmit_(c,checked);
        if(result.started){started++;usedOwners.add(owner);remote.busy.add(owner);}
        else if(result.adopted){existing++;usedOwners.add(owner);remote.busy.add(owner);}
        else if(result.deferred)break;
      }catch(e){
        // mtsRecRetrySubmit_ writes an unknown-POST marker and NEVER resends
        // the request. No automatic retry of an ambiguous submission.
        Logger.log('Запрос повтора '+id+' требует проверки: '+
          String(e&&e.message||e).slice(0,120));
      }
      continue;
    }
    const old=remote.conversions.get(id);
    if(old&&old.id){
      c.set('ID конвертации',String(old.id));
      c.set('Статус конвертации',String(old.state||'waiting').toLowerCase());
      const pct=Number(old.progress);
      if(old.progress!=null&&old.progress!==''&&Number.isFinite(pct)&&pct>=0&&pct<=100)
        c.set('Прогресс конвертации, %',pct);
      if(String(old.state||'').toLowerCase()==='completed'&&
         typeof mtsRecTimingFromRemote_==='function')
        mtsRecTimingFromRemote_(c,old);
      if(String(old.state||'').toLowerCase()==='completed'&&
         typeof mtsRecordingAuditEvent_==='function')
        mtsRecordingAuditEvent_('Конвертация MP4',c,'готово',
          'Ранее выполненная конвертация обнаружена в МТС Линк');
      existing++;continue;
    }
    if(!owner||remote.busy.has(owner)||usedOwners.has(owner))continue;
    if(typeof mtsAutoDispatchUnavailable_==='function'&&mtsAutoDispatchUnavailable_(id,owner,true))continue;
    mtsRecFillSourceInfo_(c); // Optional source metadata, never blocks conversion.
    c.set('Статус конвертации','Запрос отправлен — проверить');
    SpreadsheetApp.flush();
    const requestedAt=new Date().toISOString();
    try{
      const result=mtsRoomsApi_('post','records/'+encodeURIComponent(id)+'/conversions',
        {quality:'720',view:'chat'},{retry429:false});
      if(!result||!result.id)throw Error('API не вернул ID конвертации.');
      c.set('ID конвертации',String(result.id));c.set('Статус конвертации','waiting');
      if(typeof mtsRecTimingStart_==='function')
        mtsRecTimingStart_(c,String(result.id),requestedAt);
      usedOwners.add(owner);remote.busy.add(owner);started++;
      if(typeof mtsRecordingAuditEvent_==='function')
        mtsRecordingAuditEvent_('Конвертация MP4',c,'запущено',
          'МТС принял запрос на создание MP4');
    }catch(e){
      const refusal=typeof mtsRecPostRejection_==='function'?mtsRecPostRejection_(e,id):{kind:'unknown'};
      if(refusal.kind==='existing'){
        c.set('ID конвертации',refusal.id);
        c.set('Статус конвертации','Конвертация уже выполняется');
        c.set('Комментарий','МТС сообщил существующую конвертацию '+refusal.id+' этой записи.');
        existing++;continue;
      }
      if(['busy','organization','rate'].includes(refusal.kind)){
        if(refusal.kind==='busy'&&typeof mtsAutoDispatchExclude_==='function')mtsAutoDispatchExclude_(id,owner);
        c.set('Комментарий',mtsRecRejectionNote_(refusal));
        c.set('Статус конвертации',refusal.kind==='rate'?'Ожидает API МТС':'Ожидает лимита МТС');
        SpreadsheetApp.flush();
        if(refusal.kind==='rate'||refusal.kind==='organization')break;
        continue;
      }
      c.set('Статус конвертации','Ошибка запуска — проверить вручную');
      c.set('Комментарий',String(e.message||e).slice(0,300));
      if(typeof mtsRecDiagObserve_==='function')
        try{mtsRecDiagObserve_(c,null,String(e.message||e));}
        catch(diagError){Logger.log('Диагностика: '+String(diagError.message||diagError));}
      if([401,403].includes(Number(e&&e.httpCode)))break;
    }
  }return {started,existing,recovery};
}
/** Existing scheduled check also reconciles known secondary jobs outside
 * their local worker, or missing from a fresh organization snapshot.
 * GET only: no conversion or storage submission, no queue reset. */
function mtsSecondaryReconcileCandidates_(book){
  if(!book||typeof book.getSheetByName!=='function')return [];
  const snapshot=typeof mtsMonitorQueueSnapshot_==='function'?mtsMonitorQueueSnapshot_(book):null;
  const out=[];
  for(const name of ['МТС Архив записей','Комиссионные записи']){
    const sh=book.getSheetByName(name);
    if(!sh||sh.getLastRow()<2)continue;
    const cols=mtsRecColumns_(sh),at=h=>(cols[mtsRoomsNormalize_(h)]||0)-1;
    if(['ID записи','ID сессии','ID конвертации','Статус конвертации'].some(h=>at(h)<0))continue;
    const data=sh.getRange(2,1,sh.getLastRow()-1,sh.getLastColumn()).getDisplayValues();
    let state=null;
    try{state=name==='Комиссионные записи'?mtsCommissionState_():mtsArchiveQueueState_();}catch(_){}
    for(let i=0;i<data.length;i++){
      const v=h=>String(data[i][at(h)]||'').trim();
      const id=v('ID конвертации'),rid=v('ID записи'),sid=v('ID сессии'),status=v('Статус конвертации').toLowerCase();
      if(![rid,sid,id].every(x=>/^\d+$/.test(x))||
         !['waiting','processing','конвертация уже выполняется'].includes(status))continue;
      const row=i+2;
      const managed=state&&state.bookId===book.getId()&&
        (name==='Комиссионные записи'?state.rows?.some(r=>r.row===row):
          state.status==='running'&&mtsArchiveQueueInScope_(state,{row}));
      const conflict=!!(snapshot?.has(id)&&(snapshot.get(id).rid!==rid||snapshot.get(id).sid!==sid));
      const mismatch=!!(snapshot&&(!snapshot.has(id)||conflict));
      if(!managed||mismatch)out.push({name,sh,row,rid,sid,id,mismatch,conflict});
    }
  }
  return out;
}
function mtsSecondaryReconcilePending_(book){return mtsSecondaryReconcileCandidates_(book).length>0;}
function mtsSecondaryReconcileOne_(book,entry,history){
  const {name,sh,row,rid,sid,id}=entry,c=mtsRecContext_(sh,row);
  if(c.get('ID записи')!==rid||c.get('ID сессии')!==sid||c.get('ID конвертации')!==id)
    throw Error('Строка изменилась после чтения.');
  mtsRecRetryLocalUnique_(c,rid,id);
  if(entry.conflict)throw Error('Свежая очередь МТС связывает ID с другой записью; требуется ручная сверка.');
  if(history.some(x=>String(x.id)===id&&
      (String(x.recordFile?.id)!==rid||String(x.recordFile?.eventSession?.id)!==sid)))
    throw Error('История МТС относит ID к другой записи.');
  if(name==='Комиссионные записи')return mtsCommissionCheck_(book,c,history).status;
  const sel={book,sh,bookId:book.getId(),row,c,rid,sid};
  const exact=mtsArchiveExpExact_(history,sel),match=exact.find(x=>String(x.id)===id);
  if(!match&&mtsArchiveQueueBinding_(sel)!==sid+':'+id)
    throw Error('Нет подтверждения принадлежности сохранённого ID; статус не изменён.');
  if(exact.some(x=>mtsArchiveExpActive_(x)&&String(x.id)!==id))
    throw Error('В МТС есть другой активный ID этой записи; требуется сверка.');
  if(match&&typeof mtsRecTimingFromRemote_==='function')mtsRecTimingFromRemote_(c,match);
  return mtsRecRefresh_(c,match?new Map([[id,match]]):undefined);
}
function mtsSecondaryReconcile_(ctx){
  const report={checked:0,done:0,errors:0};
  if(typeof SpreadsheetApp==='undefined'||typeof SpreadsheetApp.getActiveSpreadsheet!=='function')return report;
  const book=SpreadsheetApp.getActiveSpreadsheet(),rows=mtsSecondaryReconcileCandidates_(book);
  if(!rows.length||Date.now()>ctx.deadline-15000)return report;
  const props=mtsAutoProps_(),key='MTS_SECONDARY_CHECK_CURSOR';
  const start=Math.max(0,Number(props.getProperty(key)||0)||0)%rows.length;
  let history=null;
  for(let i=0;i<Math.min(4,rows.length)&&Date.now()<ctx.deadline-15000;i++){
    const entry=rows[(start+i)%rows.length];
    props.setProperty(key,String((start+i+1)%rows.length));
    try{
      const binding=entry.name==='Комиссионные записи'?mtsCommissionBinding_(book,entry.rid):
        mtsArchiveQueueBinding_({bookId:book.getId(),rid:entry.rid});
      if(binding!==entry.sid+':'+entry.id&&history===null)history=mtsArchiveExpRemote_(true);
      const status=mtsSecondaryReconcileOne_(book,entry,history||[]);
      if(status==='completed')report.done++;
      report.checked++;
    }catch(e){
      report.errors++;
      const note=typeof mtsArchiveMetaError_==='function'?mtsArchiveMetaError_(e):String(e.message||e);
      try{const c=mtsRecContext_(entry.sh,entry.row);if(c.get('ID записи')===entry.rid&&c.get('ID сессии')===entry.sid&&c.get('ID конвертации')===entry.id)c.set('Комментарий','Сверка конвертации: '+note.slice(0,250));}catch(_){}
      if([401,403,429].includes(Number(e?.httpCode))||Number(e?.httpCode)>=500)break;
    }
  }
  return report;
}

function mtsAutoCheckConversions_(ctx){
  const sh=mtsRecSheet_();let done=0,checked=0;
  // Secondary checks used to be skipped when main consumed the entire slice.
  const secondary=mtsSecondaryReconcile_({...ctx,deadline:Math.min(ctx.deadline,Date.now()+32000)});
  const cands=mtsAutoRecordRows_(sh,c=>c.get('ID конвертации')&&
    !['completed','failed','canceled','cancelled','повтор конвертации']
      .includes(c.get('Статус конвертации').toLowerCase()),MTS_AUTO.check,'MTS_AUTO_CHECK_CURSOR');
  const progress=mtsRecProgressIndex_(cands);
  for(const c of cands){
    if(Date.now()>ctx.deadline)break;
    try{if(mtsRecRefresh_(c,progress)==='completed')done++;checked++;}
    catch(e){c.set('Комментарий',String(e.message||e).slice(0,300));}
  }
  return {checked:checked+secondary.checked,done:done+secondary.done,secondary};
}
function mtsAutoUpload_(ctx){
  const sh=mtsRecSheet_();mtsYdEnsureColumns_(sh);
  let uploaded=0,retried=0,confirmed=0,errors=0;
  const cands=mtsAutoRecordRows_(sh,c=>
    c.get('Статус конвертации').toLowerCase()==='completed'&&
    ((!c.get('Яндекс: путь')&&!c.get('Яндекс: операция')&&
      !c.get('Яндекс: статус')&&!c.get('Яндекс: ссылка'))||
      (typeof mtsYdRetryReady_==='function'&&mtsYdRetryReady_(c))),
    MTS_AUTO.upload,'MTS_AUTO_UPLOAD_CURSOR');
  for(const c of cands){
    if(Date.now()>ctx.deadline)break;
    try{
      if(c.get('Яндекс: статус')==='Ошибка загрузки'){
        if(typeof mtsYdRetryAutomatically_!=='function')continue;
        const result=mtsYdRetryAutomatically_(c);
        if(result.submitted){uploaded++;retried++;}
        if(result.confirmed)confirmed++;
      }else{mtsYdSubmit_(c,true);uploaded++;}
    }catch(e){
      errors++;
      const detail=typeof mtsYdSafeFailureText_==='function'?
        mtsYdSafeFailureText_(e.message||e):String(e.message||e).slice(0,180);
      c.set('Яндекс: ошибка',detail);
      if(typeof mtsRecordingAuditEvent_==='function')
        mtsRecordingAuditEvent_('Загрузка Яндекс',c,'ошибка',detail);
    }
  }return {uploaded,retried,confirmed,errors};
}
function mtsAutoCheckUploads_(ctx){
  const sh=mtsRecSheet_();mtsYdEnsureColumns_(sh);
  let checked=0,done=0;
  // Terminal failures require explicit diagnosis and human-approved retry;
  // do not poll the same failed operation every ten minutes.
  const cands=mtsAutoRecordRows_(sh,c=>c.get('Яндекс: путь')&&
    !['Загружено','Ошибка загрузки'].includes(c.get('Яндекс: статус')),
    MTS_AUTO.uploadCheck,'MTS_AUTO_UPLOADCHECK_CURSOR');
  for(const c of cands){
    if(Date.now()>ctx.deadline)break;
    try{if(mtsYdCheck_(c)==='Загружено')done++;checked++;}
    catch(e){c.set('Яндекс: ошибка',String(e.message||e).slice(0,300));}
  }return {checked,done};
}
/**
 * Publishing changes file privacy. Deliberately OFF unless a separate explicit
 * MTS_AUTO_PUBLIC_YANDEX=true flag is enabled after privacy approval.
 */
function mtsAutoPublishLinks_(ctx){
  if(mtsAutoProps_().getProperty('MTS_AUTO_PUBLIC_YANDEX')!=='true')return {disabled:true};
  const sh=mtsRecSheet_();mtsYdEnsureColumns_(sh);
  const cands=mtsAutoRecordRows_(sh,c=>c.get('Яндекс: статус')==='Загружено'&&
    !!c.get('Яндекс: путь')&&!c.get('Яндекс: ссылка'),3,'MTS_AUTO_PUBLIC_CURSOR');
  let published=0;
  for(const c of cands){
    if(Date.now()>ctx.deadline)break;
    try{
      const path=c.get('Яндекс: путь');
      const resource=mtsYdGetResource_(path);
      // Reverify existence and file size before making it public.
      mtsYdConfirmFile_(c,resource);
      mtsYdRequest_('put','/resources/publish',{path});
      const after=mtsYdGetResource_(path);
      if(!/^https:\/\//.test(String(after&&after.public_url||'')))
        throw Error('Яндекс не вернул public_url');
      c.set('Яндекс: ссылка',after.public_url);published++;
    }catch(e){c.set('Яндекс: ошибка','Публикация: '+String(e.message||e).slice(0,250));}
  }return {published};
}
function mtsAutoPartnerLinks_(ctx){
  if(mtsAutoProps_().getProperty('MTS_AUTO_PARTNER_LINKS')!=='true')return {disabled:true};
  const sh=mtsRecSheet_();mtsYdEnsureColumns_(sh);
  const headers=['Ссылка на встречу','Дисциплина','Дата занятия','ID записи','ID сессии','Ссылка на запись'];
  const targets=new Map(),seenLinks=new Map(),sources=[];
  // Validate ALL partner link mappings before writing even a journal header.
  for(const r of mtsPartnerEntries_(SpreadsheetApp.getActiveSpreadsheet())){
    const book=SpreadsheetApp.openById(r.tableId),source=book.getSheetByName(r.sheetName);
    if(!source)continue;
    const h=mtsPartnerHeader_(source);
    if(!h['ссылка'])throw Error('У партнёра '+r.partnerName+' нет столбца «ссылка».');
    const links=mtsPartnerRows_(source,h)
      .map(x=>mtsPartnerGet_(x,h,'ссылка')).filter(Boolean).map(mtsPartnerLink_);
    for(const link of links){
      if(seenLinks.has(link))throw Error('Ссылка постоянной встречи присутствует у нескольких партнёров: '+link);
      seenLinks.set(link,r.partnerName);
    }
    sources.push({book,r,links});
  }
  for(const {book,r,links} of sources){
    const journal=book.getSheetByName('МТС Записи')||book.insertSheet('МТС Записи');
    if(journal.getLastRow()===0)journal.getRange(1,1,1,headers.length).setValues([headers]);
    const jh=mtsPartnerHeader_(journal);
    // Old journals may contain "ID связи". Leave their data in place and add
    // the meeting link column without rewriting any existing record.
    for(const field of headers)if(!jh[mtsPartnerNorm_(field)])
      mtsPartnerAddColumn_(journal,jh,field);
    const recordCol=jh[mtsPartnerNorm_('ID записи')];
    const stored=new Set(journal.getLastRow()>1?
      journal.getRange(2,recordCol,journal.getLastRow()-1).getDisplayValues().map(v=>String(v[0])):[]);
    for(const link of links) {
      const key=mtsPartnerNorm_(r.partnerName)+'|'+link;
      targets.set(key,{journal,jh,stored});
    }
  }
  let copied=0;
  for(const c of mtsAutoRecordRows_(sh,c=>c.get('Яндекс: статус')==='Загружено'&&
     /^https:\/\//.test(c.get('Яндекс: ссылка')),200)){
    if(Date.now()>ctx.deadline||copied>=40)break;
    const master=ctx.index.get(c.get('ID сессии'));
    if(!master||!master.partnerName||!master.link)continue;
    const key=mtsPartnerNorm_(master.partnerName)+'|'+mtsPartnerLink_(master.link);
    const t=targets.get(key),id=c.get('ID записи');
    if(!t||t.stored.has(id))continue;
    const record={
      'Ссылка на встречу':master.link,'Дисциплина':master.title,
      'Дата занятия':c.get('Дата записи'),
      'ID записи':id,'ID сессии':master.sessionId,'Ссылка на запись':c.get('Яндекс: ссылка')
    };
    const vals=new Array(t.journal.getLastColumn()).fill('');
    for(const k of headers)vals[t.jh[mtsPartnerNorm_(k)]-1]=record[k];
    t.journal.appendRow(vals);t.stored.add(id);copied++;
  }
  return {copied};
}
/**
 * Background repair for already-completed rows: a separate cursor rotates
 * through at most 10 incomplete journal records per full cycle. No re-upload,
 * conversion request, permission change or original-record deletion.
 */
function mtsAutoReconcile_(ctx){
  const sh=mtsRecSheet_();
  mtsYdEnsureColumns_(sh);
  const unfinished=mtsAutoRecordRows_(sh,c=>{
    const state=c.get('Статус конвертации').toLowerCase();
    if(state!=='completed')return false;
    const deleted=c.get('МТС: просмотр записи')==='Удалена'||
      !!c.get('МТС: удаление');
    const missingMts=!deleted&&
      (!c.get('МТС: просмотр записи')||
       !c.get('Размер исходной записи, байт')||
       !c.get('Длительность записи, с'));
    const missingYandex=c.get('Яндекс: статус')==='Загружено'&&
      (!c.get('Яндекс: открыть файл')||
       !c.get('Яндекс: размер, байт'));
    const missingArchive=c.get('Яндекс: статус')!=='Загружено'&&
      !!c.get('Яндекс: путь');
    return missingMts||missingYandex||missingArchive||
      !c.get('Размер MP4, байт')||!c.get('Прогресс конвертации, %')||
      !c.get('Размер исходной записи, МБ');
  },10,'MTS_AUTO_RECONCILE_CURSOR');
  let checked=0,filled=0,errors=0;
  for(const c of unfinished){
    if(Date.now()>ctx.deadline-5000)break;
    try{
      const result=mtsRecReconcileOne_(c);
      checked++;filled+=result.filled;
      errors+=result.errors.length;
      if(result.errors.length)
        Logger.log('Дозаполнение записи '+c.get('ID записи')+': '+
          result.errors.join('; ').slice(0,300));
    }catch(e){
      errors++;
      Logger.log('Не удалось дозаполнить запись '+c.get('ID записи')+': '+
        String(e.message||e).slice(0,180));
    }
  }
  return {checked,filled,errors};
}
function mtsAutoRecordingsRun_(options){
  options=options||{};
  const lock=typeof mtsTrackedScriptLock_==='function'?mtsTrackedScriptLock_('Записи: полный цикл'):LockService.getScriptLock();
  if(!lock.tryLock(10000))throw Error(typeof mtsTrackedLockMessage_==='function'?mtsTrackedLockMessage_():'Записи: другой процесс уже работает.');
  try{
    const ctx={index:mtsAutoIndex_(),deadline:options.deadline||Date.now()+MTS_AUTO.minutes*60000};
    const report={at:new Date().toISOString(),meetings:ctx.index.size};
    // Scheduled full cycle and independent poll share the SAME configured
    // slot. If the fallback already scanned this slot, do not scan again.
    const scheduledAllowed=name=>options.scheduled!==true||
      typeof mtsRecordingScheduleAllowed_!=='function'||
      mtsRecordingScheduleAllowed_(name);
    const scanAt=new Date();
    const disabledDiscovery=!scheduledAllowed('discover')||
      (options.scheduled===true&&typeof mtsRecordingDiscoveryDue_==='function'&&
        !mtsRecordingDiscoveryDue_(scanAt));
    const alreadyScanned=options.scheduled===true&&
      typeof mtsRecordingDiscoveryCompleted_==='function'&&
      mtsRecordingDiscoveryCompleted_(scanAt);
    if(disabledDiscovery||alreadyScanned){
      report.discover={owners:0,remote:0,matched:0,added:0,
        complete:true,skipped:true};
    }else{
      report.discover=mtsAutoDiscover_(ctx);
      if(options.scheduled===true&&report.discover.complete===true&&
         typeof mtsRecordingDiscoveryMark_==='function')
        mtsRecordingDiscoveryMark_(report.discover,scanAt);
    }
    if(scheduledAllowed('check')&&Date.now()<ctx.deadline)
      report.conversionChecks=mtsAutoCheckConversions_(ctx);
    if(scheduledAllowed('convert')&&Date.now()<ctx.deadline)
      report.conversions=typeof mtsAutoDispatchRun_==='function'?mtsAutoDispatchRun_(ctx):mtsAutoConvert_(ctx);
    if(scheduledAllowed('upload')&&
       (options.scheduled!==true||
         mtsAutoProps_().getProperty('MTS_RECORD_AUTO_UPLOAD')==='true')&&
       Date.now()<ctx.deadline)
      report.uploads=mtsAutoUpload_(ctx);
    if(scheduledAllowed('uploadCheck')&&Date.now()<ctx.deadline)
      report.uploadChecks=mtsAutoCheckUploads_(ctx);
    if(Date.now()<ctx.deadline)report.reconcile=mtsAutoReconcile_(ctx);
    if(Date.now()<ctx.deadline)report.publish=mtsAutoPublishLinks_(ctx);
    if(Date.now()<ctx.deadline)report.partners=mtsAutoPartnerLinks_(ctx);
    report.pending=!report.discover.complete||Date.now()>=ctx.deadline||
      !!(report.conversions&&report.conversions.started>=MTS_AUTO.convert)||
      !!(report.uploads&&report.uploads.uploaded>=MTS_AUTO.upload);
    Logger.log(JSON.stringify(report));
    return report;
  }finally{lock.releaseLock();}
}
function mtsAutoDaily(){
  const p=mtsAutoProps_();
  if(p.getProperty('MTS_AUTO_ENABLED')!=='true'||p.getProperty('MTS_AUTO_RECORDINGS')!=='true') {
    Logger.log('Записи: пропуск, отсутствуют разрешения MTS_AUTO_ENABLED=true и MTS_AUTO_RECORDINGS=true.');
    return {skipped:true};
  }
  return mtsAutoRecordingsRun_();
}
function mtsAutoInstallDailyTrigger(){
  // Compatibility alias: never install three competing daily pipelines.
  return mtsCyclePrepareSchedule();
}
