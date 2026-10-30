/**
 * RecordingAutomation.js
 * Unattended, bounded pipeline. NEVER deletes MTS records; public links require separate opt-in.
 * Reads /records only for verified owner IDs in master; never scans the whole organisation.
 * Script properties: MTS_MASTER_SHEET, MTS_AUTO_ENABLED=true, optional
 * MTS_AUTO_FROM (yyyy-MM-dd), MTS_AUTO_RECORDINGS=true,
 * MTS_AUTO_PARTNER_LINKS=true.
 */
// Per-execution API/Apps Script safety budgets, NOT lifetime limits.
const MTS_AUTO=Object.freeze({discover:80,discoverPages:5,convert:3,check:20,upload:3,
  uploadCheck:20,reconcile:10,minutes:4,lookbackDays:8});
function mtsAutoProps_(){return PropertiesService.getScriptProperties();}
function mtsAutoMaster_(){
  const name=mtsAutoProps_().getProperty('MTS_MASTER_SHEET');
  if(!name)throw Error('MTS_MASTER_SHEET не настроен.');
  const sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if(!sh)throw Error('Основной лист '+name+' не найден.');
  return sh;
}
function mtsAutoIndex_(){
  const sh=mtsAutoMaster_(),h=mtsRoomsHeaderMap_(sh);
  const linkCol=(h['ссылка']||[])[0];
  if(!linkCol)throw Error('Нет столбца «ссылка».');
  const n=sh.getLastRow()-1,bySession=new Map();
  if(n<1)return bySession;
  const notes=sh.getRange(2,linkCol,n,1).getNotes();
  const rows=sh.getRange(2,1,n,sh.getLastColumn()).getDisplayValues();
  const partnerCol=mtsPartnerHeader_(sh)[mtsPartnerNorm_('Партнёр')];
  for(let i=0;i<n;i++){
    const note=notes[i][0];
    if(!note||!note.startsWith(MTS_ROOMS.statePrefix))continue;
    let state;try{state=JSON.parse(note.slice(MTS_ROOMS.statePrefix.length));}catch(_){continue;}
    if(!state.sessionId||!state.eventId)continue;
    const d={row:i+2,sessionId:String(state.sessionId),eventId:String(state.eventId),
      ownerId:String(state.ownerId||''),account:String(state.ownerEmail||''),title:rows[i][(h['дисциплина']||[])[0]-1]||'',
      link:rows[i][linkCol-1]||'',
      partnerName:partnerCol?rows[i][partnerCol-1]||'':''};
    if(!d.link||!d.title)continue;
    if(bySession.has(d.sessionId))throw Error('ID сессии '+d.sessionId+' сопоставлен нескольким строкам.');
    bySession.set(d.sessionId,d);
  }
  return bySession;
}
/**
 * Owner-scoped paginated discovery, with a durable cursor saved after every
 * processed batch. No total count/page ceiling: each continuation resumes
 * exactly at {ownerIndex,offset}. A completed sweep advances a conservative
 * watermark, while the next sweep overlaps the preceding 8 days.
 *
 * Initial scan deliberately has no arbitrary eight-day cutoff. An operator
 * may narrow its starting date with MTS_AUTO_FROM / MTS_RECORDS_FROM.
 */
function mtsAutoDiscover_(ctx){
  const p=mtsAutoProps_(),cursorKey='MTS_AUTO_DISCOVER_CURSOR';
  const watermarkKey='MTS_AUTO_DISCOVER_WATERMARK';
  const baseline=p.getProperty('MTS_AUTO_FROM')||
    p.getProperty('MTS_RECORDS_FROM')||'2000-01-01';
  if(!/^\d{4}-\d{2}-\d{2}$/.test(baseline))
    throw Error('MTS_AUTO_FROM: нужен формат yyyy-MM-dd.');
  const groups=new Map();
  for(const meeting of ctx.index.values()){
    if(!meeting.ownerId)throw Error('Для сессии '+meeting.sessionId+
      ' не сохранён ID аккаунта. Сначала привяжите встречу.');
    const owner=String(meeting.ownerId);
    if(!groups.has(owner))groups.set(owner,new Map());
    groups.get(owner).set(meeting.sessionId,meeting);
  }
  const owners=[...groups.keys()].sort();
  if(!owners.length){
    p.deleteProperty(cursorKey);
    return {owners:0,checked:0,remote:0,matched:0,added:0,complete:true};
  }
  const signature=Utilities.base64EncodeWebSafe(Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    owners.map(owner=>owner+':'+[...groups.get(owner).keys()].sort().join(',')).join('|')));
  let previous=null;
  try{previous=JSON.parse(p.getProperty(cursorKey)||'null');}catch(_){}
  const valid=previous&&previous.signature===signature&&
    /^\d{4}-\d{2}-\d{2}$/.test(String(previous.from||''))&&
    Number.isSafeInteger(previous.ownerIndex)&&previous.ownerIndex>=0&&
    previous.ownerIndex<owners.length&&Number.isSafeInteger(previous.offset)&&
    previous.offset>=0;
  let from;
  if(valid)from=previous.from;
  else {
    const watermark=p.getProperty(watermarkKey);
    let overlap=baseline;
    if(watermark&&/^\d{4}-\d{2}-\d{2}$/.test(watermark)){
      const date=new Date(watermark+'T00:00:00Z');
      date.setUTCDate(date.getUTCDate()-MTS_AUTO.lookbackDays);
      overlap=date.toISOString().slice(0,10);
    }
    from=overlap>baseline?overlap:baseline;
  }
  const beganAt=valid&&/^\d{4}-\d{2}-\d{2}$/.test(String(previous.beganAt||''))?
    previous.beganAt:new Date().toISOString().slice(0,10);
  const sh=mtsRecSheet_(),seen=mtsRecExistingIds_(sh);
  let added=0,matched=0,remote=0,checked=0,pages=0;
  let offset=valid?previous.offset:0;
  let lastFingerprint=valid?String(previous.fingerprint||''):'';
  function save(ownerIndex){
    p.setProperty(cursorKey,JSON.stringify({
      signature,from,beganAt,ownerIndex,offset,fingerprint:lastFingerprint
    }));
  }
  for(let ownerIndex=valid?previous.ownerIndex:0;ownerIndex<owners.length;ownerIndex++){
    const owner=owners[ownerIndex],sessions=groups.get(owner);
    if(ownerIndex!==(valid?previous.ownerIndex:0)){offset=0;lastFingerprint='';}
    for(;;){
      if(Date.now()>ctx.deadline-10000||pages>=MTS_AUTO.discoverPages||
         added>=MTS_AUTO.discover){
        save(ownerIndex);
        return {owners:owners.length,checked,remote,matched,added,
          pages,complete:false};
      }
      const query='records?from='+encodeURIComponent(from+' 00:00:00')+
        '&limit='+MTS_REC.listLimit+'&offset='+offset+
        '&userId='+encodeURIComponent(owner);
      const batch=mtsRoomsItems_(mtsRoomsApi_('get',query));
      pages++;
      if(batch.length>MTS_REC.listLimit)
        throw Error('МТС API вернул больше элементов, чем limit.');
      const fingerprint=batch.length?
        [String(batch[0].id||''),String(batch[batch.length-1].id||''),batch.length].join('|'):'';
      if(offset>0&&batch.length&&fingerprint===lastFingerprint)
        throw Error('МТС API повторил ту же страницу записей. Проверка приостановлена.');
      lastFingerprint=fingerprint;
      remote+=batch.length;
      for(const item of batch){
        const sessionId=String(item.eventSession&&item.eventSession.id||'');
        const row=sessions.get(sessionId),id=String(item.id||'');
        if(row&&/^\d+$/.test(id)){
          matched++;
          if(!seen.has(id)){
            mtsRecAppend_(sh,{
              'Дисциплина':row.title,'Аккаунт':row.account,'ID сессии':sessionId,
              'ID записи':id,'Дата записи':String(item.createAt||item.createdAt||''),
              'Название записи':String(item.name||row.title),
              'Статус конвертации':'Найдена, не конвертирована',
              ...mtsRecSourceFields_(item)
            });
            seen.add(id);added++;
          }
        }
        offset++;
        // Check AFTER committing this row: resume will never replay its write
        // and the next request may start in the middle of the old page.
        if(added>=MTS_AUTO.discover||Date.now()>ctx.deadline-10000){
          save(ownerIndex);
          return {owners:owners.length,checked,remote,matched,added,
            pages,complete:false};
        }
      }
      // Keep page progress durable even if the next API request fails.
      save(ownerIndex);
      if(batch.length<MTS_REC.listLimit)break;
    }
    checked++;offset=0;lastFingerprint='';
    if(ownerIndex+1<owners.length)save(ownerIndex+1);
  }
  // A sweep is complete only after every owner/page was exhausted. No
  // permanent "first 80" stop or silently truncated historical scans.
  p.deleteProperty(cursorKey);
  p.setProperty(watermarkKey,beganAt);
  return {owners:owners.length,checked,remote,matched,added,pages,complete:true};
}
function mtsAutoRecordRows_(sh,filter,max,cursorKey){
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
    if(filter(preview))result.push(mtsRecContext_(sh,idx+2));
  }
  if(cursorKey)prop.setProperty(cursorKey,String((start+examined)%n));
  return result;
}
function mtsAutoConvert_(ctx){
  const sh=mtsRecSheet_();
  const candidates=mtsAutoRecordRows_(sh,c=>c.get('Статус конвертации')==='Найдена, не конвертирована'&&
    /^\d+$/.test(c.get('ID записи'))&&ctx.index.has(c.get('ID сессии')),MTS_AUTO.convert*8,'MTS_AUTO_CONVERT_CURSOR');
  if(!candidates.length)return {started:0,existing:0};
  const selected={sh,rows:candidates.map(c=>c.row)};
  const owners=new Map([...ctx.index.values()].filter(x=>x.ownerId).map(x=>[x.sessionId,x.ownerId]));
  // Any error accessing remote conversions aborts to prevent duplicate jobs.
  const remote=mtsBulkRemoteConversions_(selected,owners);
  let started=0,existing=0;const usedOwners=new Set();
  for(const c of candidates){
    if(started>=MTS_AUTO.convert||Date.now()>ctx.deadline)break;
    const id=c.get('ID записи'),owner=owners.get(c.get('ID сессии'));
    const old=remote.conversions.get(id);
    if(old&&old.id){
      c.set('ID конвертации',String(old.id));
      c.set('Статус конвертации',String(old.state||'waiting').toLowerCase());
      const pct=Number(old.progress);
      if(old.progress!=null&&old.progress!==''&&Number.isFinite(pct)&&pct>=0&&pct<=100)
        c.set('Прогресс конвертации, %',pct);
      existing++;continue;
    }
    if(!owner||remote.busy.has(owner)||usedOwners.has(owner))continue;
    mtsRecFillSourceInfo_(c); // Optional source metadata, never blocks conversion.
    c.set('Статус конвертации','Запрос отправлен — проверить');
    SpreadsheetApp.flush();
    try{
      const result=mtsRoomsApi_('post','records/'+encodeURIComponent(id)+'/conversions',
        {quality:'720',view:'chat'});
      if(!result||!result.id)throw Error('API не вернул ID конвертации.');
      c.set('ID конвертации',String(result.id));c.set('Статус конвертации','waiting');
      usedOwners.add(owner);remote.busy.add(owner);started++;
    }catch(e){
      c.set('Статус конвертации','Ошибка запуска — проверить вручную');
      c.set('Комментарий',String(e.message||e).slice(0,300));
    }
  }return {started,existing};
}
function mtsAutoCheckConversions_(ctx){
  const sh=mtsRecSheet_();let done=0,checked=0;
  const cands=mtsAutoRecordRows_(sh,c=>c.get('ID конвертации')&&
    !['completed','failed','canceled','cancelled'].includes(c.get('Статус конвертации').toLowerCase()),MTS_AUTO.check,'MTS_AUTO_CHECK_CURSOR');
  const progress=mtsRecProgressIndex_(cands);
  for(const c of cands){
    if(Date.now()>ctx.deadline)break;
    try{if(mtsRecRefresh_(c,progress)==='completed')done++;checked++;}
    catch(e){c.set('Комментарий',String(e.message||e).slice(0,300));}
  }return {checked,done};
}
function mtsAutoUpload_(ctx){
  const sh=mtsRecSheet_();mtsYdEnsureColumns_(sh);
  let uploaded=0;
  const cands=mtsAutoRecordRows_(sh,c=>c.get('Статус конвертации').toLowerCase()==='completed'&&
    !c.get('Яндекс: путь')&&!c.get('Яндекс: операция')&&!c.get('Яндекс: статус')&&
    !c.get('Яндекс: ссылка'),MTS_AUTO.upload,'MTS_AUTO_UPLOAD_CURSOR');
  for(const c of cands){
    if(Date.now()>ctx.deadline)break;
    try{mtsYdSubmit_(c,true);uploaded++;}
    catch(e){c.set('Яндекс: ошибка',String(e.message||e).slice(0,300));}
  }return {uploaded};
}
function mtsAutoCheckUploads_(ctx){
  const sh=mtsRecSheet_();mtsYdEnsureColumns_(sh);
  let checked=0,done=0;
  const cands=mtsAutoRecordRows_(sh,c=>c.get('Яндекс: путь')&&c.get('Яндекс: статус')!=='Загружено',MTS_AUTO.uploadCheck,'MTS_AUTO_UPLOADCHECK_CURSOR');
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
  },MTS_AUTO.reconcile,'MTS_AUTO_RECONCILE_CURSOR');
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
  return {checked,filled,errors,more:checked===MTS_AUTO.reconcile&&filled>0};
}
function mtsAutoRecordingsRun_(options){
  options=options||{};
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(10000))throw Error('Записи: другой процесс уже работает.');
  try{
    const ctx={index:mtsAutoIndex_(),deadline:options.deadline||Date.now()+MTS_AUTO.minutes*60000};
    const report={at:new Date().toISOString(),meetings:ctx.index.size};
    report.discover=mtsAutoDiscover_(ctx);
    if(Date.now()<ctx.deadline)report.conversionChecks=mtsAutoCheckConversions_(ctx);
    if(Date.now()<ctx.deadline)report.conversions=mtsAutoConvert_(ctx);
    if(Date.now()<ctx.deadline)report.uploads=mtsAutoUpload_(ctx);
    if(Date.now()<ctx.deadline)report.uploadChecks=mtsAutoCheckUploads_(ctx);
    if(Date.now()<ctx.deadline)report.reconcile=mtsAutoReconcile_(ctx);
    if(Date.now()<ctx.deadline)report.publish=mtsAutoPublishLinks_(ctx);
    if(Date.now()<ctx.deadline)report.partners=mtsAutoPartnerLinks_(ctx);
    // Limits are per execution. Any saturated work queue triggers the next
    // automatic continuation; transient API errors remain logged, not retried
    // indefinitely in the same invocation.
    report.pending=!report.discover.complete||Date.now()>=ctx.deadline||
      !!(report.conversions&&report.conversions.started>=MTS_AUTO.convert)||
      !!(report.uploads&&report.uploads.uploaded>=MTS_AUTO.upload)||
      !!(report.reconcile&&report.reconcile.more);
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
