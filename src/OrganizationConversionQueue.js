/** Read-only MTS organization-visible queue snapshot.
 * GET only, no account filter; never writes any recording register.
 * List shape: https://help.mts-link.ru/article/21116 (fileSystem.user,
 * fileSystem.createAt, state, progress, recordFile.eventSession).
 */
const MTS_ORG_QUEUE=Object.freeze({
  sheet:'МТС Очередь конвертаций',marker:'МТС — очередь конвертаций (API)',
  key:'MTS_ORG_QUEUE_V1',leaseKey:'MTS_ORG_QUEUE_LEASE_V1',leaseMs:10*60000,handler:'mtsOrgQueueTick',days:89,
  headers:['Аккаунт','Дисциплина','Преподаватель','ID записи','Дата записи',
    'МТС: просмотр записи','Статус конвертации','Прогресс конвертации, %',
    'Длительность записи','Дата и время запроса, МСК','Начало конвертации, МСК','Продолжительность конвертации',
    'Размер исходной записи, МБ','Размер MP4, МБ','Название записи','ID аккаунта',
    'ID сессии','ID конвертации','Комментарий']
});
function mtsOrgQueueText_(value){
  const s=String(value==null?'':value);
  return /^[=+@\-\t\r]/.test(s)?"'"+s:s;
}
function mtsOrgQueueId_(v){const s=String(v??'');return /^[1-9]\d*$/.test(s)?s:'';}
function mtsOrgQueueState_(){
  const raw=PropertiesService.getScriptProperties().getProperty(MTS_ORG_QUEUE.key);
  return raw?JSON.parse(raw):null;
}
function mtsOrgQueueSave_(s){
  PropertiesService.getScriptProperties().setProperty(MTS_ORG_QUEUE.key,JSON.stringify(s));
}
// The monitor owns only its snapshot and timing ledger. Claim a separate
// lease under a very short ScriptLock, then release it BEFORE any API or
// Sheets work. Main, archive, commission and manual conversion operations
// must never wait for the monitor's network calls or formatting.
function mtsOrgQueueLeaseActive_(){
  const raw=PropertiesService.getScriptProperties().getProperty(MTS_ORG_QUEUE.leaseKey);
  if(!raw)return false;
  const lease=JSON.parse(raw);
  if(!lease?.id||!Number.isFinite(lease.until))throw Error('Повреждена блокировка мониторинга очереди.');
  return lease.until>Date.now();
}
function mtsOrgQueueClaim_(){
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(1))return null;
  try{
    if(mtsOrgQueueLeaseActive_())return null;
    const lease={id:Utilities.getUuid(),until:Date.now()+MTS_ORG_QUEUE.leaseMs};
    PropertiesService.getScriptProperties().setProperty(MTS_ORG_QUEUE.leaseKey,JSON.stringify(lease));
    return lease;
  }finally{lock.releaseLock();}
}
function mtsOrgQueueRelease_(lease){
  // The ten-minute lease exceeds the Apps Script execution limit. No other
  // live invocation can claim it before this execution finishes.
  const props=PropertiesService.getScriptProperties(),raw=props.getProperty(MTS_ORG_QUEUE.leaseKey);
  if(raw&&JSON.parse(raw).id===lease.id)props.deleteProperty(MTS_ORG_QUEUE.leaseKey);
}
function mtsOrgQueueRecordDate_(v){
  const iso=mtsRecTimingIso_(v);
  return iso?Utilities.formatDate(new Date(iso),'Europe/Moscow','yyyy-MM-dd HH:mm:ss'):String(v||'').trim();
}
function mtsOrgQueueDate_(v){
  const iso=mtsRecTimingIso_(v);
  return iso?Utilities.formatDate(new Date(iso),'Europe/Moscow','dd.MM.yyyy HH:mm:ss'):'';
}
function mtsOrgQueueModel_(items){
  const byId=new Map(),groups=new Map();
  let duplicates=0;
  for(const item of items){
    const state=String(item?.state||'').trim().toLowerCase();
    if(['completed','failed','error','canceled','cancelled'].includes(state))continue;
    const id=mtsOrgQueueId_(item?.id);
    if(!id)throw Error('МТС вернул незавершённое задание без корректного ID. Снимок не обновлён.');
    if(byId.has(id)){
      const old=byId.get(id);
      if(old.state!==state||old.rid!==mtsOrgQueueId_(item.recordFile?.id)||
        old.sid!==mtsOrgQueueId_(item.recordFile?.eventSession?.id)||
        old.ownerId!==mtsOrgQueueId_(item.fileSystem?.user?.id||item.user?.id))
        throw Error('Список МТС изменился во время постраничного чтения. Снимок не обновлён.');
      duplicates++;continue;
    }
    const record=item.recordFile||{},session=record.eventSession||{};
    const user=item.fileSystem?.user||item.user||{};
    const ownerId=mtsOrgQueueId_(user.id),email=String(user.email||'');
    const name=String(user.name||'');
    const owner=ownerId?(email||name||'ID '+ownerId):'Не подтверждён API';
    const raw=item.progress,progress=Number(raw);
    const started=mtsRecTimingIso_(item.fileSystem?.createAt||item.createAt);
    const row={id,state:state||'unknown',rid:mtsOrgQueueId_(record.id),sid:mtsOrgQueueId_(session.id),
      title:String(record.name||session.name||''),ownerId,owner,email,name,started,
      subject:String(session.name||''),teacher:String(session.description||''),
      progress:raw!=null&&raw!==''&&Number.isFinite(progress)&&progress>=0&&progress<=100?progress:''};
    byId.set(id,row);
    const key=ownerId||'unknown';
    const g=groups.get(key)||{owner,ownerId,processing:0,waiting:0,other:0,total:0};
    g.total++;g[state==='processing'?'processing':state==='waiting'?'waiting':'other']++;
    groups.set(key,g);
  }
  const rank=s=>s==='processing'?0:s==='waiting'?1:2;
  const rows=[...byId.values()].sort((a,b)=>rank(a.state)-rank(b.state)||a.started.localeCompare(b.started)||a.id.localeCompare(b.id));
  const perRecord=new Map();
  for(const row of rows)if(row.rid){if(!perRecord.has(row.rid))perRecord.set(row.rid,[]);perRecord.get(row.rid).push(row.id);}
  for(const row of rows)if((perRecord.get(row.rid)||[]).length>1)row.conflict='Критический конфликт: '+perRecord.get(row.rid).length+' активных заданий одной записи; новый POST запрещён.';
  const processing=rows.filter(r=>r.state==='processing').length,waiting=rows.filter(r=>r.state==='waiting').length;
  return {rows,groups:[...groups.values()].sort((a,b)=>b.total-a.total||a.owner.localeCompare(b.owner)),
    total:rows.length,processing,waiting,other:rows.length-processing-waiting,duplicates};
}
/** The conversion list does not supply a viewer URL. Join only exact
 * original-record + session identities. Never substitute the meeting URL.
 * Read-only enrichment is deliberately bounded and cached, independent of
 * fresh queue status. Missing metadata must not suppress a live job. */
function mtsOrgQueueLocalIndex_(book,wanted){
  const found=new Map();
  for(const name of ['МТС Записи','МТС Архив записей','Комиссионные записи']){
    const sh=book.getSheetByName(name);
    if(!sh||sh.getLastRow()<2)continue;
    const cols=mtsRecColumns_(sh);
    if(!cols[mtsRoomsNormalize_('ID записи')]||!cols[mtsRoomsNormalize_('ID сессии')])continue;
    const rows=sh.getRange(2,1,sh.getLastRow()-1,sh.getLastColumn()).getDisplayValues();
    for(const row of rows){
      const get=h=>String(row[(cols[mtsRoomsNormalize_(h)]||0)-1]||'').trim();
      const id=mtsOrgQueueId_(get('ID записи')),sid=mtsOrgQueueId_(get('ID сессии')),key=id+':'+sid;
      if(!id||!sid||!wanted.has(key))continue;
      const link=mtsRecViewLink_(get('МТС: просмотр записи'));
      // A modern saved link is usable only if the specific file ID is present.
      const modern=/^https:\/\/my\.mts-link\.ru\//i.test(link);
      const safeLink=link&&(!modern||new RegExp('/record-file/'+id+'/?(?:[?#].*)?$').test(link))?link:'';
      const next={date:get('Дата записи'),title:get('Название записи'),subject:get('Дисциплина'),
        teacher:get('Преподаватель'),duration:get('Длительность записи'),size:get('Размер исходной записи, МБ'),
        link:safeLink,registry:name};
      const prev=found.get(key);
      if(!prev)found.set(key,next);
      else for(const field of Object.keys(next)){
        if(field==='registry'){if(!prev.registry.includes(name))prev.registry+=' / '+name;continue;}
        if(prev[field]===null)continue;
        if(!prev[field])prev[field]=next[field];
        else if(next[field]&&next[field]!==prev[field])prev[field]=null;
      }
    }
  }
  return found;
}
function mtsOrgQueueEnrich_(book,m){
  const keys=new Set(m.rows.filter(r=>r.rid&&r.sid).map(r=>r.rid+':'+r.sid));
  const local=mtsOrgQueueLocalIndex_(book,keys),cache=CacheService.getScriptCache();
  let requests=0;
  const attempted=new Map();
  for(const row of m.rows){
    const key=row.rid+':'+row.sid;
    const saved=local.get(key)||{};
    row.subject=row.subject||saved.subject||'';row.teacher=row.teacher||saved.teacher||'';
    row.date=saved.date||'';row.duration=saved.duration||'';row.size=saved.size||'';
    row.link=saved.link||'';row.registry=saved.registry||'';
    row.title=saved.title||row.title;
    if(!row.rid||!row.sid){row.note='Нет подтверждённых ID исходной записи и сессии';continue;}
    const cacheKey='MTS_ORG_SOURCE_V1:'+key;
    let data=attempted.get(key);
    if(!data){
      try{const raw=cache.get(cacheKey);if(raw)data=JSON.parse(raw);}catch(_){}
    }
    if(!data&&(!row.link||!row.duration||!row.date||!row.teacher)&&requests<20){
      requests++;
      try{
        const file=mtsRoomsApi_('get','fileSystem/file/'+encodeURIComponent(row.rid));
        if(String(file?.id||'')!==row.rid||
          (file.eventSession?.id!=null&&String(file.eventSession.id)!==row.sid))
          throw Error('API не подтвердил принадлежность исходного файла');
        const fields=mtsRecSourceFields_(file);
        const date=String(file.createAt||file.createdAt||row.date||'');
        let link=fields['МТС: просмотр записи']||'';
        // Some file responses omit link. Use the existing exact ID+session
        // records lookup when a confirmed source date is available.
        if(!link&&!row.link&&date&&requests<20){
          requests++;
          link=mtsRecViewerFind_(row.rid,row.sid,date).url||'';
        }
        data={date,title:String(file.name||''),link,
          subject:String(file.eventSession?.name||''),teacher:String(file.eventSession?.description||''),
          duration:mtsRecDurationDisplay_(fields['Длительность записи, с']),
          size:mtsRecMegabytes_(fields['Размер исходной записи, байт'])};
        if(!link&&!row.link)data.note='МТС не вернул подтверждённую ссылку';
      }catch(e){data={note:mtsArchiveMetaError_(e)};}
      attempted.set(key,data);
      try{cache.put(cacheKey,JSON.stringify(data),data.note?300:21600);}catch(_){}
    }
    if(data){
      for(const field of ['date','title','link','duration','size','subject','teacher'])if(data[field]&&!row[field])row[field]=data[field];
      row.note=data.note||'';
    }else if(!row.link)row.note='Ссылка будет запрошена при следующем обновлении';
    if(!row.teacher){
      const sessionKey='MTS_ORG_SESSION_V1:'+row.sid;
      let session;
      try{const raw=cache.get(sessionKey);if(raw)session=JSON.parse(raw);}catch(_){}
      if(!session&&requests<20){
        requests++;
        try{
          const info=mtsRoomsApi_('get','eventsessions/'+encodeURIComponent(row.sid));
          if(String(info?.id||'')!==row.sid)throw Error('API не подтвердил ID сессии');
          session={subject:String(info.name||''),teacher:String(info.description||'')};
          cache.put(sessionKey,JSON.stringify(session),21600);
        }catch(e){row.note=[row.note,mtsArchiveMetaError_(e)].filter(Boolean).join(' — ');}
      }
      if(session){row.subject=session.subject||row.subject;row.teacher=session.teacher||row.teacher;}
    }
  }
  // Reject ambiguous shared URLs across distinct source recordings.
  const urls=new Map();
  for(const row of m.rows)if(row.link){
    if(!urls.has(row.link))urls.set(row.link,new Set());
    urls.get(row.link).add(row.rid+':'+row.sid);
  }
  for(const row of m.rows)if(row.link&&urls.get(row.link).size>1){
    row.link='';row.note='Одинаковая ссылка у разных записей — требуется сверка';
  }
  return m;
}
function mtsOrgQueueGrid_(m,at,peak,from){
  const h=MTS_ORG_QUEUE.headers,n=h.length,offset=n+1,width=n+7;
  const grid=Array.from({length:Math.max(6+m.rows.length,6+m.groups.length)},()=>Array(width).fill(''));
  const put=(r,c,v)=>grid[r][c]=v;
  put(0,0,MTS_ORG_QUEUE.marker);
  put(0,offset,'По аккаунтам (пользователь конвертации из API)');
  put(1,0,'Processing');put(1,1,m.processing);put(1,2,'Waiting');put(1,3,m.waiting);
  put(1,4,'Всего');put(1,5,m.total);put(1,6,'Другие');put(1,7,m.other);
  put(1,8,'Наблюдаемый пик processing');put(1,9,peak);
  put(1,10,'Наши активные (API)');put(1,11,m.managed??'Не проверено');
  put(1,12,'Лимит наших');put(1,13,10);
  put(1,14,'Сторонние');put(1,15,m.managed==null?'':m.total-m.managed);
  put(2,10,m.managed==null?'Принадлежность аккаунтов не проверена':m.managed>=10?'Новые запросы заблокированы до освобождения места':'Свободно по видимой очереди: '+(10-m.managed)+'; резервы проверяются перед POST');
  put(2,0,'Обновлено МСК');put(2,1,mtsOrgQueueDate_(at));put(2,4,'Данные доступны токену; период с '+from);
  put(3,0,'Состояние');put(3,1,'Актуально на время снимка');
  put(4,0,'Начало — первое наблюдение processing, не точное время. Продолжительность — нижняя оценка без ожидания.');
  if(m.duplicates)put(4,offset,'Повторные ID API исключены: '+m.duplicates);
  h.forEach((v,i)=>put(5,i,v));
  ['Аккаунт','ID аккаунта','Processing','Waiting','Другие','Всего'].forEach((v,i)=>put(5,offset+i,v));
  m.rows.forEach((r,i)=>{
    const row={
      'ID записи':r.rid,'Название записи':r.title,'Статус конвертации':r.state,
      'Дата записи':mtsOrgQueueRecordDate_(r.date),'МТС: просмотр записи':r.link,'Длительность записи':r.duration,
      'Размер исходной записи, МБ':r.size,'Дисциплина':r.subject,'Преподаватель':r.teacher,
      'Прогресс конвертации, %':r.progress,'Начало конвертации, МСК':r.processingTiming?.[1]||'',
      'Продолжительность конвертации':r.processingTiming?.[2]||'',
      'Аккаунт':r.owner,'ID аккаунта':r.ownerId,'ID сессии':r.sid,'ID конвертации':r.id,
      'Дата и время запроса, МСК':mtsOrgQueueDate_(r.started),
      'Комментарий':[r.conflict,r.registry,r.note,r.processingNote,!r.ownerId?'Пользователь не подтверждён API':''].filter(Boolean).join(' — ')
    };
    h.forEach((v,j)=>put(6+i,j,typeof row[v]==='number'?row[v]:mtsOrgQueueText_(row[v])));
  });
  m.groups.forEach((g,i)=>[mtsOrgQueueText_(g.owner),g.ownerId,g.processing,g.waiting,g.other,g.total].forEach((v,j)=>put(6+i,offset+j,v)));
  return grid;
}
function mtsOrgQueueFind_(book,s,create){
  let sh=book.getSheetByName(MTS_ORG_QUEUE.sheet);
  if(!sh&&create)sh=book.insertSheet(MTS_ORG_QUEUE.sheet);
  if(!sh)throw Error('Лист очереди отсутствует; откройте его через меню.');
  if(s&&String(sh.getSheetId())!==s.sheetId)throw Error('Лист очереди заменён; мониторинг остановлен.');
  if(sh.getLastRow()&&sh.getRange(1,1).getDisplayValue()!==MTS_ORG_QUEUE.marker)
    throw Error('Лист с таким именем содержит другие данные. Они не изменены.');
  return sh;
}
function mtsOrgQueueWrite_(sh,grid){
  const nr=Math.max(grid.length,sh.getLastRow()),nc=grid[0].length;
  if(sh.getMaxRows()<nr)sh.insertRowsAfter(sh.getMaxRows(),nr-sh.getMaxRows());
  if(sh.getMaxColumns()<nc)sh.insertColumnsAfter(sh.getMaxColumns(),nc-sh.getMaxColumns());
  const out=grid.slice();while(out.length<nr)out.push(Array(nc).fill(''));
  // The whole generated snapshot, including summary, is written in one call.
  if(nr>6){sh.getRange(7,5,nr-6,1).setNumberFormat('@');sh.getRange(7,10,nr-6,3).setNumberFormat('@');}
  sh.getRange(1,1,nr,nc).setValues(out);
  sh.setFrozenRows(6);
  sh.getRange(1,1,1,nc).setFontWeight('bold');
  sh.getRange(2,1,1,16).setFontWeight('bold');
  sh.getRange(2,1,1,2).setBackground('#d9ead3');
  sh.getRange(2,3,1,2).setBackground('#fff2cc');
  sh.getRange(6,1,1,nc).setBackground('#d9e5f1').setFontWeight('bold').setWrap(true);
  [235,300,260,125,150,220,145,145,130,180,180,175,130,130,300,125,125,125,310].forEach((w,i)=>sh.setColumnWidth(i+1,w));
  sh.setColumnWidth(MTS_ORG_QUEUE.headers.length+2,240);
  if(nr>6){
    for(const c of [4,16,17,18])sh.getRange(7,c,nr-6,1).setNumberFormat('@');
    sh.getRange(7,8,nr-6,1).setBackground('#ffffff').setNumberFormat('0.##"%"');
    sh.getRange(7,7,nr-6,1).setBackgrounds(out.slice(6).map(row=>[row[6]==='processing'?'#d9ead3':row[6]==='waiting'?'#fff2cc':'#ffffff']));
  }
}
function mtsOrgQueueRefresh_(book,sh,s){
  try{
    const from=new Date(Date.now()-MTS_ORG_QUEUE.days*86400000).toISOString().slice(0,10);
    const m=mtsOrgQueueModel_(mtsRoomsListAll_('converted-records?from='+from+'&isUncompleted=true'));
    const at=new Date().toISOString(),peak=Math.max(Number(s.peak)||0,m.processing);
    try{if(typeof mtsConversionGateScope_==='function'){const scope=mtsConversionGateScope_(book);m.managed=m.rows.filter(r=>mtsConversionGateManaged_(r,scope)).length;}}catch(_){/* Keep the current queue even if account attribution cannot be checked. */}
    try{if(typeof mtsProcTimingLedger_==='function')mtsProcTimingLedger_(book,m,at);}catch(e){for(const row of m.rows)row.processingNote='Хронометраж: '+mtsArchiveMetaError_(e);}
    try{mtsOrgQueueEnrich_(book,m);}catch(e){for(const row of m.rows)row.note='Данные записи: '+mtsArchiveMetaError_(e);}
    mtsOrgQueueWrite_(sh,mtsOrgQueueGrid_(m,at,peak,from));
    SpreadsheetApp.flush();
    s.peak=peak;s.updatedAt=at;mtsOrgQueueSave_(s);
    return {processing:m.processing,waiting:m.waiting,total:m.total,other:m.other,peak,updatedAt:at};
  }catch(e){
    // Preserve previous successful snapshot; explicitly mark it stale.
    if(sh.getLastRow()&&sh.getRange(1,1).getDisplayValue()===MTS_ORG_QUEUE.marker)
      sh.getRange(4,2).setValue('Не обновлено: '+mtsOrgQueueText_(mtsArchiveMetaError_(e)));
    throw e;
  }
}
function mtsOrgQueueView_(){
  const book=SpreadsheetApp.getActiveSpreadsheet(),sh=mtsOrgQueueFind_(book,mtsOrgQueueState_(),false);
  book.setActiveSheet(sh);return {opened:true};
}
function mtsOrgQueueOpen(){
  const book=SpreadsheetApp.getActiveSpreadsheet(),lease=mtsOrgQueueClaim_();
  if(!lease){
    const sh=book.getSheetByName(MTS_ORG_QUEUE.sheet);
    if(sh&&sh.getRange(1,1).getDisplayValue()===MTS_ORG_QUEUE.marker)book.setActiveSheet(sh);
    const message='Мониторинг занят или выполняется основная операция; обновление пропущено.'+
      '\n'+(sh?'Открыт последний сохранённый снимок. ':'')+'Автоматический мониторинг, если включён, продолжит работу по расписанию.';
    SpreadsheetApp.getUi().alert(message);return {busy:true,updated:false};
  }
  try{
    let s=mtsOrgQueueState_();
    if(s&&s.bookId!==book.getId())throw Error('Мониторинг привязан к другой таблице.');
    const sh=mtsOrgQueueFind_(book,s,true);
    if(!s)s={bookId:book.getId(),sheetId:String(sh.getSheetId()),peak:0,triggerUid:''};
    const result=mtsOrgQueueRefresh_(book,sh,s);
    const triggers=ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()===MTS_ORG_QUEUE.handler);
    if(!triggers.length){
      const t=ScriptApp.newTrigger(MTS_ORG_QUEUE.handler).timeBased().everyMinutes(5).create();
      s.triggerUid=String(t.getUniqueId());mtsOrgQueueSave_(s);
    }else{
      s.triggerUid=String(triggers[0].getUniqueId());mtsOrgQueueSave_(s);
    }
    book.setActiveSheet(sh);
    return result;
  }finally{mtsOrgQueueRelease_(lease);}
}
function mtsOrgQueueTick(e){
  const lease=mtsOrgQueueClaim_();
  if(!lease)return {busy:true};
  try{
    const s=mtsOrgQueueState_();
    if(!s||!s.triggerUid||(e?.triggerUid&&String(e.triggerUid)!==s.triggerUid))return;
    const book=SpreadsheetApp.openById(s.bookId),sh=mtsOrgQueueFind_(book,s,false);
    return mtsOrgQueueRefresh_(book,sh,s);
  }finally{mtsOrgQueueRelease_(lease);}
}
function mtsOrgQueueStop(){
  const lease=mtsOrgQueueClaim_();
  if(!lease)throw Error('Мониторинг занят или выполняется основная операция; повторите остановку.');
  try{
    const s=mtsOrgQueueState_(),book=SpreadsheetApp.getActiveSpreadsheet();
    if(s&&s.bookId!==book.getId())throw Error('Мониторинг привязан к другой таблице.');
    if(s){s.triggerUid='';mtsOrgQueueSave_(s);}
    for(const t of ScriptApp.getProjectTriggers())
      if(t.getHandlerFunction()===MTS_ORG_QUEUE.handler)ScriptApp.deleteTrigger(t);
    const sh=book.getSheetByName(MTS_ORG_QUEUE.sheet);
    if(sh&&sh.getRange(1,1).getDisplayValue()===MTS_ORG_QUEUE.marker)
      sh.getRange(4,2).setValue('Автообновление остановлено; показан последний снимок.');
    SpreadsheetApp.flush();
    return {stopped:true};
  }finally{mtsOrgQueueRelease_(lease);}
}
