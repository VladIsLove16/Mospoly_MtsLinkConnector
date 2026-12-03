/** Read-only MTS organization-visible queue snapshot.
 * GET only, no account filter; never writes any recording register.
 * List shape: https://help.mts-link.ru/article/21116 (fileSystem.user,
 * fileSystem.createAt, state, progress, recordFile.eventSession).
 */
const MTS_ORG_QUEUE=Object.freeze({
  sheet:'МТС Очередь конвертаций',marker:'МТС — очередь конвертаций (API)',
  key:'MTS_ORG_QUEUE_V1',handler:'mtsOrgQueueTick',days:89,
  headers:['Аккаунт','ID аккаунта','ID записи','Дата записи','Название записи',
    'МТС: просмотр записи','Длительность записи','Статус конвертации',
    'Прогресс конвертации, %','Конвертация: начало МСК','Время конвертации',
    'Размер исходной записи, МБ','Размер MP4, МБ','Дисциплина','Преподаватель',
    'ID сессии','ID конвертации','Дата и время запроса, МСК','Комментарий']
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
      source:record,
      progress:raw!=null&&raw!==''&&Number.isFinite(progress)&&progress>=0&&progress<=100?progress:''};
    byId.set(id,row);
    const key=ownerId||'unknown';
    const g=groups.get(key)||{owner,ownerId,processing:0,waiting:0,other:0,total:0};
    g.total++;g[state==='processing'?'processing':state==='waiting'?'waiting':'other']++;
    groups.set(key,g);
  }
  const rank=s=>s==='processing'?0:s==='waiting'?1:2;
  const rows=[...byId.values()].sort((a,b)=>rank(a.state)-rank(b.state)||a.started.localeCompare(b.started)||a.id.localeCompare(b.id));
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
      const safeLink=link&&(!modern||new RegExp('/record-file/'+id+'/?(?:[?#].*)?
  const h=MTS_ORG_QUEUE.headers,n=h.length,offset=n+1,width=n+7;
  const grid=Array.from({length:Math.max(6+m.rows.length,6+m.groups.length)},()=>Array(width).fill(''));
  const put=(r,c,v)=>grid[r][c]=v;
  put(0,0,MTS_ORG_QUEUE.marker);
  put(0,offset,'По аккаунтам (пользователь конвертации из API)');
  put(1,0,'Processing');put(1,1,m.processing);put(1,2,'Waiting');put(1,3,m.waiting);
  put(1,4,'Всего');put(1,5,m.total);put(1,6,'Другие');put(1,7,m.other);
  put(1,8,'Наблюдаемый пик processing');put(1,9,peak);
  put(2,0,'Обновлено МСК');put(2,1,mtsOrgQueueDate_(at));put(2,4,'Данные доступны токену; период с '+from);
  put(3,0,'Состояние');put(3,1,'Актуально на время снимка');
  put(4,0,'Начало МСК — время запроса, не начало processing. Пик — наблюдение, не установленный лимит.');
  if(m.duplicates)put(4,offset,'Повторные ID API исключены: '+m.duplicates);
  h.forEach((v,i)=>put(5,i,v));
  ['Аккаунт','ID аккаунта','Processing','Waiting','Другие','Всего'].forEach((v,i)=>put(5,offset+i,v));
  m.rows.forEach((r,i)=>{
    const row={
      'ID записи':r.rid,'Название записи':r.title,'Статус конвертации':r.state,
      'Дата записи':r.date,'МТС: просмотр записи':r.link,'Длительность записи':r.duration,
      'Размер исходной записи, МБ':r.size,'Дисциплина':r.subject,'Преподаватель':r.teacher,
      'Прогресс конвертации, %':r.progress,'Конвертация: начало МСК':r.started?mtsRecTimingMoscow_(r.started):'',
      'Аккаунт':r.owner,'ID аккаунта':r.ownerId,'ID сессии':r.sid,'ID конвертации':r.id,
      'Дата и время запроса, МСК':mtsOrgQueueDate_(r.started),
      'Комментарий':[r.registry,r.note,!r.ownerId?'Пользователь не подтверждён API':''].filter(Boolean).join(' — ')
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
  sh.getRange(1,1,nr,nc).setValues(out);
  sh.setFrozenRows(6);
  sh.setFrozenColumns(0);
  sh.getRange(1,1,1,nc).setFontWeight('bold');
  sh.getRange(2,1,1,10).setFontWeight('bold');
  sh.getRange(2,1,1,2).setBackground('#d9ead3');
  sh.getRange(2,3,1,2).setBackground('#fff2cc');
  sh.getRange(6,1,1,nc).setBackground('#d9e5f1').setFontWeight('bold').setWrap(true);
  [235,125,120,150,310,220,120,160,130,155,140,130,130,220,180,125,125,180,310].forEach((w,i)=>sh.setColumnWidth(i+1,w));
  sh.setColumnWidth(MTS_ORG_QUEUE.headers.length+2,240);
  if(nr>6){
    for(const c of [2,3,16,17])sh.getRange(7,c,nr-6,1).setNumberFormat('@');
    sh.getRange(7,8,nr-6,1).setBackgrounds(out.slice(6).map(row=>[row[7]==='processing'?'#d9ead3':row[7]==='waiting'?'#fff2cc':'#ffffff']));
  }
}
function mtsOrgQueueRefresh_(book,sh,s){
  try{
    const from=new Date(Date.now()-MTS_ORG_QUEUE.days*86400000).toISOString().slice(0,10);
    const m=mtsOrgQueueModel_(mtsRoomsListAll_('converted-records?from='+from+'&isUncompleted=true'));
    const at=new Date().toISOString(),peak=Math.max(Number(s.peak)||0,m.processing);
    try{mtsOrgQueueEnrich_(book,m);}catch(e){for(const row of m.rows)row.note='Данные записи: '+mtsArchiveMetaError_(e);}
    mtsOrgQueueWrite_(sh,mtsOrgQueueGrid_(m,at,peak,from));
    s.peak=peak;s.updatedAt=at;mtsOrgQueueSave_(s);
    return {processing:m.processing,waiting:m.waiting,total:m.total,other:m.other,peak,updatedAt:at};
  }catch(e){
    // Preserve previous successful snapshot; explicitly mark it stale.
    if(sh.getLastRow()&&sh.getRange(1,1).getDisplayValue()===MTS_ORG_QUEUE.marker)
      sh.getRange(4,2).setValue('Не обновлено: '+mtsOrgQueueText_(mtsArchiveMetaError_(e)));
    throw e;
  }
}
function mtsOrgQueueOpen(){
  const book=SpreadsheetApp.getActiveSpreadsheet(),lock=LockService.getScriptLock();
  if(!lock.tryLock(1000))throw Error('Другая операция выполняется. Повторите обновление.');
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
  }finally{lock.releaseLock();}
}
function mtsOrgQueueTick(e){
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(1000))return {busy:true};
  try{
    const s=mtsOrgQueueState_();
    if(!s||!s.triggerUid||(e?.triggerUid&&String(e.triggerUid)!==s.triggerUid))return;
    const book=SpreadsheetApp.openById(s.bookId),sh=mtsOrgQueueFind_(book,s,false);
    return mtsOrgQueueRefresh_(book,sh,s);
  }finally{lock.releaseLock();}
}
function mtsOrgQueueStop(){
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(1000))throw Error('Обновление выполняется; повторите остановку.');
  try{
    const s=mtsOrgQueueState_(),book=SpreadsheetApp.getActiveSpreadsheet();
    if(s&&s.bookId!==book.getId())throw Error('Мониторинг привязан к другой таблице.');
    if(s){s.triggerUid='';mtsOrgQueueSave_(s);}
    for(const t of ScriptApp.getProjectTriggers())
      if(t.getHandlerFunction()===MTS_ORG_QUEUE.handler)ScriptApp.deleteTrigger(t);
    const sh=book.getSheetByName(MTS_ORG_QUEUE.sheet);
    if(sh&&sh.getRange(1,1).getDisplayValue()===MTS_ORG_QUEUE.marker)
      sh.getRange(4,2).setValue('Автообновление остановлено; показан последний снимок.');
    return {stopped:true};
  }finally{lock.releaseLock();}
}
).test(link))?link:'';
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
    row.subject=saved.subject||'';row.teacher=saved.teacher||'';
    row.date=saved.date||'';row.duration=saved.duration||'';row.size=saved.size||'';
    row.link=saved.link||'';row.registry=saved.registry||'';
    row.title=saved.title||row.title;
    if(!row.rid||!row.sid){row.note='Нет подтверждённых ID исходной записи и сессии';continue;}
    const cacheKey='MTS_ORG_SOURCE_V1:'+key;
    let data=attempted.get(key);
    if(!data){
      try{const raw=cache.get(cacheKey);if(raw)data=JSON.parse(raw);}catch(_){}
    }
    if(!data&&(!row.link||!row.duration||!row.date)&&requests<20){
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
          duration:mtsRecDurationDisplay_(fields['Длительность записи, с']),
          size:mtsRecMegabytes_(fields['Размер исходной записи, байт'])};
        if(!link&&!row.link)data.note='МТС не вернул подтверждённую ссылку';
      }catch(e){data={note:mtsArchiveMetaError_(e)};}
      attempted.set(key,data);
      try{cache.put(cacheKey,JSON.stringify(data),data.note?300:21600);}catch(_){}
    }
    if(data){
      for(const field of ['date','title','link','duration','size'])if(data[field]&&!row[field])row[field]=data[field];
      row.note=data.note||'';
    }else if(!row.link)row.note='Ссылка будет запрошена при следующем обновлении';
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
  put(2,0,'Обновлено МСК');put(2,1,mtsOrgQueueDate_(at));put(2,4,'Данные доступны токену; период с '+from);
  put(3,0,'Состояние');put(3,1,'Актуально на время снимка');
  put(4,0,'Начало МСК — время запроса, не начало processing. Пик — наблюдение, не установленный лимит.');
  if(m.duplicates)put(4,offset,'Повторные ID API исключены: '+m.duplicates);
  h.forEach((v,i)=>put(5,i,v));
  ['Аккаунт','ID аккаунта','Processing','Waiting','Другие','Всего'].forEach((v,i)=>put(5,offset+i,v));
  m.rows.forEach((r,i)=>{
    const row={
      'ID записи':r.rid,'Название записи':r.title,'Статус конвертации':r.state,
      'Прогресс конвертации, %':r.progress,'Конвертация: начало МСК':r.started?mtsRecTimingMoscow_(r.started):'',
      'Аккаунт':r.owner,'ID аккаунта':r.ownerId,'ID сессии':r.sid,'ID конвертации':r.id,
      'Дата и время запроса, МСК':mtsOrgQueueDate_(r.started),
      'Комментарий':!r.ownerId?'Пользователь не подтверждён API':''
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
  sh.getRange(1,1,nr,nc).setValues(out);
  sh.setFrozenRows(6);
  sh.getRange(1,1,1,nc).setFontWeight('bold');
  sh.getRange(2,1,1,10).setFontWeight('bold');
  sh.getRange(2,1,1,2).setBackground('#d9ead3');
  sh.getRange(2,3,1,2).setBackground('#fff2cc');
  sh.getRange(6,1,1,nc).setBackground('#d9e5f1').setFontWeight('bold').setWrap(true);
  [180,180,120,150,310,180,120,160,130,155,140,130,130,220,125,125,125,180,260].forEach((w,i)=>sh.setColumnWidth(i+1,w));
  sh.setColumnWidth(MTS_ORG_QUEUE.headers.length+2,240);
  if(nr>6){
    for(const c of [3,15,16,17])sh.getRange(7,c,nr-6,1).setNumberFormat('@');
    sh.getRange(7,8,nr-6,1).setBackgrounds(out.slice(6).map(row=>[row[7]==='processing'?'#d9ead3':row[7]==='waiting'?'#fff2cc':'#ffffff']));
  }
}
function mtsOrgQueueRefresh_(book,sh,s){
  try{
    const from=new Date(Date.now()-MTS_ORG_QUEUE.days*86400000).toISOString().slice(0,10);
    const m=mtsOrgQueueModel_(mtsRoomsListAll_('converted-records?from='+from+'&isUncompleted=true'));
    const at=new Date().toISOString(),peak=Math.max(Number(s.peak)||0,m.processing);
    mtsOrgQueueWrite_(sh,mtsOrgQueueGrid_(m,at,peak,from));
    s.peak=peak;s.updatedAt=at;mtsOrgQueueSave_(s);
    return {processing:m.processing,waiting:m.waiting,total:m.total,other:m.other,peak,updatedAt:at};
  }catch(e){
    // Preserve previous successful snapshot; explicitly mark it stale.
    if(sh.getLastRow()&&sh.getRange(1,1).getDisplayValue()===MTS_ORG_QUEUE.marker)
      sh.getRange(4,2).setValue('Не обновлено: '+mtsOrgQueueText_(mtsArchiveMetaError_(e)));
    throw e;
  }
}
function mtsOrgQueueOpen(){
  const book=SpreadsheetApp.getActiveSpreadsheet(),lock=LockService.getScriptLock();
  if(!lock.tryLock(1000))throw Error('Другая операция выполняется. Повторите обновление.');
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
  }finally{lock.releaseLock();}
}
function mtsOrgQueueTick(e){
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(1000))return {busy:true};
  try{
    const s=mtsOrgQueueState_();
    if(!s||!s.triggerUid||(e?.triggerUid&&String(e.triggerUid)!==s.triggerUid))return;
    const book=SpreadsheetApp.openById(s.bookId),sh=mtsOrgQueueFind_(book,s,false);
    return mtsOrgQueueRefresh_(book,sh,s);
  }finally{lock.releaseLock();}
}
function mtsOrgQueueStop(){
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(1000))throw Error('Обновление выполняется; повторите остановку.');
  try{
    const s=mtsOrgQueueState_(),book=SpreadsheetApp.getActiveSpreadsheet();
    if(s&&s.bookId!==book.getId())throw Error('Мониторинг привязан к другой таблице.');
    if(s){s.triggerUid='';mtsOrgQueueSave_(s);}
    for(const t of ScriptApp.getProjectTriggers())
      if(t.getHandlerFunction()===MTS_ORG_QUEUE.handler)ScriptApp.deleteTrigger(t);
    const sh=book.getSheetByName(MTS_ORG_QUEUE.sheet);
    if(sh&&sh.getRange(1,1).getDisplayValue()===MTS_ORG_QUEUE.marker)
      sh.getRange(4,2).setValue('Автообновление остановлено; показан последний снимок.');
    return {stopped:true};
  }finally{lock.releaseLock();}
}
