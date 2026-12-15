/** Observe the real processing transition, not the request timestamp.
 * One row per conversion ID, verified against record and session. No POSTs.
 * A first processing observation is an upper bound on start; the displayed
 * duration is a lower bound, and can never include waiting before observation.
 */
const MTS_PROC_TIME=Object.freeze({
  sheet:'МТС Хронометраж',request:'Дата и время запроса, МСК',begin:'Начало конвертации, МСК',
  duration:'Продолжительность конвертации',legacy:'От запроса до MP4 (включая ожидание)',
  headers:['ID конвертации','ID записи','ID сессии','Запрос UTC','Последний waiting UTC',
    'Первый processing UTC','Завершение UTC','Последний статус','Последнее наблюдение UTC','Примечание']
});
function mtsProcTimingMoscow_(v){
  const iso=mtsRecTimingIso_(v);
  return iso?Utilities.formatDate(new Date(iso),'Europe/Moscow','dd.MM.yyyy HH:mm:ss'):'';
}
function mtsProcTimingObserve_(old,r,at){
  const id=String(r.id||''),rid=String(r.rid||''),sid=String(r.sid||'');
  if(!/^\d+$/.test(id)||!/^\d+$/.test(rid)||!/^\d+$/.test(sid)||!mtsRecTimingIso_(at))return null;
  if(old&&(old[0]!==id||old[1]!==rid||old[2]!==sid))throw Error('Хронометраж: конфликт ID конвертации '+id);
  const a=old?old.slice():[id,rid,sid,'','','','','','',''];
  const req=mtsRecTimingIso_(r.started),state=String(r.state||'').trim().toLowerCase();
  if(req)a[3]=req;
  if(a[8]&&at<a[8])return a;
  if(state==='waiting'){
    if(a[5]){a[5]='';a[6]='';a[9]='Повторный waiting: предыдущий интервал обработки не используется.';}
    a[4]=at;
  }else if(state==='processing'){
    if(!a[5])a[5]=at;
    a[9]=a[4]?'Начало между последним waiting и первым processing.':'Начало не позднее первого processing; предыдущий waiting не наблюдался.';
  }else if(state==='completed'){
    const end=mtsRecTimingIso_(r.end);
    if(end)a[6]=end;
    else if(!a[6])a[9]='Завершение подтверждено, точное время не получено.';
  }
  a[7]=state;a[8]=at;
  return a;
}
function mtsProcTimingValues_(a,at){
  if(!a)return ['','',''];
  const end=a[7]==='processing'?at:a[7]==='completed'?a[6]:'';
  const elapsed=a[5]&&end?Date.parse(end)-Date.parse(a[5]):NaN;
  return [mtsProcTimingMoscow_(a[3]),mtsProcTimingMoscow_(a[5]),mtsRecTimingText_(elapsed)];
}
function mtsProcTimingNote_(a){
  if(!a||!a[5])return 'Фактическое начало processing не наблюдалось; длительность не рассчитывается из времени запроса.';
  return 'Первое наблюдение processing: '+mtsProcTimingMoscow_(a[5])+
    (a[4]?'; последний waiting: '+mtsProcTimingMoscow_(a[4]):'; предшествующий waiting не наблюдался')+
    '. Начало не позднее указанного времени; продолжительность — нижняя оценка, без ожидания. '+
    (a[6]?'Завершение по API: '+mtsProcTimingMoscow_(a[6])+'.':'');
}
function mtsProcTimingLedger_(book,m,at){
  const h=MTS_PROC_TIME.headers;let sh=book.getSheetByName(MTS_PROC_TIME.sheet);
  if(!sh){sh=book.insertSheet(MTS_PROC_TIME.sheet);sh.getRange(1,1,1,h.length).setValues([h]).setFontWeight('bold');sh.setFrozenRows(1);}
  const actual=sh.getRange(1,1,1,h.length).getDisplayValues()[0];
  if(h.some((v,i)=>actual[i]!==v))throw Error('Хронометраж: другая структура технического листа.');
  const n=sh.getLastRow()-1,rows=n>0?sh.getRange(2,1,n,h.length).getDisplayValues():[],byId=new Map();
  for(const a of rows){if(!a[0])continue;if(byId.has(a[0]))throw Error('Хронометраж: повтор ID '+a[0]);byId.set(a[0],a);}
  const active=new Set();
  for(const r of m.rows){
    active.add(r.id);const a=mtsProcTimingObserve_(byId.get(r.id),r,at);if(a)byId.set(r.id,a);
  }
  let checks=0;
  // A vanished job is not necessarily completed. Check exact identity and
  // terminal state; keep unresolved rows for the following regular polls.
  for(const [id,a] of byId){
    if(active.has(id)||!['waiting','processing','completed'].includes(a[7])||a[6]||checks>=15)continue;
    checks++;
    try{
      const j=mtsRoomsApi_('get','records/conversions/'+id,undefined,{retry429:false});
      if(String(j?.id||'')!==id||String(j?.recordFile?.id||j?.recordFileId||'')!==a[1]||
         (j?.recordFile?.eventSession?.id||j?.eventSessionId)&&String(j.recordFile?.eventSession?.id||j.eventSessionId)!==a[2])continue;
      const next=mtsProcTimingObserve_(a,{id,rid:a[1],sid:a[2],state:j.state,
        started:j.fileSystem?.createAt||j.createAt||a[3],end:j.convertedAt},at);
      if(next)byId.set(id,next);
    }catch(_){}
  }
  const out=[...byId.values()];
  if(out.length+1>sh.getMaxRows())sh.insertRowsAfter(sh.getMaxRows(),out.length+1-sh.getMaxRows());
  if(out.length){const range=sh.getRange(2,1,out.length,h.length);range.setNumberFormat('@');range.setValues(out);}
  for(const r of m.rows){const a=byId.get(r.id);r.processingTiming=mtsProcTimingValues_(a,at);r.processingNote=mtsProcTimingNote_(a);}
  return byId;
}
function mtsProcTimingLegacyHeader_(h){
  return h===MTS_PROC_TIME.request?'Конвертация: начало МСК':h===MTS_PROC_TIME.legacy?'Время конвертации':h;
}
function mtsProcTimingEnsure_(sh,hr){
  let h=sh.getRange(hr,1,1,sh.getLastColumn()).getDisplayValues()[0];
  const req=h.findIndex(x=>['Конвертация: начало МСК','Время запроса, МСК',MTS_PROC_TIME.request].includes(x));
  const old=h.findIndex(x=>['Время конвертации',MTS_PROC_TIME.legacy].includes(x));
  if(req<0||old<0)return null;
  if(h.filter(x=>['Конвертация: начало МСК','Время запроса, МСК',MTS_PROC_TIME.request].includes(x)).length!==1||
     h.filter(x=>['Время конвертации',MTS_PROC_TIME.legacy].includes(x)).length!==1)throw Error('Хронометраж: неоднозначная шапка '+sh.getName());
  const extras=[MTS_PROC_TIME.begin,MTS_PROC_TIME.duration];
  if(extras.some(k=>h.filter(x=>x===k).length>1))throw Error('Хронометраж: повтор заголовка.');
  if(h[req]===MTS_PROC_TIME.request&&h[req+1]===extras[0]&&h[req+2]===extras[1]&&h[old]===MTS_PROC_TIME.legacy)return req+1;
  for(let i=0;i<extras.length;i++){
    const name=extras[i],dest=req+2+i,from=h.indexOf(name)+1;
    if(!from){sh.insertColumnsAfter(dest-1,1);sh.getRange(hr,dest).setValue(name);h.splice(dest-1,0,name);}
    else if(from!==dest){
      // moveColumns destination is before the original destination index.
      sh.moveColumns(sh.getRange(hr,from),from<dest?dest+1:dest);
      h.splice(dest-1,0,h.splice(from-1,1)[0]);
    }
  }
  sh.getRange(hr,req+1).setValue(MTS_PROC_TIME.request);
  const legacy=h.findIndex(x=>['Время конвертации',MTS_PROC_TIME.legacy].includes(x))+1;
  sh.getRange(hr,legacy).setValue(MTS_PROC_TIME.legacy);
  sh.hideColumns(legacy);
  const count=sh.getMaxRows()-hr;
  if(count>0)sh.getRange(hr+1,req+1,count,3).setNumberFormat('@');
  for(let i=0;i<3;i++){sh.showColumns(req+1+i);sh.setColumnWidth(req+1+i,i===2?175:180);}
  sh.getRange(hr,req+2).setNote('Первое наблюдение processing, начало не позднее этого момента.');
  sh.getRange(hr,req+3).setNote('Нижняя оценка времени обработки от первого processing; ожидание не включается.');
  return req+1;
}
function mtsProcTimingSync_(book,byId,at){
  const knownRequests=new Map();
  for(const name of ['МТС Записи','МТС Архив записей','Комиссионные записи','МТС Единый реестр записей']){
    const sh=book.getSheetByName(name);if(!sh)continue;
    const hr=name==='МТС Единый реестр записей'?9:1;
    // The unified registry migrates itself first, before its strict schema
    // validation. Do not alter a foreign or incomplete header.
    const dest=mtsProcTimingEnsure_(sh,hr);if(!dest)continue;
    const h=sh.getRange(hr,1,1,sh.getLastColumn()).getDisplayValues()[0],n=sh.getLastRow()-hr;
    if(n<=0)continue;
    const ix=k=>h.indexOf(k),cid=ix('ID конвертации'),rid=ix('ID записи'),sid=ix('ID сессии'),raw=ix('Конвертация: начало UTC');
    if([cid,rid,sid].some(i=>i<0))continue;
    const read=i=>i<0?Array.from({length:n},()=>['']):sh.getRange(hr+1,i+1,n,1).getDisplayValues();
    const ids=read(cid),records=read(rid),sessions=read(sid),starts=read(raw),
      existing=sh.getRange(hr+1,dest,n,3).getDisplayValues(),out=[],notes=[];
    for(let i=0;i<n;i++){
      const a=byId.get(ids[i][0]),match=a&&a[1]===records[i][0]&&a[2]===sessions[i][0];
      const values=match?mtsProcTimingValues_(a,at):['','',''];
      const iso=mtsRecTimingIso_(starts[i][0]);
      // Do not guess the date from a time-only legacy cell.
      const saved=existing[i][0],ymd=/^(\d{4})-(\d{2})-(\d{2}) (\d{2}:\d{2}:\d{2})$/.exec(saved);
      const full=/^\d{2}\.\d{2}\.\d{4} \d{2}:\d{2}:\d{2}$/.test(saved)?saved:ymd?ymd[3]+'.'+ymd[2]+'.'+ymd[1]+' '+ymd[4]:'';
      const key=[ids[i][0],records[i][0],sessions[i][0]].join(':');
      values[0]=ids[i][0]?(values[0]||mtsProcTimingMoscow_(iso)||knownRequests.get(key)||full):'';
      if(values[0]&&ids[i][0]&&records[i][0]&&sessions[i][0])knownRequests.set(key,values[0]);
      out.push(values);notes.push([mtsProcTimingNote_(match?a:null),mtsProcTimingNote_(match?a:null)]);
    }
    if(out.some((r,i)=>r.some((v,j)=>v!==existing[i][j]))){
      sh.getRange(hr+1,dest,n,3).setValues(out);
      sh.getRange(hr+1,dest+1,n,2).setNotes(notes);
    }
  }
}

// Called only by the existing recording poll while it owns ScriptLock.
// Do not modify the source registers from an independent monitoring trigger.
// Claiming a new monitor lease also requires ScriptLock, so a finished ledger
// cannot be replaced while we read it. Skip an already-running monitor.
function mtsProcTimingSyncPending_(book){
  if(typeof mtsOrgQueueState_!=='function'||typeof mtsOrgQueueLeaseActive_!=='function'||mtsOrgQueueLeaseActive_())return {skipped:true};
  const state=mtsOrgQueueState_();
  if(!state||state.bookId!==book.getId()||!mtsRecTimingIso_(state.updatedAt))return {skipped:true};
  const props=PropertiesService.getScriptProperties(),key='MTS_PROC_TIMING_SYNC_V1:'+book.getId();
  if(props.getProperty(key)===state.updatedAt)return {skipped:true};
  const sh=book.getSheetByName(MTS_PROC_TIME.sheet);
  if(!sh||sh.getLastRow()<1)return {skipped:true};
  const h=MTS_PROC_TIME.headers,actual=sh.getRange(1,1,1,h.length).getDisplayValues()[0];
  if(h.some((v,i)=>actual[i]!==v))throw Error('Хронометраж: другая структура технического листа.');
  const n=sh.getLastRow()-1,rows=n?sh.getRange(2,1,n,h.length).getDisplayValues():[],byId=new Map();
  for(const a of rows){if(!a[0])continue;if(byId.has(a[0]))throw Error('Хронометраж: повтор ID '+a[0]);byId.set(a[0],a);}
  mtsProcTimingSync_(book,byId,state.updatedAt);
  SpreadsheetApp.flush();
  props.setProperty(key,state.updatedAt);
  return {synced:byId.size};
}
