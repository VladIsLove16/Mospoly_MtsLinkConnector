/**
 * Display-only recording timing. Does NOT start/stop/redo MTS conversions.
 *
 * The visible "Время конвертации" is HH:MM:SS TEXT: includes queue+processing,
 * does not wrap at 24 h. Prefer MTS's exact timestamps; when unavailable,
 * use the first observed completed poll and mark the result as estimated.
 *
 * Hidden timestamps are UTC ISO 8601 and tied to a confirmed conversion ID.
 * No guesswork on historic MP4s without a matching MTS history record.
 */
const MTS_REC_TIMING=Object.freeze({
  display:'Время конвертации',
  start:'Конвертация: начало UTC',
  end:'Конвертация: завершение UTC',
  source:'Конвертация: источник времени',
  maxMs:31*86400000,
  historicDays:90,
  pages:4,
  pageSize:500,
  maxRunMs:120000
});
function mtsRecTimingCols_(c){
  if(!c||!c.sh||typeof mtsRecColumns_!=='function')return null;
  try{
    const cols=mtsRecColumns_(c.sh),norm=name=>mtsRoomsNormalize_(name);
    return [MTS_REC_TIMING.display,MTS_REC_TIMING.start,
      MTS_REC_TIMING.end,MTS_REC_TIMING.source]
      .every(name=>!!cols[norm(name)])?cols:null;
  }catch(_){return null;}
}
function mtsRecTimingIso_(value){
  const text=String(value==null?'':value).trim();
  // UserAPI may serialize offsets as +03:00 or +0300.
  const normalized=text.replace(/([+-]\d{2})(\d{2})$/, '$1:$2');
  if(!/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}(?::\d{2})?(?:\.\d+)?(?:Z|[+-]\d{2}:\d{2})$/i
     .test(normalized))return '';
  const millis=Date.parse(normalized);
  return Number.isFinite(millis)?new Date(millis).toISOString():'';
}
function mtsRecTimingText_(ms){
  if(!Number.isFinite(ms)||ms<0||ms>MTS_REC_TIMING.maxMs)return '';
  const seconds=Math.round(ms/1000);
  return [Math.floor(seconds/3600),Math.floor(seconds%3600/60),seconds%60]
    .map(x=>String(x).padStart(2,'0')).join(':');
}
function mtsRecTimingMoscow_(value){
  const iso=mtsRecTimingIso_(value);
  return iso?Utilities.formatDate(new Date(iso),'Europe/Moscow','HH:mm:ss'):'';
}
/** Derive a visible date/time from the original UTC timestamp, never
 * reinterpret a date without its timezone or overwrite the UTC source. */
function mtsRecTimingMoscowBackfill_(sh){
  const cols=mtsRecColumns_(sh),raw=cols[mtsRoomsNormalize_(MTS_REC_TIMING.start)],
    display=cols[mtsRoomsNormalize_('Конвертация: начало МСК')];
  if(!raw||!display)return 0;
  if(sh.getMaxRows()>1)sh.getRange(2,display,sh.getMaxRows()-1,1).setNumberFormat('@');
  const n=sh.getLastRow()-1;
  if(n<1)return 0;
  const values=sh.getRange(2,raw,n,1).getValues();
  const full=!!cols[mtsRoomsNormalize_('Дата и время запроса, МСК')];
  const out=values.map(x=>{const v=x[0] instanceof Date?x[0].toISOString():x[0];return [full&&typeof mtsProcTimingMoscow_==='function'?mtsProcTimingMoscow_(v):mtsRecTimingMoscow_(v)];});
  sh.getRange(2,display,n,1).setValues(out);
  return out.filter(x=>x[0]).length;
}
function mtsRecTimingWrite_(c,fields){
  const cols=mtsRecTimingCols_(c);
  if(!cols)return false;
  try{
    for(const [name,value] of Object.entries(fields))
      c.set(name,String(value==null?'':value));
    if(Object.hasOwn(fields,MTS_REC_TIMING.start)&&cols[mtsRoomsNormalize_('Конвертация: начало МСК')])
      c.set('Конвертация: начало МСК',cols[mtsRoomsNormalize_('Дата и время запроса, МСК')]&&typeof mtsProcTimingMoscow_==='function'?mtsProcTimingMoscow_(fields[MTS_REC_TIMING.start]):mtsRecTimingMoscow_(fields[MTS_REC_TIMING.start]));
    return true;
  }catch(e){
    Logger.log('Время MP4: не удалось записать метаданные: '+
      String(e&&e.message||e).slice(0,120));
    return false;
  }
}
function mtsRecTimingRead_(c,name){
  if(!mtsRecTimingCols_(c))return '';
  try{return String(c.get(name)||'').trim();}catch(_){return '';}
}
/** Call ONLY after POST returns an unambiguous NEW conversion ID. */
function mtsRecTimingStart_(c,conversionId,requestedAt){
  if(!/^\d+$/.test(String(conversionId||''))||
     String(c.get('ID конвертации'))!==String(conversionId))return false;
  const iso=mtsRecTimingIso_(requestedAt)||new Date().toISOString();
  const cols=mtsRecTimingCols_(c);
  if(cols)for(const k of ['Начало конвертации, МСК','Продолжительность конвертации'])if(cols[mtsRoomsNormalize_(k)])c.set(k,'');
  return mtsRecTimingWrite_(c,{
    [MTS_REC_TIMING.start]:iso,
    [MTS_REC_TIMING.end]:'',
    [MTS_REC_TIMING.display]:'',
    [MTS_REC_TIMING.source]:''
  });
}
/**
 * Only accepts exact conversion ID, and matching original record/session
 * when MTS supplies those identities; never mixes two different jobs.
 */
function mtsRecTimingFromRemote_(c,item){
  if(!item||String(item.id||'')!==String(c.get('ID конвертации'))||
     !/^\d+$/.test(String(item.id||'')))return false;
  // Exact server-derived duration requires ALL three identities, not only
  // a conversion ID copied from an editable cell.
  const record=item.recordFile||{};
  if(!/^[0-9]+$/.test(String(record.id||''))||
     String(record.id)!==String(c.get('ID записи'))||
     !record.eventSession||!/^[0-9]+$/.test(String(record.eventSession.id||''))||
     String(record.eventSession.id)!==String(c.get('ID сессии')))return false;
  const start=mtsRecTimingIso_(item.fileSystem&&item.fileSystem.createAt||
    item.createAt||item.createdAt);
  const end=mtsRecTimingIso_(item.convertedAt);
  if(!start||!end)return false;
  const duration=Date.parse(end)-Date.parse(start);
  const formatted=mtsRecTimingText_(duration);
  if(!formatted)return false;
  if(String(item.state||'').toLowerCase()!=='completed'&&
     String(c.get('Статус конвертации')).toLowerCase()!=='completed')return false;
  return mtsRecTimingWrite_(c,{
    [MTS_REC_TIMING.start]:start,
    [MTS_REC_TIMING.end]:end,
    [MTS_REC_TIMING.display]:formatted,
    [MTS_REC_TIMING.source]:'МТС API (точно)'
  });
}
/** Poll completion: prefer exact server history; otherwise mark an estimate.
 * Existing exact or already-observed end times are never overwritten.
 */
function mtsRecTimingCompleted_(c,snapshot){
  if(!mtsRecTimingCols_(c))return false;
  if(mtsRecTimingFromRemote_(c,snapshot))return true;
  if(mtsRecTimingRead_(c,MTS_REC_TIMING.display))return false;
  const start=mtsRecTimingIso_(mtsRecTimingRead_(c,MTS_REC_TIMING.start));
  if(!start)return false; // Historical starts are not guessed.
  const end=mtsRecTimingIso_(mtsRecTimingRead_(c,MTS_REC_TIMING.end))||
    new Date().toISOString();
  const elapsed=mtsRecTimingText_(Date.parse(end)-Date.parse(start));
  if(!elapsed)return false;
  return mtsRecTimingWrite_(c,{
    [MTS_REC_TIMING.end]:end,
    [MTS_REC_TIMING.display]:elapsed,
    [MTS_REC_TIMING.source]:'По проверке (приблизительно)'
  });
}
/**
 * On-demand read-only MTS history scan, bounded to 90 days / 4 pages.
 * Writes ONLY empty timing fields for completed rows if exact start/end and
 * record/session/conversion identity are verified. No MTS PUT/POST/DELETE.
 */
function mtsRecTimingBackfillFromMenu(){
  try{
    const ui=SpreadsheetApp.getUi();
    if(ui.alert('Восстановление времени конвертации',
      'Найти точные времена старых completed в истории МТС за последние '+
      MTS_REC_TIMING.historicDays+' дней (не более '+
      (MTS_REC_TIMING.pages*MTS_REC_TIMING.pageSize)+
      ' записей)?\n\nИзменятся только пустые поля времени. '+
      'Конвертация, Яндекс, ссылки и права доступа НЕ изменяются.',
      ui.ButtonSet.YES_NO)!==ui.Button.YES)return {canceled:true};
    const lock=LockService.getScriptLock();
    if(!lock.tryLock(1000))throw Error('Другой процесс работает. Повторите позже.');
    let report;
    try{
      const sh=mtsRecSheet_(),cols=mtsRecColumns_(sh);
      const idx=name=>cols[mtsRoomsNormalize_(name)]-1;
      const required=['ID конвертации','ID записи','ID сессии',
        'Статус конвертации',MTS_REC_TIMING.display];
      if(required.some(name=>!cols[mtsRoomsNormalize_(name)]))
        throw Error('Нет нужных столбцов в «МТС Записи».');
      const count=Math.max(0,sh.getLastRow()-1),width=sh.getLastColumn();
      const rows=count?sh.getRange(2,1,count,width).getDisplayValues():[];
      const targets=new Map();
      for(let i=0;i<rows.length;i++){
        const v=rows[i],id=String(v[idx('ID конвертации')]||'').trim();
        if(!/^\d+$/.test(id)||String(v[idx('Статус конвертации')]).toLowerCase()!=='completed'||
           String(v[idx(MTS_REC_TIMING.display)]||'').trim())continue;
        if(!targets.has(id))targets.set(id,[]);
        targets.get(id).push(i+2);
      }
      report={eligible:[...targets.values()].reduce((n,x)=>n+x.length,0),
        scanned:0,restored:0,notFound:0,truncated:false};
      if(targets.size){
        const from=new Date(Date.now()-MTS_REC_TIMING.historicDays*86400000)
          .toISOString().slice(0,10);
        const until=Date.now()+MTS_REC_TIMING.maxRunMs;
        const matching=new Map();
        for(let page=1;page<=MTS_REC_TIMING.pages;page++){
          if(Date.now()>until-10000){report.truncated=true;break;}
          const result=mtsRoomsApi_('get','converted-records?from='+from+
            '&isUncompleted=true&perPage='+MTS_REC_TIMING.pageSize+'&page='+page);
          const items=mtsRoomsItems_(result);
          report.scanned+=items.length;
          for(const item of items){
            const id=String(item&&item.id||'');
            if(targets.has(id)){
              if(!matching.has(id))matching.set(id,[]);
              matching.get(id).push(item);
            }
          }
          if(items.length<MTS_REC_TIMING.pageSize)break;
          if(page===MTS_REC_TIMING.pages)report.truncated=true;
        }
        for(const [id,locations] of targets){
          const history=matching.get(id)||[];
          if(history.length!==1||locations.length!==1){report.notFound+=locations.length;continue;}
          const c=mtsRecContext_(sh,locations[0]);
          if(String(c.get('ID конвертации'))!==id||
             String(c.get('Статус конвертации')).toLowerCase()!=='completed'||
             c.get(MTS_REC_TIMING.display))continue;
          if(mtsRecTimingFromRemote_(c,history[0]))report.restored++;
          else report.notFound++;
        }
      }
    }finally{lock.releaseLock();}
    ui.alert('Время конвертации',
      'Подходящих старых строк: '+report.eligible+
      '\nПросмотрено в истории МТС: '+report.scanned+
      '\nВосстановлено точно: '+report.restored+
      '\nБез подтверждённых времён: '+report.notFound+
      (report.truncated?'\nИстория обработана не полностью из-за лимита.':'')+
      '\nНикаких запросов на новую конвертацию не отправлялось.',
      ui.ButtonSet.OK);
    return report;
  }catch(e){mtsRoomsError_(e);}
}

/** Rename in place, keeping legacy internal key via mtsRecColumns_ alias. */
function mtsRecTimingRenameHeaders_(book){
  for(const name of ['МТС Записи','МТС Архив записей','Комиссионные записи']){
    const sh=book.getSheetByName(name);if(!sh||!sh.getLastColumn())continue;
    const h=sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0];
    const old=h.indexOf('Конвертация: начало МСК'),current=h.indexOf('Время запроса, МСК');
    if(old>=0&&current<0&&h.filter(x=>x==='Конвертация: начало МСК').length===1)
      sh.getRange(1,old+1).setValue('Время запроса, МСК');
  }
}
