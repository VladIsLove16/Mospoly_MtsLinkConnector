/** The existing 10-minute recording poll is the only required automatic
 * dispatcher. No start-selection state, extra trigger or frozen row scope.
 * The common POST gate remains the authority for identity and live capacity.
 */
let MTS_AUTO_DISPATCH_PASS_=null;
function mtsAutoDispatchUnavailable_(rid,owner,main){
  return !!MTS_AUTO_DISPATCH_PASS_&&(MTS_AUTO_DISPATCH_PASS_.records.has(rid)||
    !!owner&&MTS_AUTO_DISPATCH_PASS_.owners.has(owner));
}
function mtsAutoDispatchExclude_(rid,owner){
  if(!MTS_AUTO_DISPATCH_PASS_)return;
  if(rid)MTS_AUTO_DISPATCH_PASS_.records.add(String(rid));
  if(owner)MTS_AUTO_DISPATCH_PASS_.owners.add(String(owner));
}
function mtsAutoDispatchId_(id){return /^[1-9]\d*$/.test(String(id||''));}
function mtsAutoDispatchNoFile_(row){
  return !['MP4 ссылка','Яндекс: путь','Яндекс: операция','Яндекс: ссылка',
    'Облако Mail: путь','Облако Mail: операция','Облако Mail: ссылка'].some(k=>row.get(k))&&
    !['Яндекс: статус','Облако Mail: статус'].some(k=>row.get(k)==='Загружено');
}
// Existing commission links become eligible automatically; imported future
// defenses still require the exact approved link and end+30 minute boundary.
function mtsAutoDispatchCommissionRows_(book,rows){
  rows=rows||mtsDispatchRows_(book,'Комиссионные записи');
  const now=Date.now(),job=typeof mtsComScheduleState_==='function'?mtsComScheduleState_():null;
  const keys=new Map(),ids=new Map(),links=new Map();
  for(const row of rows){
    if(row.rid)ids.set(row.rid,(ids.get(row.rid)||0)+1);
    let link;
    try{link=mtsCommissionSource_({get:row.get});}catch(_){continue;}
    const key=mtsCommissionLinkKey_(link);
    if(!key)continue;
    links.set(row.row,{link,key});keys.set(key,(keys.get(key)||0)+1);
  }
  return rows.flatMap(row=>{
    const ref=links.get(row.row);
    if(!ref||keys.get(ref.key)!==1||row.cv||!MTS_COMMISSION.pending.includes(row.state)||!mtsAutoDispatchNoFile_(row))return [];
    if(row.rid&&(!mtsAutoDispatchId_(row.rid)||ids.get(row.rid)!==1)||row.sid&&!mtsAutoDispatchId_(row.sid))return [];
    if(row.get('МТС: удаление')||row.get('МТС: удалена, дата'))return [];
    const scheduled=['Комиссия: плановая дата','Комиссия: окончание','Комиссия: источник графика','Комиссия: запрос обработки'].some(k=>row.get(k));
    if(scheduled&&(job&&job.phase!=='done'||!mtsComScheduleDue_(row.get,now)))return [];
    const next=Date.parse(row.get('Комиссия: следующая проверка UTC'));
    if(Number.isFinite(next)&&now<next)return [];
    return [{...row,link:ref.link,known:mtsAutoDispatchId_(row.rid)&&mtsAutoDispatchId_(row.sid)}];
  });
}
function mtsAutoDispatchArchiveRows_(book){
  if(mtsArchiveExpState_())return [];
  const sh=book.getSheetByName('МТС Архив записей');
  if(!sh||sh.getLastRow()<2)return [];
  const other=new Set([...mtsDispatchRows_(book,'МТС Записи'),...mtsDispatchRows_(book,'Комиссионные записи')].map(row=>row.rid).filter(Boolean));
  const rows=mtsDispatchRows_(book,'МТС Архив записей'),byRow=new Map(rows.map(row=>[row.row,row]));
  return mtsArchiveQueueRows_(sh).filter(row=>{
    const source=byRow.get(row.row);
    return !row.issue&&!row.id&&!other.has(row.rid)&&mtsArchiveQueuePending_(row.status)&&source&&
      mtsAutoDispatchNoFile_(source)&&!source.get('МТС: удаление')&&!source.get('МТС: удалена, дата');
  });
}
function mtsAutoDispatchCommissionReady_(book){
  const other=new Set([...mtsDispatchRows_(book,'МТС Записи'),...mtsDispatchRows_(book,'МТС Архив записей')].map(row=>row.rid).filter(Boolean));
  return mtsAutoDispatchCommissionRows_(book).filter(row=>!row.rid||!other.has(row.rid));
}
function mtsAutoDispatchOwnsSecondary_(book,source){
  return mtsRecordingScheduleEnabled_()&&mtsDispatchSecondarySettings_(book)[source]===true;
}
function mtsAutoDispatchPending_(book){
  const settings=mtsDispatchSecondarySettings_(book);
  return settings.commission&&mtsAutoDispatchCommissionReady_(book).length>0||
    settings.archive&&mtsAutoDispatchArchiveRows_(book).length>0;
}
function mtsAutoDispatchRotate_(rows,key){
  if(!rows.length)return [];
  const props=PropertiesService.getScriptProperties(),last=Number(props.getProperty(key)||0);
  return rows.filter(row=>row.row>last).concat(rows.filter(row=>row.row<=last));
}
function mtsAutoDispatchCursor_(key,row){
  PropertiesService.getScriptProperties().setProperty(key,String(row));
}
function mtsAutoDispatchCapacity_(){
  // Same reservation ledger and lock as POST. Never free a slot based on
  // a stale monitoring sheet or an absent remote job alone.
  const lock=LockService.getDocumentLock();
  if(!lock||!lock.tryLock(1000))return null;
  try{
    const from=new Date(Date.now()-89*86400000).toISOString().slice(0,10);
    const all=mtsConversionGateActive_(mtsRoomsListAll_('converted-records?from='+from+'&isUncompleted=true'));
    return mtsConversionGateCapacity_(PropertiesService.getScriptProperties(),all);
  }finally{lock.releaseLock();}
}
function mtsAutoDispatchBackoffCommission_(sh,row,failed){
  const c=mtsRecContext_(sh,row.row),cols=mtsRecColumns_(sh);
  if(c.get('МТС: исходная ссылка')!==row.link)return;
  if(!cols[mtsRoomsNormalize_('Комиссия: следующая проверка UTC')])return;
  let delay=10*60000;
  if(failed){
    const key='Комиссия: попыток поиска';
    const attempts=cols[mtsRoomsNormalize_(key)]?Math.max(0,Number(c.get(key))||0)+1:1;
    if(cols[mtsRoomsNormalize_(key)])c.set(key,attempts);
    delay=Math.min(24*60,30*Math.pow(2,Math.min(5,attempts-1)))*60000;
  }
  c.set('Комиссия: следующая проверка UTC',new Date(Date.now()+delay).toISOString());
}
function mtsAutoDispatchCommission_(book,limit,deadline){
  const sh=book.getSheetByName('Комиссионные записи'),rows=mtsAutoDispatchCommissionReady_(book);
  const report={started:0,existing:0,checked:0,errors:0,deferred:0};
  if(!sh||!rows.length||limit<=0||Date.now()>deadline-15000)return report;
  const knownKey='MTS_AUTO_COMMISSION_KNOWN_CURSOR',unknownKey='MTS_AUTO_COMMISSION_SEARCH_CURSOR';
  const known=mtsAutoDispatchRotate_(rows.filter(row=>row.known),knownKey);
  const unknown=mtsAutoDispatchRotate_(rows.filter(row=>!row.known),unknownKey).slice(0,1);
  const options={history:mtsArchiveExpRemote_(true),deadline};
  // Resolved rows first. A bounded unknown-link search does not monopolize
  // the entire queue; rotate through new links on future polls.
  for(const row of known.concat(unknown).slice(0,Math.max(10,limit*2)+1)){
    if(report.started>=limit||Date.now()>deadline-15000)break;
    mtsAutoDispatchCursor_(row.known?knownKey:unknownKey,row.row);
    const result=mtsCommissionPass_(book,sh,[{row:row.row,link:row.link}],'convert',options);
    report.started+=result.stats.started;report.checked+=result.stats.checked;report.errors+=result.errors.length;report.deferred+=result.stats.deferred;
    if(result.errors.length){
      mtsAutoDispatchExclude_(row.rid);
      mtsAutoDispatchBackoffCommission_(sh,row,true);
    }else if(result.stats.deferred){
      if(result.deferredReasons?.includes('busy')){
        mtsAutoDispatchExclude_(row.rid);mtsAutoDispatchBackoffCommission_(sh,row,false);
      }
      if(result.deferredReasons?.some(x=>x==='rate'||x==='organization'))break;
    }
  }
  return report;
}
function mtsAutoDispatchArchive_(book,limit,deadline){
  const sh=book.getSheetByName('МТС Архив записей'),rows=mtsAutoDispatchArchiveRows_(book);
  const report={started:0,existing:0,errors:0,deferred:0};
  if(!sh||!rows.length||limit<=0||Date.now()>deadline-10000)return report;
  const key='MTS_AUTO_ARCHIVE_CURSOR',history=mtsArchiveExpRemote_(true),blocked=new Set();
  for(const row of mtsAutoDispatchRotate_(rows,key).slice(0,25)){
    if(report.started>=limit||Date.now()>deadline-10000)break;
    mtsAutoDispatchCursor_(key,row.row);
    let sel,plan;
    try{
      sel=mtsArchiveQueueSelection_(book,sh,row);
      // Re-read the exact current row before every send. Never reset a
      // previous ID, failed/canceled job or ambiguous POST.
      if(sel.c.get('ID конвертации')||!mtsArchiveQueuePending_(sel.c.get('Статус конвертации')))continue;
      plan=mtsArchiveExpConvertPlan_(sel,history);
    }catch(e){
      report.errors++;const code=Number(e?.httpCode)||0;
      if([401,403,408,429].includes(code)||code>=500)break;
      mtsAutoDispatchExclude_(row.rid);
      if(sel&&sel.c.get('ID записи')===row.rid&&sel.c.get('ID сессии')===row.sid&&!sel.c.get('ID конвертации')){
        sel.c.set('Статус конвертации','Архив: требуется проверка');
        sel.c.set('Комментарий','Автоочередь: '+mtsArchiveMetaError_(e));
      }
      continue;
    }
    try{
      if(plan.existing){mtsArchiveExpAdopt_(sel,plan.existing);report.existing++;continue;}
      const owner=String(plan.p?.owner?.id||'');
      if(owner&&blocked.has(owner)){mtsAutoDispatchExclude_(row.rid);continue;}
      const result=mtsArchiveExpSubmit_(sel,plan);
      SpreadsheetApp.flush();
      if(result.deferred){
        report.deferred++;
        if(result.kind==='rate'||result.kind==='organization')break;
        mtsAutoDispatchExclude_(row.rid,owner);if(owner)blocked.add(owner);
      }else if(result.adopted)report.existing++;
      else report.started++;
    }catch(e){
      report.errors++;
      // The submitter owns write-ahead protection. Never turn its error
      // back into pending; other records can be revisited next poll.
      break;
    }
  }
  return report;
}
function mtsAutoDispatchOrder_(ranks,settings){
  const order=[...new Set(['РТК ИТ','РТК ИТ ПД','Другие текущие'].map(name=>ranks.get(name)))].map(rank=>({source:'main',rank}));
  if(settings.commission)order.push({source:'commission',rank:ranks.get('Комиссионные')});
  if(settings.archive)order.push({source:'archive',rank:ranks.get('Архивные')});
  return order.sort((a,b)=>a.rank-b.rank);
}
function mtsAutoDispatchRun_(ctx){
  const book=SpreadsheetApp.getActiveSpreadsheet(),report={started:0,existing:0,free:0,bySource:{main:0,commission:0,archive:0},stages:[]};
  if(typeof mtsPriorityActive_==='function'&&mtsPriorityActive_())return {...report,priorityPaused:true};
  const ranks=mtsDispatchRead_(book),settings=mtsDispatchSecondarySettings_(book);
  const cap=mtsAutoDispatchCapacity_();
  if(!cap)return {...report,busy:true};
  report.free=Math.max(0,MTS_CONVERSION_GATE.limit-cap.count);
  if(!report.free)return report;
  MTS_AUTO_DISPATCH_PASS_={records:new Set(),owners:new Set()};
  try{
    const order=mtsAutoDispatchOrder_(ranks,settings);
    for(const stage of order){
      const limit=report.free-report.started;
      if(limit<=0||Date.now()>ctx.deadline-10000)break;
      let result;
      try{
        if(stage.source==='main')result=mtsAutoConvert_({...ctx,dispatchRanks:ranks,dispatchRank:stage.rank,dispatchLimit:limit});
        else if(stage.source==='commission')result=mtsAutoDispatchCommission_(book,limit,ctx.deadline);
        else result=mtsAutoDispatchArchive_(book,limit,ctx.deadline);
      }catch(e){
        // A temporary API outage must not start a parallel competing pass.
        report.stages.push({...stage,error:mtsArchiveMetaError_(e)});break;
      }
      report.started+=result.started||0;report.existing+=result.existing||0;
      report.bySource[stage.source]+=result.started||0;report.stages.push({...stage,...result});
    }
    return report;
  }finally{MTS_AUTO_DISPATCH_PASS_=null;}
}
