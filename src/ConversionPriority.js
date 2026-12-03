/** Durable priority transaction. A local saga, not a server-side priority.
 * Never cancel processing intentionally, never re-send an ambiguous POST.
 * Only unique managed register jobs with verified original IDs are moved.
 * Properties are authoritative; the sheet is a readable, regenerated journal.
 */
const MTS_PRIORITY=Object.freeze({key:'MTS_PRIORITY_V1',prefix:'MTS_PRIORITY_JOB_V1:',sheet:'МТС Приоритет конвертаций',marker:'МТС — журнал перестановки очереди',handler:'mtsPriorityTick',limit:100});
let MTS_PRIORITY_INTERNAL=false;
function mtsPriorityProps_(){return PropertiesService.getScriptProperties();}
function mtsPriorityState_(){const raw=mtsPriorityProps_().getProperty(MTS_PRIORITY.key);return raw?JSON.parse(raw):null;}
function mtsPriorityActive_(){const s=mtsPriorityState_();return !!s&&s.phase!=='done';}
function mtsPriorityGuard_(){if(!MTS_PRIORITY_INTERNAL&&mtsPriorityActive_())throw Error('Работает перестановка очереди. Откройте «МТС Приоритет конвертаций».');}
function mtsPrioritySave_(s){
  s.updatedAt=new Date().toISOString();
  const raw=JSON.stringify(s);if(raw.length>8000)throw Error('Состояние перестановки слишком велико.');
  mtsPriorityProps_().setProperty(MTS_PRIORITY.key,raw);
}
function mtsPriorityJobKey_(s,id){return MTS_PRIORITY.prefix+s.run+':'+id;}
function mtsPriorityJob_(s,id){
  const raw=mtsPriorityProps_().getProperty(mtsPriorityJobKey_(s,id));
  if(!raw)throw Error('Утрачена запись журнала '+id+'; требуется сверка.');
  return JSON.parse(raw);
}
function mtsPriorityPut_(s,j,phase,note){
  j.phase=phase;j.note=String(note||'').slice(0,300);j.at=new Date().toISOString();
  mtsPriorityProps_().setProperty(mtsPriorityJobKey_(s,j.id),JSON.stringify(j));
}
function mtsPriorityTrigger_(){
  if(!ScriptApp.getProjectTriggers().some(t=>t.getHandlerFunction()===MTS_PRIORITY.handler))
    ScriptApp.newTrigger(MTS_PRIORITY.handler).timeBased().everyMinutes(5).create();
}
function mtsPriorityClean_(){
  for(const t of ScriptApp.getProjectTriggers())if(t.getHandlerFunction()===MTS_PRIORITY.handler)ScriptApp.deleteTrigger(t);
}
function mtsPrioritySheet_(book,s,create){
  let sh=book.getSheetByName(MTS_PRIORITY.sheet);
  if(!sh&&create)sh=book.insertSheet(MTS_PRIORITY.sheet);
  if(!sh||s.journalId&&String(sh.getSheetId())!==s.journalId)throw Error('Лист журнала заменён или отсутствует.');
  if(sh.getLastRow()&&sh.getRange(1,1).getDisplayValue()!==MTS_PRIORITY.marker)
    throw Error('Одноимённый лист содержит посторонние данные.');
  return sh;
}
function mtsPriorityPhaseText_(phase){
  return ({prepare:'Проверка ссылок',prepared:'Данные подтверждены',cancel:'Снятие waiting',
    commission:'Постановка приоритетных записей',restore:'Восстановление очереди',done:'Завершено',
    planned:'Запланирована отмена',cancel_sent:'Отмена — сверка',canceled:'Отменено, ждёт восстановления',
    restore_sent:'Повтор — сверка',new_id:'Новый ID — синхронизация',restored:'Восстановлено',
    accepted:'Принято МТС',skipped:'Не перемещается'})[phase]||phase;
}
function mtsPriorityReport_(book,s){
  const sh=mtsPrioritySheet_(book,s,false),jobs=s.jobs.map(id=>mtsPriorityJob_(s,id)),w=12;
  const rows=[
    [MTS_PRIORITY.marker,s.run],
    ['Этап',(s.paused?'Приостановлено: ':'')+mtsPriorityPhaseText_(s.phase),'Причина',s.error||'','Обновлено МСК',mtsOrgQueueDate_(s.updatedAt)],
    ['Приоритетных подтверждено',s.mode==='queue'?(s.targets||[]).length:s.commission.filter(c=>c.phase==='accepted').length,'Всего',s.mode==='queue'?(s.targets||[]).length:s.commission.length,'Не перемещаются',s.skipped||0],
    ['Отменено / ожидает восстановления',jobs.filter(j=>['canceled','restore_sent','new_id'].includes(j.phase)).length,'Восстановлено',jobs.filter(j=>j.phase==='restored').length,'Пропущено',jobs.filter(j=>j.phase==='skipped').length],
    ['Тип','Реестр / строка','ID записи','ID сессии','Старый ID','Новый ID','Аккаунт','Этап','Комментарий','Обновлено МСК','Ссылка на встречу','Порядок']
  ];
  for(const c of s.commission)rows.push(['Комиссионная','Комиссионные записи / '+c.row,c.rid||'',c.sid||'','',c.id||'',c.owner||'',mtsPriorityPhaseText_(c.phase||'prepare'),c.note||'','',c.link,'']);
  for(const c of s.targets||[])if(s.mode==='queue')rows.push(['Приоритетная',c.sheet||'МТС Очередь конвертаций',c.rid,c.sid,c.id,c.id,c.owner||'','Оставлена без отмены',c.note||'','','',c.order||'']);
  for(const j of jobs)rows.push(['Отложенная',j.sheet||'',j.rid,j.sid,j.id,j.newId||'',j.owner||'',mtsPriorityPhaseText_(j.phase),j.note||'',mtsOrgQueueDate_(j.at),'',j.order]);
  const n=Math.max(rows.length,sh.getLastRow());
  if(sh.getMaxRows()<n)sh.insertRowsAfter(sh.getMaxRows(),n-sh.getMaxRows());
  if(sh.getMaxColumns()<w)sh.insertColumnsAfter(sh.getMaxColumns(),w-sh.getMaxColumns());
  const grid=Array.from({length:n},(_,i)=>Array.from({length:w},(_,k)=>{
    const x=rows[i]?.[k];return typeof x==='number'?x:mtsOrgQueueText_(x);
  }));
  if(n>5)sh.getRange(6,3,n-5,4).setNumberFormat('@');
  sh.getRange(1,1,n,w).setValues(grid);
  sh.setFrozenRows(5);
  sh.getRange(5,1,1,w).setFontWeight('bold').setBackground('#d9e5f1').setWrap(true);
  [130,220,125,125,125,125,230,145,380,170,240,90].forEach((x,i)=>sh.setColumnWidth(i+1,x));
}
/** Only the exact original-record/session row in one managed register may
 * be reordered. A saved different ID or completed/uploaded MP4 is a blocker. */
function mtsPriorityLocal_(book,j,allowNew){
  const result=[];
  for(const name of ['МТС Записи','МТС Архив записей','Комиссионные записи']){
    const sh=book.getSheetByName(name);if(!sh||sh.getLastRow()<2)continue;
    const cols=mtsRecColumns_(sh),n=sh.getLastRow()-1;
    const at=h=>cols[mtsRoomsNormalize_(h)]||0;
    if(!at('ID записи')||!at('ID сессии')||!at('ID конвертации'))throw Error('Неполная схема '+name);
    const rows=sh.getRange(2,1,n,sh.getLastColumn()).getDisplayValues();
    for(let i=0;i<n;i++)if(String(rows[i][at('ID записи')-1]||'').trim()===j.rid){
      const c=mtsRecContext_(sh,i+2),saved=c.get('ID конвертации');
      if(c.get('ID сессии')!==j.sid||saved!==j.id&&(!allowNew||saved!==j.newId))
        throw Error('ID в реестре не совпадают с журналом.');
      if(c.get('MP4 ссылка')||mtsRecRetryOptional_(c,'Яндекс: путь')||mtsRecRetryOptional_(c,'Яндекс: операция')||
        mtsRecRetryOptional_(c,'Яндекс: статус')==='Загружено'||mtsRecRetryOptional_(c,'Облако Mail: путь')||
        mtsRecRetryOptional_(c,'Облако Mail: операция')||mtsRecRetryOptional_(c,'Облако Mail: статус')==='Загружено')
        throw Error('Есть MP4 или следы загрузки; отмена запрещена.');
      result.push({name,sh,c,row:i+2});
    }
  }
  if(result.length!==1||j.sheet&&result[0].name!==j.sheet)throw Error('Не найдена единственная строка нашего реестра.');
  return result[0];
}
function mtsPriorityOwner_(item){return String(item.fileSystem?.user?.id||item.user?.id||'');}
function mtsPriorityVerify_(book,j,allowNew){
  const l=mtsPriorityLocal_(book,j,allowNew);
  mtsRecRetryVerifySource_(l.c,j.rid,j.sid);
  const session=mtsRoomsApi_('get','eventsessions/'+j.sid);
  if(String(session?.id||'')!==j.sid||mtsArchiveExpOwner_(session)!==j.ownerId)
    throw Error('МТС не подтвердил прежнего владельца сессии.');
  const exp=mtsArchiveExpState_();
  if(exp&&(exp.rid===j.rid||exp.sid===j.sid))throw Error('Выполняется перенос владельца.');
  return l;
}
function mtsPriorityIdentity_(history,j){
  const m=history.filter(x=>String(x.id||'')===j.id);
  return m.length===1&&String(m[0].recordFile?.id||'')===j.rid&&
    String(m[0].recordFile?.eventSession?.id||'')===j.sid&&mtsPriorityOwner_(m[0])===j.ownerId?m[0]:null;
}
/** The visible queue is sorted by request timestamp, then conversion ID.
 * Keep selected jobs in place. Only predecessors of the last selected
 * waiting job are displaced, not jobs that already follow all selections.
 * New (not yet submitted) selected records are handled by commission mode.
 */
function mtsPriorityQueueBlockers_(history,targets){
  const selected=new Map(targets.map(x=>[x.id,x]));
  const exclude=new Set(targets.map(x=>x.rid)),waiting=[],seen=new Set();
  for(const item of history){
    const id=mtsOrgQueueId_(item.id),rid=mtsOrgQueueId_(item.recordFile?.id),sid=mtsOrgQueueId_(item.recordFile?.eventSession?.id);
    if(!id||seen.has(id))throw Error('Неоднозначный ID очереди.');
    seen.add(id);
    if(selected.has(id)){
      const target=selected.get(id);
      if(rid!==target.rid||sid!==target.sid)throw Error('Приоритетный ID относится к другой записи.');
      if(!['waiting','processing','completed'].includes(String(item.state||'').toLowerCase()))
        throw Error('Статус приоритетной записи не подтверждён.');
    }
    if(String(item.state||'').toLowerCase()!=='waiting')continue;
    waiting.push({item,id,rid,order:String(item.fileSystem?.createAt||item.createAt||'')});
  }
  for(const target of targets)if(!seen.has(target.id)){
    const state=mtsOrgCancelRemoteState_(target.id);
    if(!['processing','completed'].includes(state))throw Error('Приоритетное задание '+target.id+' исчезло из очереди.');
  }
  if(!waiting.some(x=>selected.has(x.id)))return [];
  if(waiting.some(x=>!Number.isFinite(Date.parse(x.order))))
    throw Error('МТС не вернул время запроса некоторых waiting; порядок не подтверждён.');
  waiting.sort((a,b)=>Date.parse(a.order)-Date.parse(b.order)||a.id.localeCompare(b.id));
  let last=-1;
  for(let i=0;i<waiting.length;i++)if(selected.has(waiting[i].id))last=i;
  return waiting.slice(0,last).filter(x=>!exclude.has(x.rid)).map(x=>x.item);
}
function mtsPrioritySnapshot_(book,s,history){
  const exclude=new Set(s.commission.map(c=>c.rid)),ids=[],seen=new Set(),pending=[];
  const candidates=s.mode==='queue'?mtsPriorityQueueBlockers_(history,s.targets):
    s.commission.length&&s.commission.every(c=>c.phase==='accepted')?
      mtsPriorityQueueBlockers_(history,s.commission):history;
  for(const item of candidates){
    if(String(item.state||'').toLowerCase()!=='waiting')continue;
    const id=mtsOrgQueueId_(item.id),rid=mtsOrgQueueId_(item.recordFile?.id),sid=mtsOrgQueueId_(item.recordFile?.eventSession?.id);
    if(exclude.has(rid))continue;
    if(!id||seen.has(id))throw Error('Неоднозначный ID очереди; отмена не начата.');
    seen.add(id);
    const j={id,rid,sid,ownerId:mtsPriorityOwner_(item),owner:String(item.fileSystem?.user?.email||item.user?.email||''),order:String(item.fileSystem?.createAt||item.createAt||'')};
    try{
      if(!rid||!sid||!mtsOrgQueueId_(j.ownerId))throw Error('Не подтверждены ID или владелец.');
      const l=mtsPriorityLocal_(book,j,false);j.sheet=l.name;
      j.phase='planned';
    }catch(e){j.phase='skipped';j.note=mtsArchiveMetaError_(e);s.skipped=(s.skipped||0)+1;}
    pending.push(j);
  }
  if(pending.length>MTS_PRIORITY.limit)throw Error('Более '+MTS_PRIORITY.limit+' ожидающих заданий; операция не начата.');
  pending.sort((a,b)=>a.order.localeCompare(b.order)||a.id.localeCompare(b.id));
  // Persist the entire immutable plan BEFORE the first cancellation.
  for(const j of pending){mtsPriorityPut_(s,j,j.phase,j.note);ids.push(j.id);}
  s.jobs=ids;s.phase='cancel';mtsPrioritySave_(s);
}
function mtsPriorityCancel_(book,s,j,history){
  if(j.phase==='cancel_sent'){
    const state=mtsOrgCancelRemoteState_(j.id);
    if(/^(canceled|cancelled)$/.test(state)){
      const l=mtsPriorityLocal_(book,j,false);
      l.c.set('Статус конвертации','canceled');SpreadsheetApp.flush();
      mtsPriorityPut_(s,j,'canceled','Отмена подтверждена после прерывания');return;
    }
    if(['processing','completed','failed','error'].includes(state)){
      mtsPriorityPut_(s,j,'skipped','Старое задание: '+state);return;
    }
    throw Error('Неопределённый результат отмены '+j.id+' ('+state+'); повтор POST запрещён.');
  }
  if(j.phase!=='planned')return;
  const remote=mtsPriorityIdentity_(history,j);
  if(!remote||String(remote.state).toLowerCase()!=='waiting'){
    mtsPriorityPut_(s,j,'skipped','Задание уже не waiting или отсутствует в свежем списке');return;
  }
  try{mtsPriorityVerify_(book,j,false);}
  catch(e){mtsPriorityPut_(s,j,'skipped',mtsArchiveMetaError_(e));return;}
  if(mtsOrgCancelRemoteState_(j.id)!=='waiting'){mtsPriorityPut_(s,j,'skipped','Статус изменился');return;}
  mtsPriorityPut_(s,j,'cancel_sent','Перед запросом отмены');
  const result=mtsOrgCancelOne_(book,{id:j.id,rid:j.rid,sid:j.sid,state:'waiting'},history);
  if(result.kind==='canceled')mtsPriorityPut_(s,j,'canceled','Подтверждена отмена МТС');
  else if(result.kind==='skip')mtsPriorityPut_(s,j,'skipped',result.reason);
  else throw Error(result.reason||'Не подтверждена отмена '+j.id);
}
function mtsPrioritySyncNew_(book,s,j){
  const l=mtsPriorityLocal_(book,j,true),c=l.c;
  if(l.name==='МТС Архив записей'){
    const sel={book,bookId:book.getId(),sh:l.sh,row:l.row,rid:j.rid,sid:j.sid};
    const b=mtsArchiveQueueBinding_(sel);
    if(b&&b!==j.sid+':'+j.id&&b!==j.sid+':'+j.newId)throw Error('Изменилась архивная привязка.');
    if(b===j.sid+':'+j.id)mtsArchiveQueueForget_(sel,j.id);
    mtsArchiveQueueRemember_(sel,j.newId);
    const a=mtsArchiveQueueState_();
    if(a?.active?.rid===j.rid&&a.active.sid===j.sid&&a.active.id===j.id){a.active.id=j.newId;mtsArchiveQueueSave_(a);}
  }
  if(l.name==='Комиссионные записи'){
    const b=mtsCommissionBinding_(book,j.rid);
    if(b&&b!==j.sid+':'+j.id&&b!==j.sid+':'+j.newId)throw Error('Изменилась комиссионная привязка.');
    if(b===j.sid+':'+j.id)mtsPriorityProps_().deleteProperty(mtsCommissionBindingKey_(book,j.rid));
    mtsCommissionRemember_(book,j.rid,j.sid,j.newId);
  }
  if(c.get('ID конвертации')!==j.newId){
    c.set('ID конвертации',j.newId);c.set('Прогресс конвертации, %','');
    mtsRecTimingStart_(c,j.newId,j.requestedAt||new Date().toISOString());
  }
  c.set('Статус конвертации',j.newState||'waiting');
  c.set('Комментарий','Перестановка очереди: старый ID '+j.id+', новый ID '+j.newId);
  SpreadsheetApp.flush();mtsPriorityPut_(s,j,'restored','Новый ID сохранён в реестре');
}
function mtsPriorityRestoreOne_(book,s,j,history){
  if(j.phase==='new_id'){mtsPrioritySyncNew_(book,s,j);return;}
  if(!['canceled','restore_sent'].includes(j.phase))return;
  if(!/^(canceled|cancelled)$/.test(mtsOrgCancelRemoteState_(j.id)))
    throw Error('Старое задание '+j.id+' больше не подтверждено canceled.');
  const exact=history.filter(x=>String(x.recordFile?.id||'')===j.rid&&String(x.id)!==j.id);
  if(exact.some(x=>String(x.recordFile?.eventSession?.id||'')!==j.sid||!mtsOrgQueueId_(x.id)))throw Error('Неоднозначная история '+j.rid);
  const live=exact.filter(x=>!/^(failed|error|canceled|cancelled)$/i.test(String(x.state||'')));
  if(live.length>1)throw Error('Несколько новых или готовых конвертаций '+j.rid);
  if(live.length===1){
    const x=live[0];
    if(!['waiting','processing','completed'].includes(String(x.state).toLowerCase())||mtsPriorityOwner_(x)!==j.ownerId)
      throw Error('Новый ID не подтверждён как подходящее задание.');
    j.newId=String(x.id);j.newState=String(x.state).toLowerCase();j.requestedAt=x.fileSystem?.createAt||x.createAt||'';
    mtsPriorityPut_(s,j,'new_id','Найден существующий MP4; новый POST не нужен');mtsPrioritySyncNew_(book,s,j);return;
  }
  if(j.phase==='restore_sent')throw Error('Неопределённый результат повторного запуска '+j.id+'; повтор POST запрещён.');
  mtsPriorityVerify_(book,j,false);
  const converted=mtsRoomsItems_(mtsRoomsApi_('get','eventsessions/'+j.sid+'/converted-records'));
  if(converted.some(x=>String(x.id||'')!==j.id&&
    (!mtsOrgQueueId_(x.recordFile?.id)||String(x.recordFile.id)===j.rid)&&
    !/^(failed|error|canceled|cancelled)$/i.test(String(x.state||''))))
    throw Error('У сессии есть другой или неоднозначный MP4; новый POST запрещён.');
  j.requestedAt=new Date().toISOString();mtsPriorityPut_(s,j,'restore_sent','Перед повторным POST');
  let result;
  try{result=mtsRoomsApi_('post','records/'+j.rid+'/conversions',{quality:'720',view:'chat'},{retry429:false});}
  catch(e){
    const r=mtsRecPostRejection_(e,j.rid);
    if(['busy','organization','rate'].includes(r.kind)){
      mtsPriorityPut_(s,j,'canceled',mtsRecRejectionNote_(r));return {deferred:r.kind};
    }
    // Same-record conflict is reconciled through fresh exact history next run.
    if(r.kind==='existing')return {deferred:'existing'};
    throw e;
  }
  const id=mtsOrgQueueId_(result?.id);
  if(!id||id===j.id)throw Error('МТС не подтвердил новый ID; повтор запрещён.');
  j.newId=id;j.newState='waiting';mtsPriorityPut_(s,j,'new_id','Новый ID подтверждён');
  mtsPrioritySyncNew_(book,s,j);
}
function mtsPriorityCommissionContext_(sh,c){
  const ctx=mtsRecContext_(sh,c.row);
  if(mtsCommissionSource_(ctx)!==c.link)throw Error('Комиссионная ссылка изменилась.');
  if(c.rid&&(ctx.get('ID записи')!==c.rid||ctx.get('ID сессии')!==c.sid))throw Error('Комиссионные ID изменились.');
  return ctx;
}
function mtsPriorityPrepare_(book,sh,s,deadline){
  const members=mtsRoomsListAll_('organization/members');
  for(const item of s.commission){
    if(['prepared','accepted'].includes(item.phase))continue;
    if(Date.now()>deadline)return;
    const c=mtsPriorityCommissionContext_(sh,item);
    const p=mtsCommissionResolve_(item.link,members,{period:mtsCommissionPeriod_(c.get('Облако Mail: папка назначения'))});
    if(s.commission.some(x=>x!==item&&x.rid===p.rid))throw Error('Две комиссионные ссылки ведут к одной записи.');
    mtsCommissionFill_(c,p);
    item.rid=p.rid;item.sid=p.sid;item.eid=p.eid;item.owner=p.owner.email;item.phase='prepared';item.note='';
    mtsPrioritySave_(s);
  }
  // Preflight any already existing conversions and local conflicts BEFORE
  // removing other jobs. Only accepted/completed commission jobs qualify.
  const history=mtsArchiveExpRemote_(true);
  for(const item of s.commission){
    const c=mtsPriorityCommissionContext_(sh,item),saved=c.get('ID конвертации'),status=c.get('Статус конвертации').toLowerCase();
    const exact=mtsCommissionHistory_(history,item.rid,item.sid);
    if(saved&&!exact.rows.some(x=>String(x.id)===saved)&&mtsCommissionBinding_(book,item.rid)!==item.sid+':'+saved)
      throw Error('Не подтверждён старый ID комиссионной записи '+item.rid);
    if(!saved&&!exact.active.length&&!exact.rows.some(x=>String(x.state).toLowerCase()==='completed')){
      if(exact.rows.length||!MTS_COMMISSION.pending.includes(status)||mtsCommissionBinding_(book,item.rid))
        throw Error('Комиссионная запись '+item.rid+' требует ручной сверки.');
      for(const name of ['МТС Записи','МТС Архив записей']){
        const other=book.getSheetByName(name);
        if(other&&mtsRecExistingIds_(other).has(item.rid))throw Error('Комиссионная запись уже находится в '+name);
      }
      const converted=mtsRoomsItems_(mtsRoomsApi_('get','eventsessions/'+item.sid+'/converted-records'));
      if(converted.some(x=>!mtsOrgQueueId_(x.recordFile?.id)||String(x.recordFile.id)===item.rid))
        throw Error('У выбранной комиссионной сессии есть неоднозначный MP4: '+item.sid);
    }else{
      const checked=mtsCommissionCheck_(book,c,history);
      if(checked.kind==='terminal'&&checked.status!=='completed'||checked.kind==='missing')
        throw Error('Предыдущая комиссионная конвертация требует сверки: '+item.rid);
      item.id=checked.id;item.phase='accepted';item.note=checked.status||'Принято МТС';
      mtsPrioritySave_(s);
    }
    if(/^(failed|error|canceled|cancelled)$/.test(status))throw Error('Комиссионная запись имеет терминальную ошибку: '+item.rid);
  }
  mtsPrioritySnapshot_(book,s,mtsArchiveExpRemote_());
}
function mtsPrioritySubmitCommission_(book,sh,s,deadline){
  const history=mtsArchiveExpRemote_(true);
  for(const item of s.commission){
    if(item.phase==='accepted')continue;
    if(Date.now()>deadline)return;
    const c=mtsPriorityCommissionContext_(sh,item);
    const checked=mtsCommissionCheck_(book,c,history);
    let r=checked;
    if(checked.kind==='missing'){
      mtsRecRetryVerifySource_(c,item.rid,item.sid);
      r=mtsCommissionSubmit_(book,c,item,history);
    }
    if(r.kind==='started'||r.kind==='active'||r.kind==='terminal'&&r.status==='completed'){
      item.id=r.id;item.phase='accepted';item.note=r.status||'МТС принял задание';mtsPrioritySave_(s);
    }else if(r.kind==='deferred'){
      item.note='Ожидает лимита: '+r.reason;mtsPrioritySave_(s);
      if(['organization','rate'].includes(r.reason))return;
    }else throw Error('Комиссионное задание '+item.rid+' не принято: '+(r.status||r.kind));
  }
  if(s.commission.every(x=>x.phase==='accepted')){
    for(const item of s.commission){
      const c=mtsPriorityCommissionContext_(sh,item);
      if(c.get('ID конвертации')!==item.id)throw Error('ID комиссионной конвертации изменился.');
      const state=mtsOrgCancelRemoteState_(item.id);
      if(!['waiting','processing','completed'].includes(state))
        throw Error('Комиссионная конвертация '+item.id+' имеет статус '+state);
      item.note=state;
    }
    s.phase='restore';mtsPrioritySave_(s);
  }
}
function mtsPriorityFinish_(book,sh,s){
  // Continue polling accepted commission jobs after reordering. No new
  // commission submission if the operator chose the recovery-only path.
  const rows=s.commission.filter(x=>x.phase==='accepted').map(x=>({row:x.row,link:x.link}));
  if(rows.length){
    const existing=mtsCommissionState_();
    if(existing){
      if(existing.bookId!==book.getId()||existing.sheetId!==String(sh.getSheetId()))throw Error('Другая комиссионная очередь; требуется сверка.');
      const merged=new Map(existing.rows.map(x=>[x.row,x]));
      for(const row of rows){
        if(merged.has(row.row)&&merged.get(row.row).link!==row.link)throw Error('Строка комиссионной очереди изменилась.');
        merged.set(row.row,row);
      }
      existing.rows=[...merged.values()];
      if(JSON.stringify(existing).length>7500)throw Error('Состояние комиссионной очереди слишком велико.');
      mtsCommissionSave_(existing);
    }else mtsCommissionSave_({bookId:book.getId(),sheetId:String(sh.getSheetId()),rows});
    if(!mtsCommissionTriggers_().length)ScriptApp.newTrigger(MTS_COMMISSION.handler).timeBased().everyMinutes(5).create();
  }
  s.phase='done';s.error='';mtsPrioritySave_(s);mtsPriorityClean_();
}
function mtsPriorityRun_(book,s){
  const sh=book.getSheetByName('Комиссионные записи');
  if(s.mode!=='queue'&&(!sh||String(sh.getSheetId())!==s.commissionId))throw Error('Комиссионный лист заменён.');
  const deadline=Date.now()+150000;
  MTS_PRIORITY_INTERNAL=true;
  try{
    if(s.phase==='prepare'){
      if(s.mode==='queue')mtsPrioritySnapshot_(book,s,mtsArchiveExpRemote_());
      else mtsPriorityPrepare_(book,sh,s,deadline);
    }
    if(s.phase==='cancel'){
      const h=mtsArchiveExpRemote_();
      for(const id of s.jobs){
        if(Date.now()>deadline)return;
        const j=mtsPriorityJob_(s,id);
        mtsPriorityCancel_(book,s,j,h);
      }
      s.phase=s.mode==='queue'?'restore':'commission';mtsPrioritySave_(s);
    }
    if(s.phase==='commission')mtsPrioritySubmitCommission_(book,sh,s,deadline);
    if(s.phase==='restore'){
      const h=mtsArchiveExpRemote_(true);
      for(const id of s.jobs){
        if(Date.now()>deadline)return;
        const j=mtsPriorityJob_(s,id);
        if(j.phase==='planned'){mtsPriorityPut_(s,j,'skipped','Восстановление без новых отмен');continue;}
        if(j.phase==='cancel_sent'){
          // Recover the result only, never issue a new cancellation.
          mtsPriorityCancel_(book,s,j,h);
        }
        const r=mtsPriorityRestoreOne_(book,s,j,h);
        if(r?.deferred==='organization'||r?.deferred==='rate')return;
      }
      if(s.jobs.every(id=>['restored','skipped'].includes(mtsPriorityJob_(s,id).phase)))mtsPriorityFinish_(book,sh,s);
    }
  }catch(e){
    s.error=mtsArchiveMetaError_(e);s.paused=true;mtsPrioritySave_(s);
    // Keep guard engaged; operator can resume/recover, preserving all IDs.
    mtsPriorityClean_();
  }finally{MTS_PRIORITY_INTERNAL=false;mtsPriorityReport_(book,s);}
}
function mtsPriorityTick(){
  const lock=LockService.getScriptLock();if(!lock.tryLock(1000))return;
  try{
    const s=mtsPriorityState_();
    if(!s||s.phase==='done'){mtsPriorityClean_();return;}
    if(s.paused)return;
    mtsPriorityRun_(SpreadsheetApp.openById(s.bookId),s);
  }finally{lock.releaseLock();}
}
function mtsPrioritySelection_(book,sh){
  const name=sh.getName();
  if(name==='Комиссионные записи'){
    const p=mtsCommissionPlan_(sh,'selected');
    if(!p.rows.length||p.errors.length)throw Error('Выберите корректные комиссионные ссылки: '+p.errors.join('; '));
    return {mode:'commission',rows:p.rows};
  }
  let rows=[];
  if(name===MTS_ORG_QUEUE.sheet){
    if(sh.getRange(1,1).getDisplayValue()!==MTS_ORG_QUEUE.marker)throw Error('Сначала обновите очередь.');
    const list=SpreadsheetApp.getActiveRangeList(),ranges=list?list.getRanges():[SpreadsheetApp.getActiveRange()].filter(Boolean);
    const p=mtsOrgCancelSelectedRows_(sh,'waiting',ranges);
    rows=p.rows;
    if(!rows.length)throw Error('Выделите ожидающие задания waiting на листе очереди.');
  }else if(['МТС Записи','МТС Архив записей'].includes(name)){
    for(const row of mtsBulkRows_(sh,'selected')){
      if(row>sh.getLastRow())continue;
      const c=mtsRecContext_(sh,row);
      const id=mtsOrgQueueId_(c.get('ID конвертации')),rid=mtsOrgQueueId_(c.get('ID записи')),sid=mtsOrgQueueId_(c.get('ID сессии'));
      if(!rid&&!sid&&!id)continue;
      if(!id||!rid||!sid)throw Error('Строка '+row+': сначала запустите обычную конвертацию; затем можно повысить её приоритет.');
      if(c.get('Статус конвертации').toLowerCase()!=='waiting')continue;
      rows.push({row,id,rid,sid,state:'waiting',sheet:name});
    }
    if(!rows.length)throw Error('Выделите записи waiting или воспользуйтесь листом очереди.');
  }else throw Error('Выделите записи на одном из трёх реестров или на листе очереди.');
  const seen=new Set();
  for(const r of rows){if(seen.has(r.id))throw Error('Повтор ID конвертации в выделении.');seen.add(r.id);}
  if(rows.length>MTS_PRIORITY.limit)throw Error('Выберите не более '+MTS_PRIORITY.limit+' ожидающих записей.');
  return {mode:'queue',rows};
}
function mtsPriorityStart(){
  const book=SpreadsheetApp.getActiveSpreadsheet(),ui=SpreadsheetApp.getUi(),sh=book.getActiveSheet();
  // Capture immutable selection BEFORE the confirmation and any automatic
  // refresh, so row movement cannot silently change the intended IDs.
  const p=mtsPrioritySelection_(book,sh);
  if(ui.alert('Повысить приоритет — выделенные записи',
    'Выбрано '+p.rows.length+' записей. '+
    (p.mode==='commission'?'Новые комиссионные задания будут найдены по ссылкам и поставлены перед остальными waiting. ':
      'Выбранные waiting не отменяются. Будут сняты только невыбранные waiting перед последней выбранной записью по времени запроса. ')+
    'После этого автоматически восстановим отменённые (720p, чат). Уже выполняющиеся задания и задания без подтверждённой строки реестра намеренно не трогаем. Возможна смена статуса на сервере между проверкой и отменой. Автозапуски временно приостанавливаются. Продолжить?',
    ui.ButtonSet.YES_NO)!==ui.Button.YES)return {aborted:true};
  const lock=LockService.getScriptLock();if(!lock.tryLock(1000))throw Error('Другая операция выполняется.');
  try{
    const previous=mtsPriorityState_();
    if(previous&&previous.phase!=='done')throw Error('Предыдущая перестановка не завершена.');
    if(mtsArchiveExpState_())throw Error('Сначала завершите эксперимент переноса владельца.');
    const commission=book.getSheetByName('Комиссионные записи');
    if(p.mode==='commission'){
      if(!commission||commission.getSheetId()!==sh.getSheetId())throw Error('Комиссионный лист изменился.');
      for(const item of p.rows)mtsPriorityCommissionContext_(sh,item);
    }
    const s={run:Utilities.getUuid(),bookId:book.getId(),commissionId:commission?String(commission.getSheetId()):'',mode:p.mode,phase:'prepare',jobs:[],
      commission:p.mode==='commission'?p.rows.map(x=>({...x,phase:'prepare'})):[],
      targets:p.mode==='queue'?p.rows.map(x=>({id:x.id,rid:x.rid,sid:x.sid,sheet:x.sheet||MTS_ORG_QUEUE.sheet})):[],skipped:0};
    const report=mtsPrioritySheet_(book,s,true);s.journalId=String(report.getSheetId());
    mtsPrioritySave_(s);mtsPriorityReport_(book,s);mtsPriorityTrigger_();
    if(previous)for(const id of previous.jobs)mtsPriorityProps_().deleteProperty(mtsPriorityJobKey_(previous,id));
    mtsPriorityRun_(book,s);book.setActiveSheet(report);
    return {phase:s.phase,paused:!!s.paused};
  }finally{lock.releaseLock();}
}
function mtsPriorityContinue(){
  const book=SpreadsheetApp.getActiveSpreadsheet(),lock=LockService.getScriptLock();
  if(!lock.tryLock(1000))throw Error('Операция выполняется.');
  try{
    const s=mtsPriorityState_();if(!s||s.bookId!==book.getId())throw Error('Нет операции для этой таблицы.');
    const report=mtsPrioritySheet_(book,s,false);book.setActiveSheet(report);
    if(s.phase==='done')return {phase:'done'};
    s.paused=false;s.error='';mtsPrioritySave_(s);mtsPriorityTrigger_();mtsPriorityRun_(book,s);
    return {phase:s.phase,paused:!!s.paused};
  }finally{lock.releaseLock();}
}
function mtsPriorityRestore(){
  const book=SpreadsheetApp.getActiveSpreadsheet(),ui=SpreadsheetApp.getUi();
  if(ui.alert('Восстановить без приоритета','Прекратить новые отмены и запуски приоритетных записей. Восстановить только подтверждённо отменённые задания? Уже принятые приоритетные задания не отменяются.',ui.ButtonSet.YES_NO)!==ui.Button.YES)return {aborted:true};
  const lock=LockService.getScriptLock();if(!lock.tryLock(1000))throw Error('Операция выполняется.');
  try{
    const s=mtsPriorityState_();if(!s||s.phase==='done'||s.bookId!==book.getId())throw Error('Нет незавершённой операции.');
    s.phase='restore';s.paused=false;s.error='';mtsPrioritySave_(s);mtsPriorityTrigger_();mtsPriorityRun_(book,s);
    return {phase:s.phase,paused:!!s.paused};
  }finally{lock.releaseLock();}
}
