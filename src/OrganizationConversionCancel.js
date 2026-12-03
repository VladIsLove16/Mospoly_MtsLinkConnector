/** Selected-only cancellation. MTS API route documented in article 21125:
 * POST /userapi/convertedrecords/{convertedRecordId}/cancel (ApiKey: userapi_records).
 * Use the existing v3 UserAPI base, never DELETE /records.
 * A GET immediately before POST reduces (but cannot eliminate) state races.
 * Do not automatically retry cancellation POSTs.
 */
function mtsOrgCancelSelectedRows_(sh,wanted,ranges){
  const h=MTS_ORG_QUEUE.headers,n=h.length;
  const actual=sh.getRange(6,1,1,n).getDisplayValues()[0];
  if(h.some((v,i)=>actual[i]!==v))throw Error('Сначала обновите лист очереди.');
  const at=x=>h.indexOf(x),last=sh.getLastRow(),numbers=new Set(),rows=[],skipped=[];
  for(const range of ranges){
    if(range.getColumn()>n)continue; // summary on the right is not a recording selection
    for(let i=Math.max(7,range.getRow());i<=Math.min(last,range.getLastRow());i++)numbers.add(i);
  }
  for(const i of [...numbers].sort((a,b)=>a-b)){
    const row=sh.getRange(i,1,1,n).getDisplayValues()[0];
    const state=String(row[at('Статус конвертации')]||'').trim().toLowerCase();
    const id=mtsOrgQueueId_(row[at('ID конвертации')]),rid=mtsOrgQueueId_(row[at('ID записи')]),sid=mtsOrgQueueId_(row[at('ID сессии')]);
    if(state!==wanted||!id||!rid||!sid){skipped.push('Строка '+i+': другой статус или отсутствуют ID');continue;}
    const old=rows.find(x=>x.id===id);
    if(old){
      if(old.rid!==rid||old.sid!==sid)throw Error('Неоднозначный ID конвертации '+id);
      continue;
    }
    rows.push({row:i,id,rid,sid,state});
  }
  return {rows,skipped};
}
function mtsOrgCancelRemoteState_(id){
  return String(mtsRoomsApi_('get','records/conversions/'+encodeURIComponent(id))?.state||'').trim().toLowerCase();
}
/** Locate exact original-record + session rows across the three registers.
 * Bind an untracked active conversion before cancellation so the ordinary
 * automation cannot mistake it for a new unconverted recording afterwards.
 * A different saved job must never be overwritten.
 */
function mtsOrgCancelLocalRows_(book,job){
  const result=[];
  for(const name of ['МТС Записи','МТС Архив записей','Комиссионные записи']){
    const sh=book.getSheetByName(name);
    if(!sh||sh.getLastRow()<2)continue;
    const cols=mtsRecColumns_(sh);
    const need=['ID записи','ID сессии','ID конвертации','Статус конвертации'];
    if(need.some(h=>!cols[mtsRoomsNormalize_(h)]))continue;
    const rows=sh.getRange(2,1,sh.getLastRow()-1,sh.getLastColumn()).getDisplayValues();
    for(let i=0;i<rows.length;i++){
      const get=h=>String(rows[i][cols[mtsRoomsNormalize_(h)]-1]||'').trim();
      if(get('ID записи')!==job.rid||get('ID сессии')!==job.sid)continue;
      const saved=get('ID конвертации'),state=get('Статус конвертации').toLowerCase();
      if(saved&&saved!==job.id){
        // A terminal different job is not the selected conversion. Do not edit.
        if(/^(completed|failed|error|canceled|cancelled)$/.test(state))continue;
        throw Error('В реестре '+name+' сохранён другой ID конвертации: '+saved);
      }
      if(state==='completed')throw Error('В реестре '+name+' запись уже завершена; нужна сверка.');
      result.push({sh,row:i+2,name,saved,cols});
    }
  }
  return result;
}
function mtsOrgCancelBind_(book,job,locals){
  // Validate all existing archive bindings before changing any local row.
  for(const l of locals)if(l.name==='МТС Архив записей'){
    const sel={book,sh:l.sh,bookId:book.getId(),row:l.row,rid:job.rid,sid:job.sid};
    const b=mtsArchiveQueueBinding_(sel);
    if(b&&b!==job.sid+':'+job.id)throw Error('В архиве сохранена другая привязка конвертации.');
  }
  for(const l of locals){
    const c=mtsRecContext_(l.sh,l.row);
    if(c.get('ID записи')!==job.rid||c.get('ID сессии')!==job.sid||c.get('ID конвертации')!==l.saved)
      throw Error('Строка реестра изменилась. Отмена не отправлена.');
    if(l.name==='МТС Архив записей'){
      const sel={book,sh:l.sh,bookId:book.getId(),row:l.row,rid:job.rid,sid:job.sid};
      mtsArchiveQueueRemember_(sel,job.id);
    }
    if(!l.saved)c.set('ID конвертации',job.id);
    c.set('Статус конвертации',job.state);
  }
  SpreadsheetApp.flush();
}
function mtsOrgCancelMark_(job,locals){
  for(const l of locals){
    const c=mtsRecContext_(l.sh,l.row);
    if(c.get('ID записи')!==job.rid||c.get('ID сессии')!==job.sid||c.get('ID конвертации')!==job.id)continue;
    c.set('Статус конвертации','canceled');
    if(l.cols[mtsRoomsNormalize_('Комментарий')])
      c.set('Комментарий',[c.get('Комментарий'),'Отменено оператором через очередь МТС, ID '+job.id].filter(Boolean).join('\n'));
    // Keep archive binding until its own worker acknowledges the terminal
    // status; it may still hold this job in durable single-job state.
  }
}
function mtsOrgCancelOne_(book,job,history){
  const matches=history.filter(x=>String(x.id||'')===job.id);
  if(matches.length!==1||String(matches[0].recordFile?.id||'')!==job.rid||
    String(matches[0].recordFile?.eventSession?.id||'')!==job.sid)
    return {kind:'skip',reason:'МТС не подтвердил точную принадлежность задания'};
  if(String(matches[0].state||'').toLowerCase()!==job.state)
    return {kind:'skip',reason:'Статус уже изменился'};
  const locals=mtsOrgCancelLocalRows_(book,job);
  const state=mtsOrgCancelRemoteState_(job.id);
  if(state!==job.state)return {kind:'skip',reason:'Сейчас '+(state||'статус неизвестен')};
  mtsOrgCancelBind_(book,job,locals);
  // Re-read after local preparation, directly before POST. No atomic
  // conditional cancellation is documented, so a server race remains possible.
  const current=mtsOrgCancelRemoteState_(job.id);
  if(current!==job.state)return {kind:'skip',reason:'Сейчас '+(current||'статус неизвестен')};
  let postError='';
  try{mtsRoomsApi_('post','convertedrecords/'+encodeURIComponent(job.id)+'/cancel',{}, {retry429:false});}
  catch(e){postError=mtsArchiveMetaError_(e);}
  let after;
  try{after=mtsOrgCancelRemoteState_(job.id);}
  catch(e){return {kind:'unknown',reason:'Отмена не подтверждена: '+(postError||mtsArchiveMetaError_(e))};}
  if(!['canceled','cancelled'].includes(after))
    return {kind:'unknown',reason:'Отмена не подтверждена, статус '+(after||'неизвестен')+(postError?' — '+postError:'')};
  mtsOrgCancelMark_(job,locals);
  return {kind:'canceled'};
}
function mtsOrgCancelSelected_(wanted){
  if(typeof mtsPriorityGuard_==='function')mtsPriorityGuard_();
  if(!['waiting','processing'].includes(wanted))throw Error('Недопустимый статус.');
  const book=SpreadsheetApp.getActiveSpreadsheet(),sh=book.getActiveSheet(),ui=SpreadsheetApp.getUi();
  if(sh.getName()!==MTS_ORG_QUEUE.sheet||sh.getRange(1,1).getDisplayValue()!==MTS_ORG_QUEUE.marker)
    throw Error('Откройте «МТС Очередь конвертаций» и выделите строки записей.');
  const list=SpreadsheetApp.getActiveRangeList(),ranges=list?list.getRanges():[SpreadsheetApp.getActiveRange()].filter(Boolean);
  const plan=mtsOrgCancelSelectedRows_(sh,wanted,ranges);
  if(!plan.rows.length){ui.alert('Нет выделенных заданий '+wanted+'. Пропущено: '+plan.skipped.length);return {canceled:0,skipped:plan.skipped.length};}
  const caption=wanted==='waiting'?'Отменить ожидающие конвертации':'Прервать выполняемые конвертации';
  if(ui.alert(caption,'Отменить только '+plan.rows.length+' выделенных заданий '+wanted+'?\n'+
    (wanted==='processing'?'Уже выполненная обработка может быть потеряна.\n':'')+
    'Исходные записи не удаляются. Статус проверяется непосредственно перед отменой.\n'+
    'При изменении статуса задание пропускается; МТС не предоставляет атомарную условную отмену.\n'+
    'ID: '+plan.rows.slice(0,20).map(x=>x.id).join(', ')+
    (plan.rows.length>20?' …':'')+'\nПропущено при выборе: '+plan.skipped.length,ui.ButtonSet.YES_NO)!==ui.Button.YES)return {aborted:true};
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(1000))throw Error('Другая операция выполняется. Повторите команду.');
  const skipped=plan.skipped.slice(),errors=[];let canceled=0;
  try{
    if(typeof mtsPriorityGuard_==='function')mtsPriorityGuard_();
    const history=mtsArchiveExpRemote_(),began=Date.now();
    for(const job of plan.rows){
      if(Date.now()-began>180000){skipped.push('ID '+job.id+': предел времени выполнения');continue;}
      try{
        const result=mtsOrgCancelOne_(book,job,history);
        if(result.kind==='canceled')canceled++;
        else (result.kind==='skip'?skipped:errors).push('ID '+job.id+': '+result.reason);
      }catch(e){errors.push('ID '+job.id+': '+mtsArchiveMetaError_(e));}
    }
    // Refresh from server only; selection has already been captured by ID.
    try{
      const s=mtsOrgQueueState_();
      if(s&&s.bookId===book.getId()&&s.sheetId===String(sh.getSheetId()))mtsOrgQueueRefresh_(book,sh,s);
    }catch(e){errors.push('Обновление листа: '+mtsArchiveMetaError_(e));}
  }finally{lock.releaseLock();}
  mtsBulkReport_(caption,{'Подтверждена отмена':canceled,'Пропущено':skipped.length,'Требуют проверки':errors.length},errors,skipped);
  return {canceled,skipped:skipped.length,errors:errors.length};
}
