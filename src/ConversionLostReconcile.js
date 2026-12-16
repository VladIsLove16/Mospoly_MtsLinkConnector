/** Positive-only reconciliation across registers. Unknown submission
 * outcomes remain unknown unless organization history proves identity.
 */
function mtsConversionLostRows_(book){
  const rows=[];
  for(const name of ['МТС Записи','Комиссионные записи','МТС Архив записей']){
    for(const x of mtsDispatchRows_(book,name))if(/^\d+$/.test(x.rid)&&/^\d+$/.test(x.sid))
      rows.push({...x,name});
  }
  const counts=new Map();
  for(const x of rows)counts.set(x.rid,(counts.get(x.rid)||0)+1);
  return rows.filter(x=>counts.get(x.rid)===1&&
    (/^ошибка запуска|^запрос отправлен|^архив: требуется проверка/i.test(x.state)||/^(canceled|cancelled|failed|error)$/.test(x.state))&&
    !(typeof mtsRecoveryIntentional_==='function'&&mtsRecoveryIntentional_(x.get('Комментарий')))&&
    !x.get('МТС: удаление')&&!x.get('МТС: удалена, дата'));
}
function mtsConversionLostMatch_(row,history){
  const same=history.filter(x=>String(x.recordFile?.id||'')===row.rid);
  if(same.some(x=>String(x.recordFile?.eventSession?.id||'')!==row.sid||!/^\d+$/.test(String(x.id||''))))return null;
  if(row.cv&&history.some(x=>String(x.id)===row.cv&&(String(x.recordFile?.id||'')!==row.rid||String(x.recordFile?.eventSession?.id||'')!==row.sid)))return null;
  const live=same.filter(x=>['waiting','processing','completed'].includes(String(x.state).toLowerCase()));
  if(live.length!==1)return null;
  return live[0];
}
function mtsConversionLostPending_(book){
  const p=PropertiesService.getScriptProperties(),at=Number(p.getProperty('MTS_CONVERSION_LOST_LAST')||0);
  return Date.now()-at>=30*60000&&mtsConversionLostRows_(book).length>0;
}
function mtsConversionLostReconcile_(book,deadline){
  const report={checked:0,adopted:0,errors:0};
  if(!mtsConversionLostPending_(book)||Date.now()>deadline-5000)return report;
  const p=PropertiesService.getScriptProperties(),rows=mtsConversionLostRows_(book),history=mtsArchiveExpRemote_(true);
  p.setProperty('MTS_CONVERSION_LOST_LAST',String(Date.now()));
  const start=Math.max(0,Number(p.getProperty('MTS_CONVERSION_LOST_CURSOR')||0))%rows.length;
  for(let i=0;i<rows.length&&i<12&&Date.now()<deadline;i++){
    const row=rows[(start+i)%rows.length],sh=book.getSheetByName(row.name);
    p.setProperty('MTS_CONVERSION_LOST_CURSOR',String((start+i+1)%rows.length));
    const x=mtsConversionLostMatch_(row,history);report.checked++;
    if(!x)continue;
    try{
      const c=mtsRecContext_(sh,row.row),id=String(x.id);
      if(c.get('ID записи')!==row.rid||c.get('ID сессии')!==row.sid||c.get('ID конвертации')!==row.cv||c.get('Статус конвертации').toLowerCase()!==row.state)continue;
      if(row.get('MP4 ссылка')||row.get('Яндекс: путь')||row.get('Яндекс: операция')||row.get('Облако Mail: путь')||row.get('Облако Mail: операция'))continue;
      mtsRecRetryLocalUnique_(c,row.rid,id);
      if(row.name==='Комиссионные записи')mtsCommissionRemember_(book,row.rid,row.sid,id);
      else if(row.name==='МТС Архив записей')mtsArchiveQueueRemember_({book,bookId:book.getId(),sh,row:row.row,c,rid:row.rid,sid:row.sid},id);
      c.set('ID конвертации',id);
      c.set('Статус конвертации',String(x.state).toLowerCase()==='completed'?'Конвертация уже выполняется':String(x.state).toLowerCase());
      if(typeof mtsRecTimingFromRemote_==='function')mtsRecTimingFromRemote_(c,x);
      mtsRecRefresh_(c,new Map([[id,x]]));
      c.set('Комментарий','Сверка истории: МТС подтвердил ID '+id+' этой записи; повторный POST не выполнялся.');
      report.adopted++;
      if(typeof mtsRecordingAuditEvent_==='function')mtsRecordingAuditEvent_('Сверка конвертации',c,'подтверждено','ID '+id);
    }catch(e){report.errors++;Logger.log('Сверка '+row.rid+': '+String(e.message||e).slice(0,180));}
  }
  return report;
}
