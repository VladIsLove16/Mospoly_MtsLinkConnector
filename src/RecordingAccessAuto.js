/** Automatic rights for newly discovered managed online records only.
 * A dedicated journal cell persists intent before PUT, so discovery restarts
 * cannot resubmit an ambiguous outcome. No changes to archive or MP4 state. */
const MTS_RECORD_ACCESS_AUTO=Object.freeze({
  flag:'MTS_RECORD_ACCESS_AUTO_NEW',column:'МТС: доступ к онлайн-записи',
  pending:'Ожидает выдачи прав',sent:'Отправлено — проверить',applied:'Применено'
});
function mtsRecAccessAutoEnabled_(){
  // User approved automatic policy; explicit false disables it.
  const raw=mtsRecAccessProps_().getProperty(MTS_RECORD_ACCESS_AUTO.flag);
  return raw==null||raw===''||raw==='true';
}
function mtsRecAccessAutoInit_(sh){
  if(!mtsRecAccessAutoEnabled_())return null;
  if(sh.getName()!==MTS_REC.sheetName)throw Error('Автоправа только для основного журнала.');
  const name=MTS_RECORD_ACCESS_AUTO.column,headers=sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0];
  const matches=headers.map((h,i)=>mtsRoomsNormalize_(h)===mtsRoomsNormalize_(name)?i+1:0).filter(Boolean);
  if(matches.length>1)throw Error('Дублируется столбец автоправ.');
  let col=matches[0];
  if(!col){
    col=sh.getLastColumn()+1;
    if(col>sh.getMaxColumns())sh.insertColumnAfter(sh.getMaxColumns());
    sh.getRange(1,col).setValue(name).setFontWeight('bold');
  }
  const map=mtsRecColumns_(sh),idCol=map[mtsRoomsNormalize_('ID записи')],sidCol=map[mtsRoomsNormalize_('ID сессии')];
  if(!idCol||!sidCol)throw Error('Нет ID записи или сессии.');
  const n=sh.getLastRow()-1,rows=new Map();
  if(n>0){
    const ids=sh.getRange(2,idCol,n,1).getDisplayValues();
    const sids=sh.getRange(2,sidCol,n,1).getDisplayValues();
    const statuses=sh.getRange(2,col,n,1).getDisplayValues();
    for(let i=0;i<n;i++){
      const id=String(ids[i][0]).trim();
      if(id)rows.set(id,rows.has(id)?null:{row:i+2,sid:String(sids[i][0]).trim(),status:String(statuses[i][0])});
    }
  }
  return {sh,col,idCol,sidCol,rows,verified:null,remote:null,disabled:false,
    runId:'auto-access-'+Utilities.getUuid(),applied:0,failed:0};
}
function mtsRecAccessAutoRegister_(a,id,sid){
  if(!a)return;
  a.rows.set(id,{row:a.sh.getLastRow(),sid,status:MTS_RECORD_ACCESS_AUTO.pending});
}
function mtsRecAccessAutoApply_(a,item,meeting,deadline){
  if(!a||a.disabled||Date.now()>deadline-15000)return;
  const id=String(item?.id||''),sid=String(item?.eventSession?.id||''),entry=a.rows.get(id);
  if(!entry||entry.status!==MTS_RECORD_ACCESS_AUTO.pending||!/^([1-9]\d*)$/.test(id)||
     sid!==entry.sid||sid!==meeting.sessionId)return;
  const sh=a.sh,row=entry.row,cell=sh.getRange(row,a.col);
  if(String(sh.getRange(row,a.idCol).getDisplayValue()).trim()!==id||
     String(sh.getRange(row,a.sidCol).getDisplayValue()).trim()!==sid||
     cell.getDisplayValue()!==MTS_RECORD_ACCESS_AUTO.pending)return;
  const set=(status,detail)=>{
    cell.setValue(status);entry.status=status;
    mtsRecAccessAudit_(a,id,status,detail);
  };
  if([true,1,'true','1'].includes(item.isDeleted)){
    set('Пропущено — запись удалена','Удаление подтверждено API.');return;
  }
  try{
    if(!a.verified)a.verified=mtsRecAccessVerifiedIndex_();
    if(!a.remote)a.remote=mtsRecAccessRemote_();
    const m=a.verified.index.get(sid);
    const reason=a.verified.issues.get(sid)?.reason||(!m?'Нет подтверждённой встречи':
      mtsRecAccessRemoteIssue_(m,a.remote))||
      (m&&m.ownerId!==meeting.ownerId?'Владелец изменился':'');
    const remoteOwner=item.eventSession?.createUser?.id??item.eventSession?.createdByUser?.id;
    if(reason||(remoteOwner!=null&&String(remoteOwner)!==meeting.ownerId)){
      set('Ошибка — проверить вручную',reason||'Владелец записи не совпадает.');a.failed++;return;
    }
  }catch(e){
    // No write sent: leave pending for another discovery pass.
    a.disabled=true;a.failed++;
    mtsRecAccessAudit_(a,id,'ошибка предварительной проверки',mtsRecAccessAutoError_(e));return;
  }
  if(Date.now()>deadline-10000)return;
  if(item.isViewable===true&&item.viewAccess===MTS_RECORD_ACCESS.policy){
    set(MTS_RECORD_ACCESS_AUTO.applied,'API уже подтвердил memberships.');a.applied++;return;
  }
  cell.setValue(MTS_RECORD_ACCESS_AUTO.sent);entry.status=MTS_RECORD_ACCESS_AUTO.sent;
  SpreadsheetApp.flush();
  try{
    mtsRoomsApi_('put','records/'+id,{isViewable:'true',viewAccess:MTS_RECORD_ACCESS.policy});
    set(MTS_RECORD_ACCESS_AUTO.applied,'МТС принял PUT конкретной записи (memberships).');a.applied++;
  }catch(e){
    const code=Number(e.httpCode),message=mtsRecAccessAutoError_(e);
    // Uncertain transport failures retain the write-ahead marker.
    const definitive=code>=400&&code<500&&code!==408;
    set(definitive?'Ошибка — проверить вручную':MTS_RECORD_ACCESS_AUTO.sent,message);a.failed++;
    if([401,403,429].includes(code)||!definitive)a.disabled=true;
  }
}
function mtsRecAccessAutoSafely_(a,item,meeting,deadline){
  try{mtsRecAccessAutoApply_(a,item,meeting,deadline);}
  catch(e){
    a.disabled=true;a.failed++;
    mtsRecAccessAudit_(a,String(item?.id||''),'ошибка автовыдачи',mtsRecAccessAutoError_(e));
  }
}
function mtsRecAccessAutoError_(e){
  return String(e?.message||e).replace(/https?:\/\/\S+/gi,'[URL]')
    .replace(/\b(?:OAuth|Bearer)\s+\S+/gi,'[токен скрыт]').slice(0,180);
}
function mtsRecAccessAutoToggleFromMenu(){
  const ui=SpreadsheetApp.getUi(),before=mtsRecAccessAutoEnabled_();
  if(ui.alert('Автовыдача прав новых записей',
    'Сейчас: '+(before?'включена':'выключена')+'. '+(before?'Отключить?':'Включить доступ всем сотрудникам организации для новых записей управляемых встреч?')+
    '\nПароли, MP4 и Яндекс не изменяются.',ui.ButtonSet.YES_NO)!==ui.Button.YES)return {canceled:true};
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(30000))throw Error('Другая операция выполняется.');
  try{
    if(mtsRecAccessAutoEnabled_()!==before)throw Error('Настройка изменилась.');
    mtsRecAccessProps_().setProperty(MTS_RECORD_ACCESS_AUTO.flag,String(!before));
  }finally{lock.releaseLock();}
  ui.alert('Автовыдача прав: '+(!before?'включена':'выключена')+'. Триггеры не изменены.');
  return {enabled:!before};
}
