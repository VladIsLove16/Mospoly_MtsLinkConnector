/** Shared, editable dispatch policy. Smaller number = higher priority.
 * Priority reserves capacity for locally eligible higher-ranked jobs; it
 * never cancels MTS jobs, and never bypasses the common submission gate.
 * Separate explicit priority/reordering workflow remains an operator override.
 */
const MTS_DISPATCH=Object.freeze({
  sheet:'МТС Приоритеты очереди',
  headers:['Категория','Приоритет (1 — высший)','Описание'],
  rows:[
    ['РТК ИТ',1,'Текущие занятия РТК ИТ'],
    ['РТК ИТ ПД',1,'Текущие занятия РТК ИТ ПД'],
    ['Комиссионные',2,'Записи из листа «Комиссионные записи»'],
    ['Архивные',3,'Записи из листа «МТС Архив записей»'],
    ['Другие текущие',2,'Остальные записи основного реестра']
  ],
  pending:['найдена, не конвертирована','ожидает лимита мтс','ожидает api мтс']
});
function mtsDispatchCategory_(partner){
  const n=String(partner||'').trim().toUpperCase().replace(/\s+/g,' ');
  return n==='РТК ИТ'||n==='РТК ИТ ПД'?n:'Другие текущие';
}
function mtsDispatchParse_(rows){
  const ranks=new Map(),names=new Set(MTS_DISPATCH.rows.map(r=>r[0]));
  for(const row of rows){
    const name=String(row[0]||'').trim(),raw=String(row[1]??'').trim();
    if(!names.has(name)||ranks.has(name)||!(/^[1-5]$/).test(raw))
      throw Error('«'+MTS_DISPATCH.sheet+'»: каждой категории нужен приоритет 1–5, без повторов категорий.');
    ranks.set(name,Number(raw));
  }
  if(ranks.size!==names.size)throw Error('«'+MTS_DISPATCH.sheet+'»: не хватает категорий.');
  return ranks;
}
// Current records follow the existing global conversion schedule. Secondary
// registers join it by default, without an operator-created queue or trigger.
// Column D is a durable operator pause, not a per-batch launch command.
function mtsDispatchSecondarySettings_(book){
  const sh=book.getSheetByName(MTS_DISPATCH.sheet),enabled={commission:true,archive:true};
  if(!sh)return enabled;
  const rows=sh.getRange(3,1,6,4).getDisplayValues();
  if(!rows[0][3]){
    if(rows.slice(1).some(row=>row[3]))throw Error('Столбец D настроек приоритета занят.');
    return enabled;
  }
  if(rows[0][3]!=='Автопополнение')throw Error('Неверный заголовок D3 настроек очереди.');
  for(const [name,key] of [['Комиссионные','commission'],['Архивные','archive']]){
    const matches=rows.slice(1).filter(row=>row[0]===name);
    if(matches.length!==1||!['Да','Нет'].includes(matches[0][3]))
      throw Error('Автопополнение «'+name+'»: выберите Да или Нет.');
    enabled[key]=matches[0][3]==='Да';
  }
  return enabled;
}
function mtsDispatchEnsureSecondarySettings_(sh){
  const rows=sh.getRange(3,1,6,4).getDisplayValues();
  if(rows[0][3]){
    if(rows[0][3]!=='Автопополнение')throw Error('Столбец D настроек приоритета занят.');
    return;
  }
  if(rows.slice(1).some(row=>row[3]))throw Error('Столбец D настроек приоритета занят.');
  sh.getRange(3,4).setValue('Автопополнение').setBackground('#e4ebf3').setFontWeight('bold');
  const rule=SpreadsheetApp.newDataValidation().requireValueInList(['Да','Нет'],true).setAllowInvalid(false).build();
  for(let i=1;i<rows.length;i++){
    const cell=sh.getRange(i+3,4),secondary=['Комиссионные','Архивные'].includes(rows[i][0]);
    cell.setValue(secondary?'Да':'По расписанию');
    if(secondary)cell.setDataValidation(rule).setBackground('#e8f0fe');
  }
  sh.setColumnWidth(4,160);
}
function mtsDispatchPauseSecondary_(book,category){
  const sh=book.getSheetByName(MTS_DISPATCH.sheet);
  if(!sh)throw Error('Не найден лист «'+MTS_DISPATCH.sheet+'».');
  mtsDispatchRead_(book);mtsDispatchEnsureSecondarySettings_(sh);
  const rows=sh.getRange(4,1,5,1).getDisplayValues(),i=rows.findIndex(row=>row[0]===category);
  if(i<0)throw Error('Категория не найдена.');
  sh.getRange(i+4,4).setValue('Нет');SpreadsheetApp.flush();
}
function mtsDispatchRead_(book){
  const sh=book.getSheetByName(MTS_DISPATCH.sheet);
  if(!sh)return mtsDispatchParse_(MTS_DISPATCH.rows);
  const h=sh.getRange(3,1,1,3).getDisplayValues()[0];
  if(MTS_DISPATCH.headers.some((v,i)=>h[i]!==v))throw Error('Неверная шапка листа «'+MTS_DISPATCH.sheet+'».');
  return mtsDispatchParse_(sh.getRange(4,1,5,2).getDisplayValues());
}
function mtsDispatchOpen_(){
  const book=SpreadsheetApp.getActiveSpreadsheet(),lock=LockService.getScriptLock();
  if(!lock.tryLock(1000))throw Error('Выполняется другая операция; откройте лист или повторите команду.');
  try{
    let sh=book.getSheetByName(MTS_DISPATCH.sheet);
    if(!sh){
      sh=book.insertSheet(MTS_DISPATCH.sheet);
      sh.getRange(1,1,1,3).merge().setValue('Приоритеты автоматической конвертации MP4').setFontWeight('bold').setFontSize(14);
      sh.getRange(2,1,1,3).merge().setValue('Меняйте только B4:B8: 1 — высший, 5 — низший. Равные числа = равный приоритет. Уже запущенные задания не отменяются.').setWrap(true);
      sh.getRange(3,1,1,3).setValues([MTS_DISPATCH.headers]).setBackground('#e4ebf3').setFontWeight('bold').setWrap(true);
      sh.getRange(4,1,5,3).setValues(MTS_DISPATCH.rows).setWrap(true);
      sh.getRange(4,2,5,1).setBackground('#e8f0fe').setHorizontalAlignment('center').setNumberFormat('0')
        .setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['1','2','3','4','5'],true).setAllowInvalid(false).build());
      sh.setFrozenRows(3);sh.setColumnWidth(1,210);sh.setColumnWidth(2,180);sh.setColumnWidth(3,430);sh.setRowHeight(2,48);
    }
    mtsDispatchRead_(book);mtsDispatchEnsureSecondarySettings_(sh);mtsDispatchSecondarySettings_(book);book.setActiveSheet(sh);return {opened:true};
  }finally{lock.releaseLock();}
}
// Snapshot all registries once for one gate decision. Status markers on the
// record being submitted are intentionally not used to determine its category.
function mtsDispatchRows_(book,name){
  const sh=book.getSheetByName(name);
  if(!sh||sh.getLastRow()<2)return [];
  const h=mtsRecColumns_(sh);
  const values=sh.getRange(2,1,sh.getLastRow()-1,sh.getLastColumn()).getDisplayValues();
  return values.map((v,i)=>{
    const get=k=>String(v[(h[mtsRoomsNormalize_(k)]||0)-1]||'').trim();
    return {row:i+2,rid:get('ID записи'),sid:get('ID сессии'),cv:get('ID конвертации'),
      state:get('Статус конвертации').toLowerCase(),email:get('Аккаунт').toLowerCase(),get};
  });
}
function mtsDispatchBuild_(book){
  const ranks=mtsDispatchRead_(book),index=mtsAutoIndex_(()=>{});
  const ownerEmails=new Map();
  for(const x of index.values())if(x.ownerId&&x.account)ownerEmails.set(String(x.account).toLowerCase(),String(x.ownerId));
  const all=[],mainAllowed=mtsRecordingScheduleEnabled_()&&mtsRecordingScheduleAllowed_('convert',new Date());
  const settings=mtsDispatchSecondarySettings_(book);
  const ar=mtsArchiveQueueState_(),co=mtsCommissionState_(),archiveExperiment=mtsArchiveExpState_();
  const archiveManual=ar?.status==='running'&&ar.bookId===book.getId()&&!mtsArchiveQueueCancelled_(ar);
  const commissionManual=co?.bookId===book.getId();
  const selected=new Map(commissionManual?(co.rows||[]).map(x=>[x.row,x]):[]);
  const registryNames=['МТС Записи','Комиссионные записи','МТС Архив записей'];
  const registries=new Map(registryNames.map(name=>[name,mtsDispatchRows_(book,name)]));
  const otherIds=new Set([...registries.get('МТС Записи'),...registries.get('Комиссионные записи')].map(row=>row.rid).filter(Boolean));
  const mainIds=new Set(registries.get('МТС Записи').map(row=>row.rid).filter(Boolean));
  const archiveIds=new Set(registries.get('МТС Архив записей').map(row=>row.rid).filter(Boolean));
  const autoCommission=mainAllowed&&settings.commission&&typeof mtsAutoDispatchCommissionRows_==='function'?
    new Set(mtsAutoDispatchCommissionRows_(book,registries.get('Комиссионные записи')).map(row=>row.row)):new Set();
  const id=v=>/^[1-9]\d*$/.test(String(v||''));
  for(const [name,type] of [['МТС Записи','main'],['Комиссионные записи','commission'],['МТС Архив записей','archive']]){
    const rows=registries.get(name),counts=new Map();
    for(const row of rows)counts.set(row.rid,(counts.get(row.rid)||0)+1);
    for(const row of rows){
      if(!id(row.rid))continue;
      const meeting=index.get(row.sid),owner=String(meeting?.ownerId||row.get('ID владельца по API')||ownerEmails.get(row.email)||'');
      const category=type==='main'?mtsDispatchCategory_(meeting?.partnerName):type==='commission'?'Комиссионные':'Архивные';
      const valid=id(row.sid)&&counts.get(row.rid)===1;
      let eligible=false;
      if(valid&&!row.cv){
        if(type==='main')eligible=mainAllowed&&!!meeting?.ownerId&&MTS_DISPATCH.pending.includes(row.state);
        if(type==='archive')eligible=!otherIds.has(row.rid)&&!archiveExperiment&&
          ((mainAllowed&&settings.archive)||(archiveManual&&mtsArchiveQueueInScope_(ar,row)))&&mtsArchiveQueuePending_(row.state)&&
          (typeof mtsAutoDispatchNoFile_!=='function'||mtsAutoDispatchNoFile_(row)&&!row.get('МТС: удаление')&&!row.get('МТС: удалена, дата'));
        if(type==='commission'){
          const item=selected.get(row.row);
          const due=typeof mtsComScheduleEndMs_==='function'?mtsComScheduleEndMs_(row.get):NaN;
          eligible=!mainIds.has(row.rid)&&!archiveIds.has(row.rid)&&
            (autoCommission.has(row.row)||!!item&&item.link===row.get('МТС: исходная ссылка')&&
              (!Number.isFinite(due)||Date.now()>=due)&&MTS_COMMISSION.pending.includes(row.state));
        }
      }
      all.push({rid:row.rid,sid:row.sid,owner,category,rank:ranks.get(category),eligible,main:type==='main'});
    }
  }
  return {all,ranks,index,settings};
}
// Count distinct, currently available higher-priority requests. An ordinary
// pending record reserves at most one slot per permanent-meeting owner.
// Unverified retries and unresolved source links do not reserve slots;
// their own verified POST still gets its configured priority.
function mtsDispatchDecision_(snapshot,rid,active,capacity,props){
  const matches=snapshot.all.filter(x=>x.rid===rid),rank=matches.length?Math.min(...matches.map(x=>x.rank)):snapshot.ranks.get('Другие текущие');
  const targetOwners=new Set(matches.map(x=>x.owner).filter(Boolean));
  const occupied=new Set(active.map(x=>x.rid)),busy=new Set();
  for(const x of active){
    if(x.ownerId)busy.add(String(x.ownerId));
    const owner=snapshot.index.get(x.sid)?.ownerId;if(owner)busy.add(String(owner));
  }
  for(const key of Object.keys(capacity.reserved)){
    occupied.add(key);
    for(const x of snapshot.all)if(x.rid===key&&x.owner)busy.add(x.owner);
  }
  const higher=new Map(),categories=new Set();
  const markers=typeof props.getProperties==='function'?props.getProperties():null;
  for(const x of snapshot.all){
    if(x.rid===rid||!x.eligible||x.rank>=rank||occupied.has(x.rid)||x.main&&busy.has(x.owner))continue;
    if(typeof mtsAutoDispatchUnavailable_==='function'&&mtsAutoDispatchUnavailable_(x.rid,x.owner,x.main))continue;
    // A previous accepted/sent POST is not a new job. Never reserve a slot
    // forever for a record whose uncertain or already-finished POST needs GET.
    if(markers?markers[MTS_CONVERSION_GATE.prefix+x.rid]:props.getProperty(MTS_CONVERSION_GATE.prefix+x.rid))continue;
    const key=x.main?'owner:'+x.owner:'record:'+x.rid;
    const prev=higher.get(key);
    if(!prev||x.rank<prev.rank)higher.set(key,x);
    categories.add(x.category);
  }
  const free=Math.max(0,MTS_CONVERSION_GATE.limit-capacity.count);
  const sameOwner=[...higher.values()].some(x=>x.main&&targetOwners.has(x.owner));
  return {defer:higher.size>0&&(free<=higher.size||sameOwner),higher:higher.size,free,categories:[...categories].sort()};
}
function mtsDispatchCheck_(rid,active,capacity,props){
  if(typeof MTS_PRIORITY_INTERNAL!=='undefined'&&MTS_PRIORITY_INTERNAL)return;
  let d;
  try{d=mtsDispatchDecision_(mtsDispatchBuild_(SpreadsheetApp.getActiveSpreadsheet()),rid,active,capacity,props);}
  catch(e){
    const error=Error('Приоритеты очереди: '+String(e.message||e).slice(0,200)+'; POST не отправлен.');
    error.mtsGateKind='priority';throw error;
  }
  if(d.defer){
    const error=Error('Ожидает приоритета: '+d.categories.join(', ')+
      '; выше по приоритету '+d.higher+', свободно '+d.free+'. POST не отправлен.');
    error.mtsGateKind='priority';throw error;
  }
}
