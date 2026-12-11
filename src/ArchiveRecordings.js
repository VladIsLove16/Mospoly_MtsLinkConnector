/**
 * Independent archive inventory. No MTS mutations, conversion, upload,
 * partner changes, triggers or modification of the ordinary recording sheet.
 */
const MTS_ARCHIVE_REC=Object.freeze({
  sheet:'МТС Архив записей',limit:500,maxPages:20,
  extra:['ID мероприятия','Тип встречи','Исходный владелец','ID исходного аккаунта',
    'Владелец по API','ID владельца по API','Источник сведений о владельце','Есть в МТС Записи','Дата поиска'],
  folder:'MTS_ARCHIVE_YANDEX_FOLDER'
});
function mtsArchiveHeaders_(){
  return MTS_REC.headers.concat(MTS_YD.columns,MTS_ARCHIVE_REC.extra);
}
function mtsArchiveDate_(value){
  let s=String(value||'').trim();
  const ru=/^(\d{2})\.(\d{2})\.(\d{2}|\d{4})$/.exec(s);
  if(ru)s=(ru[3].length===2?'20'+ru[3]:ru[3])+'-'+ru[2]+'-'+ru[1];
  if(!/^\d{4}-\d{2}-\d{2}$/.test(s)||Number(s.slice(0,4))<1900)
    throw Error('Введите дату в формате ДД.ММ.ГГГГ или ГГГГ-ММ-ДД.');
  const d=new Date(s+'T00:00:00Z');
  if(!Number.isFinite(d.getTime())||d.toISOString().slice(0,10)!==s)
    throw Error('Некорректная календарная дата: '+s);
  return s;
}
function mtsArchiveOwner_(members,value){
  const wanted=String(value||'').trim().toLowerCase();
  if(!wanted)throw Error('Укажите email или числовой ID аккаунта.');
  const matches=members.filter(m=>String(m.id)===wanted||
    String(m.email||'').trim().toLowerCase()===wanted);
  if(matches.length!==1||!/^\d+$/.test(String(matches[0].id))||
     !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(matches[0].email||'')))
    throw Error('Аккаунт не найден однозначно среди сотрудников организации.');
  return {id:String(matches[0].id),email:String(matches[0].email).trim().toLowerCase()};
}
function mtsArchiveSearch_(owner,from,to){
  from=mtsArchiveDate_(from);to=mtsArchiveDate_(to);
  if(from>to)throw Error('Дата начала позже даты окончания.');
  if(!owner||!/^\d+$/.test(String(owner.id)))throw Error('Нужен подтверждённый ID аккаунта.');
  const records=[],seen=new Set();
  for(let page=0;page<MTS_ARCHIVE_REC.maxPages;page++){
    const route='records?from='+encodeURIComponent(from+' 00:00:00')+
      '&to='+encodeURIComponent(to+' 23:59:59')+
      '&userId='+encodeURIComponent(owner.id)+
      '&limit='+MTS_ARCHIVE_REC.limit+'&offset='+(page*MTS_ARCHIVE_REC.limit);
    const batch=mtsRoomsItems_(mtsRoomsApi_('get',route));
    if(batch.length>MTS_ARCHIVE_REC.limit)throw Error('API нарушил лимит страницы.');
    for(const r of batch){
      if(!r||!/^\d+$/.test(String(r.id)))throw Error('API вернул запись без корректного ID.');
      const id=String(r.id);
      if(seen.has(id))throw Error('API вернул повтор ID '+id+'; поиск нужно повторить, ничего не импортировано.');
      seen.add(id);
      // The API is scoped by date and owner. Reject inconsistent dates
      // rather than silently importing data outside the requested period.
      const date=String(r.createAt||r.createdAt||'').slice(0,10);
      if(!/^\d{4}-\d{2}-\d{2}$/.test(date)||date<from||date>to)
        throw Error('Дата записи '+id+' не подтверждает выбранный период. Импорт отменён.');
      if(r.isDeleted!==true&&r.isDeleted!==1&&r.isDeleted!=='true')records.push(r);
    }
    if(batch.length<MTS_ARCHIVE_REC.limit)return records;
  }
  throw Error('Слишком много записей. Сократите период поиска.');
}
function mtsArchiveText_(v){
  const s=String(v==null?'':v);
  return /^[=+\-@\t\r\n]/.test(s)?"'"+s:s;
}
function mtsArchiveMeetingIndex_(){
  // Absence from the permanent list does not prove a meeting was one-off.
  const index=new Map(),duplicates=new Set();
  for(const m of mtsRoomsListAll_('eventsessions/endless')){
    if(!m||m.id==null)continue;
    const id=String(m.id);
    if(index.has(id)){duplicates.add(id);index.delete(id);}
    else if(!duplicates.has(id))index.set(id,m);
  }
  return index;
}
function mtsArchiveRow_(r,owner,permanent,mainIds,stamp){
  const session=r.eventSession||{},sid=String(session.id||'');
  const meeting=permanent.get(sid);
  const apiOwner=meeting?.createdByUser||session.createdByUser||session.createUser||{};
  const ownerSource=meeting?.createdByUser?'Постоянная встреча: createdByUser':
    session.createdByUser?'Сессия: createdByUser':session.createUser?'Сессия: createUser (создатель)':'Не подтверждён';
  // Do not infer the event ID from a URL or invent an owner from the search filter.
  const event=meeting?.eventId??session.eventId??session.event?.id??'';
  const id=String(r.id),name=mtsArchiveText_(r.name||meeting?.name||session.name||'');
  const source=mtsRecSourceFields_(r);
  const duration=source['Длительность записи, с'],bytes=source['Размер исходной записи, байт'];
  return {'Дисциплина':name,'Название записи':name,'Аккаунт':owner.email,
    'ID записи':id,'ID сессии':/^\d+$/.test(sid)?sid:'',
    'Дата записи':mtsArchiveText_(r.createAt||r.createdAt),
    'Статус конвертации':'Не проверена',
    ...source,'Длительность записи':mtsRecDurationDisplay_(duration),
    'Размер исходной записи, МБ':mtsRecMegabytes_(bytes),
    'ID мероприятия':/^\d+$/.test(String(event))?String(event):'',
    'Тип встречи':meeting?'Постоянная':'Не определён',
    'Исходный владелец':owner.email,'ID исходного аккаунта':owner.id,
    'Владелец по API':mtsArchiveText_(apiOwner.email||''),
    'ID владельца по API':/^\d+$/.test(String(apiOwner.id))?String(apiOwner.id):'',
    'Источник сведений о владельце':ownerSource,
    'Есть в МТС Записи':mainIds.has(id)?'Да':'Нет',
    'Дата поиска':stamp};
}
function mtsArchiveSheet_(book,create){
  let sh=book.getSheetByName(MTS_ARCHIVE_REC.sheet);
  const headers=mtsArchiveHeaders_();
  if(!sh&&!create)return null;
  if(!sh){
    sh=book.insertSheet(MTS_ARCHIVE_REC.sheet);
    if(sh.getMaxColumns()<headers.length)
      sh.insertColumnsAfter(sh.getMaxColumns(),headers.length-sh.getMaxColumns());
    sh.getRange(1,1,1,headers.length).setValues([headers]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }else{
    const found=sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0]
      .map(h=>['Время запроса, МСК','Дата и время запроса, МСК'].includes(h)?'Конвертация: начало МСК':h==='От запроса до MP4 (включая ожидание)'?'Время конвертации':h)
      .filter(h=>!['Начало конвертации, МСК','Продолжительность конвертации'].includes(h));
    // Legacy archive may lack only the new derived Moscow-time column.
    const optional='Конвертация: начало МСК';
    const expected=headers.filter(h=>h!==optional||found.includes(optional));
    if(found.length!==expected.length||expected.some(h=>found.filter(x=>x===h).length!==1))
      throw Error('Лист «'+MTS_ARCHIVE_REC.sheet+'» имеет другую структуру. Не перезаписываем данные.');
    if(create&&headers.includes(optional)&&!found.includes(optional))mtsArchiveEnsureMoscow_(sh);
  }
  return sh;
}
function mtsArchiveEnsureMoscow_(sh){
  const name='Конвертация: начало МСК',headers=sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0];
  if(headers.includes(name)||headers.includes('Время запроса, МСК')||headers.includes('Дата и время запроса, МСК'))return;
  const col=sh.getLastColumn()+1;
  if(col>sh.getMaxColumns())sh.insertColumnAfter(sh.getMaxColumns());
  sh.getRange(1,col).setValue(name).setFontWeight('bold');
  if(typeof mtsRecTimingMoscowBackfill_==='function')mtsRecTimingMoscowBackfill_(sh);
}
function mtsArchiveImport_(book,records,owner,permanent){
  const sh=mtsArchiveSheet_(book,true),headers=sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0];
  const main=book.getSheetByName(MTS_REC.sheetName);
  const mainIds=main?mtsRecExistingIds_(main):new Set();
  const existing=mtsRecExistingIds_(sh);
  const viewers=new Map(),idAt=headers.indexOf('ID записи'),viewerAt=headers.indexOf('МТС: просмотр записи');
  if(sh.getLastRow()>1){
    const rows=sh.getRange(2,1,sh.getLastRow()-1,headers.length).getDisplayValues();
    for(const row of rows)if(row[viewerAt])viewers.set(row[viewerAt],row[idAt]);
  }
  let duration=0,unknownDuration=0,overlap=0,skipped=0;
  const rows=[],stamp=Utilities.formatDate(new Date(),'Europe/Moscow','yyyy-MM-dd HH:mm:ss');
  for(const record of records){
    const id=String(record.id),row=mtsArchiveRow_(record,owner,permanent,mainIds,stamp);
    const secs=Number(row['Длительность записи, с']);
    if(secs>0)duration+=secs;else unknownDuration++;
    if(mainIds.has(id))overlap++;
    if(existing.has(id)){skipped++;continue;}
    const link=row['МТС: просмотр записи'];
    if(link&&viewers.has(link)&&viewers.get(link)!==id)row['МТС: просмотр записи']='';
    else if(link)viewers.set(link,id);
    existing.add(id);
    rows.push(headers.map(h=>row[h]??''));
  }
  if(rows.length){
    const start=sh.getLastRow()+1,end=start+rows.length-1;
    if(end>sh.getMaxRows())sh.insertRowsAfter(sh.getMaxRows(),end-sh.getMaxRows());
    for(const h of ['ID записи','ID сессии','ID мероприятия','ID исходного аккаунта',
      'ID владельца по API','Длительность записи','Дата записи','Конвертация: начало МСК','Конвертация: начало UTC','Конвертация: завершение UTC','Время конвертации'])
      if(headers.includes(h))sh.getRange(start,headers.indexOf(h)+1,rows.length,1).setNumberFormat('@');
    sh.getRange(start,1,rows.length,headers.length).setValues(rows);
  }
  return {sh,found:records.length,added:rows.length,existing:skipped,overlap,duration,unknownDuration};
}
function mtsArchivePrompt_(ui,title,message){
  const result=ui.prompt(title,message,ui.ButtonSet.OK_CANCEL);
  return result.getSelectedButton()===ui.Button.OK?String(result.getResponseText()||'').trim():null;
}
function mtsArchiveDiscoverFromMenu(){
  const ui=SpreadsheetApp.getUi(),book=SpreadsheetApp.getActiveSpreadsheet();
  try{
    const account=mtsArchivePrompt_(ui,'Поиск архивных записей','Email или числовой ID исходного аккаунта МТС:');
    if(account===null)return {canceled:true};
    const from=mtsArchivePrompt_(ui,'Дата начала','ДД.ММ.ГГГГ (включительно):');
    if(from===null)return {canceled:true};
    const to=mtsArchivePrompt_(ui,'Дата окончания','ДД.ММ.ГГГГ (включительно):');
    if(to===null)return {canceled:true};
    const start=mtsArchiveDate_(from),end=mtsArchiveDate_(to);
    if(start>end)throw Error('Дата начала позже даты окончания.');
    const owner=mtsArchiveOwner_(mtsRoomsListAll_('organization/members'),account);
    const records=mtsArchiveSearch_(owner,start,end);
    if(ui.alert('Импорт архива',
      owner.email+'\n'+start+' — '+end+'\nНайдено записей: '+records.length+
      '\nДобавить в отдельный лист? Конвертация, права и владельцы не изменяются.',
      ui.ButtonSet.YES_NO)!==ui.Button.YES)return {canceled:true};
    let permanent=new Map(),classificationWarning='';
    try{permanent=mtsArchiveMeetingIndex_();}
    catch(_){classificationWarning='\nНе удалось получить список постоянных встреч; тип не определён.';}
    const lock=LockService.getScriptLock();
    if(!lock.tryLock(30000))throw Error('Другая операция Apps Script выполняется; повторите поиск.');
    let result;
    try{result=mtsArchiveImport_(book,records,owner,permanent);mtsArchiveLayout_(result.sh);}
    finally{lock.releaseLock();}
    book.setActiveSheet(result.sh);
    ui.alert('Найдено: '+result.found+'\nДобавлено: '+result.added+
      '\nУже в архиве: '+result.existing+'\nЕсть в основном журнале: '+result.overlap+
      '\nИзвестная длительность: '+mtsArchiveTotalDuration_(result.duration)+
      '\nБез длительности: '+result.unknownDuration+
      '\nКонвертации пока не проверялись.'+classificationWarning);
    return {found:result.found,added:result.added,existing:result.existing};
  }catch(e){mtsRoomsError_(e);throw e;}
}
function mtsArchiveOpenFromMenu(){
  const book=SpreadsheetApp.getActiveSpreadsheet();
  const sh=mtsArchiveSheet_(book,false);
  if(!sh){SpreadsheetApp.getUi().alert('Сначала выполните «Найти записи аккаунта за период».');return;}
  book.setActiveSheet(sh);
}
/** Same authenticated disk, independent existing folder (possibly shared). */
function mtsArchiveYdConfig_(){
  const props=PropertiesService.getScriptProperties();
  const folder=String(props.getProperty(MTS_ARCHIVE_REC.folder)||'').trim().replace(/\/$/,'');
  if(!/^disk:\/[^?#]+$/.test(folder)||folder.includes('..')||folder.includes('//')||
      folder.slice(6).split('/').some(x=>!x.trim()||x==='.'||/[\u0000-\u001f]/.test(x)))
    throw Error('Задайте '+MTS_ARCHIVE_REC.folder+' в формате disk:/MTS-Archive.');
  const primary=mtsYdFolder_();
  if(folder===primary||folder.startsWith(primary+'/')||primary.startsWith(folder+'/'))
    throw Error('Архивная папка должна быть отдельной от основной, без вложенности.');
  return {folder,primary};
}
function mtsArchiveYdCheck_(){
  const c=mtsArchiveYdConfig_();
  const disk=mtsYdRequest_('get','/');
  const resource=mtsYdGetResource_(c.folder);
  if(!resource)throw Error('Архивная папка не найдена или недоступна. Добавьте её в свой Яндекс Диск и проверьте путь.');
  if(resource.type!=='dir')throw Error('Указанный архивный путь не является папкой.');
  const actual=String(resource.path||'').replace(/\/$/,'');
  if(actual!==c.folder)throw Error('API вернул другой путь папки. Проверьте конфигурацию.');
  return {folder:c.folder,login:String(disk?.user?.login||''),
    free:Math.max(0,Number(disk.total_space||0)-Number(disk.used_space||0))};
}
function mtsArchiveYdCheckFromMenu(){
  try{
    const r=mtsArchiveYdCheck_();
    SpreadsheetApp.getUi().alert('Архивная папка Яндекс Диска доступна.\nАккаунт: '+(r.login||'API не сообщил')+
      '\nПапка: '+r.folder+'\nСвободно на диске аккаунта: '+(r.free/1e9).toFixed(2)+' ГБ'+
      '\nИспользуется основной OAuth-токен. Проверен доступ на чтение; возможность записи не проверялась.'+
      '\nПапка и файлы не создавались.');
    return {verified:true,folder:r.folder};
  }catch(e){mtsRoomsError_(e);throw e;}
}
