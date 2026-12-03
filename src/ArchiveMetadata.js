/** Archive-only layout and bounded, read-only MTS metadata recovery. */
const MTS_ARCHIVE_VISIBLE=Object.freeze([
  'Название записи','Дата записи','Длительность записи','Размер исходной записи, МБ',
  'Исходный владелец','Владелец по API','Тип встречи','ID мероприятия','ID сессии','ID записи',
  'Статус конвертации','Прогресс конвертации, %','Конвертация: начало UTC','Время конвертации','Размер MP4, МБ',
  'МТС: просмотр записи','MP4 ссылка','Яндекс: статус','Яндекс: открыть файл',
  'МТС: диагностика','Комментарий'
]);
function mtsArchiveTotalDuration_(seconds){
  const n=Math.floor(Math.max(0,Number(seconds)||0)/60);
  return Math.floor(n/1440)+' суток '+Math.floor(n%1440/60)+' часов '+n%60+' минут';
}
function mtsArchiveLayout_(sh){
  if(sh.getName()!==MTS_ARCHIVE_REC.sheet)throw Error('Это не архивный лист.');
  const headers=()=>sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0];
  const initial=headers();
  // Preserve all technical fields for shared conversion code. Reorder columns
  // as columns, not copied values: notes, hyperlinks and formats move with them.
  const visible=MTS_ARCHIVE_VISIBLE.filter(h=>initial.includes(h));
  sh.showColumns(1,initial.length);
  for(let i=0;i<visible.length;i++){
    const at=headers().indexOf(visible[i])+1;
    if(at!==i+1)sh.moveColumns(sh.getRange(1,at,sh.getMaxRows(),1),i+1);
  }
  if(initial.length>visible.length)sh.hideColumns(visible.length+1,initial.length-visible.length);
  const c=headers(),n=sh.getLastRow()-1;
  if(n>0){
    const raw=c.indexOf('Длительность записи, с')+1,display=c.indexOf('Длительность записи')+1;
    const bytes=c.indexOf('Размер исходной записи, байт')+1,mb=c.indexOf('Размер исходной записи, МБ')+1;
    const dur=sh.getRange(2,raw,n,1).getValues();
    const out=sh.getRange(2,display,n,1);
    out.setNumberFormat('@');
    out.setValues(dur.map(x=>[mtsRecDurationDisplay_(x[0])]));
    sh.getRange(2,mb,n,1).setValues(sh.getRange(2,bytes,n,1).getValues().map(x=>[mtsRecMegabytes_(x[0])])).setNumberFormat('0.00');
  }
  sh.setFrozenRows(1);
  sh.setColumnWidth(1,360);
  sh.setColumnWidth(2,165);
  sh.setColumnWidth(3,125);
  sh.setColumnWidth(4,160);
  const startCol=c.indexOf('Конвертация: начало UTC')+1;
  if(startCol>0)sh.setColumnWidth(startCol,190);
}
function mtsArchiveMetadataSummary_(sh){
  const cols=mtsRecColumns_(sh),n=sh.getLastRow()-1;
  if(n<1)return {total:0,duration:0,missingDuration:0,missingSize:0};
  const get=(name)=>sh.getRange(2,cols[mtsRoomsNormalize_(name)],n,1).getValues().map(x=>Number(x[0]));
  const dur=get('Длительность записи, с'),sizes=get('Размер исходной записи, байт');
  return {total:n,duration:dur.reduce((a,x)=>a+(Number.isFinite(x)&&x>0?x:0),0),
    missingDuration:dur.filter(x=>!(x>0&&Number.isFinite(x))).length,
    missingSize:sizes.filter(x=>!(x>0&&Number.isFinite(x))).length};
}
function mtsArchiveMetadataText_(s){
  return 'Записей в архиве: '+s.total+
    '\nСуммарная известная длительность: '+mtsArchiveTotalDuration_(s.duration)+
    '\nБез подтверждённой длительности: '+s.missingDuration+
    '\nБез подтверждённого размера: '+s.missingSize+
    (s.missingDuration?'\nИтог неполный: длительность части записей неизвестна.':'');
}
function mtsArchiveExistingSheet_(){
  const book=SpreadsheetApp.getActiveSpreadsheet(),sh=mtsArchiveSheet_(book,false);
  if(!sh)throw Error('Сначала найдите записи аккаунта за период.');
  return {book,sh};
}
function mtsArchiveLayoutFromMenu(){
  const {book,sh}=mtsArchiveExistingSheet_();
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(30000))throw Error('Другая операция выполняется.');
  let summary;
  try{mtsArchiveLayout_(sh);summary=mtsArchiveMetadataSummary_(sh);}
  finally{lock.releaseLock();}
  book.setActiveSheet(sh);
  SpreadsheetApp.getUi().alert(mtsArchiveMetadataText_(summary));
  return summary;
}
function mtsArchiveFillMetadataRow_(c){
  const id=c.get('ID записи'),sid=c.get('ID сессии');
  if(!/^[1-9]\d*$/.test(id))throw Error('Нет числового ID записи.');
  const fields=mtsRoomsApi_('get','fileSystem/file/'+encodeURIComponent(id));
  if(String(fields?.id||'')!==id||
     (fields.eventSession?.id!=null&&String(fields.eventSession.id)!==sid))
    throw Error('API не подтвердил идентификатор исходного файла.');
  const metadata=mtsRecSourceFields_(fields);
  let filled=0;
  for(const name of ['Длительность записи, с','Размер исходной записи, байт']){
    const value=Number(metadata[name]);
    if(!(Number(c.get(name))>0)&&Number.isFinite(value)&&value>0){
      c.set(name,value);filled++;
    }
  }
  return filled;
}
function mtsArchiveMetadataFromMenu(){
  const {book,sh}=mtsArchiveExistingSheet_(),lock=LockService.getScriptLock();
  if(!lock.tryLock(30000))throw Error('Другая операция выполняется.');
  let report;
  try{
    const props=PropertiesService.getScriptProperties(),key='MTS_ARCHIVE_METADATA_CURSOR_'+book.getId();
    const last=sh.getLastRow(),saved=Number(props.getProperty(key)||2);
    let next=Number.isInteger(saved)&&saved>=2&&saved<=last?saved:2,checked=0,filled=0;
    const errors=[],start=Date.now();
    while(next<=last&&checked<50&&Date.now()-start<180000){
      const c=mtsRecContext_(sh,next);
      if(Number(c.get('Длительность записи, с'))>0&&Number(c.get('Размер исходной записи, байт'))>0){next++;continue;}
      checked++;
      try{filled+=mtsArchiveFillMetadataRow_(c);}
      catch(e){
        errors.push('Строка '+next+': '+String(e.message||e).replace(/https?:\/\/\S+/gi,'[URL]').slice(0,180));
        if([401,403,429].includes(Number(e.httpCode)))break;
      }
      next++;
    }
    const remaining=next<=last;
    if(remaining)props.setProperty(key,String(next));else props.deleteProperty(key);
    mtsArchiveLayout_(sh);
    report={checked,filled,errors,remaining,...mtsArchiveMetadataSummary_(sh)};
  }finally{lock.releaseLock();}
  book.setActiveSheet(sh);
  SpreadsheetApp.getUi().alert('Проверено в этом пакете: '+report.checked+
    '\nДозаполнено полей: '+report.filled+'\nОшибок: '+report.errors.length+
    '\n'+mtsArchiveMetadataText_(report)+
    (report.remaining?'\nПовторите команду для следующего пакета.':'\nТекущий проход завершён.')+
    (report.errors.length?'\n'+report.errors.slice(0,8).join('\n'):''));
  return report;
}
