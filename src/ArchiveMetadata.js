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
/** Persistent, archive-only job. The recurring trigger is also a watchdog
 * if an execution is interrupted before it can return normally. */
const MTS_ARCHIVE_META_JOB=Object.freeze({
  key:'MTS_ARCHIVE_METADATA_JOB_V2',cancel:'MTS_ARCHIVE_METADATA_CANCEL_V2',
  handler:'mtsArchiveMetadataTick',runMs:270000,maxRateRetries:3
});
function mtsArchiveMetaProps_(){return PropertiesService.getScriptProperties();}
function mtsArchiveMetaState_(){
  const raw=mtsArchiveMetaProps_().getProperty(MTS_ARCHIVE_META_JOB.key);
  return raw?JSON.parse(raw):null;
}
function mtsArchiveMetaSave_(s){
  s.updatedAt=new Date().toISOString();
  mtsArchiveMetaProps_().setProperty(MTS_ARCHIVE_META_JOB.key,JSON.stringify(s));
}
function mtsArchiveMetaClean_(uid){
  for(const t of ScriptApp.getProjectTriggers())
    if(t.getHandlerFunction()===MTS_ARCHIVE_META_JOB.handler&&String(t.getUniqueId())===String(uid))
      ScriptApp.deleteTrigger(t);
}
function mtsArchiveMetaSnapshot_(sh){
  const n=sh.getLastRow()-1,cols=mtsRecColumns_(sh);
  const col=cols[mtsRoomsNormalize_('ID записи')],sid=cols[mtsRoomsNormalize_('ID сессии')];
  if(!col||!sid)throw Error('Нет ID записи или сессии.');
  const ids=n>0?sh.getRange(2,col,n,1).getDisplayValues().map(r=>String(r[0]).trim()):[];
  const sessions=n>0?sh.getRange(2,sid,n,1).getDisplayValues().map(r=>String(r[0]).trim()):[];
  if(ids.some(x=>!/^[1-9]\d*$/.test(x))||new Set(ids).size!==ids.length)
    throw Error('В архиве есть пустые, повторяющиеся или некорректные ID записей.');
  const hash=Utilities.base64EncodeWebSafe(Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,JSON.stringify([ids,sessions])));
  return {ids,sessions,hash,last:n+1};
}
function mtsArchiveMetaError_(e){
  return String(e&&e.message||e).replace(/https?:\/\/\S+/gi,'[URL]')
    .replace(/\b(?:OAuth|Bearer)\s+\S+/gi,'[токен скрыт]').slice(0,180);
}
function mtsArchiveMetaFinish_(s,status,reason){
  s.status=status;s.reason=reason||'';
  mtsArchiveMetaSave_(s);
  // Persist terminal status first. Even if trigger deletion fails, a
  // stale invocation will never process rows and will try to remove itself.
  try{mtsArchiveMetaClean_(s.triggerUid);}catch(e){Logger.log(mtsArchiveMetaError_(e));}
  return s;
}
function mtsArchiveMetaCancelled_(s){
  return mtsArchiveMetaProps_().getProperty(MTS_ARCHIVE_META_JOB.cancel)===s.id;
}
function mtsArchiveMetaFormat_(sh){
  const c=mtsRecColumns_(sh),n=sh.getLastRow()-1;
  if(n>0){
    sh.getRange(2,c[mtsRoomsNormalize_('Длительность записи')],n,1).setNumberFormat('@');
    sh.getRange(2,c[mtsRoomsNormalize_('Размер исходной записи, МБ')],n,1).setNumberFormat('0.00');
  }
}
function mtsArchiveMetadataTick(e){
  const uid=String(e&&e.triggerUid||''),lock=LockService.getScriptLock();
  // Do not wait behind the ordinary automation. The next 5-minute tick
  // retries without creating another trigger.
  if(!lock.tryLock(1000))return {busy:true};
  let s;
  try{
    s=mtsArchiveMetaState_();
    if(!s||s.status!=='running'||(uid&&uid!==s.triggerUid)){
      if(uid)mtsArchiveMetaClean_(uid);
      return s||{status:'idle'};
    }
    if(mtsArchiveMetaCancelled_(s))return mtsArchiveMetaFinish_(s,'stopped','Остановлено пользователем.');
    const began=Date.now(),book=SpreadsheetApp.openById(s.bookId),sh=mtsArchiveSheet_(book,false);
    if(!sh||String(sh.getSheetId())!==s.sheetId)
      throw Error('Исходный архивный лист отсутствует или заменён.');
    const snapshot=mtsArchiveMetaSnapshot_(sh);
    if(snapshot.hash!==s.hash||snapshot.last!==s.last)
      throw Error('Состав или порядок записей изменился. Запустите дозаполнение заново.');
    s.batches++;
    while(s.next<=s.last&&Date.now()-began<MTS_ARCHIVE_META_JOB.runMs){
      if(mtsArchiveMetaCancelled_(s))return mtsArchiveMetaFinish_(s,'stopped','Остановлено пользователем.');
      const c=mtsRecContext_(sh,s.next),i=s.next-2;
      if(c.get('ID записи')!==snapshot.ids[i]||c.get('ID сессии')!==snapshot.sessions[i])
        throw Error('Строка изменилась во время обработки. Запустите дозаполнение заново.');
      if(!(Number(c.get('Длительность записи, с'))>0&&Number(c.get('Размер исходной записи, байт'))>0)){
        s.checked++;
        try{
          s.filled+=mtsArchiveFillMetadataRow_(c);
          s.rateRetries=0;
        }catch(e){
          const code=Number(e.httpCode),message='Строка '+s.next+': '+mtsArchiveMetaError_(e);
          s.errors++;s.lastError=message;
          if([401,403].includes(code))return mtsArchiveMetaFinish_(s,'error',message);
          if(code===429||code>=500){
            s.rateRetries++;
            if(s.rateRetries>=MTS_ARCHIVE_META_JOB.maxRateRetries)
              return mtsArchiveMetaFinish_(s,'error','Повторяющаяся ошибка API. '+message);
            mtsArchiveMetaSave_(s);
            break; // Same row next tick; bounded retries.
          }
          s.rateRetries=0;
        }
      }else s.rateRetries=0;
      // Preserve row position after completed writes. A crash before this
      // checkpoint only causes an idempotent re-read, never a mutation on MTS.
      SpreadsheetApp.flush();
      s.next++;
      mtsArchiveMetaSave_(s);
    }
    s.summary=mtsArchiveMetadataSummary_(sh);
    if(mtsArchiveMetaCancelled_(s))return mtsArchiveMetaFinish_(s,'stopped','Остановлено пользователем.');
    if(s.next>s.last)return mtsArchiveMetaFinish_(s,'completed','Текущий проход завершён.');
    mtsArchiveMetaSave_(s);
    return s;
  }catch(e){
    if(s&&s.status==='running'&&(!uid||uid===s.triggerUid))
      return mtsArchiveMetaFinish_(s,'error',mtsArchiveMetaError_(e));
    throw e;
  }finally{lock.releaseLock();}
}
function mtsArchiveMetaReport_(s,summary){
  const labels={running:'Выполняется автоматически',completed:'Завершено',stopped:'Остановлено',error:'Остановлено с ошибкой'};
  return (s?'Состояние: '+(labels[s.status]||s.status)+
    '\nПройдено строк: '+Math.max(0,s.next-2)+' из '+Math.max(0,s.last-1)+
    '\nЗапросов к записям: '+s.checked+'\nДозаполнено полей: '+s.filled+
    '\nОшибок запросов: '+s.errors+'\nПакетов: '+s.batches+
    (s.reason?'\n'+s.reason:'')+(s.lastError&&s.reason!==s.lastError?'\nПоследняя ошибка: '+s.lastError:'')+
    (s.status==='running'?'\nСледующий пакет запускается автоматически.':'')+'\n\n':'Нет запущенного дозаполнения.\n\n')+
    (summary?mtsArchiveMetadataText_(summary):'');
}
function mtsArchiveMetadataFromMenu(){
  const {book,sh}=mtsArchiveExistingSheet_(),lock=LockService.getScriptLock();
  if(!lock.tryLock(1000))throw Error('Другая операция выполняется. Если дозаполнение уже запущено, оно продолжится автоматически.');
  let s,created=false;
  try{
    s=mtsArchiveMetaState_();
    if(s&&s.status==='running'){
      if(s.bookId!==book.getId())throw Error('Дозаполнение уже запущено для другой таблицы.');
    }else{
      const snapshot=mtsArchiveMetaSnapshot_(sh);
      mtsArchiveMetaFormat_(sh);
      if(snapshot.last<2){
        s={status:'completed',next:2,last:1,checked:0,filled:0,errors:0,batches:0,
          summary:mtsArchiveMetadataSummary_(sh),reason:'В архиве нет записей.'};
      }else{
        const t=ScriptApp.newTrigger(MTS_ARCHIVE_META_JOB.handler).timeBased().everyMinutes(5).create();
        try{
          s={id:Utilities.getUuid(),bookId:book.getId(),sheetId:String(sh.getSheetId()),hash:snapshot.hash,
            next:2,last:snapshot.last,status:'running',triggerUid:String(t.getUniqueId()),
            checked:0,filled:0,errors:0,batches:0,rateRetries:0,summary:mtsArchiveMetadataSummary_(sh)};
          mtsArchiveMetaSave_(s);created=true;
        }catch(e){ScriptApp.deleteTrigger(t);throw e;}
      }
    }
  }finally{lock.releaseLock();}
  // Run the first slice immediately. Later slices have no UI dependency.
  if(created)s=mtsArchiveMetadataTick()||s;
  if(s.busy)s=mtsArchiveMetaState_();
  book.setActiveSheet(sh);
  SpreadsheetApp.getUi().alert(mtsArchiveMetaReport_(s,s?.summary));
  return s;
}
function mtsArchiveMetadataStatusFromMenu(){
  const {book,sh}=mtsArchiveExistingSheet_(),state=mtsArchiveMetaState_();
  const s=state&&state.bookId===book.getId()?state:null;
  const summary=mtsArchiveMetadataSummary_(sh);
  SpreadsheetApp.getUi().alert(mtsArchiveMetaReport_(s,summary));
  return {state:s,summary};
}
function mtsArchiveMetadataStopFromMenu(){
  const {book}=mtsArchiveExistingSheet_(),s=mtsArchiveMetaState_(),ui=SpreadsheetApp.getUi();
  if(!s||s.status!=='running'||s.bookId!==book.getId()){
    ui.alert('Нет запущенного дозаполнения для этой таблицы.');return {stopped:false};
  }
  // Request cancellation without waiting for the long-running worker's lock.
  mtsArchiveMetaProps_().setProperty(MTS_ARCHIVE_META_JOB.cancel,s.id);
  const result=mtsArchiveMetadataTick();
  ui.alert(result?.status==='stopped'?'Дозаполнение остановлено.':
    'Остановка запрошена. Текущий запрос закончится; новые пакеты не будут запускаться.');
  return result;
}
