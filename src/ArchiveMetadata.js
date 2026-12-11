/** Archive layout and bounded metadata recovery for archive and main journal. */
/** Archive-specific fields follow the common recording schema. */
function mtsArchiveVisible_(){
  return MTS_REC_LAYOUT.visible.concat(['Исходный владелец','Владелец по API','Тип встречи','ID мероприятия']);
}
function mtsArchiveTotalDuration_(seconds){
  const n=Math.floor(Math.max(0,Number(seconds)||0)/60);
  return Math.floor(n/1440)+' суток '+Math.floor(n%1440/60)+' часов '+n%60+' минут';
}
function mtsArchiveLayout_(sh){
  if(sh.getName()!==MTS_ARCHIVE_REC.sheet)throw Error('Это не архивный лист.');
  mtsArchiveEnsureMoscow_(sh);
  mtsRecLayoutArrange_(sh);
  const c=mtsRecColumns_(sh),n=sh.getLastRow()-1;
  // Common columns have identical order; archive-only fields remain at right.
  for(const name of ['Исходный владелец','Владелец по API','Тип встречи','ID мероприятия']){
    const col=c[mtsRoomsNormalize_(name)];
    if(col){sh.showColumns(col);sh.setColumnWidth(col,name==='Тип встречи'?145:190);}
  }
  for(const name of ['MP4 ссылка','Комментарий']){
    const col=c[mtsRoomsNormalize_(name)];if(col)sh.showColumns(col);
  }
  for(const name of ['ID исходного аккаунта','ID владельца по API','Источник сведений о владельце','Есть в МТС Записи','Дата поиска']){
    const col=c[mtsRoomsNormalize_(name)];if(col)sh.hideColumns(col);
  }
  if(n>0){
    sh.getRange(2,c[mtsRoomsNormalize_('Длительность записи')],n,1).setNumberFormat('@');
    sh.getRange(2,c[mtsRoomsNormalize_('Конвертация: начало UTC')],n,1).setNumberFormat('@');
    sh.getRange(2,c[mtsRoomsNormalize_('Конвертация: завершение UTC')],n,1).setNumberFormat('@');
  }
  mtsRecTimingMoscowBackfill_(sh);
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
  const lock=typeof mtsTrackedScriptLock_==='function'?mtsTrackedScriptLock_("Настройка вида архива"):LockService.getScriptLock();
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
/** Persistent metadata job (one archive or main journal pass at a time). The recurring trigger is also a watchdog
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
/** Invalid row identity is a warning, not a sheet-wide failure.
 * Do not choose an arbitrary winner for a duplicate ID. */
function mtsArchiveRowIdentityIssues_(ids){
  const counts=new Map();
  for(const id of ids)counts.set(id,(counts.get(id)||0)+1);
  return ids.map(id=>!id?'Пустой ID записи':
    !/^[1-9]\d*$/.test(id)?'Некорректный ID записи':
    counts.get(id)>1?'Повторяющийся ID записи '+id:'');
}
function mtsArchiveRowWarnings_(rows){
  const bad=rows.filter(row=>row.issue);
  return {count:bad.length,examples:bad.slice(0,15).map(row=>'Строка '+row.row+': '+row.issue)};
}
function mtsArchiveWarningText_(warnings){
  return warnings&&warnings.count?'\nПредупреждения: пропущено строк '+warnings.count+
    '\n'+warnings.examples.join('\n')+(warnings.count>warnings.examples.length?'\n… остальные проблемные строки не обработаны.':''):'';
}
function mtsArchiveMetaSnapshot_(sh,last){
  const actual=sh.getLastRow();
  if(last!=null&&actual<last)throw Error('Исходные строки удалены. Запустите сверку заново.');
  const n=(last==null?actual:last)-1,cols=mtsRecColumns_(sh);
  const col=cols[mtsRoomsNormalize_('ID записи')],sid=cols[mtsRoomsNormalize_('ID сессии')];
  if(!col||!sid)throw Error('Нет ID записи или сессии.');
  const ids=n>0?sh.getRange(2,col,n,1).getDisplayValues().map(r=>String(r[0]).trim()):[];
  const sessions=n>0?sh.getRange(2,sid,n,1).getDisplayValues().map(r=>String(r[0]).trim()):[];
  // Hash all original positions, including bad rows: edits/reordering
  // during a running job still invalidate the approved snapshot.
  const allIds=actual>n+1?sh.getRange(2,col,actual-1,1).getDisplayValues().map(r=>String(r[0]).trim()):ids;
  const issues=mtsArchiveRowIdentityIssues_(allIds).slice(0,ids.length);
  const hash=Utilities.base64EncodeWebSafe(Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,JSON.stringify([ids,sessions])));
  return {ids,sessions,issues,hash,last:n+1};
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
/** Always verify the original online-file ID, including any returned
 * session binding. Neither cached seconds nor legacy display are evidence. */
function mtsRecRepairDurationRow_(c){
  const id=c.get('ID записи'),sid=c.get('ID сессии');
  if(!/^[1-9]\d*$/.test(id)||!/^[1-9]\d*$/.test(sid))
    throw Error('Нет подтверждённых ID записи и сессии.');
  const fields=mtsRoomsApi_('get','fileSystem/file/'+encodeURIComponent(id));
  if(String(fields?.id||'')!==id||
     (fields.eventSession?.id!=null&&String(fields.eventSession.id)!==sid))
    throw Error('API не подтвердил идентификатор исходного файла.');
  const seconds=Number(mtsRecSourceFields_(fields)['Длительность записи, с']);
  if(!Number.isFinite(seconds)||seconds<=0)
    throw Error('API не вернул подтверждённую длительность записи.');
  if(c.get('ID записи')!==id||c.get('ID сессии')!==sid)
    throw Error('Строка изменилась во время запроса к МТС.');
  const display=mtsRecDurationDisplay_(seconds);
  const changed=Number(c.get('Длительность записи, с'))!==seconds||
    c.get('Длительность записи')!==display;
  // Context mirrors duration display from the raw numeric value.
  if(changed)c.set('Длительность записи, с',seconds);
  return changed?1:0;
}
function mtsRecDurationTarget_(book){
  const sh=book.getSheetByName(MTS_REC.sheetName);
  if(!sh)throw Error('Нет листа «МТС Записи».');
  const required=['ID записи','ID сессии','Длительность записи, с','Длительность записи'];
  const headers=sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0].map(mtsRoomsNormalize_);
  for(const name of required)
    if(headers.filter(x=>x===mtsRoomsNormalize_(name)).length!==1)
      throw Error('Лист «МТС Записи»: отсутствует или повторяется столбец «'+name+'».');
  return sh;
}
function mtsRecDurationExistingSheet_(){
  const book=SpreadsheetApp.getActiveSpreadsheet();
  return {book,sh:mtsRecDurationTarget_(book)};
}
function mtsArchiveMetaTarget_(mode){
  return mode==='duration'?mtsRecDurationExistingSheet_():mtsArchiveExistingSheet_();
}
function mtsArchiveMetaSummaryFor_(sh,mode,last){
  if(mode!=='duration')return mtsArchiveMetadataSummary_(sh);
  const n=Math.max(0,last-1),cols=mtsRecColumns_(sh);
  const raw=n?sh.getRange(2,cols[mtsRoomsNormalize_('Длительность записи, с')],n,1).getValues():[];
  const shown=n?sh.getRange(2,cols[mtsRoomsNormalize_('Длительность записи')],n,1).getDisplayValues():[];
  let mismatch=0,missing=0;
  raw.forEach((v,i)=>{
    const expected=mtsRecDurationDisplay_(v[0]);
    if(!expected)missing++;
    else if(expected!==shown[i][0])mismatch++;
  });
  return {total:n,missingDuration:missing,mismatch};
}
function mtsArchiveMetaFormat_(sh,mode){
  const c=mtsRecColumns_(sh),n=sh.getLastRow()-1;
  if(n>0){
    sh.getRange(2,c[mtsRoomsNormalize_('Длительность записи')],n,1).setNumberFormat('@');
    if(mode!=='duration')sh.getRange(2,c[mtsRoomsNormalize_('Размер исходной записи, МБ')],n,1).setNumberFormat('0.00');
  }
}
function mtsArchiveMetadataTick(e){
  const uid=String(e&&e.triggerUid||''),lock=typeof mtsTrackedScriptLock_==='function'?mtsTrackedScriptLock_("Метаданные архива / триггер"):LockService.getScriptLock();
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
    const began=Date.now(),book=SpreadsheetApp.openById(s.bookId);
    const mode=s.mode||'archive',sh=mode==='duration'?mtsRecDurationTarget_(book):mtsArchiveSheet_(book,false);
    if(!sh||String(sh.getSheetId())!==s.sheetId)
      throw Error('Исходный лист отсутствует или заменён.');
    const snapshot=mtsArchiveMetaSnapshot_(sh,mode==='duration'?s.last:undefined);
    if(snapshot.hash!==s.hash||snapshot.last!==s.last)
      throw Error('Состав или порядок записей изменился. Запустите дозаполнение заново.');
    s.warnings=mtsArchiveRowWarnings_(snapshot.issues.map((issue,i)=>({row:i+2,issue})));
    s.batches++;
    while(s.next<=s.last&&Date.now()-began<MTS_ARCHIVE_META_JOB.runMs){
      if(mtsArchiveMetaCancelled_(s))return mtsArchiveMetaFinish_(s,'stopped','Остановлено пользователем.');
      const c=mtsRecContext_(sh,s.next),i=s.next-2;
      if(c.get('ID записи')!==snapshot.ids[i]||c.get('ID сессии')!==snapshot.sessions[i])
        throw Error('Строка изменилась во время обработки. Запустите дозаполнение заново.');
      if(snapshot.issues[i]){
        s.rateRetries=0;s.next++;mtsArchiveMetaSave_(s);continue;
      }
      if(mode==='duration'||!(Number(c.get('Длительность записи, с'))>0&&Number(c.get('Размер исходной записи, байт'))>0)){
        s.checked++;
        try{
          s.filled+=mode==='duration'?mtsRecRepairDurationRow_(c):mtsArchiveFillMetadataRow_(c);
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
    s.summary=mtsArchiveMetaSummaryFor_(sh,mode,s.last);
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
function mtsArchiveMetaReport_(s,summary,mode='archive'){
  const labels={running:'Выполняется автоматически',completed:'Завершено',stopped:'Остановлено',error:'Остановлено с ошибкой'};
  return (s?'Состояние: '+(labels[s.status]||s.status)+
    '\nПройдено строк: '+Math.max(0,s.next-2)+' из '+Math.max(0,s.last-1)+
    '\nЗапросов к записям: '+s.checked+'\n'+(mode==='duration'?'Исправлено строк: ':'Дозаполнено полей: ')+s.filled+
    '\nОшибок запросов: '+s.errors+'\nПакетов: '+s.batches+
    mtsArchiveWarningText_(s.warnings)+
    (s.reason?'\n'+s.reason:'')+(s.lastError&&s.reason!==s.lastError?'\nПоследняя ошибка: '+s.lastError:'')+
    (s.status==='running'?'\nСледующий пакет запускается автоматически.':'')+'\n\n':'Нет запущенного дозаполнения.\n\n')+
    (summary?(mode==='duration'?'Строк в выборке: '+summary.total+'\nБез длительности в секундах: '+summary.missingDuration+'\nНесогласованных отображений: '+summary.mismatch:mtsArchiveMetadataText_(summary)):'');
}
function mtsArchiveMetadataFromMenu(){return mtsArchiveMetaStart_('archive');}
function mtsRecDurationRepairFromMenu(){
  const ui=SpreadsheetApp.getUi();
  if(ui.alert('Сверить длительность всех записей',
    'Повторно получить длительность по ID каждой записи через GET МТС. Исправляются только секунды и ЧЧ:ММ:СС; при отсутствии подтверждения прежние данные сохраняются. Продолжить?',
    ui.ButtonSet.YES_NO)!==ui.Button.YES)return {canceled:true};
  return mtsArchiveMetaStart_('duration');
}
function mtsArchiveMetaStart_(mode){
  const {book,sh}=mtsArchiveMetaTarget_(mode),lock=typeof mtsTrackedScriptLock_==='function'?mtsTrackedScriptLock_("Метаданные архива / запуск"):LockService.getScriptLock();
  if(!lock.tryLock(1000))throw Error('Другая операция выполняется. Если дозаполнение уже запущено, оно продолжится автоматически.');
  let s,created=false;
  try{
    s=mtsArchiveMetaState_();
    if(s&&s.status==='running'){
      if(s.bookId!==book.getId()||(s.mode||'archive')!==mode)
        throw Error('Уже выполняется другая сверка метаданных. Завершите её или остановите соответствующей командой.');
    }else{
      const snapshot=mtsArchiveMetaSnapshot_(sh);
      mtsArchiveMetaFormat_(sh,mode);
      if(snapshot.last<2){
        s={mode,status:'completed',next:2,last:1,checked:0,filled:0,errors:0,batches:0,
          summary:mtsArchiveMetaSummaryFor_(sh,mode,1),reason:'На листе нет записей.'};
      }else{
        const t=ScriptApp.newTrigger(MTS_ARCHIVE_META_JOB.handler).timeBased().everyMinutes(5).create();
        try{
          s={mode,id:Utilities.getUuid(),bookId:book.getId(),sheetId:String(sh.getSheetId()),hash:snapshot.hash,
            next:2,last:snapshot.last,status:'running',triggerUid:String(t.getUniqueId()),
            checked:0,filled:0,errors:0,batches:0,rateRetries:0,summary:mtsArchiveMetaSummaryFor_(sh,mode,snapshot.last)};
          mtsArchiveMetaSave_(s);created=true;
        }catch(e){ScriptApp.deleteTrigger(t);throw e;}
      }
    }
  }finally{lock.releaseLock();}
  // Run the first slice immediately. Later slices have no UI dependency.
  if(created)s=mtsArchiveMetadataTick()||s;
  if(s.busy)s=mtsArchiveMetaState_();
  book.setActiveSheet(sh);
  SpreadsheetApp.getUi().alert(mtsArchiveMetaReport_(s,s?.summary,mode));
  return s;
}
function mtsArchiveMetadataStatusFromMenu(){return mtsArchiveMetaStatus_('archive');}
function mtsRecDurationRepairStatusFromMenu(){return mtsArchiveMetaStatus_('duration');}
function mtsArchiveMetaStatus_(mode){
  const {book,sh}=mtsArchiveMetaTarget_(mode),state=mtsArchiveMetaState_();
  const s=state&&state.bookId===book.getId()&&(state.mode||'archive')===mode?state:null;
  const summary=mtsArchiveMetaSummaryFor_(sh,mode,sh.getLastRow());
  SpreadsheetApp.getUi().alert(mtsArchiveMetaReport_(s,summary,mode));
  return {state:s,summary};
}
function mtsArchiveMetadataStopFromMenu(){return mtsArchiveMetaStop_('archive');}
function mtsRecDurationRepairStopFromMenu(){return mtsArchiveMetaStop_('duration');}
function mtsArchiveMetaStop_(mode){
  const {book}=mtsArchiveMetaTarget_(mode),s=mtsArchiveMetaState_(),ui=SpreadsheetApp.getUi();
  if(!s||s.status!=='running'||s.bookId!==book.getId()||(s.mode||'archive')!==mode){
    ui.alert('Нет запущенного дозаполнения для этой таблицы.');return {stopped:false};
  }
  // Request cancellation without waiting for the long-running worker's lock.
  mtsArchiveMetaProps_().setProperty(MTS_ARCHIVE_META_JOB.cancel,s.id);
  const result=mtsArchiveMetadataTick();
  ui.alert(result?.status==='stopped'?'Дозаполнение остановлено.':
    'Остановка запрошена. Текущий запрос закончится; новые пакеты не будут запускаться.');
  return result;
}
