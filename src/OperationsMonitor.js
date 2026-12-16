/**
 * Current operations and unresolved errors, without moving or modifying
 * original meeting/record/partner rows. A disposable, derived "МТС Контроль"
 * view. The existing recording poll maintains it; partner API reconciliation
 * is read-only and performed once per Moscow calendar day.
 */
const MTS_MONITOR=Object.freeze({
  sheet:'МТС Контроль',
  partnerKey:'MTS_MONITOR_PARTNER_V1',
  dailyKey:'MTS_MONITOR_PARTNER_DAY_V1',
  zone:'Europe/Moscow',
  // Appended: the existing nine monitoring columns keep their positions.
  header:['Тип','Этап','Источник','Строка / ID','Объект',
    'Состояние','Подробности','Что делать','Проверено (МСК)','Аккаунт'],
  maxConflicts:24,maxWarnings:12,
  maxPropertyLength:8500
});
function mtsMonitorProps_(){return PropertiesService.getScriptProperties();}
function mtsMonitorTime_(){
  return Utilities.formatDate(new Date(),MTS_MONITOR.zone,'dd.MM.yyyy HH:mm:ss');
}
function mtsMonitorDay_(){
  return Utilities.formatDate(new Date(),MTS_MONITOR.zone,'yyyy-MM-dd');
}
function mtsMonitorSafe_(raw,max){
  const clean=String(raw==null?'':raw)
    .replace(/https?:\/\/\S+/gi,'[адрес скрыт]')
    .replace(/(?:token|authorization|secret|password|oauth)\s*[:=]\s*\S+/gi,'[секрет скрыт]')
    .replace(/bearer\s+\S+/gi,'Bearer [скрыто]')
    .replace(/[\r\n\t]+/g,' ').replace(/\s+/g,' ').trim();
  return clean.slice(0,max||210);
}
function mtsMonitorPartnerSnapshot_(report,error){
  // Routine empty optional fields are not actionable monitoring errors.
  const actionable=((report&&report.warnings)||[]).filter(s=>
    !/поле «[^»]+» пусто; сохранено старое значение/i.test(String(s)));
  const snapshot={
    at:new Date().toISOString(),
    checkedAt:mtsMonitorTime_(),
    status:error?'error':'checked',
    checked:Number(report&&report.scanned)||0,
    total:Number(report&&report.total)||0,
    error:error?mtsMonitorSafe_(error,180):'',
    conflictCount:Array.isArray(report&&report.conflicts)?report.conflicts.length:0,
    warningCount:actionable.length,
    conflicts:((report&&report.conflicts)||[]).slice(0,MTS_MONITOR.maxConflicts)
      .map(s=>mtsMonitorSafe_(s,190)),
    warnings:actionable.slice(0,MTS_MONITOR.maxWarnings)
      .map(s=>mtsMonitorSafe_(s,190))
  };
  // Apps Script ScriptProperties limits a value to 9 KB.
  let data=JSON.stringify(snapshot);
  while(data.length>MTS_MONITOR.maxPropertyLength&&snapshot.warnings.length){
    snapshot.warnings.pop();data=JSON.stringify(snapshot);
  }
  while(data.length>MTS_MONITOR.maxPropertyLength&&snapshot.conflicts.length){
    snapshot.conflicts.pop();data=JSON.stringify(snapshot);
  }
  if(data.length>MTS_MONITOR.maxPropertyLength)
    throw Error('Не удалось сохранить сводку сверки партнёров.');
  mtsMonitorProps_().setProperty(MTS_MONITOR.partnerKey,data);
  return snapshot;
}
function mtsMonitorPartnerRead_(){
  const raw=mtsMonitorProps_().getProperty(MTS_MONITOR.partnerKey);
  if(!raw)return null;
  try{
    const s=JSON.parse(raw);
    if(!s||!s.at||!Array.isArray(s.conflicts)||!Array.isArray(s.warnings))
      throw Error('Состояние неизвестно');
    return s;
  }catch(_){return {status:'error',checkedAt:'',error:'Повреждён снимок сверки партнёров.',
    conflicts:[],warnings:[],conflictCount:0,warningCount:0};}
}
function mtsMonitorClassifyConversion_(status){
  const s=String(status||'').trim().toLowerCase();
  if(['canceled','cancelled','failed','error'].includes(s)||
     /^ошибка|^запрос отправлен/i.test(s))
    return 'Проблема';
  if(['waiting','processing','конвертация уже выполняется',
    'найдена, не конвертирована','повтор конвертации','ожидает лимита мтс','ожидает api мтс'].includes(s))
    return 'В работе';
  return '';
}
function mtsMonitorClassifyYandex_(status){
  const s=String(status||'').trim().toLowerCase();
  if(/^ошибка|^запрос отправлен/i.test(s)||['failed','error'].includes(s))
    return 'Проблема';
  if(['в процессе','ожидание','ожидает загрузки'].includes(s))
    return 'В работе';
  return '';
}
/** Diagnostic metadata only. LockService remains the authority; the marker
 * never grants, expires or releases somebody else's lock. A stale marker is
 * labelled as last recorded, not asserted to be an active execution. */
function mtsTrackedScriptLock_(operation){
  const lock=LockService.getScriptLock(),key='MTS_TRACKED_SCRIPT_LOCK_V1';
  let token='';
  return {
    tryLock(ms){
      if(!lock.tryLock(ms))return false;
      try{
        token=Utilities.getUuid();
        mtsMonitorProps_().setProperty(key,JSON.stringify({token,operation,startedAt:Date.now()}));
      }catch(_){}
      return true;
    },
    releaseLock(){
      try{
        const p=mtsMonitorProps_(),raw=p.getProperty(key);
        if(token&&raw&&JSON.parse(raw).token===token)p.deleteProperty(key);
      }catch(_){}
      finally{lock.releaseLock();}
    }
  };
}
function mtsTrackedLockMessage_(){
  let s=null;
  try{s=JSON.parse(mtsMonitorProps_().getProperty('MTS_TRACKED_SCRIPT_LOCK_V1')||'null');}catch(_){}
  const age=s?Date.now()-Number(s.startedAt):NaN;
  if(s&&s.operation&&Number.isFinite(age)&&age>=0&&age<6*60000)
    return 'Общая блокировка Apps Script занята. Последняя зарегистрированная операция: '+s.operation+
      '; начало '+Utilities.formatDate(new Date(s.startedAt),MTS_MONITOR.zone,'dd.MM.yyyy HH:mm:ss')+
      '; прошло '+Math.floor(age/1000)+' с. Запрос не выполнен; повторите после освобождения.';
  return 'Общая блокировка Apps Script занята. Выполняется операция без зарегистрированного имени. Точный процесс доступен в Apps Script → Выполнения. Обновление не выполнено.';
}
/** Read only a fresh, successful organization snapshot. Absence is evidence
 * for reconciliation, NOT evidence of cancellation or completion. */
function mtsMonitorQueueSnapshot_(book){
  try{
    if(typeof mtsOrgQueueState_!=='function')return null;
    const s=mtsOrgQueueState_(),sh=book.getSheetByName('МТС Очередь конвертаций');
    const age=s?Date.now()-Date.parse(s.updatedAt):NaN;
    if(!s||s.bookId!==book.getId()||!sh||String(sh.getSheetId())!==s.sheetId||
       !Number.isFinite(age)||age<0||age>12*60000||sh.getLastRow()<6||
       sh.getRange(4,2).getDisplayValue()!=='Актуально на время снимка')return null;
    const h=sh.getRange(6,1,1,19).getDisplayValues()[0],at=k=>h.indexOf(k);
    const id=at('ID конвертации'),rid=at('ID записи'),sid=at('ID сессии');
    if([id,rid,sid].some(i=>i<0))return null;
    const data=sh.getLastRow()>6?sh.getRange(7,1,sh.getLastRow()-6,19).getDisplayValues():[];
    const ids=new Map();
    for(const row of data)if(row[id])ids.set(String(row[id]),{rid:String(row[rid]),sid:String(row[sid])});
    return ids;
  }catch(_){return null;}
}
function mtsMonitorQueueMismatch_(snapshot,status,id,rid,sid){
  if(!snapshot||!['waiting','processing','конвертация уже выполняется'].includes(String(status||'').toLowerCase()))return '';
  if(!/^\d+$/.test(String(id||'')))return 'Нет подтверждённого ID конвертации.';
  const item=snapshot.get(String(id));
  if(!item)return 'ID '+id+' отсутствует в свежем снимке очереди МТС. Нужен адресный GET; новый POST не разрешён.';
  if(item.rid!==String(rid)||item.sid!==String(sid))return 'ID '+id+' в очереди МТС относится к другой записи или сессии.';
  return '';
}
/** Secondary registries already have their own conversion workers; don't
 * pretend that the main-register recovery worker can operate on them. */
function mtsMonitorSecondary_(book,push,snapshot){
  for(const name of ['МТС Архив записей','Комиссионные записи']){
    const sh=book.getSheetByName(name);
    if(!sh||sh.getLastRow()<2)continue;
    const cols=mtsRecColumns_(sh),at=h=>(cols[mtsRoomsNormalize_(h)]||0)-1;
    if(at('Статус конвертации')<0||at('ID записи')<0){
      push('Проблема','Конвертация',name,'—',name,'Нет столбцов статусов','Реестр не прочитан полностью.','Диагностика');
      continue;
    }
    const archive=name==='МТС Архив записей',storage=archive||at('Яндекс: статус')>=0?'Яндекс':'Облако Mail';
    const rows=sh.getRange(2,1,sh.getLastRow()-1,sh.getLastColumn()).getDisplayValues();
    let pending=0;
    for(let i=0;i<rows.length;i++){
      const v=h=>String(rows[i][at(h)]||'').trim();
      const id=v('ID записи'),sid=v('ID сессии'),cv=v('ID конвертации');
      if(!id&&!v('МТС: исходная ссылка')&&!v('МТС: просмотр записи'))continue;
      const title=v('Дисциплина')||v('Название записи')||'Запись '+(id||i+2);
      const ref='строка '+(i+2)+(id?' / ID '+id:''),account=v('Аккаунт'),status=v('Статус конвертации');
      const mismatch=mtsMonitorQueueMismatch_(snapshot,status,cv,id,sid);
      let type=mtsMonitorClassifyConversion_(status);
      if(/^архив: требуется проверка/i.test(status)||v('Статус поиска записи')==='Требует проверки')type='Проблема';
      if(archive&&/^не проверена$/i.test(status))pending++;
      const check='Записи → Конвертация → Проверить конвертации — выделенные';
      if(type||mismatch)push(mismatch?'Проблема':type,'Конвертация',name,ref,title,
        mismatch?'Статус расходится с очередью':status||'Требуется проверка',
        [mismatch,v('МТС: диагностика'),v('Комментарий')].filter(Boolean).join(' — ')||'Состояние реестра',
        !archive&&/^cancell?ed$/i.test(status)?'Записи → Конвертация → Конвертировать — выделенные':check,account);
      const y=v(storage+': статус'),yType=mtsMonitorClassifyYandex_(y);
      if(yType)push(yType,'Архивирование',name,ref,title,y,v(storage+': ошибка')||'Состояние '+storage,
        storage==='Яндекс'?'Записи → Загрузка и хранение → Проверить загрузку — выделенные':'Проверить состояние Облако Mail',account);
      if((archive||v('Яндекс: запрос загрузки'))&&status.toLowerCase()==='completed'&&!y&&!v('Яндекс: ссылка'))
        push('В работе','Архивирование',name,ref,title,'MP4 готов — ожидает загрузки','','Записи → Загрузка и хранение → Загрузить — выделенные',account);
    }
    if(archive&&typeof mtsArchiveQueueState_==='function'){
      try{
        const s=mtsArchiveQueueState_();
        const unified=typeof mtsAutoDispatchRun_==='function'&&mtsDispatchSecondarySettings_(book).archive;
        if(unified&&pending)push('В работе','Конвертация',name,'—','Архивная очередь','Обрабатывается общей автоочередью','Непроверенных строк: '+pending,'МТС Приоритеты очереди');
        if(s&&s.bookId===book.getId()&&['running','error'].includes(s.status)&&(!unified||s.probe))
          push(s.status==='error'?'Проблема':'В работе','Конвертация',name,'—','Архивная очередь',
            s.status==='running'?'Очередь работает':'Очередь остановилась с ошибкой',
            [s.reason,s.lastError,'Непроверенных строк: '+pending].filter(Boolean).join(' — '),
            'Записи → Конвертация → Статус очереди архива / теста');
      }catch(e){push('Проблема','Конвертация',name,'—','Архивная очередь','Не удалось прочитать состояние',e.message||e,'Диагностика');}
    }
    if(!archive&&typeof mtsCommissionState_==='function'){
      try{
        const s=mtsCommissionState_();
        if(s&&s.bookId===book.getId()&&s.rows?.length)
          push('В работе','Конвертация',name,'—','Комиссионная очередь','Очередь работает','В очереди строк: '+s.rows.length,'Записи → Конвертация → Проверить конвертации — выделенные');
      }catch(e){push('Проблема','Конвертация',name,'—','Комиссионная очередь','Не удалось прочитать состояние',e.message||e,'Диагностика');}
    }
  }
}

function mtsMonitorCollect_(book){
  const checked=mtsMonitorTime_(),rows=[],
    push=(type,stage,source,ref,title,status,details,action,account)=>{
      rows.push([type,stage,source,ref,title,status,
        mtsMonitorSafe_(details,320),action,checked,
        mtsMonitorSafe_(account,150)]);
    };
  const queueSnapshot=mtsMonitorQueueSnapshot_(book);
  if(queueSnapshot){
    const groups=new Map();
    for(const [id,item] of queueSnapshot){
      if(!/^\d+$/.test(item.rid))continue;
      if(!groups.has(item.rid))groups.set(item.rid,[]);
      groups.get(item.rid).push(id);
    }
    for(const [rid,ids] of groups)if(ids.length>1)
      push('Проблема','Конвертация','МТС Очередь конвертаций',rid,'Критический конфликт',
        'Несколько активных конвертаций','ID: '+ids.join(', ')+'; новый POST запрещён.',
        'Не отменять автоматически. Сначала подтвердить готовый MP4 и его загрузку.');
  }
  const recordings=book.getSheetByName(MTS_REC.sheetName);
  if(recordings&&recordings.getLastRow()>1){
    const map=mtsRecColumns_(recordings),idx=name=>
      (map[mtsRoomsNormalize_(name)]||0)-1;
    const col={id:idx('ID записи'),title:idx('Дисциплина'),
      teacher:idx('Преподаватель'),account:idx('Аккаунт'),
      conv:idx('Статус конвертации'),
      yd:idx('Яндекс: статус'),ydErr:idx('Яндекс: ошибка'),
      diag:idx('МТС: диагностика'),action:idx('МТС: действие'),
      mp4:idx('MP4 ссылка'),ydLink:idx('Яндекс: ссылка')};
    if(col.conv<0||col.yd<0||col.id<0)
      throw Error('В «МТС Записи» отсутствуют необходимые столбцы статусов.');
    const count=recordings.getLastRow()-1;
    const data=recordings.getRange(2,1,count,recordings.getLastColumn())
      .getDisplayValues();
    for(let i=0;i<data.length;i++){
      const item=data[i],v=key=>col[key]<0?'':String(item[col[key]]||'').trim();
      const id=v('id'),ref='строка '+(i+2)+(id?' / ID '+id:''),
        title=v('title')||v('teacher')||'Запись '+(id||i+2);
      const status=v('conv'),y=v('yd');
      let state=mtsMonitorClassifyConversion_(status);
      const recovery=typeof mtsRecoveryMonitor_==='function'?mtsRecoveryMonitor_(book,id,status,v('diag'),item[idx('Комментарий')],item[idx('ID конвертации')],item[idx('ID сессии')]):null;
      if(recovery)state=recovery.type;
      const mismatch=mtsMonitorQueueMismatch_(queueSnapshot,status,item[idx('ID конвертации')],id,item[idx('ID сессии')]);
      if(mismatch){
        push('Проблема','Конвертация','МТС Записи',ref,title,'Статус расходится с очередью',mismatch,'Исправить — выделенные проблемы',v('account'));
      }else if(state){
        const action=state==='Проблема'?
          /cancell?ed/i.test(status)?'Конвертация → Повторить все canceled (вручную)':
          'Конвертация → Диагностировать ошибки':
          /повтор конвертации/i.test(status)?'Автоматическая повторная конвертация':
          'Автоматическая конвертация';
        push(state,'Конвертация','МТС Записи',ref,title,recovery?.status||(/повтор конвертации/i.test(status)?'Ожидает автоматического повторного запуска':status),
          recovery?.detail||(/повтор конвертации/i.test(status)?'Повтор уже разрешён. Скрипт отправит запрос при свободном лимите; вручную запускать не нужно. '+(v('diag')||''):
            (v('diag')||'Текущее состояние МТС Линк')),
          recovery?.action||(/повтор конвертации/i.test(status)?action:(v('action')||action)),
          v('account'));
      }
      const yState=mtsMonitorClassifyYandex_(y);
      if(yState)push(yState,'Архивирование','МТС Записи',ref,title,y,
        v('ydErr')||'Состояние загрузки на Яндекс Диск',
        yState==='Проблема'?'Архивирование → Проверить загрузку / повторить':
          'Автоматическая проверка Яндекс',v('account'));
      if(!state&&status.toLowerCase()==='completed'&&!y&&v('mp4')&&!v('ydLink')){
        push('В работе','Архивирование','МТС Записи',ref,title,
          'MP4 готов — ожидает загрузки','','Автоматическая загрузка на Яндекс',
        v('account'));
      }
    }
  }
  mtsMonitorSecondary_(book,push,queueSnapshot);
  // Last successful members snapshot, refreshed by account refresh/creation.
  // Never query MTS or modify the registry while merely viewing monitoring.
  if(typeof mtsAccountsNameConflicts_==='function'){
    try{
      const s=mtsAccountsNameConflicts_();
      if(s&&Array.isArray(s.items)){
        for(const x of s.items){
          push('Проблема','Аккаунты','МТС Аккаунты','Комната '+x.number,'Неоднозначное имя комнаты',
            'Совпадение имени — не блокирует email/ID',
            x.total+' аккаунта: '+x.detail,'Если нужен этот аккаунт, укажите точный email; автоматическое добавление пропускает этот номер.');
          if(s.at&&Number.isFinite(Date.parse(s.at)))rows[rows.length-1][8]=Utilities.formatDate(new Date(s.at),MTS_MONITOR.zone,'dd.MM.yyyy HH:mm:ss');
        }
        if(s.total>s.items.length)push('Проблема','Аккаунты','МТС Аккаунты','—','Другие совпадения',
          'Неоднозначные номера: '+(s.total-s.items.length),'Показаны первые '+s.items.length+' совпадений.',
          'Диагностика → Проверить API и сотрудников');
      }
    }catch(e){push('Проблема','Аккаунты','МТС Аккаунты','—','Диагностика имён',
      'Не удалось прочитать результаты сверки',e.message||e,'Настройки → Аккаунты и комнаты → Обновить аккаунты из МТС Линк');}
  }
  // The access plan is the source of truth; do not write directly to this view.
  if(typeof mtsRecAccessMonitorRows_==='function'){
    try{
      for(const item of mtsRecAccessMonitorRows_(book)){
        push(item.type||'Проблема','Права записей','МТС Доступ к записям',
          item.ref,item.title,item.status,item.detail,item.action,item.account);
        if(item.at)rows[rows.length-1][8]=item.at;
      }
    }catch(e){
      push('Проблема','Права записей','МТС Доступ к записям','—','План доступа',
        'Не удалось прочитать план',e&&e.message||e,
        'Записи → Права онлайн-записей → Открыть план и статус');
    }
  }
  if(typeof mtsPartnerOnboardJobs_==='function'){
    try{
      const names={import:'Импорт',sync:'Синхронизация',create:'Создание встреч',deliver:'Передача ссылок',update:'Обновление встреч',done:'Завершено'};
      for(const job of mtsPartnerOnboardJobs_()){
        if(job.phase==='done')continue;
        const status={pending:'Ожидает порции',running:'Выполняется',paused:'Приостановлено',error:'Ошибка обработки'}[job.status]||job.status;
        const detail=[names[job.phase],'импортировано '+(job.imported||0),'синхронизировано '+(job.synced||0),'создано '+(job.created||0),
          'ссылок проверено '+(job.verified||0),'обновлено '+(job.updated||0),job.lastError].filter(Boolean).join('; ');
        push(job.status==='error'?'Проблема':'В работе','Обработка партнёров','МТС Партнёры',job.partnerId,job.partnerName,status,detail,
          job.status==='error'||job.status==='paused'?'Партнёры → Обработать выбранного партнёра':'Автоматическое продолжение; МТС Журнал');
        if(job.updatedAt&&Number.isFinite(Date.parse(job.updatedAt)))rows[rows.length-1][8]=Utilities.formatDate(new Date(job.updatedAt),MTS_MONITOR.zone,'dd.MM.yyyy HH:mm:ss');
      }
    }catch(e){push('Проблема','Обработка партнёров','МТС Партнёры','—','Очередь партнёров','Не удалось прочитать состояние',e.message||e,'Диагностика');}
  }
  if(typeof mtsWorkloadState_==='function'&&typeof mtsWorkloadProgress_==='function'){
    try{
      const job=mtsWorkloadState_();
      if(job&&job.bookId===book.getId()){
        const p=mtsWorkloadProgress_(job);
        push(job.phase==='error'||p.stale||p.partial?'Проблема':job.phase==='done'?'Готово':'В работе',
          'Прогноз нагрузки','МТС Единый реестр записей',job.requestedDay||'—','Сбор данных и пересчёт',
          p.status,mtsWorkloadProgressText_(p)+(job.error?'; '+job.error:''),
          job.phase==='error'?'Мониторинг → Обновить прогноз нагрузки':'Открыть единый реестр записей (A2)');
        if(job.updatedAt&&Number.isFinite(Date.parse(job.updatedAt)))rows[rows.length-1][8]=Utilities.formatDate(new Date(job.updatedAt),MTS_MONITOR.zone,'dd.MM.yyyy HH:mm:ss');
      }
    }catch(e){push('Проблема','Прогноз нагрузки','МТС Единый реестр записей','—','Состояние пересчёта','Не удалось прочитать состояние',e.message||e,'Диагностика');}
  }
  const snapshot=mtsMonitorPartnerRead_();
  const auto=mtsMonitorProps_().getProperty('MTS_AUTO_ENABLED')==='true';
  let dailyTrigger=false;
  try{
    dailyTrigger=ScriptApp.getProjectTriggers().some(t=>
      t.getHandlerFunction()==='mtsMonitorDaily');
  }catch(_){/* This is reported as an unverified schedule, never assumed enabled. */}
  if(!auto||!dailyTrigger){
    push('Проблема','Автоматизация','Настройки','—','Расписание',
      'Ежедневная сверка не включена',
      auto?'Отсутствует ежедневный триггер mtsMonitorDaily.':
        'Главный переключатель автоматизации выключен.',
      'Автоматизация → Состояние расписаний / Настроить автоматизацию');
  }
  if(!snapshot){
    push('Проблема','Сверка партнёров','МТС Партнёры','—','Все партнёры',
      'Нет результатов ежедневной сверки',
      'Проверка партнёров ещё не запускалась после установки мониторинга.',
      'Диагностика → Обновить мониторинг и сверить');
  }else{
    const date=Date.parse(snapshot.at||'');
    if(snapshot.status==='error'){
      push('Проблема','Сверка партнёров','МТС Партнёры','—','Все партнёры',
        'Проверка не завершилась',snapshot.error,
        'Проверьте доступ к таблицам партнёров и повторите сверку');
    }
    if(Number.isFinite(date)&&Date.now()-date>36*3600000){
      push('Проблема','Сверка партнёров','МТС Партнёры','—','Все партнёры',
        'Данные сверки устарели','Последняя проверка: '+snapshot.checkedAt,
        'Проверить автоматизацию / запустить ручную сверку');
    }
    for(const message of snapshot.conflicts)
      push('Проблема','Сверка партнёров','Таблицы партнёров','—','Сопоставление',
        'Конфликт сопоставления',message,'Партнёры → Синхронизация → Сверить');
    for(const message of snapshot.warnings)
      push('Проблема','Сверка партнёров','Таблицы партнёров','—','Проверка данных',
        'Требует внимания',message,'Проверить исходные данные партнёра');
    const extra=Math.max(0,snapshot.conflictCount-snapshot.conflicts.length)+
      Math.max(0,snapshot.warningCount-snapshot.warnings.length);
    if(extra)push('В работе','Сверка партнёров','Таблицы партнёров','—','Дополнительные замечания',
      'Справочно: ещё '+extra+' сообщений',
      'Отчёт ограничен по объёму. Это не отдельная ошибка. Сверка всех строк только читает данные, не меняет встречи или таблицы партнёров.',
      'Партнёры → Синхронизация → Сверить — все строки (без изменений)');
  }
  if(typeof mtsBulkCreateStatus_==='function'){
    try{
      const s=mtsBulkCreateStatus_();
      if(s&&s.job.status!=='complete'){
        const blocked=s.job.status==='error'||!s.paused&&!s.scheduled;
        push(blocked?'Проблема':'В работе','Создание встреч',s.job.sheetName,s.job.id,'Ручное создание встреч',
          s.job.status==='error'?'Остановлено из-за ошибки':s.paused?'Продолжения на паузе':s.scheduled?'Автопродолжение запланировано':'Нет триггера продолжения',
          'Обработано '+s.job.cursor+' из '+s.total+'; осталось '+s.remaining+(s.job.lastError?'; '+s.job.lastError:''),
          blocked?'Встречи → Создание и привязка → повторить исходную команду':s.paused?'Автоматизация → Возобновить после паузы':'Не требуется');
      }
    }catch(e){push('Проблема','Создание встреч','Автоматизация','—','Ручное создание встреч','Не удалось прочитать состояние',e.message||e,'Проверьте журнал');}
  }
  if(typeof mtsManualConversionJobs_==='function'){
    try{
      for(const j of mtsManualConversionJobs_()){
        push(j.status==='error'?'Проблема':'В работе','Конвертация',j.sheetName,j.id,
          'Отложенный ручной запрос',j.status==='error'?'Требуется проверка':j.status==='running'?'Выполняется':'Принят — ожидает блокировки',
          'Выбрано записей: '+j.count+(j.detail?'; '+j.detail:''),
          j.status==='error'?'Проверить фактический статус МТС и журнал':'Автоматический запуск; повторять команду не нужно');
      }
    }catch(e){push('Проблема','Конвертация','Автоматизация','—','Отложенные ручные запросы',
      'Не удалось прочитать очередь',String(e.message||e),'Проверить журнал');}
  }
  let cycle=null;
  try{cycle=JSON.parse(mtsMonitorProps_().getProperty('MTS_CYCLE_STATE_V1')||'null');}catch(_){}
  if(cycle&&cycle.status==='error')
    push('Проблема','Полный цикл','Автоматизация','—','Автоматизация',
      'Ошибка цикла',cycle.lastError||'Ошибка выполнения полного цикла',
      'Автоматизация → Статус полного цикла');
  else if(cycle&&['running','pending'].includes(cycle.status))
    push('В работе','Полный цикл','Автоматизация','—','Автоматизация',
      'Цикл '+cycle.status,'Этап №'+(Number(cycle.stage)+1),
      'Автоматизация → Статус полного цикла');
  let retry=null;
  try{retry=JSON.parse(mtsMonitorProps_().getProperty('MTS_REC_RETRY_CANCELED_ALL_V1')||'null');}catch(_){}
  if(retry&&retry.stats)
    push('В работе','Повтор canceled','МТС Записи','—','Массовый повтор',
      'Очередь активна','Новых запросов: '+(retry.stats.started||0)+
        '; проверено: '+(retry.stats.checked||0)+
        '; следующая строка: '+(retry.next||2),
      'Конвертация → Остановить очередь / повторить все canceled');
  // Never show successful/completed entries. Problems appear before active jobs.
  rows.sort((a,b)=>{
    const pa=a[0]==='Проблема'?0:1,pb=b[0]==='Проблема'?0:1;
    return pa-pb||a[1].localeCompare(b[1],'ru')||a[3].localeCompare(b[3],'ru');
  });
  return {rows,checked,partnerChecked:snapshot?snapshot.checkedAt:'нет',
    problems:rows.filter(x=>x[0]==='Проблема').length,
    active:rows.filter(x=>x[0]==='В работе').length};
}
function mtsMonitorSheet_(book){
  let sh=book.getSheetByName(MTS_MONITOR.sheet);
  if(!sh){
    sh=book.insertSheet(MTS_MONITOR.sheet);
    sh.setFrozenRows(4);
    sh.getRange(4,1,1,MTS_MONITOR.header.length)
      .setValues([MTS_MONITOR.header]).setFontWeight('bold');
    sh.getRange(1,1).setValue('МТС Линк — текущие операции и проблемы')
      .setFontWeight('bold').setFontSize(14);
    sh.getRange(3,1).setValue('Это представление создаётся автоматически. Исходные строки не перемещаются.');
  }else{
    // The first nine positions are stable in every deployed monitoring sheet.
    // Add the tenth account field in-place rather than clearing/recreating
    // the entire tab, which would lose existing filters and formatting.
    const historical=MTS_MONITOR.header.slice(0,-1);
    const actual=sh.getRange(4,1,1,historical.length).getDisplayValues()[0];
    if(actual.some((text,i)=>text!==historical[i]))
      throw Error('Лист «'+MTS_MONITOR.sheet+
        '» уже существует с другими заголовками. Ничего не перезаписано.');
    const accountCol=MTS_MONITOR.header.length;
    if(typeof sh.getMaxColumns==='function'&&
       typeof sh.insertColumnsAfter==='function'&&
       sh.getMaxColumns()<accountCol){
      const current=sh.getMaxColumns();
      sh.insertColumnsAfter(current,accountCol-current);
    }
    const current=String(sh.getRange(4,accountCol).getDisplayValues()[0][0]||'').trim();
    if(current&&current!=='Аккаунт')
      throw Error('Столбец J листа «'+MTS_MONITOR.sheet+
        '» занят другими данными. Ничего не перезаписано.');
    if(!current){
      // Protect user-added data in an otherwise unlabeled tenth column.
      const n=Math.max(4,sh.getLastRow());
      const values=sh.getRange(1,accountCol,n,1).getDisplayValues();
      if(values.some(r=>String(r[0]||'').trim()))
        throw Error('Столбец J листа «'+MTS_MONITOR.sheet+
          '» содержит данные без заголовка. Ничего не перезаписано.');
      sh.getRange(4,accountCol).setValue('Аккаунт').setFontWeight('bold');
    }
  }
  return sh;
}
/**
 * Caller must hold ScriptLock. Shared by the scheduled monitor and by a
 * confirmed exception decision; never acquire a nested ScriptLock.
 */
function mtsMonitorRefreshUnlocked_(book){
  book=book||SpreadsheetApp.getActiveSpreadsheet();
  const raw=mtsMonitorCollect_(book);
  if(typeof mtsExceptionReconcile_==='function')
    mtsExceptionReconcile_(book,raw.rows);
  const summary=typeof mtsExceptionFilter_==='function'
    ?mtsExceptionFilter_(book,raw):raw;
  const sh=mtsMonitorSheet_(book);
  const old=Math.max(0,sh.getLastRow()-4),total=Math.max(old,summary.rows.length);
  const rows=summary.rows.concat(
    Array.from({length:total-summary.rows.length},
      ()=>Array(MTS_MONITOR.header.length).fill('')));
  if(rows.length){
    const need=4+rows.length;
    if(sh.getMaxRows()<need)sh.insertRowsAfter(sh.getMaxRows(),need-sh.getMaxRows());
    sh.getRange(5,1,rows.length,MTS_MONITOR.header.length).setValues(rows);
  }
  sh.getRange(2,1,1,4).setValues([[
    'Ошибок: '+summary.problems,'В работе: '+summary.active,
    'Обновлено: '+summary.checked,
    'Партнёры сверены: '+summary.partnerChecked
  ]]);
  return {...summary,sheet:sh};
}
function mtsMonitorRefresh_(syncTiming=false){
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(1000))return {skipped:true,reason:'Лист занят другим процессом'};
  try{
    const book=SpreadsheetApp.getActiveSpreadsheet();
    // Only the existing ten-minute recording poll requests the local timing
    // synchronization, after its conversion work. No extra API calls here.
    if(syncTiming&&typeof mtsProcTimingSyncPending_==='function'){
      try{mtsProcTimingSyncPending_(book);}
      catch(e){Logger.log('Хронометраж: '+mtsMonitorSafe_(e&&e.message||e,160));}
    }
    return mtsMonitorRefreshUnlocked_(book);
  }finally{lock.releaseLock();}
}
/** One independent daily READ-ONLY partner check, including weekends.
 * Runs via dedicated daily trigger; avoids long partner reads inside MP4 polling.
 */
function mtsMonitorScheduled_(){
  const props=mtsMonitorProps_();
  if(props.getProperty('MTS_AUTO_ENABLED')!=='true')
    return {skipped:true,reason:'Автоматизация отключена'};
  const day=mtsMonitorDay_();
  let due=false;
  const lock=LockService.getScriptLock();
  if(lock.tryLock(1000)){
    try{
      if(props.getProperty(MTS_MONITOR.dailyKey)!==day){
        props.setProperty(MTS_MONITOR.dailyKey,day);
        due=true;
      }
    }finally{lock.releaseLock();}
  }
  if(due){
    try{
      const report=mtsPartnerRun_({scope:'all',dryRun:true});
      mtsMonitorPartnerSnapshot_(report);
    }catch(e){
      mtsMonitorPartnerSnapshot_(null,e&&e.message||e);
      Logger.log('Мониторинг: сверка партнёров не завершена: '+
        mtsMonitorSafe_(e&&e.message||e,160));
    }
  }
  return mtsMonitorRefresh_();
}
function mtsMonitorDaily(){return mtsMonitorScheduled_();}
function mtsMonitorOpenFromMenu(){
  try{
    const result=mtsMonitorRefresh_();
    const book=SpreadsheetApp.getActiveSpreadsheet();
    const sheet=book.getSheetByName(MTS_MONITOR.sheet);
    if(sheet)SpreadsheetApp.setActiveSheet(sheet);
    if(result.skipped)SpreadsheetApp.getUi().alert(
      mtsTrackedLockMessage_());
    return result;
  }catch(e){mtsRoomsError_(e);}
}
function mtsMonitorCheckNowFromMenu(){
  try{
    // A manual read-only scan can refresh partner findings on demand.
    const report=mtsPartnerRun_({scope:'all',dryRun:true});
    mtsMonitorPartnerSnapshot_(report);
    const summary=mtsMonitorRefresh_();
    if(!summary.skipped)SpreadsheetApp.setActiveSheet(summary.sheet);
    SpreadsheetApp.getUi().alert(
      'Мониторинг: проблем '+(summary.problems||0)+
      ', активных операций '+(summary.active||0)+
      '. Сверка партнёров выполнена без изменения исходных таблиц.');
    return summary;
  }catch(e){
    try{
      mtsMonitorPartnerSnapshot_(null,e&&e.message||e);
      mtsMonitorRefresh_();
    }catch(_){}
    mtsRoomsError_(e);
  }
}
