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
function mtsMonitorCollect_(book){
  const checked=mtsMonitorTime_(),rows=[],
    push=(type,stage,source,ref,title,status,details,action,account)=>{
      rows.push([type,stage,source,ref,title,status,
        mtsMonitorSafe_(details,320),action,checked,
        mtsMonitorSafe_(account,150)]);
    };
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
      if(state){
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
  // The access plan is the source of truth; do not write directly to this view.
  if(typeof mtsRecAccessMonitorRows_==='function'){
    try{
      for(const item of mtsRecAccessMonitorRows_(book)){
        push('Проблема','Права записей','МТС Доступ к записям',
          item.ref,item.title,item.status,item.detail,item.action,item.account);
        if(item.at)rows[rows.length-1][8]=item.at;
      }
    }catch(e){
      push('Проблема','Права записей','МТС Доступ к записям','—','План доступа',
        'Не удалось прочитать план',e&&e.message||e,
        'Записи → Права онлайн-записей → Открыть план и статус');
    }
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
function mtsMonitorRefresh_(){
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(1000))return {skipped:true,reason:'Лист занят другим процессом'};
  try{return mtsMonitorRefreshUnlocked_(SpreadsheetApp.getActiveSpreadsheet());}
  finally{lock.releaseLock();}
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
      'Мониторинг временно занят другим процессом. Повторите открытие.');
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
