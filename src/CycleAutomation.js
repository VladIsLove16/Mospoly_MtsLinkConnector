/**
 * One-button, resumable full cycle.
 *
 * Independent operations retain their own locks/cursors. This coordinator
 * never holds the Apps Script lock while calling them (no nested deadlocks).
 * Scheduled runs are OFF unless explicitly enabled after the pilot.
 */
const MTS_CYCLE=Object.freeze({
  sheet:'МТС Журнал',
  stateKey:'MTS_CYCLE_STATE_V1',
  leaseKey:'MTS_CYCLE_LEASE_V1',
  pauseKey:'MTS_CYCLE_PAUSED',
  scheduleKey:'MTS_CYCLE_SCHEDULE_ENABLED',
  stages:['partners','create','update','recordings'],
  maxMs:210000,
  delayMs:120000
});

function mtsCycleProps_(){return PropertiesService.getScriptProperties();}
function mtsCycleReadState_(){
  const saved=mtsCycleProps_().getProperty(MTS_CYCLE.stateKey);
  if(!saved)return null;
  let state;
  try{state=JSON.parse(saved);}catch(_){throw Error('Повреждён курсор цикла. Сначала проверьте MTS_CYCLE_STATE_V1.');}
  if(!state||!Number.isInteger(state.stage)||state.stage<0||state.stage>MTS_CYCLE.stages.length||
    !state.id||!['manual','scheduled'].includes(state.mode))
    throw Error('Некорректный курсор цикла. Автоматический сброс запрещён.');
  return state;
}
function mtsCycleSave_(state){mtsCycleProps_().setProperty(MTS_CYCLE.stateKey,JSON.stringify(state));}

/** A short-lived lease guards two simultaneous one-click runs. */
function mtsCycleAcquire_(){
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(10000))throw Error('Другой запуск МТС Линк уже выполняется.');
  try{
    const p=mtsCycleProps_();
    let previous=null;
    try{previous=JSON.parse(p.getProperty(MTS_CYCLE.leaseKey)||'null');}catch(_){}
    if(previous&&Number(previous.until)>Date.now())
      throw Error('Полный цикл уже выполняется. Проверьте журнал.');
    const lease={id:Utilities.getUuid(),until:Date.now()+6*60000};
    p.setProperty(MTS_CYCLE.leaseKey,JSON.stringify(lease));
    return lease;
  }finally{lock.releaseLock();}
}
function mtsCycleRelease_(lease){
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(10000))return;
  try{
    const p=mtsCycleProps_();
    let current=null;
    try{current=JSON.parse(p.getProperty(MTS_CYCLE.leaseKey)||'null');}catch(_){}
    if(current&&current.id===lease.id)p.deleteProperty(MTS_CYCLE.leaseKey);
  }finally{lock.releaseLock();}
}

/**
 * Shared, private audit in the EXISTING "МТС Журнал".
 * The first five historic columns are never renamed or moved. New filterable
 * columns are appended, not overlaid on any user-created columns.
 * Audit failures never repeat or abort a committed MTS/Yandex API operation.
 */
const MTS_AUDIT_EXTRA=['Дата','Тип операции','ID записи','Аккаунт','Источник'];
var MTS_AUDIT_RUN_ID='';
function mtsAuditRun_(runId){
  const previous=MTS_AUDIT_RUN_ID;
  MTS_AUDIT_RUN_ID=String(runId||'');
  return previous;
}
function mtsAuditDate_(at){
  const iso=typeof Utilities!=='undefined'&&typeof Utilities.formatDate==='function'
    ?Utilities.formatDate(at,'Europe/Moscow','yyyy-MM-dd')
    :at.toISOString().slice(0,10);
  // Store an actual date value, not a string, so Sheets date-condition filters
  // ("is before", "is after", "is between") work as expected.
  return typeof Utilities!=='undefined'&&typeof Utilities.parseDate==='function'
    ?Utilities.parseDate(iso,'Europe/Moscow','yyyy-MM-dd')
    :new Date(iso+'T00:00:00Z');
}
function mtsAuditPrepare_(book){
  let sh=book.getSheetByName(MTS_CYCLE.sheet);
  const base=['Время','ID запуска','Этап','Результат','Сообщение'];
  if(!sh){
    sh=book.insertSheet(MTS_CYCLE.sheet);
    sh.getRange(1,1,1,base.length+MTS_AUDIT_EXTRA.length)
      .setValues([base.concat(MTS_AUDIT_EXTRA)]);
    sh.setFrozenRows(1);
  }else{
    const actual=sh.getRange(1,1,1,base.length).getDisplayValues()[0];
    if(base.some((h,i)=>actual[i]!==h))
      throw Error('Неподходящие заголовки на листе «'+MTS_CYCLE.sheet+'».');
  }
  // Some existing tests provide a five-column mock. Real Sheets always
  // implement getLastColumn; retaining the old layout is safe for that mock.
  if(typeof sh.getLastColumn!=='function')return {sh,cols:null,width:5};
  const width=Math.max(5,sh.getLastColumn());
  const headings=sh.getRange(1,1,1,width).getDisplayValues()[0];
  const byName=new Map();
  headings.forEach((name,i)=>{if(name&&!byName.has(name))byName.set(name,i+1);});
  let next=width;
  for(const name of MTS_AUDIT_EXTRA){
    if(byName.has(name))continue;
    const col=++next;
    if(typeof sh.getMaxColumns==='function'&&typeof sh.insertColumnsAfter==='function'){
      const current=sh.getMaxColumns();
      if(current<col)sh.insertColumnsAfter(current,col-current);
    }
    sh.getRange(1,col).setValue(name);
    if(name==='Дата'&&typeof sh.getMaxRows==='function'&&sh.getMaxRows()>1){
      const dates=sh.getRange(2,col,sh.getMaxRows()-1,1);
      if(typeof dates.setNumberFormat==='function')
        dates.setNumberFormat('yyyy-mm-dd');
    }
    byName.set(name,col);
  }
  const finalWidth=Math.max(width,next);
  // Install an ordinary filter covering all structured columns. If an older
  // basic filter covers only five columns, preserve its existing criteria
  // while expanding the filter. Never touch saved filter views.
  try{
    if(typeof sh.getFilter==='function'&&typeof sh.getMaxRows==='function'){
      const old=sh.getFilter();
      let rebuild=!old;
      let criteria=[];
      if(old&&old.getRange){
        const range=old.getRange();
        if(range.getRow()===1&&range.getColumn()===1&&
           (range.getLastColumn()<finalWidth||range.getLastRow()<sh.getMaxRows())){
          if(old.getColumnFilterCriteria)
            for(let col=1;col<=range.getLastColumn();col++)
              criteria.push([col,old.getColumnFilterCriteria(col)]);
          old.remove();
          rebuild=true;
        }
      }
      if(rebuild){
        const created=sh.getRange(1,1,sh.getMaxRows(),finalWidth).createFilter();
        for(const [col,filter] of criteria)
          if(filter)created.setColumnFilterCriteria(col,filter);
      }
    }
  }catch(e){Logger.log('Не удалось настроить фильтры журнала: '+String(e.message||e));}
  return {sh,cols:byName,width:finalWidth};
}
function mtsAuditWrite_(at,runId,stage,status,note,operation,recordId,account,source){
  const message=String(note||'').slice(0,700);
  try{
    const target=mtsAuditPrepare_(SpreadsheetApp.getActiveSpreadsheet());
    const row=new Array(target.width).fill('');
    row[0]=at;row[1]=String(runId||'').slice(0,100);
    row[2]=String(stage||'').slice(0,80);
    row[3]=String(status||'').slice(0,80);
    row[4]=message;
    if(target.cols){
      const fields={'Дата':mtsAuditDate_(at),
        'Тип операции':String(operation||'').slice(0,90),
        'ID записи':String(recordId||'').slice(0,90),
        'Аккаунт':String(account||'').slice(0,150),
        'Источник':String(source||'').slice(0,80)};
      for(const [name,value] of Object.entries(fields))
        row[target.cols.get(name)-1]=value;
    }
    target.sh.appendRow(row);
    return true;
  }catch(e){
    Logger.log('Ошибка записи централизованного журнала: '+String(e.message||e));
    return false;
  }
}
/** Existing cycle events remain compatible with the first five columns. */
function mtsCycleLog_(state,stage,status,note){
  const message=String(note||'').slice(0,700);
  Logger.log(JSON.stringify({run:state.id,stage,status,message}));
  return mtsAuditWrite_(new Date(),state.id,stage,status,message,
    'Полный цикл','','','автоматизация');
}
/** Record ID and account are metadata, never temporary MP4 URLs or tokens. */
function mtsRecordingAuditEvent_(operation,c,status,note){
  const get=name=>{try{return c.get(name);}catch(_){return '';}};
  const recordId=get('ID записи');
  const account=get('Аккаунт');
  const message='Запись '+recordId+(note?'; '+String(note).slice(0,400):'');
  Logger.log(JSON.stringify({audit:operation,id:recordId,status}));
  return mtsAuditWrite_(new Date(),MTS_AUDIT_RUN_ID,'записи',status,message,
    operation,recordId,account,'МТС/Яндекс');
}
/** One summary for every in-hours poll, including idle and skipped runs. */
function mtsRecordingAuditPoll_(status,note,runId,operation){
  Logger.log(JSON.stringify({audit:'poll',status,message:note}));
  return mtsAuditWrite_(new Date(),runId||MTS_AUDIT_RUN_ID,'автопроверка',
    status,note,operation||'Проверка 10 мин','','','расписание');
}

function mtsCyclePreflight_(){
  const sh=mtsAutoMaster_();
  const map=mtsRoomsHeaderMap_(sh);
  const required=['дисциплина','преподаватель','почта преподавателя',
    'ссылка','дата создания','аккаунт'];
  for(const col of required)if(!map[col]||!map[col].length)
    throw Error('Основной лист: отсутствует столбец «'+col+'».');
  // Do not modify partner sheets until the allowed meeting owners are verified.
  const configured=PropertiesService.getScriptProperties().getProperty('MTS_MASTER_SHEET');
  const autoAdd=!!configured&&configured!=='МТС Тест';
  if(autoAdd)mtsAccountsEnsureSheet_();
  const accounts=mtsAccountsSelected_(mtsRoomsListAll_('organization/members'),autoAdd);
  if(typeof mtsPartnerOnboardQueueCycle_==='function')return {master:sh.getName(),rows:Math.max(0,sh.getLastRow()-1),partners:mtsPartnerEntries_(SpreadsheetApp.getActiveSpreadsheet()).length,accounts:accounts.length};
  const importEnabled=PropertiesService.getScriptProperties().getProperty('MTS_AUTO_IMPORT_PARTNERS')==='true';
  const pendingImport=importEnabled?mtsPartnerImportPlan_():null;
  if(pendingImport&&pendingImport.conflicts.length)
    throw Error('Конфликты импорта: '+pendingImport.conflicts.slice(0,3).join('; '));
  // An existing link in a newly arrived partner row is legitimately absent
  // from master until the import phase runs. Recheck sync conflicts after import.
  const preview=(!pendingImport||!pendingImport.candidates.length)
    ?mtsPartnerRun_({dryRun:true,scope:'all'}):null;
  if(preview&&preview.conflicts.length)
    throw Error('Сначала устраните конфликты партнёров: '+preview.conflicts.slice(0,3).join('; '));
  return {master:sh.getName(),rows:Math.max(0,sh.getLastRow()-1),
    partners:preview?preview.total:pendingImport.candidates.length,accounts:accounts.length};
}
function mtsCycleStage_(stage,deadline,mode,cycleState){
  if(stage==='partners'){
    if(typeof mtsPartnerOnboardQueueCycle_==='function'&&cycleState){
      if(!cycleState.partnerJobs){
        const jobs=mtsPartnerOnboardQueueCycle_(mode);
        if(!jobs)return {complete:false,detail:'Очередь партнёров занята; повтор автоматически.'};
        cycleState.partnerJobs=jobs;
      }
      const progress=mtsPartnerOnboardCycleProgress_(cycleState.partnerJobs);
      return {complete:progress.pending===0,detail:'Единая очередь партнёров: всего '+cycleState.partnerJobs.length+
        '; завершено '+progress.done+'; ожидают '+progress.pending+'; ошибки '+progress.errors+'; на паузе '+progress.paused};
    }
    if(PropertiesService.getScriptProperties().getProperty('MTS_AUTO_IMPORT_PARTNERS')==='true'){
      const plan=mtsPartnerImportPlan_();
      if(plan.conflicts.length)
        throw Error('Конфликты импорта: '+plan.conflicts.slice(0,5).join('; '));
      if(plan.candidates.length){
        const imported=mtsPartnerImportApply_(plan);
        return {complete:false,detail:'Импортировано новых строк: '+imported.imported+
          '; осталось после порции: '+imported.remaining};
      }
    }
    const report=mtsPartnerRun_({scope:'all',dryRun:false});
    if(report.conflicts.length)throw Error(report.conflicts.slice(0,5).join('; '));
    return {complete:report.next==null,detail:'Изменено: '+report.applied+
      ', добавлено: '+report.created+', просмотрено: '+report.scanned+'/'+report.total};
  }
  if(stage==='create'){
    // The creation worker audits rows immediately, before a later API
    // failure can interrupt this stage. Do not repeat its audit here.
    const count=Math.max(0,mtsAutoMaster_().getLastRow()-1);
    const progress=cycleState?(cycleState.meetingCreate=cycleState.meetingCreate||{total:count,scanned:0}):{total:count,scanned:0};
    if(progress.total!==count){progress.total=count;progress.scanned=0;}
    const report=mtsAutoCreateMeetingsBatch_({deadline,maxScan:Math.max(0,count-progress.scanned),excludePartners:(cycleState?.partnerJobs||[]).map(j=>j.name)});
    progress.scanned=Math.min(count,progress.scanned+(report.scanned||0));
    const warnings=report.warnings||[];
    if(report.issues&&report.issues.length)
      throw Error(report.issues.slice(0,5).join('; '));
    return {complete:progress.scanned>=count,detail:'Создано: '+report.created+
      ', просмотрено суммарно: '+progress.scanned+' из '+count+
      ', пропущено из-за неполных/неоднозначных данных: '+warnings.length};
  }
  if(stage==='update'){
    // Legacy MTS_AUTO_UPDATE_MEETINGS does NOT permit role or metadata
    // changes. Only these two independently confirmed flags can do that.
    const props=PropertiesService.getScriptProperties();
    const enabled={
      details:props.getProperty('MTS_AUTO_MEETING_DETAILS')==='true',
      participants:props.getProperty('MTS_AUTO_MEETING_PARTICIPANTS')==='true'
    };
    if(!enabled.details&&!enabled.participants)
      return {complete:true,detail:'Обновление встреч отключено: разрешений нет.'};
    const progress=cycleState?
      (cycleState.meetingUpdate=cycleState.meetingUpdate||{
        details:false,participants:false}):
      {details:false,participants:false};
    const reports=[];
    for(const task of ['details','participants']){
      if(!enabled[task]||progress[task])continue;
      const report=mtsMeetingBulk_({scope:'all',dryRun:false,limit:8,task,excludePartners:(cycleState?.partnerJobs||[]).map(j=>j.name)});
      if(report.errors&&report.errors.length)
        throw Error(task+': '+report.errors.slice(0,5).join('; '));
      if(!report.nextRow)progress[task]=true;
      reports.push({task,...report});
      // Finish one responsibility before beginning the next, without
      // rerunning already completed tasks on later scheduled continuations.
      if(report.nextRow)break;
    }
    const complete=(!enabled.details||progress.details)&&
      (!enabled.participants||progress.participants);
    return {complete,detail:reports.length?reports.map(r=>
      r.task+': '+r.changed+' изменено, '+r.scanned+
      ' проверено, далее '+(r.nextRow||'конец')).join('; '):
      'Разрешённые операции уже обработаны.'};
  }
  if(stage==='recordings'){
    const report=mtsAutoRecordingsRun_({deadline,scheduled:mode==='scheduled'});
    return {complete:!report.pending,detail:'Новых записей: '+report.discover.added+
      ', конвертаций: '+(report.conversions?.started||0)+
      ', отправлено на Диск: '+(report.uploads?.uploaded||0)};
  }
  throw Error('Неизвестный этап: '+stage);
}
function mtsCycleEnsureContinuation_(){
  const handler='mtsCycleContinue';
  if(ScriptApp.getProjectTriggers().some(t=>t.getHandlerFunction()===handler))return;
  ScriptApp.newTrigger(handler).timeBased().after(MTS_CYCLE.delayMs).create();
}
function mtsCycleClearContinuations_(){
  for(const t of ScriptApp.getProjectTriggers())
    if(t.getHandlerFunction()==='mtsCycleContinue')ScriptApp.deleteTrigger(t);
}
function mtsCycleRun_(opts){
  opts=opts||{};
  const p=mtsCycleProps_();
  if(p.getProperty(MTS_CYCLE.pauseKey)==='true')return {skipped:true,reason:'Цикл приостановлен'};
  if(opts.mode==='scheduled'&&!mtsCycleScheduleAllowed_())
    return {skipped:true,reason:'Расписание выключено'};
  const lease=mtsCycleAcquire_();
  let state=null;
  try{
    state=mtsCycleReadState_();
    if(!state||state.stage===MTS_CYCLE.stages.length){
      mtsCyclePreflight_();
      state={id:Utilities.getUuid(),mode:opts.mode||'manual',stage:0,
        startedAt:new Date().toISOString(),status:'running'};
      mtsCycleSave_(state);
      mtsCycleLog_(state,'цикл','начат','Новый проход по основной таблице');
    }
    // Upgrade an old full-cycle checkpoint without repeating completed recording work.
    if(typeof mtsPartnerOnboardQueueCycle_==='function'&&!state.partnerJobs&&state.stage>0&&state.stage<3){state.stage=0;delete state.meetingCreate;delete state.meetingUpdate;mtsCycleSave_(state);}
    // An explicit manual confirmation can take over a paused scheduled cycle.
    if(opts.mode==='manual')state.mode='manual';
    state.status='running';
    delete state.lastError;
    const deadline=Date.now()+MTS_CYCLE.maxMs;
    const steps=[];
    while(state.stage<MTS_CYCLE.stages.length&&Date.now()<deadline-25000){
      const stage=MTS_CYCLE.stages[state.stage];
      const previousAudit=MTS_AUDIT_RUN_ID;
      if(stage==='recordings')mtsAuditRun_(state.id);
      let result;
      try{result=mtsCycleStage_(stage,deadline,state.mode,state);}
      finally{if(stage==='recordings')mtsAuditRun_(previousAudit);}
      steps.push({stage,...result});
      if(result.complete)state.stage++;
      state.status=state.stage===MTS_CYCLE.stages.length?'complete':'pending';
      state.updatedAt=new Date().toISOString();
      mtsCycleSave_(state); // Store checkpoint BEFORE writing a potentially failing audit entry.
      mtsCycleLog_(state,stage,result.complete?'готово':'продолжение',result.detail);
      if(!result.complete)break;
    }
    if(state.stage<MTS_CYCLE.stages.length){
      state.status='pending';mtsCycleSave_(state);
      try{mtsCycleEnsureContinuation_();}
      catch(e){
        mtsCycleLog_(state,'планировщик','ошибка','Не удалось запланировать продолжение: '+String(e.message||e));
        return {id:state.id,status:state.status,stage:MTS_CYCLE.stages[state.stage],
          steps,warning:'Автопродолжение не создано. Повторите запуск вручную.'};
      }
    }else{
      mtsCycleLog_(state,'цикл','завершён','Все этапы текущего прохода обработаны.');
    }
    return {id:state.id,status:state.status,stage:MTS_CYCLE.stages[state.stage]||'завершён',steps};
  }catch(e){
    if(state){
      state.status='error';state.lastError=String(e.message||e).slice(0,400);
      mtsCycleSave_(state);
      mtsCycleLog_(state,MTS_CYCLE.stages[state.stage]||'цикл','ошибка',state.lastError);
    }
    throw e;
  }finally{mtsCycleRelease_(lease);}
}
function mtsCycleScheduleAllowed_(){
  const p=mtsCycleProps_();
  return ['MTS_AUTO_ENABLED',MTS_CYCLE.scheduleKey,'MTS_AUTO_PARTNERS',
    'MTS_AUTO_CREATE_MEETINGS','MTS_AUTO_UPDATE_MEETINGS','MTS_AUTO_RECORDINGS']
    .every(key=>p.getProperty(key)==='true')&&
    (typeof mtsRecordingScheduleAllowed_!=='function'||
      mtsRecordingScheduleAllowed_('meetings'));
}
function mtsCycleScheduled(){return mtsCycleRun_({mode:'scheduled'});}
function mtsCycleContinue(){
  mtsCycleClearContinuations_();
  const state=mtsCycleReadState_();
  if(!state||state.stage===MTS_CYCLE.stages.length)return {skipped:true};
  if(state.mode==='scheduled'&&!mtsCycleScheduleAllowed_())return {skipped:true};
  // During the unified weekday schedule, never continue scheduled work at
  // night or on a weekend. The next morning/afternoon trigger resumes cursor.
  if(state.mode==='scheduled'&&
     mtsCycleProps_().getProperty('MTS_RECORD_SCHEDULE_ENABLED')==='true'&&
     typeof mtsRecordingScheduleWindow_==='function'&&
     !mtsRecordingScheduleWindow_())
    return {skipped:true,reason:'Следующее рабочее окно по Москве'};
  return mtsCycleRun_({mode:state.mode});
}
function mtsCycleRunFromMenu(){
  const ui=SpreadsheetApp.getUi();
  try{
    const state=mtsCycleReadState_();
    const pre=mtsCyclePreflight_();
    const remaining=state&&state.stage<MTS_CYCLE.stages.length?
      'Продолжить запуск '+state.id+' с этапа «'+MTS_CYCLE.stages[state.stage]+'»?':
      'Запустить новый цикл для '+pre.rows+' строк основного листа?';
    if(ui.alert('Полный цикл МТС Линк',remaining+'\n'+
      'Будут синхронизированы партнёры и созданы встречи, '+ 
      'запущены конвертации и загрузка записей. Изменения существующих встреч '+ 
      'выполняются только для отдельно разрешённых категорий; '+ 
      'если разрешены участники, возможны приглашения и изменения ADMIN. '+ 
      'Обработка продолжится в фоне, пока не закончатся порции.\n'+
      'Публичный доступ к MP4 отдельно выключен по умолчанию.',
      ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
    const result=mtsCycleRun_({mode:'manual'});
    ui.alert('МТС Линк: '+result.status+'\n'+
      (result.stage||'')+(result.warning?'\n'+result.warning:'')+
      '\nПодробности: лист «'+MTS_CYCLE.sheet+'».');
  }catch(e){ui.alert('Полный цикл: '+String(e.message||e));throw e;}
}
function mtsCycleShowStatus(){
  const state=mtsCycleReadState_();
  const paused=mtsCycleProps_().getProperty(MTS_CYCLE.pauseKey)==='true';
  const creation=typeof mtsBulkCreateStatus_==='function'?mtsBulkCreateStatus_():null;
  const extra=creation?'\nРучное создание встреч: '+(creation.paused&&creation.job.status==='pending'?'на паузе':creation.job.status)+
    '; обработано '+creation.job.cursor+' из '+creation.total+'; осталось '+creation.remaining+(creation.job.lastError?'\nОшибка: '+creation.job.lastError:''):'';
  SpreadsheetApp.getUi().alert((state?
    'Запуск: '+state.id+'\nСтатус: '+state.status+
    '\nЭтап: '+(MTS_CYCLE.stages[state.stage]||'завершён')+
    '\nПауза: '+(paused?'да':'нет')+
    (state.lastError?'\nОшибка: '+state.lastError:''):
    'Полный цикл ещё не запускался.')+extra);
}
function mtsCycleOpenJournal(){
  const book=SpreadsheetApp.getActiveSpreadsheet();
  const sh=book.getSheetByName(MTS_CYCLE.sheet);
  if(!sh){SpreadsheetApp.getUi().alert('Журнал пока пуст.');return;}
  book.setActiveSheet(sh);
}
function mtsCyclePause(){
  mtsCycleProps_().setProperty(MTS_CYCLE.pauseKey,'true');
  mtsCycleClearContinuations_();
  if(typeof mtsBulkCreatePause_==='function')mtsBulkCreatePause_();
  SpreadsheetApp.getUi().alert('Продолжения приостановлены. Выполняющийся сейчас шаг не прерывается.');
}
function mtsCycleResume(){
  mtsCycleProps_().deleteProperty(MTS_CYCLE.pauseKey);
  if(typeof mtsBulkCreateResume_==='function')mtsBulkCreateResume_();
  SpreadsheetApp.getUi().alert('Пауза снята. Ручное создание продолжится автоматически, если было запланировано. Для полного цикла нажмите «Запустить / продолжить полный цикл».');
}
/** Installs an inert daily trigger; flags still need explicit pilot approval. */
function mtsCyclePrepareSchedule(){
  const ui=SpreadsheetApp.getUi();
  if(ui.alert('Ежедневный запуск',
    'Установить ежедневный триггер полного цикла (~04:00 Москва)? '+
    'Он НЕ будет выполнять действия, пока не заданы все разрешающие флаги.',
    ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
  const legacy=['mtsAutoPartnerDaily','mtsAutoMeetingDaily','mtsAutoDaily'];
  const triggers=ScriptApp.getProjectTriggers();
  if(triggers.some(t=>legacy.includes(t.getHandlerFunction())))
    throw Error('Найдены прежние ежедневные триггеры. Сначала отключите их, чтобы не было дублей.');
  if(!triggers.some(t=>t.getHandlerFunction()==='mtsCycleScheduled'))
    ScriptApp.newTrigger('mtsCycleScheduled').timeBased().everyDays(1).atHour(4)
      .inTimezone('Europe/Moscow').create();
  ui.alert('Триггер подготовлен, но выполнение выключено. Инструкция: docs/TEST_ENVIRONMENT.md.');
}
