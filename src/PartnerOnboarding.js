/**
 * Shared, resumable partner workflow for both scheduled cycles and menu requests:
 * import -> sync -> create -> deliver -> optional authorized meeting updates.
 * Never deletes meetings, records or partner data.
 */
const MTS_PARTNER_ONBOARD=Object.freeze({
  key:'MTS_PARTNER_ONBOARD_V1', // legacy job; read until migrated
  prefix:'MTS_PARTNER_ONBOARD_JOB_V2:',
  cursor:'MTS_PARTNER_ONBOARD_CURSOR_V2',
  triggerKey:'MTS_PARTNER_ONBOARD_TRIGGER_V2',
  leaseKey:'MTS_PARTNER_ONBOARD_LEASE_V1',
  handler:'mtsPartnerOnboardContinue',
  deliverBatch:10,
  intervalMinutes:1,
  maxMs:150000
});

function mtsPartnerOnboardSelection_(){
  const book=SpreadsheetApp.getActiveSpreadsheet();
  const sh=book.getActiveSheet();
  if(sh.getName()!==MTS_PARTNERS.registry)
    throw Error('Откройте «МТС Партнёры» и выделите строку нужного партнёра.');
  const selected=SpreadsheetApp.getActiveRange();
  if(!selected||selected.getRow()<2)
    throw Error('Выделите строку партнёра ниже заголовков.');
  const h=mtsPartnerHeader_(sh);
  const entry=mtsPartnerRows_(sh,h).find(r=>r.row===selected.getRow());
  if(!entry)throw Error('Не найдена выбранная строка партнёра.');
  const ref=mtsPartnerEntries_(book).find(r=>r.registryRow===selected.getRow());
  if(!ref)throw Error('Партнёр не найден или отключён в реестре.');
  return ref;
}

// Each partner owns a separate durable checkpoint. The old singleton is
// included until its own first save; it is never overwritten by another job.
function mtsPartnerOnboardJobs_(){
  const p=PropertiesService.getScriptProperties(),all=p.getProperties(),jobs=new Map();
  const read=raw=>{
    let state;
    try{state=JSON.parse(raw);}catch(_){throw Error('Повреждено состояние обработки партнёра.');}
    if(!state||!state.partnerId||!['import','sync','create','deliver','update','done'].includes(state.phase))
      throw Error('Некорректное состояние обработки партнёра.');
    return state;
  };
  if(all[MTS_PARTNER_ONBOARD.key]){
    const legacy=read(all[MTS_PARTNER_ONBOARD.key]);jobs.set(legacy.partnerId,legacy);
  }
  for(const [key,raw] of Object.entries(all)){
    if(!key.startsWith(MTS_PARTNER_ONBOARD.prefix))continue;
    const job=read(raw);
    if(key!==MTS_PARTNER_ONBOARD.prefix+encodeURIComponent(job.partnerId))
      throw Error('Ключ задания партнёра не соответствует его ID.');
    jobs.set(job.partnerId,job);
  }
  return [...jobs.values()].sort((a,b)=>String(a.partnerId).localeCompare(String(b.partnerId)));
}
function mtsPartnerOnboardRead_(partnerId){
  const jobs=mtsPartnerOnboardJobs_();
  return (partnerId?jobs.find(j=>j.partnerId===partnerId):jobs[0])||null;
}
function mtsPartnerOnboardSave_(state){
  const p=PropertiesService.getScriptProperties();
  // Keep the entire checkpoint below the 9 KB per-property limit.
  // Full warnings/errors remain in the audit sheet.
  let raw=JSON.stringify(state);
  while(raw.length>6800&&state.issues?.length){state.issues.pop();raw=JSON.stringify(state);}
  p.setProperty(MTS_PARTNER_ONBOARD.prefix+encodeURIComponent(state.partnerId),raw);
  const legacy=p.getProperty(MTS_PARTNER_ONBOARD.key);
  if(legacy&&JSON.parse(legacy).partnerId===state.partnerId)p.deleteProperty(MTS_PARTNER_ONBOARD.key);
}
function mtsPartnerOnboardRunnable_(job){
  return job.phase!=='done'&&!['paused','error'].includes(job.status);
}
function mtsPartnerOnboardMetaLock_(){
  // Queue bookkeeping is short and independent of the shared operation lock.
  // Never hold it while importing data or making MTS requests.
  return typeof LockService.getDocumentLock==='function'?LockService.getDocumentLock():LockService.getScriptLock();
}
function mtsPartnerOnboardTriggers_(enable){
  const p=PropertiesService.getScriptProperties(),key=MTS_PARTNER_ONBOARD.triggerKey;
  const triggers=ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()===MTS_PARTNER_ONBOARD.handler);
  if(!enable){for(const t of triggers)ScriptApp.deleteTrigger(t);p.deleteProperty(key);return;}
  const uid=p.getProperty(key);
  let keep=uid&&triggers.find(t=>String(t.getUniqueId())===uid);
  if(!keep){
    // Replace legacy one-shot continuations with a recurring trigger. A
    // busy execution can skip a tick without losing all future progress.
    keep=ScriptApp.newTrigger(MTS_PARTNER_ONBOARD.handler).timeBased()
      .everyMinutes(MTS_PARTNER_ONBOARD.intervalMinutes).create();
    p.setProperty(key,String(keep.getUniqueId()));
  }
  for(const t of triggers)if(String(t.getUniqueId())!==String(keep.getUniqueId()))ScriptApp.deleteTrigger(t);
}
function mtsPartnerOnboardAllowed_(job){
  if(job.mode!=='scheduled')return true;
  const p=PropertiesService.getScriptProperties();
  return p.getProperty('MTS_AUTO_ENABLED')==='true'&&
    p.getProperty('MTS_AUTO_PARTNERS')==='true'&&p.getProperty('MTS_CYCLE_SCHEDULE_ENABLED')==='true'&&
    p.getProperty('MTS_CYCLE_PAUSED')!=='true'&&
    (typeof mtsRecordingScheduleAllowed_!=='function'||mtsRecordingScheduleAllowed_('meetings'))&&
    (typeof mtsRecordingScheduleWindow_!=='function'||mtsRecordingScheduleWindow_());
}
function mtsPartnerOnboardOptions_(mode){
  const p=PropertiesService.getScriptProperties(),manual=mode==='manual';
  return {import:manual||p.getProperty('MTS_AUTO_IMPORT_PARTNERS')==='true',
    sync:true,create:manual||p.getProperty('MTS_AUTO_CREATE_MEETINGS')==='true',
    // Existing meeting edits are never enabled by a general flag. Both
    // selected/manual and automatic paths use these explicit permissions.
    details:p.getProperty('MTS_AUTO_MEETING_DETAILS')==='true',
    participants:p.getProperty('MTS_AUTO_MEETING_PARTICIPANTS')==='true'};
}
function mtsPartnerOnboardReset_(job,ref,mode,options){
  return {...job,partnerId:ref.partnerId,partnerName:ref.partnerName,
    mode,options,phase:options.import?'import':'sync',status:'pending',
    imported:0,synced:0,created:0,verified:0,updated:0,
    syncFrom:0,syncScanned:0,syncTotal:0,createRow:2,deliverRow:2,deliverFrom:0,updateRow:2,updateTask:0,
    sourceAvailable:!!ref.tableId,deliveryAvailable:undefined,
    sourceDiagnostics:undefined,lastError:undefined,refreshRequested:undefined,
    issues:[],startedAt:new Date().toISOString(),updatedAt:new Date().toISOString()};
}
// Caller holds the short document lock. An explicit request always scans
// live source data again; if currently writing, restart AFTER that batch.
function mtsPartnerOnboardEnqueueLocked_(ref,mode,explicit){
  const prior=mtsPartnerOnboardRead_(ref.partnerId),options=mtsPartnerOnboardOptions_(mode),
    props=PropertiesService.getScriptProperties(),lease=JSON.parse(props.getProperty(MTS_PARTNER_ONBOARD.leaseKey)||'null');
  const active=prior&&lease&&lease.until>Date.now()&&lease.partnerId===prior.partnerId;
  if(prior&&!explicit&&prior.status==='paused')return prior;
  if(prior&&!explicit&&mtsPartnerOnboardRunnable_(prior)&&prior.options&&!(mode==='manual'&&prior.mode==='scheduled'))return prior;
  let job;
  if(active){
    job={...prior,refreshRequested:{mode,options},status:'pending'};
  }else{
    job=mtsPartnerOnboardReset_({id:'partner-'+Utilities.getUuid()},ref,mode,options);
  }
  mtsPartnerOnboardSave_(job);
  return job;
}
function mtsPartnerOnboardQueueCycle_(mode){
  const book=SpreadsheetApp.getActiveSpreadsheet(),refs=mtsPartnerEntries_(book);
  const lock=mtsPartnerOnboardMetaLock_();
  if(!lock.tryLock(1000))return null;
  try{
    const jobs=refs.map(ref=>mtsPartnerOnboardEnqueueLocked_(ref,mode==='manual'?'manual':'scheduled',false));
    mtsPartnerOnboardTriggers_(mtsPartnerOnboardJobs_().some(mtsPartnerOnboardRunnable_));
    return jobs.map(j=>({id:j.id,partnerId:j.partnerId,name:j.partnerName}));
  }finally{lock.releaseLock();}
}
function mtsPartnerOnboardCycleProgress_(queued){
  const jobs=new Map(mtsPartnerOnboardJobs_().map(j=>[j.partnerId,j]));
  let pending=0,errors=0,paused=0,done=0;
  for(const q of queued){
    const j=jobs.get(q.partnerId);
    if(!j){errors++;continue;}
    if(j.status==='error')errors++;
    else if(j.status==='paused')paused++;
    else if(j.phase==='done')done++;
    else pending++;
  }
  return {pending,errors,paused,done};
}
function mtsPartnerOnboardNext_(jobs,cursor){
  const runnable=jobs.filter(j=>mtsPartnerOnboardRunnable_(j)&&mtsPartnerOnboardAllowed_(j));
  if(!runnable.length)return null;
  const after=runnable.find(j=>String(j.partnerId).localeCompare(String(cursor||''))>0);
  return after||runnable[0];
}
/** Save progress without undoing an operator pause requested during a batch. */
function mtsPartnerOnboardFinishBatch_(job,lease){
  const lock=mtsPartnerOnboardMetaLock_(),p=PropertiesService.getScriptProperties();
  if(!lock.tryLock(10000))throw Error('Не удалось сохранить состояние обработки партнёра.');
  try{
    const latest=mtsPartnerOnboardRead_(job.partnerId);
    if(latest?.status==='paused'){job.status=job.phase==='done'?job.status:'paused';delete job.refreshRequested;}
    else if(latest?.refreshRequested){
      const req=latest.refreshRequested;
      Object.assign(job,mtsPartnerOnboardReset_(job,{partnerId:job.partnerId,partnerName:job.partnerName,tableId:job.sourceAvailable},req.mode,req.options));
    }
    mtsPartnerOnboardSave_(job);
    mtsPartnerOnboardTriggers_(mtsPartnerOnboardJobs_().some(mtsPartnerOnboardRunnable_));
  }finally{lock.releaseLock();}
}
/** Log every completed batch and error in the existing shared «МТС Журнал». */
function mtsPartnerOnboardAudit_(job,stage,status,note){
  const event={partner:job.partnerName,stage,status,message:String(note||'').slice(0,450)};
  Logger.log('Partner onboarding: '+JSON.stringify(event));
  if(typeof mtsAuditWrite_!=='function')return false;
  try{
    return mtsAuditWrite_(new Date(),job.id||('partner-'+job.partnerId),
      'партнёры: '+stage,status,job.partnerName+'; '+event.message,
      'Обработка партнёра','','',job.partnerName);
  }catch(e){
    Logger.log('Ошибка записи обработки партнёра в журнал: '+String(e.message||e));
    return false;
  }
}
/** A missing/unreadable source must not be reported as a successful zero-row import. */
function mtsPartnerOnboardValidateImport_(plan){
  const d=plan.diagnostics;
  if(!d)return; // Compatibility with existing test stubs.
  if(d.sourceFailures||(!d.sourcesRead&&!d.sourcesSkipped))
    throw Error('Невозможно продолжить импорт: источники прочитаны '+d.sourcesRead+
      ', ошибки чтения '+d.sourceFailures+', отсутствуют обязательные столбцы '+
      d.missingColumns+'. '+plan.warnings.slice(0,3).join('; '));
}
function mtsPartnerOnboardIssue_(state,message){
  state.issues=state.issues||[];
  if(state.issues.length<20)state.issues.push(String(message).slice(0,350));
}

function mtsPartnerOnboardAfterDelivery_(job){return job.options?.details||job.options?.participants?'update':'done';}
function mtsPartnerOnboardCreateBatch_(name,startRow){
  const sh=mtsMeetingMaster_(),last=sh.getLastRow(),start=Math.max(2,startRow||2);
  if(start>last)return {created:0,nextRow:start,done:true,issues:[]};
  const r=mtsAutoCreateMeetingsBatch_({partnerName:name,startRow:start,
    maxScan:last-start+1,deadline:Date.now()+MTS_PARTNER_ONBOARD.maxMs});
  if(r.issues?.length)throw Error(r.issues.slice(0,5).join('; '));
  const nextRow=start+(r.scanned||0);
  return {created:r.created,nextRow,done:nextRow>last,issues:r.warnings||[],found:r.scanned,withLinks:r.skipped};
}

function mtsPartnerOnboardDeliverScoped_(job){
  const r=mtsPartnerRun_({scope:'all',partnerId:job.partnerId,from:job.deliverFrom||0,dryRun:false,deliverMissingLinks:true});
  if(r.conflicts.length)throw Error('Конфликты передачи ссылок: '+r.conflicts.slice(0,5).join('; '));
  job.deliverFrom=r.next||0;
  return {checked:(r.differences||[]).filter(d=>d.target==='partner'&&d.field==='Ссылка на встречу').length,
    nextRow:job.deliverRow,done:r.next==null,issues:r.warnings||[]};
}
function mtsPartnerOnboardDeliverBatch_(name,startRow){
  const sh=mtsMeetingMaster_(),h=mtsPartnerHeader_(sh);
  const nameColumn=h[mtsPartnerNorm_(MTS_PARTNERS.partnerName)],linkColumn=h['ссылка'];
  if(!nameColumn||!linkColumn)throw Error('На основном листе нужны «Партнёр» и «ссылка».');
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(1000))throw Error('Передача ссылок: другая операция выполняется.');
  let checked=0,row=Math.max(2,startRow||2),issues=[];
  const last=sh.getLastRow(),began=Date.now();
  try{
    while(row<=last&&checked<MTS_PARTNER_ONBOARD.deliverBatch&&
      Date.now()-began<MTS_PARTNER_ONBOARD.maxMs){
      if(mtsRoomsNormalize_(sh.getRange(row,nameColumn).getDisplayValue())!==mtsRoomsNormalize_(name)){
        row++;continue;
      }
      const cell=sh.getRange(row,linkColumn),link=cell.getDisplayValue().trim();
      if(link){
        const state=mtsRoomsReadState_(cell);
        if(!state||!state.eventId||!state.sessionId||
          mtsPartnerLink_(state.link)!==mtsPartnerLink_(link)){
          issues.push('Строка '+row+': ссылка без подтверждённых ID; сначала привяжите встречу.');
        }else{
          try{
            if(mtsPartnerPushLinkForRow_(sh,row))checked++;
            else issues.push('Строка '+row+': ссылка не подтверждена у партнёра.');
          }catch(e){issues.push('Строка '+row+': '+String(e.message||e));}
        }
      }
      row++;
    }
  }finally{lock.releaseLock();}
  return {checked,nextRow:row,done:row>last,issues};
}

/** Called from a user click or its own one-shot trigger. */
function mtsPartnerOnboardContinue(){
  const props=PropertiesService.getScriptProperties(),leaseKey=MTS_PARTNER_ONBOARD.leaseKey;
  const lock=mtsPartnerOnboardMetaLock_();
  if(!lock.tryLock(1000))return {skipped:true,reason:'Очередь обработки партнёров занята'};
  let lease,job=null;
  try{
    const old=JSON.parse(props.getProperty(leaseKey)||'null');
    if(old&&old.until>Date.now())return {skipped:true,reason:'Порция обработки уже выполняется'};
    job=mtsPartnerOnboardNext_(mtsPartnerOnboardJobs_(),props.getProperty(MTS_PARTNER_ONBOARD.cursor));
    if(!job){mtsPartnerOnboardTriggers_(mtsPartnerOnboardJobs_().some(mtsPartnerOnboardRunnable_));return {skipped:true};}
    // Keep retries alive even if the script is terminated before completion.
    mtsPartnerOnboardTriggers_(true);
    lease={id:Utilities.getUuid(),partnerId:job.partnerId,until:Date.now()+10*60000};
    props.setProperty(leaseKey,JSON.stringify(lease));
    props.setProperty(MTS_PARTNER_ONBOARD.cursor,String(job.partnerId));
    job.status='running';mtsPartnerOnboardSave_(job);
  }finally{lock.releaseLock();}
  try{
    // Resolve the live registry identity before every batch. A stale
    // display name must never cause creation in another partner's rows.
    if(typeof mtsPartnerEntries_==='function'){
      const ref=mtsPartnerEntries_(SpreadsheetApp.getActiveSpreadsheet()).find(r=>r.partnerId===job.partnerId);
      if(!ref)throw Error('Партнёр с сохранённым ID отключён или отсутствует в реестре.');
      if(job.partnerName!==ref.partnerName||!job.options){
        const oldName=job.partnerName;
        Object.assign(job,mtsPartnerOnboardReset_(job,ref,job.mode||'manual',job.options||mtsPartnerOnboardOptions_('manual')));
        mtsPartnerOnboardAudit_(job,'идентификация','предупреждение','Проверка сохранённого задания: '+oldName+' → '+ref.partnerName+'; повторная проверка источника.');
      }
    }
    const stage=job.phase;
    let detail='';
    if(job.mode==='scheduled'&&job.phase==='import'&&PropertiesService.getScriptProperties().getProperty('MTS_AUTO_IMPORT_PARTNERS')!=='true'){
      job.phase='sync';detail='Импорт отключён настройкой.';
    }else if(job.phase==='import'){
      const plan=mtsPartnerImportPlan_({partnerId:job.partnerId});
      if(plan.conflicts.length)throw Error('Конфликты импорта: '+plan.conflicts.slice(0,5).join('; '));
      mtsPartnerOnboardValidateImport_(plan);
      const d=plan.diagnostics||{};
      job.sourceDiagnostics=d;
      job.sourceAvailable=!d.sourcesSkipped;
      job.deliveryAvailable=typeof d.deliverySources==='number'?d.deliverySources>0:job.sourceAvailable;
      for(const warning of plan.warnings.slice(0,20)){
        mtsPartnerOnboardIssue_(job,warning);
        mtsPartnerOnboardAudit_(job,'импорт','предупреждение',warning);
      }
      if(plan.warnings.length>20)mtsPartnerOnboardAudit_(job,'импорт','предупреждение',
        'Дополнительных предупреждений: '+(plan.warnings.length-20)+
        '. Проверьте исходные строки и соответствия столбцов.');
      if(d.sourcesRead&&d.sourceRows===0)
        mtsPartnerOnboardIssue_(job,'Источник прочитан, но содержит 0 строк данных.');
      else if(d.sourceRows&&d.rowsWithData===0)
        mtsPartnerOnboardIssue_(job,'Источник содержит строки, но ни в одной не найдено дисциплины, преподавателя или ссылки.');
      if(plan.candidates.length){
        const result=mtsPartnerImportApply_(plan,{partnerId:job.partnerId});
        job.imported+=result.imported;
        detail='Импортировано '+result.imported+' строк; всего '+job.imported+
          '; прочитано строк источника '+(d.sourceRows??'?')+
          '; строк с данными '+(d.rowsWithData??'?')+
          '; восстановлено значений объединённых ячеек '+(d.mergedValuesExpanded??'?')+
          '; пропущено неполных строк '+(d.skippedIncomplete??'?');
        result.warnings.slice(0,5).forEach(x=>mtsPartnerOnboardIssue_(job,x));
      }else{
        job.phase=job.options?.sync&&job.sourceAvailable?'sync':'create';
        detail=(job.sourceAvailable?'Импорт завершён: новых строк 0; ':'Нет внешней таблицы: импорт пропущен; ')+
          'строк источника '+(d.sourceRows??'?')+
          '; с данными '+(d.rowsWithData??'?')+
          '; восстановлено значений объединённых ячеек '+(d.mergedValuesExpanded??'?')+
          '; пропущено неполных '+(d.skippedIncomplete??'?')+
          '; уже в основном листе '+(d.existingMasterRows??'?');
      }
    }else if(job.phase==='sync'){
      if(job.sourceAvailable===false){
        job.phase='create';detail='Внешний источник не настроен; синхронизация пропущена.';
      }else{
        const result=mtsPartnerRun_({scope:'all',partnerId:job.partnerId,from:job.syncFrom||0,dryRun:false,deliverMissingLinks:false});
        if(result.conflicts.length)throw Error('Конфликты синхронизации: '+result.conflicts.slice(0,5).join('; '));
        job.synced=(job.synced||0)+result.applied;
        job.syncFrom=result.next||0;job.syncTotal=result.total;job.syncScanned=(job.syncScanned||0)+result.scanned;
        detail='Синхронизировано ячеек '+result.applied+'; просмотрено '+job.syncScanned+'/'+result.total;
        if(result.next==null)job.phase='create';
      }
    }else if(job.phase==='create'){
      const disabled=job.options?.create===false||job.mode==='scheduled'&&PropertiesService.getScriptProperties().getProperty('MTS_AUTO_CREATE_MEETINGS')!=='true';
      const result=disabled?{created:0,nextRow:job.createRow,done:true,issues:[]}:
        mtsPartnerOnboardCreateBatch_(job.partnerName,job.createRow);
      job.created+=result.created;
      detail='Создано '+result.created+' встреч; всего '+job.created+
        '; строк партнёра в порции '+(result.found??'?')+
        '; уже со ссылкой '+(result.withLinks??'?');
      job.createRow=result.nextRow;
      result.issues.forEach(x=>{
        mtsPartnerOnboardIssue_(job,x);
        mtsPartnerOnboardAudit_(job,'создание встреч','пропущено',x);
      });
      if(result.done){
        job.phase=job.sourceAvailable===false||job.deliveryAvailable===false?mtsPartnerOnboardAfterDelivery_(job):'deliver';
        if(job.deliveryAvailable===false)detail+='; передача ссылок не предусмотрена настройками источника.';
      }
    }else if(job.phase==='deliver'){
      if(job.sourceAvailable===false||job.deliveryAvailable===false){
        job.phase=mtsPartnerOnboardAfterDelivery_(job);
        detail='Передача во внешнюю таблицу пропущена: источник или столбец ссылки не настроен.';
      }else{
      const result=job.options?.sync?mtsPartnerOnboardDeliverScoped_(job):mtsPartnerOnboardDeliverBatch_(job.partnerName,job.deliverRow);
      job.verified+=result.checked;
      detail='Подтверждено '+result.checked+' ссылок; всего '+job.verified;
      job.deliverRow=result.nextRow;
      result.issues.forEach(x=>{
        mtsPartnerOnboardIssue_(job,x);
        mtsPartnerOnboardAudit_(job,'передача ссылок','предупреждение',x);
      });
      if(result.done)job.phase=mtsPartnerOnboardAfterDelivery_(job);
      }
    }else if(job.phase==='update'){
      const p=PropertiesService.getScriptProperties();
      const tasks=['details','participants'].filter(task=>job.options?.[task]);
      const task=tasks[job.updateTask||0];
      if(!task){job.phase='done';detail='Разрешённые обновления завершены.';}
      else if(p.getProperty(task==='details'?'MTS_AUTO_MEETING_DETAILS':'MTS_AUTO_MEETING_PARTICIPANTS')!=='true'){
        job.updateTask=(job.updateTask||0)+1;job.updateRow=2;detail='Разрешение обновления отозвано; этап пропущен.';
      }else{
        const result=mtsMeetingBulk_({scope:'all',partnerName:job.partnerName,startRow:job.updateRow||2,task,dryRun:false,limit:8,deadline:Date.now()+MTS_PARTNER_ONBOARD.maxMs});
        job.updated=(job.updated||0)+result.changed;
        for(const issue of result.errors){mtsPartnerOnboardIssue_(job,issue);mtsPartnerOnboardAudit_(job,'обновление встреч','предупреждение',issue);}
        job.updateRow=result.nextRow||2;
        if(!result.nextRow)job.updateTask=(job.updateTask||0)+1;
        detail='Обновление '+task+': изменено '+result.changed+'; проверено '+result.scanned+'; ошибок '+result.errors.length;
      }
      if((job.updateTask||0)>=tasks.length)job.phase='done';
    }
    job.status=job.phase==='done'
      ?(job.issues&&job.issues.length?'complete_with_warnings':'complete'):'pending';
    job.updatedAt=new Date().toISOString();
    mtsPartnerOnboardFinishBatch_(job,lease);
    mtsPartnerOnboardAudit_(job,stage,job.status,detail+
      '; следующий этап '+job.phase+'; предупреждений в журнале '+(job.issues||[]).length);
    return job;
  }catch(e){
    if(job){
      job.lastError=String(e.message||e).slice(0,1000);
      const busy=/другая операция (уже )?выполняется|другая синхронизация выполняется|другой запуск ещё работает|Данные изменились после предварительной проверки/i.test(job.lastError);
      job.status=busy?'pending':'error';
      job.updatedAt=new Date().toISOString();
      mtsPartnerOnboardFinishBatch_(job,lease);
      mtsPartnerOnboardAudit_(job,job.phase,busy?'отложено':'ошибка',job.lastError);
      if(busy)return job;
    }
    // A real error is isolated to this partner. Other pending jobs keep
    // the recurring trigger and can proceed at its next tick.
    throw e;
  }finally{
    const unlock=mtsPartnerOnboardMetaLock_();
    if(unlock.tryLock(10000)){
      try{const saved=JSON.parse(props.getProperty(leaseKey)||'null');
        if(saved&&lease&&saved.id===lease.id)props.deleteProperty(leaseKey);
      }finally{unlock.releaseLock();}
    }
  }
}

function mtsPartnerOnboardFromMenu(){
  const ui=SpreadsheetApp.getUi();
  try{
    const ref=mtsPartnerOnboardSelection_(),options=mtsPartnerOnboardOptions_('manual');
    if(ui.alert('Обработать партнёра: '+ref.partnerName,
      'Заново проверить источник и обработать только этого партнёра?'+
      '\n'+(ref.tableId?'Импорт новых строк → синхронизация → создание недостающих встреч → передача ссылок.':'Создание недостающих встреч из основного листа.')+
      (options.details||options.participants?'\nТакже разрешённые обновления существующих встреч: '+[options.details?'названия/описания':null,options.participants?'участники/роли':null].filter(Boolean).join(', ')+'.':'')+
      '\nДругие партнёры обрабатываются независимо. Существующие встречи не завершаются и не удаляются.',
      ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
    const lock=mtsPartnerOnboardMetaLock_();
    if(!lock.tryLock(10000))throw Error('Очередь обработки партнёров временно занята; запрос не принят.');
    let job;
    try{
      job=mtsPartnerOnboardEnqueueLocked_(ref,'manual',true);
      mtsPartnerOnboardTriggers_(true);
    }finally{lock.releaseLock();}
    mtsPartnerOnboardAudit_(job,'обработка','поставлено в очередь','Запрос принят; этап '+job.phase);
    ui.alert('Запрос принят: '+ref.partnerName+
      '\nЭтап: '+(job.refreshRequested?'повторная проверка после текущей порции':{import:'импорт',sync:'синхронизация',create:'создание встреч',deliver:'передача ссылок',update:'обновление встреч',done:'завершено'}[job.phase])+
      '\nДальше автоматически. Другие партнёры не остановлены.'+
      '\nХод выполнения — «МТС Журнал».');
    return job;
  }catch(e){mtsRoomsError_(e);}
}
function mtsPartnerOnboardPauseFromMenu(){
  const ui=SpreadsheetApp.getUi();
  try{
    const ref=mtsPartnerOnboardSelection_(),s=mtsPartnerOnboardRead_(ref.partnerId);
    if(!s||s.phase==='done'){ui.alert('Нет незавершённой обработки этого партнёра.');return;}
    if(ui.alert('Приостановить обработку «'+s.partnerName+'»?',
      'Остановятся только будущие порции этого партнёра. Текущая порция может закончиться. Встречи не завершаются, другие партнёры продолжают работу.',
      ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
    const lock=mtsPartnerOnboardMetaLock_();
    if(!lock.tryLock(10000))throw Error('Очередь обработки партнёров временно занята.');
    try{
      const latest=mtsPartnerOnboardRead_(ref.partnerId);
      if(!latest||latest.phase==='done'){ui.alert('Обработка уже завершена.');return;}
      latest.status='paused';delete latest.refreshRequested;mtsPartnerOnboardSave_(latest);
      mtsPartnerOnboardTriggers_(mtsPartnerOnboardJobs_().some(mtsPartnerOnboardRunnable_));
      mtsPartnerOnboardAudit_(latest,latest.phase,'приостановлено','Остановлены будущие порции только этого партнёра');
    }finally{lock.releaseLock();}
    ui.alert('Обработка '+ref.partnerName+' приостановлена. Для возобновления выберите этого партнёра.');
  }catch(e){mtsRoomsError_(e);}
}
