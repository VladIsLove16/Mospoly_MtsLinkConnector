/**
 * Independent, resumable three-step jobs for partners selected in
 * "МТС Партнёры": import -> create meetings -> verify/link delivery.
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
    if(!state||!state.partnerId||!['import','create','deliver','done'].includes(state.phase))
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
function mtsPartnerOnboardNext_(jobs,cursor){
  const runnable=jobs.filter(mtsPartnerOnboardRunnable_);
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
    if(latest?.status==='paused'&&job.phase!=='done')job.status='paused';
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

function mtsPartnerOnboardCreateBatch_(name,startRow){
  const sh=mtsMeetingMaster_(),map=mtsRoomsHeaderMap_(sh);
  for(const col of ['дисциплина','преподаватель','почта преподавателя',
    ...MTS_ROOMS.outputColumns])
    if(!map[col]||!map[col].length)throw Error('Основной лист: отсутствует столбец «'+col+'».');
  const h=mtsPartnerHeader_(sh),partnerColumn=h[mtsPartnerNorm_(MTS_PARTNERS.partnerName)];
  if(!partnerColumn)throw Error('На основном листе отсутствует «Партнёр».');
  const last=sh.getLastRow(),lock=LockService.getScriptLock();
  if(!lock.tryLock(1000))throw Error('Создание встреч: другая операция выполняется.');
  let created=0,row=Math.max(2,startRow||2),issues=[],snapshot=null;
  let found=0,withLinks=0;
  const began=Date.now();
  try{
    while(row<=last&&
      Date.now()-began<MTS_PARTNER_ONBOARD.maxMs){
      if(mtsRoomsNormalize_(sh.getRange(row,partnerColumn).getDisplayValue())!==mtsRoomsNormalize_(name)){
        row++;continue;
      }
      found++;
      const d=mtsRoomsRow_(sh,row,map);
      if(d.link){withLinks++;row++;continue;}
      if(!d.title||!d.description||!d.teacherEmails.length){
        issues.push('Строка '+row+': невозможно создать встречу, отсутствует '+[
          !d.title?'дисциплина':null,
          !d.description?'преподаватель':null,
          !d.teacherEmails.length?'почта преподавателя':null
        ].filter(Boolean).join(', ')+'.');
        row++;continue;
      }
      try{
        if(!snapshot)snapshot=mtsRoomsSnapshot_({allowNew:true});
        const cell=sh.getRange(row,map['ссылка'][0]);
      const previous=mtsRoomsReadState_(cell);
      const owner=mtsRoomsChooseOwner_(snapshot,d,previous);
      const added=mtsRoomsCreateRow_(sh,d,map,owner,previous);
        if(added)snapshot.counts.set(String(owner.id),
          (snapshot.counts.get(String(owner.id))||0)+1);
        created++;
        if(typeof mtsMeetingCreateAudit_==='function')
          mtsMeetingCreateAudit_(sh,row,'создано','постоянная ссылка сохранена',
            'Подключение партнёра');
        row++;
      }catch(e){
        if(typeof mtsMeetingCreateAudit_==='function')
          mtsMeetingCreateAudit_(sh,row,'ошибка',String(e.message||e),
            'Подключение партнёра');
        throw Error('Строка '+row+' (партнёр '+name+'): '+String(e.message||e));
      }
    }
  }finally{lock.releaseLock();}
  return {created,nextRow:row,done:row>last,issues,found,withLinks};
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
    if(!job){mtsPartnerOnboardTriggers_(false);return {skipped:true};}
    // Keep retries alive even if the script is terminated before completion.
    mtsPartnerOnboardTriggers_(true);
    lease={id:Utilities.getUuid(),partnerId:job.partnerId,until:Date.now()+10*60000};
    props.setProperty(leaseKey,JSON.stringify(lease));
    props.setProperty(MTS_PARTNER_ONBOARD.cursor,String(job.partnerId));
    job.status='running';mtsPartnerOnboardSave_(job);
  }finally{lock.releaseLock();}
  try{
    const stage=job.phase;
    let detail='';
    if(job.phase==='import'){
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
        job.phase='create';
        detail=(job.sourceAvailable?'Импорт завершён: новых строк 0; ':'Нет внешней таблицы: импорт пропущен; ')+
          'строк источника '+(d.sourceRows??'?')+
          '; с данными '+(d.rowsWithData??'?')+
          '; восстановлено значений объединённых ячеек '+(d.mergedValuesExpanded??'?')+
          '; пропущено неполных '+(d.skippedIncomplete??'?')+
          '; уже в основном листе '+(d.existingMasterRows??'?');
      }
    }else if(job.phase==='create'){
      const result=mtsPartnerOnboardCreateBatch_(job.partnerName,job.createRow);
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
        job.phase=job.sourceAvailable===false||job.deliveryAvailable===false?'done':'deliver';
        if(job.deliveryAvailable===false)detail+='; передача ссылок не предусмотрена настройками источника.';
      }
    }else if(job.phase==='deliver'){
      if(job.sourceAvailable===false||job.deliveryAvailable===false){
        job.phase='done';
        detail='Передача во внешнюю таблицу пропущена: источник или столбец ссылки не настроен.';
      }else{
      const result=mtsPartnerOnboardDeliverBatch_(job.partnerName,job.deliverRow);
      job.verified+=result.checked;
      detail='Подтверждено '+result.checked+' ссылок; всего '+job.verified;
      job.deliverRow=result.nextRow;
      result.issues.forEach(x=>{
        mtsPartnerOnboardIssue_(job,x);
        mtsPartnerOnboardAudit_(job,'передача ссылок','предупреждение',x);
      });
      if(result.done)job.phase='done';
      }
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
      const busy=/другая операция выполняется|Данные изменились после предварительной проверки/i.test(job.lastError);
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
    const ref=mtsPartnerOnboardSelection_(),prior=mtsPartnerOnboardRead_(ref.partnerId);
    const continuing=prior&&prior.phase!=='done';
    if(ui.alert('Обработать партнёра: '+ref.partnerName,
      (continuing?'Продолжить обработку с сохранённого этапа?':'Найти новые записи и создать недостающие постоянные встречи?')+
      '\n'+(ref.tableId?'1. Импортировать новые строки.':'1. Использовать строки основного листа.')+
      '\n2. Создать только недостающие постоянные встречи.'+
      (ref.tableId?'\n3. Передать/проверить ссылки, если это настроено.':'')+
      '\nДругие партнёры обрабатываются независимо. Существующие встречи не завершаются и не удаляются.',
      ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
    const lock=mtsPartnerOnboardMetaLock_();
    if(!lock.tryLock(10000))throw Error('Очередь обработки партнёров временно занята; запрос не принят.');
    let job;
    try{
      const latest=mtsPartnerOnboardRead_(ref.partnerId);
      const lease=JSON.parse(PropertiesService.getScriptProperties().getProperty(MTS_PARTNER_ONBOARD.leaseKey)||'null');
      if(latest&&latest.phase!=='done'){
        job=latest;
        if(!(lease&&lease.until>Date.now()&&lease.partnerId===job.partnerId)){
          job.status='pending';delete job.lastError;mtsPartnerOnboardSave_(job);
        }else if(job.status==='paused'){
          job.status='pending';mtsPartnerOnboardSave_(job);
        }
      }else{
        job={id:'partner-'+Utilities.getUuid(),partnerId:ref.partnerId,partnerName:ref.partnerName,phase:'import',
          status:'pending',imported:0,created:0,verified:0,
          createRow:2,deliverRow:2,sourceAvailable:!!ref.tableId,
          issues:[],startedAt:new Date().toISOString()};
        mtsPartnerOnboardSave_(job);
      }
      mtsPartnerOnboardTriggers_(true);
    }finally{lock.releaseLock();}
    mtsPartnerOnboardAudit_(job,'обработка','поставлено в очередь','Запрос принят; этап '+job.phase);
    ui.alert('Запрос принят: '+ref.partnerName+
      '\nЭтап: '+({import:'импорт',create:'создание встреч',deliver:'передача ссылок',done:'завершено'}[job.phase])+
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
      latest.status='paused';mtsPartnerOnboardSave_(latest);
      mtsPartnerOnboardTriggers_(mtsPartnerOnboardJobs_().some(mtsPartnerOnboardRunnable_));
      mtsPartnerOnboardAudit_(latest,latest.phase,'приостановлено','Остановлены будущие порции только этого партнёра');
    }finally{lock.releaseLock();}
    ui.alert('Обработка '+ref.partnerName+' приостановлена. Для возобновления выберите этого партнёра.');
  }catch(e){mtsRoomsError_(e);}
}
