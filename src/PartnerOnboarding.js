/**
 * A bounded, resumable three-step onboarding for ONE partner selected in
 * "МТС Партнёры": import -> create meetings -> verify/link delivery.
 * Never deletes meetings, records or partner data.
 */
const MTS_PARTNER_ONBOARD=Object.freeze({
  key:'MTS_PARTNER_ONBOARD_V1',
  leaseKey:'MTS_PARTNER_ONBOARD_LEASE_V1',
  handler:'mtsPartnerOnboardContinue',
  deliverBatch:10,
  delayMs:120000,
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

function mtsPartnerOnboardRead_(){
  const raw=PropertiesService.getScriptProperties().getProperty(MTS_PARTNER_ONBOARD.key);
  if(!raw)return null;
  let state;
  try{state=JSON.parse(raw);}catch(_){throw Error('Повреждено состояние подключения партнёра.');}
  if(!state||!state.partnerId||!['import','create','deliver','done'].includes(state.phase))
    throw Error('Некорректное состояние подключения партнёра.');
  return state;
}
function mtsPartnerOnboardSave_(state){
  PropertiesService.getScriptProperties().setProperty(MTS_PARTNER_ONBOARD.key,JSON.stringify(state));
}
function mtsPartnerOnboardTriggers_(enable){
  for(const t of ScriptApp.getProjectTriggers())
    if(t.getHandlerFunction()===MTS_PARTNER_ONBOARD.handler)ScriptApp.deleteTrigger(t);
  if(enable)ScriptApp.newTrigger(MTS_PARTNER_ONBOARD.handler).timeBased()
    .after(MTS_PARTNER_ONBOARD.delayMs).create();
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
  if(!lock.tryLock(30000))throw Error('Создание встреч: другая операция выполняется.');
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
  if(!lock.tryLock(30000))throw Error('Передача ссылок: другая операция выполняется.');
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
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(10000))return {skipped:true,reason:'Выполняется другая операция'};
  let lease;
  try{
    const old=JSON.parse(props.getProperty(leaseKey)||'null');
    if(old&&old.until>Date.now())return {skipped:true,reason:'Подключение уже выполняется'};
    lease={id:Utilities.getUuid(),until:Date.now()+5*60000};
    props.setProperty(leaseKey,JSON.stringify(lease));
  }finally{lock.releaseLock();}
  let job=null;
  try{
    job=mtsPartnerOnboardRead_();
    if(!job||job.phase==='done'||job.status==='paused')return {skipped:true};
    job.status='running';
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
    mtsPartnerOnboardSave_(job);
    mtsPartnerOnboardTriggers_(job.phase!=='done');
    mtsPartnerOnboardAudit_(job,stage,job.status,detail+
      '; следующий этап '+job.phase+'; предупреждений в журнале '+(job.issues||[]).length);
    return job;
  }catch(e){
    if(job){
      job.status='error';job.lastError=String(e.message||e).slice(0,1000);
      mtsPartnerOnboardSave_(job);
      mtsPartnerOnboardAudit_(job,job.phase,'ошибка',job.lastError);
    }
    mtsPartnerOnboardTriggers_(false);
    throw e;
  }finally{
    const unlock=LockService.getScriptLock();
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
    const ref=mtsPartnerOnboardSelection_(),prior=mtsPartnerOnboardRead_();
    if(prior&&prior.phase!=='done'&&prior.partnerId!==ref.partnerId)
      throw Error('Сначала завершите или остановите подключение партнёра «'+prior.partnerName+'».');
    const plan=mtsPartnerImportPlan_({partnerId:ref.partnerId});
    if(plan.conflicts.length)throw Error('Импорт блокируют конфликты: '+plan.conflicts.slice(0,5).join('; '));
    mtsPartnerOnboardValidateImport_(plan);
    const continuing=prior&&prior.partnerId===ref.partnerId&&prior.phase!=='done';
    if(ui.alert('Обработать партнёра: '+ref.partnerName,
      (continuing?'Продолжить существующее подключение?':'Начать подключение?')+
      (ref.tableId?'\n1. Импорт новых строк (порциями по 120).':
        '\n1. Без внешней таблицы: работаем со строками основного листа.')+
      '\n2. Создание постоянных встреч (по времени выполнения, с автопродолжением).'+
      (ref.tableId&&plan.diagnostics?.deliverySources!==0?'\n3. Проверка/повтор передачи ссылок.':
        '\n3. Передача во внешнюю таблицу не требуется.')+
      '\nНовых строк сейчас: '+plan.candidates.length+
      (plan.remaining?'; далее: '+plan.remaining:'')+
      '; строк источника: '+(plan.diagnostics?.sourceRows??'?')+
      '; объединённых значений восстановлено: '+(plan.diagnostics?.mergedValuesExpanded??'?')+
      '; уже в основном листе: '+(plan.diagnostics?.existingMasterRows??'?')+
      '; предупреждений: '+plan.warnings.length+
      '\nВозможны уведомления преподавателям. Файлы и встречи не удаляются.',
      ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
    const job=continuing?prior:{
      id:'partner-'+Utilities.getUuid(),partnerId:ref.partnerId,partnerName:ref.partnerName,phase:'import',
      status:'pending',imported:0,created:0,verified:0,
      createRow:2,deliverRow:2,sourceAvailable:!!ref.tableId,
      issues:[],startedAt:new Date().toISOString()
    };
    job.status='pending';delete job.lastError;
    mtsPartnerOnboardSave_(job);
    if(!continuing)mtsPartnerOnboardAudit_(job,'подключение','начато',
      'Запуск вручную; новых строк '+plan.candidates.length);
    const result=mtsPartnerOnboardContinue();
    ui.alert('Обработка партнёра: '+ref.partnerName+
      '\nСтатус: '+(result.status||result.reason||'запущена')+
      '\nДальнейшая обработка — автоматически по порциям.'+
      '\nПодробности и ошибки — на листе «МТС Журнал».');
  }catch(e){mtsRoomsError_(e);}
}
function mtsPartnerOnboardPauseFromMenu(){
  const ui=SpreadsheetApp.getUi(),s=mtsPartnerOnboardRead_();
  if(!s||s.phase==='done'){ui.alert('Нет активного подключения.');return;}
  if(ui.alert('Остановить обработку партнёра «'+s.partnerName+'»?',
    'Новые продолжения будут отменены. Уже выполненные операции не откатываются.',
    ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
  s.status='paused';mtsPartnerOnboardSave_(s);
  mtsPartnerOnboardTriggers_(false);
  mtsPartnerOnboardAudit_(s,s.phase,'приостановлено','Остановлены будущие продолжения');
  ui.alert('Подключение приостановлено. Для возобновления выберите партнёра в реестре.');
}
