'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const vm=require('node:vm');
const fs=require('node:fs');
const path=require('node:path');

function scenario() {
  const props=new Map(),calls=[],triggers=[],audit=[];
  const sandbox={
    Logger:{log(){}},
    mtsAuditWrite_:(...args)=>{audit.push(args);return true;},
    Utilities:{getUuid:()=>String(calls.length+1)},
    LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock(){}})},
    PropertiesService:{getScriptProperties:()=>({
      getProperties:()=>Object.fromEntries(props),
      getProperty:k=>props.get(k)||'',
      setProperty:(k,v)=>props.set(k,v),
      deleteProperty:k=>props.delete(k)
    })},
    ScriptApp:{
      getProjectTriggers:()=>triggers.slice(),
      deleteTrigger:t=>{const i=triggers.indexOf(t);if(i>=0)triggers.splice(i,1);},
      newTrigger:handler=>({timeBased(){return this;},everyMinutes(n){assert.equal(n,1);return this;},
        create(){const id=String(triggers.length+1);const t={getHandlerFunction:()=>handler,getUniqueId:()=>id};triggers.push(t);return t;}})
    },
    mtsPartnerImportPlan_:opts=>{
      assert.equal(opts.partnerId,'partner-id');
      calls.push('plan');
      return {conflicts:[],warnings:[],candidates:calls.filter(c=>c==='apply').length?[]:[{partnerRow:2}]};
    },
    mtsPartnerImportApply_:(_plan,opts)=>{
      assert.equal(opts.partnerId,'partner-id');calls.push('apply');
      return {imported:1,warnings:[]};
    },
    mtsPartnerOnboardCreateBatch_:(name,row)=>{
      assert.equal(name,'Example');assert.equal(row,2);
      calls.push('create');return {created:2,nextRow:5,done:true,issues:[]};
    },
    mtsPartnerOnboardDeliverBatch_:(name,row)=>{
      assert.equal(name,'Example');assert.equal(row,2);
      calls.push('deliver');return {checked:2,nextRow:5,done:true,issues:[]};
    }
  };
  const createStub=sandbox.mtsPartnerOnboardCreateBatch_;
  const deliveryStub=sandbox.mtsPartnerOnboardDeliverBatch_;
  const c=vm.createContext(sandbox);
  vm.runInContext(fs.readFileSync(path.join(__dirname,'../src/PartnerOnboarding.js'),'utf8'),c);
  // The module declares its real handlers; replace them with isolated unit-test stubs.
  c.mtsPartnerOnboardCreateBatch_=createStub;
  c.mtsPartnerOnboardDeliverBatch_=deliveryStub;
  c.mtsPartnerOnboardSave_({partnerId:'partner-id',partnerName:'Example',
    phase:'import',status:'pending',imported:0,created:0,verified:0,
    createRow:2,deliverRow:2,issues:[]});
  return {c,props,triggers,calls,audit};
}

test('one partner: import, create, verify delivery are separated and resumable',()=>{
  const s=scenario();
  let result=s.c.mtsPartnerOnboardContinue();
  assert.equal(result.phase,'import');
  assert.equal(result.imported,1);
  assert.equal(s.triggers.length,1);
  result=s.c.mtsPartnerOnboardContinue();
  assert.equal(result.phase,'create');
  assert.equal(result.created,0);
  result=s.c.mtsPartnerOnboardContinue();
  assert.equal(result.phase,'deliver');
  assert.equal(result.created,2);
  result=s.c.mtsPartnerOnboardContinue();
  assert.equal(result.status,'complete');
  assert.equal(result.verified,2);
  assert.equal(s.triggers.length,0);
  assert.equal(s.calls.filter(c=>c==='apply').length,1);
  assert.equal(s.calls.filter(c=>c==='create').length,1);
  assert.equal(s.calls.filter(c=>c==='deliver').length,1);
  const replay=s.c.mtsPartnerOnboardContinue();
  assert.equal(replay.skipped,true);
  assert.equal(s.calls.filter(c=>c==='create').length,1);
});

test('paused onboarding never imports or creates meetings',()=>{
  const s=scenario();
  const state=s.c.mtsPartnerOnboardRead_();
  state.status='paused';
  s.c.mtsPartnerOnboardSave_(state);
  const result=s.c.mtsPartnerOnboardContinue();
  assert.equal(result.skipped,true);
  assert.equal(s.calls.length,0);
});

test('a conflict stops before import or meeting API',()=>{
  const s=scenario();
  s.c.mtsPartnerImportPlan_=()=>({conflicts:['duplicate link'],candidates:[]});
  assert.throws(()=>s.c.mtsPartnerOnboardContinue(),/Конфликты импорта/);
  assert.equal(s.c.mtsPartnerOnboardRead_().status,'error');
  assert.equal(s.calls.filter(c=>c==='apply'||c==='create').length,0);
  assert.equal(s.triggers.length,0);
});

test('unreadable partner sheet is an error, never a clean zero-row completion',()=>{
  const s=scenario();
  s.c.mtsPartnerImportPlan_=()=>({
    candidates:[],conflicts:[],
    diagnostics:{sourcesRead:0,sourceFailures:1,missingColumns:0,sourceRows:0},
    warnings:['Example: не удалось прочитать источник: Нет листа']
  });
  assert.throws(()=>s.c.mtsPartnerOnboardContinue(),/Невозможно продолжить импорт/);
  assert.equal(s.c.mtsPartnerOnboardRead_().status,'error');
  assert.equal(s.calls.filter(c=>c==='create').length,0);
  assert.ok(s.audit.some(entry=>entry[3]==='ошибка'));
});

test('readable empty partner sheet is reported with warning in the shared audit',()=>{
  const s=scenario();
  s.c.mtsPartnerImportPlan_=()=>({
    candidates:[],conflicts:[],warnings:[],
    diagnostics:{sourcesRead:1,sourceFailures:0,missingColumns:0,
      sourceRows:0,rowsWithData:0,existingMasterRows:0}
  });
  const result=s.c.mtsPartnerOnboardContinue();
  assert.equal(result.phase,'create');
  assert.match(result.issues.join(' '),/0 строк данных/);
  assert.ok(s.audit.some(entry=>String(entry[4]).includes('строк источника 0')));
  assert.equal(s.calls.filter(c=>c==='create').length,0);
});

test('missing source columns are warnings and onboarding continues with usable master rows',()=>{
  const s=scenario();
  s.c.mtsPartnerImportPlan_=()=>({
    candidates:[],conflicts:[],
    diagnostics:{sourcesRead:1,sourceFailures:0,missingColumns:1,sourceRows:3,deliverySources:0},
    warnings:['Example: часть полей не сопоставлена.']
  });
  const result=s.c.mtsPartnerOnboardContinue();
  assert.equal(result.phase,'create');
  assert.equal(result.deliveryAvailable,false);
  assert.equal(result.status,'pending');
  assert.match(result.issues.join(' '),/не сопоставлена/);
  const completed=s.c.mtsPartnerOnboardContinue();
  assert.equal(completed.phase,'done');
  assert.equal(completed.created,2);
  assert.equal(s.calls.includes('deliver'),false);
});

test('master-only partner skips import and link delivery but still creates meetings',()=>{
  const s=scenario();
  s.c.mtsPartnerImportPlan_=()=>({
    candidates:[],conflicts:[],warnings:[],
    diagnostics:{sourcesRead:0,sourcesSkipped:1,sourceFailures:0,
      missingColumns:0,sourceRows:0,rowsWithData:0,existingMasterRows:3}
  });
  let result=s.c.mtsPartnerOnboardContinue();
  assert.equal(result.phase,'create');
  assert.equal(result.sourceAvailable,false);
  assert.equal(result.status,'pending');
  assert.ok(s.audit.some(entry=>String(entry[4]).includes('Нет внешней таблицы')));
  result=s.c.mtsPartnerOnboardContinue();
  assert.equal(result.phase,'done');
  assert.equal(result.status,'complete');
  assert.equal(result.created,2);
  assert.equal(result.verified,0);
  assert.equal(s.calls.filter(x=>x==='deliver').length,0);
  assert.equal(s.triggers.length,0);
});

test('legacy RTK checkpoint survives new partner enqueue and partners rotate independently',()=>{
 const s=scenario(),legacy=s.c.mtsPartnerOnboardRead_('partner-id');
 s.props.clear();s.props.set('MTS_PARTNER_ONBOARD_V1',JSON.stringify(legacy));
 s.c.mtsPartnerOnboardSave_({partnerId:'other-id',partnerName:'Other',phase:'import',status:'pending',imported:0,created:0,verified:0,createRow:2,deliverRow:2,issues:[]});
 assert.equal(s.c.mtsPartnerOnboardJobs_().length,2);
 const ids=[];
 s.c.mtsPartnerImportPlan_=opts=>{ids.push(opts.partnerId);return {conflicts:[],warnings:[],candidates:[]};};
 assert.equal(s.c.mtsPartnerOnboardContinue().partnerId,'other-id');
 assert.equal(s.c.mtsPartnerOnboardContinue().partnerId,'partner-id');
 assert.deepEqual(ids,['other-id','partner-id']);
 assert.equal(s.c.mtsPartnerOnboardRead_('other-id').phase,'create');
 assert.equal(s.c.mtsPartnerOnboardRead_('partner-id').phase,'create');
 assert.equal(s.triggers.length,1);
});
test('a failed partner does not stop another pending job or its recurring trigger',()=>{
 const s=scenario();
 s.c.mtsPartnerOnboardSave_({partnerId:'z-other',partnerName:'Other',phase:'import',status:'pending',imported:0,created:0,verified:0,createRow:2,deliverRow:2,issues:[]});
 s.c.mtsPartnerImportPlan_=opts=>opts.partnerId==='partner-id'?{conflicts:['problem'],candidates:[]}:{conflicts:[],warnings:[],candidates:[]};
 assert.throws(()=>s.c.mtsPartnerOnboardContinue(),/Конфликты/);
 assert.equal(s.triggers.length,1);
 assert.equal(s.c.mtsPartnerOnboardContinue().partnerId,'z-other');
 assert.equal(s.c.mtsPartnerOnboardRead_('partner-id').status,'error');
});
test('temporary contention defers a partner rather than stopping the queue',()=>{
 const s=scenario();
 s.c.mtsPartnerImportApply_=()=>{throw Error('Импорт: другая операция выполняется.');};
 assert.equal(s.c.mtsPartnerOnboardContinue().status,'pending');
 assert.equal(s.triggers.length,1);
});
test('menu queues another partner while an unrelated partner has an active lease',()=>{
 const s=scenario();
 s.c.mtsPartnerOnboardSelection_=()=>({partnerId:'other',partnerName:'Other',tableId:'source'});
 s.c.SpreadsheetApp={getUi:()=>({alert:()=>1,ButtonSet:{YES_NO:0},Button:{YES:1}})};
 s.props.set('MTS_PARTNER_ONBOARD_LEASE_V1',JSON.stringify({id:'run',partnerId:'partner-id',until:Date.now()+60000}));
 const job=s.c.mtsPartnerOnboardFromMenu();
 assert.equal(job.partnerId,'other');assert.equal(job.status,'pending');
 assert.equal(s.c.mtsPartnerOnboardRead_('partner-id').status,'pending');
 assert.equal(s.calls.length,0);assert.equal(s.triggers.length,1);
});

test('explicit restart rescans source instead of continuing a stale create cursor',()=>{
 const s=scenario(),old=s.c.mtsPartnerOnboardRead_('partner-id');
 old.phase='create';old.createRow=900;s.c.mtsPartnerOnboardSave_(old);
 const job=s.c.mtsPartnerOnboardEnqueueLocked_({partnerId:'partner-id',partnerName:'Example',tableId:'source'},'manual',true);
 assert.equal(job.phase,'import');assert.equal(job.createRow,2);
 assert.equal(s.c.mtsPartnerOnboardContinue().imported,1);
});
test('a restart requested during a running batch is applied after it, without losing other jobs',()=>{
 const s=scenario(),old=s.c.mtsPartnerOnboardRead_('partner-id');
 old.phase='create';s.c.mtsPartnerOnboardSave_(old);
 s.props.set('MTS_PARTNER_ONBOARD_LEASE_V1',JSON.stringify({id:'run',partnerId:'partner-id',until:Date.now()+60000}));
 const queued=s.c.mtsPartnerOnboardEnqueueLocked_({partnerId:'partner-id',partnerName:'Example',tableId:'source'},'manual',true);
 assert.ok(queued.refreshRequested);
 s.c.mtsPartnerOnboardFinishBatch_({...old,phase:'deliver',status:'pending'},{id:'run'});
 assert.equal(s.c.mtsPartnerOnboardRead_('partner-id').phase,'import');
});
test('manual and cycle jobs run the same import/sync/create pipeline',()=>{
 const s=scenario();
 const ref={partnerId:'partner-id',partnerName:'Example',tableId:'source'};
 s.c.mtsPartnerEntries_=()=>[ref];s.c.SpreadsheetApp={getActiveSpreadsheet:()=>({})};
 s.c.mtsPartnerOnboardEnqueueLocked_(ref,'manual',true);
 s.c.mtsPartnerRun_=opts=>{assert.equal(opts.partnerId,'partner-id');assert.equal(opts.from,0);s.calls.push('sync');return {conflicts:[],applied:2,scanned:1,total:1,next:null};};
 assert.equal(s.c.mtsPartnerOnboardContinue().phase,'import');
 assert.equal(s.c.mtsPartnerOnboardContinue().phase,'sync');
 assert.equal(s.c.mtsPartnerOnboardContinue().phase,'create');
 assert.equal(s.c.mtsPartnerOnboardContinue().phase,'deliver');
 assert.equal(s.c.mtsPartnerOnboardContinue().phase,'done');
 assert.ok(s.calls.indexOf('sync')<s.calls.indexOf('create'));
 const queued=s.c.mtsPartnerOnboardQueueCycle_('manual');
 assert.equal(queued.length,1);assert.equal(s.c.mtsPartnerOnboardRead_('partner-id').phase,'import');
});
test('a stale saved name is resolved from the stable registry ID before any create',()=>{
 const s=scenario();
 const old=s.c.mtsPartnerOnboardRead_('partner-id');old.phase='create';old.partnerName='Wrong';s.c.mtsPartnerOnboardSave_(old);
 s.c.SpreadsheetApp={getActiveSpreadsheet:()=>({})};
 s.c.mtsPartnerEntries_=()=>[{partnerId:'partner-id',partnerName:'Example',tableId:'source'}];
 assert.equal(s.c.mtsPartnerOnboardContinue().partnerName,'Example');
 assert.ok(s.calls.includes('apply'));assert.ok(!s.calls.includes('create'));
});

test('scheduled jobs never run when global automation is disabled, explicit manual launch takes over',()=>{
 const s=scenario();
 const ref={partnerId:'partner-id',partnerName:'Example',tableId:'source'};
 let job=s.c.mtsPartnerOnboardEnqueueLocked_(ref,'scheduled',false);
 assert.equal(job.mode,'scheduled');
 assert.equal(s.c.mtsPartnerOnboardContinue().skipped,true);
 assert.equal(s.calls.length,0);
 job=s.c.mtsPartnerOnboardEnqueueLocked_(ref,'manual',true);
 assert.equal(job.phase,'import');
 assert.equal(s.c.mtsPartnerOnboardContinue().imported,1);
});
