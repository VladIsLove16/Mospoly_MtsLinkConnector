'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const path=require('node:path');
const vm=require('node:vm');
const crypto=require('node:crypto');
function fixture(){
  const props=new Map(),triggers=[],audit=[],calls=[];
  let blocked=true,held=false,meta=false,seq=0;
  const values=[{rid:'101',sid:'201'},{rid:'102',sid:'202'}];
  const main={getSheetId:()=>1,getName:()=> 'МТС Записи',getLastRow:()=>3};
  const commission={getSheetId:()=>2,getName:()=> 'Комиссионные записи',getLastRow:()=>3};
  const archive={getSheetId:()=>3,getName:()=> 'МТС Архив записей',getLastRow:()=>3};
  const book={getId:()=> 'book',getSheets:()=>[main,commission,archive]};
  const cv={link:'https://my.mts-link.ru/j/alias/333',id:'9001',status:'canceled'};
  const c=vm.createContext({
    Logger:{log(){}},
    Utilities:{getUuid:()=>String(++seq),DigestAlgorithm:{SHA_256:'sha'},computeDigest:(_a,b)=>crypto.createHash('sha256').update(b).digest(),base64EncodeWebSafe:b=>b.toString('base64url')},
    PropertiesService:{getScriptProperties:()=>({
      getProperties:()=>Object.fromEntries(props),getProperty:k=>props.get(k)||null,setProperty:(k,v)=>props.set(k,v),deleteProperty:k=>props.delete(k)
    })},
    LockService:{
      getScriptLock:()=>({tryLock:()=>{if(blocked||held)return false;held=true;return true;},releaseLock:()=>{held=false;}}),
      getDocumentLock:()=>({tryLock:()=>{if(meta)return false;meta=true;return true;},releaseLock:()=>{meta=false;}})
    },
    ScriptApp:{getProjectTriggers:()=>triggers.slice(),deleteTrigger:t=>triggers.splice(triggers.indexOf(t),1),
      newTrigger:name=>({timeBased:()=>({everyMinutes:n=>({create:()=>{const t={n,getHandlerFunction:()=>name};triggers.push(t);return t;}})})})},
    SpreadsheetApp:{openById:id=>{assert.equal(id,'book');return book;}},
    MTS_REC:{sheetName:'МТС Записи'},MTS_COMMISSION:{sheet:'Комиссионные записи'},
    mtsAuditWrite_:(...args)=>{audit.push(args);return true;},
    mtsBulkCreateEncode_:rows=>rows.join(','),
    mtsBulkCreateDecode_:rows=>rows.split(',').map(Number),
    mtsRecContext_:(sh,row)=>({get:k=>sh===commission?
      {'МТС: исходная ссылка':cv.link,'ID конвертации':cv.id,'Статус конвертации':cv.status}[k]||'':
      {'ID записи':values[row-2].rid,'ID сессии':values[row-2].sid}[k]||''}),
    mtsBulkConvertLocked_:selected=>{assert.equal(held,true);calls.push(['main',Array.from(selected.rows)]);return {started:1,skipped:0,issues:[],reasons:[]};},
    mtsCommissionSource_:ctx=>ctx.get('МТС: исходная ссылка'),
    mtsCommissionRunLocked_:(_book,sh,plan,action)=>{assert.equal(held,true);assert.equal(sh,commission);assert.equal(action,'convert');calls.push(['commission',plan.rows[0].retryCanceledId]);return {stats:{started:1},retry:[],errors:[]};},
    mtsArchiveQueueRegisterLocked_:(_book,sh,payload)=>{assert.equal(held,true);assert.equal(sh,archive);calls.push(['archive',payload.hash]);return {id:'archive-id'};}
  });
  vm.runInContext(fs.readFileSync(path.resolve(__dirname,'../src/ManualConversionQueue.js'),'utf8'),c);
  const enqueueMain=()=>c.mtsManualConversionEnqueue_('main',book,main,c.mtsManualConversionMainPayload_({sh:main,rows:[2,3]}),2);
  const enqueueCommission=()=>c.mtsManualConversionEnqueue_('commission',book,commission,{rows:[{row:2,link:cv.link,retryCanceledId:cv.id}]},1);
  return {c,props,triggers,audit,calls,values,cv,enqueueMain,enqueueCommission,
    enqueueArchive:()=>c.mtsManualConversionEnqueue_('archive',book,archive,{hash:'hash',last:3,ranges:null,probe:false},2),
    free:()=>{blocked=false;},block:()=>{blocked=true;}};
}
test('confirmed command is persisted during lock contention and processed once after release',()=>{
  const f=fixture(),job=f.enqueueMain();
  assert.equal(job.queued,true);
  assert.equal(f.triggers.length,1);
  assert.equal(f.c.mtsManualConversionTick().busy,true);
  assert.equal(f.calls.length,0);
  assert.equal(f.enqueueMain().duplicate,true);
  assert.equal(f.c.mtsManualConversionJobs_().length,1);
  f.free();
  assert.equal(f.c.mtsManualConversionTick().complete,true);
  assert.deepEqual(f.calls,[['main',[2,3]]]);
  assert.equal(f.triggers.length,0);
  assert.equal(f.c.mtsManualConversionJobs_().length,0);
  assert.equal(f.c.mtsManualConversionTick().skipped,true);
  assert.equal(f.calls.length,1);
});
test('all three registry requests share one trigger and execute in order under ScriptLock',()=>{
  const f=fixture();f.enqueueMain();f.enqueueCommission();f.enqueueArchive();
  assert.equal(f.triggers.length,1);
  f.free();
  for(let i=0;i<3;i++)assert.equal(f.c.mtsManualConversionTick().complete,true);
  assert.deepEqual(f.calls.map(x=>x[0]).sort(),['archive','commission','main']);
  assert.equal(f.triggers.length,0);
});
test('deferred original selection and canceled identity are revalidated before any work',()=>{
  const f=fixture();f.enqueueMain();f.enqueueCommission();
  f.values[0].rid='999';f.cv.id='9002';f.free();
  for(let i=0;i<2;i++)assert.equal(f.c.mtsManualConversionTick().error,true);
  assert.equal(f.calls.length,0);
  assert.equal(f.c.mtsManualConversionJobs_().filter(j=>j.status==='error').length,2);
  assert.equal(f.triggers.length,0);
});
test('interrupted claimed command is never replayed',()=>{
  const f=fixture();f.enqueueMain();
  const job=f.c.mtsManualConversionJobs_()[0];job.status='running';f.c.mtsManualConversionSave_(job);
  f.free();
  assert.equal(f.c.mtsManualConversionTick().skipped,true);
  assert.equal(f.calls.length,0);
  assert.equal(f.c.mtsManualConversionJobs_()[0].status,'error');
  assert.match(f.c.mtsManualConversionJobs_()[0].detail,/Автоповтор запрещён/);
});
test('operator can cancel pending jobs without touching already running job',()=>{
  const f=fixture();f.enqueueMain();f.enqueueCommission();
  const job=f.c.mtsManualConversionJobs_().find(j=>j.kind==='main');job.status='running';f.c.mtsManualConversionSave_(job);
  assert.equal(f.c.mtsManualConversionCancel_(),1);
  assert.equal(f.c.mtsManualConversionJobs_().length,1);
  assert.equal(f.c.mtsManualConversionJobs_()[0].kind,'main');
  assert.equal(f.triggers.length,1);
});
