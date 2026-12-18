'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs'),vm=require('node:vm'),path=require('node:path');

const source=fs.readFileSync(path.join(__dirname,'../src/AutomationControl.js'),'utf8');
function fixture({existing=[],properties={},hour=10,weekday=true,failCreation=false,meetingsEnabled=true}={}){
 const propMap=new Map(Object.entries({
  MTS_MASTER_SHEET:'Основной лист',MTS_TOKEN:'secret-token',MTS_YANDEX_TOKEN:'secret-yandex',
  MTS_RECORD_DELETE_ENABLED:'false',...properties
 }));
 const triggers=existing.map((handler,i)=>({handler,id:i,getHandlerFunction(){return this.handler;}}));
 const deleted=[],created=[],calls=[],dialogs=[];
 const book={getSheetByName:name=>name==='Основной лист'?{}:null};
 const props={getProperty:k=>propMap.get(k)||'',
  setProperty:(k,v)=>{propMap.set(k,v);calls.push('flag:'+k+'='+v);},
  deleteProperty:k=>propMap.delete(k)};
 const ui={ButtonSet:{YES_NO:'YN'},Button:{YES:'YES'},confirmResult:'YES',
  alert:(...args)=>{dialogs.push(args);return args.length>1?ui.confirmResult:undefined;}};
 const api={
   getProjectTriggers:()=>triggers.slice(),
   deleteTrigger:t=>{
     deleted.push(t.handler);
     const index=triggers.indexOf(t);if(index>=0)triggers.splice(index,1);
   },
   newTrigger:handler=>{
     if(failCreation)throw Error('Cannot create triggers');
     return {timeBased(){return this;},everyDays(){return this;},
      atHour(){return this;},nearMinute(){return this;},inTimezone(){return this;},
      everyMinutes(n){assert.equal(n,10);return this;},
      create(){
       const t={handler,getHandlerFunction(){return this.handler;}};
       triggers.push(t);created.push(handler);return t;
      }};
   }
 };
 const sandbox={
  PropertiesService:{getScriptProperties:()=>props},
  SpreadsheetApp:{getActiveSpreadsheet:()=>book,getUi:()=>ui},
  LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock(){}})},
  ScriptApp:api,MTS_CYCLE:{pauseKey:'MTS_CYCLE_PAUSED'},
  mtsRecordingScheduleWindow_:()=>weekday&&hour>=9&&hour<18,
   mtsRecordingScheduleAllowed_:()=>meetingsEnabled,
  mtsCycleRun_:args=>{calls.push('cycle');return {mode:args.mode};},
  mtsRoomsError_:e=>{throw e;}
 };
 const ctx=vm.createContext(sandbox);
 vm.runInContext(source,ctx);
 return {ctx,propMap,triggers,created,deleted,calls,dialogs,ui};
}
test('setup creates four automation handlers including daily partner monitor and enables required gates',()=>{
 const f=fixture();
 const before=f.ctx.mtsUnifiedSnapshot_();
 assert.equal(before.configured,false);
 const state=f.ctx.mtsUnifiedInstall_();
 assert.equal(state.configured,true);
 assert.deepEqual(f.created,['mtsUnifiedMorning','mtsUnifiedAfternoon','mtsRecordingSchedulePoll','mtsMonitorDaily']);
 assert.equal(f.triggers.length,4);
 for(const key of Array.from(vm.runInContext('MTS_UNIFIED_SCHEDULE.flags',f.ctx)))
   assert.equal(f.propMap.get(key),'true',key);
 assert.equal(f.propMap.get('MTS_AUTO_PUBLIC_YANDEX'),'false');
 assert.equal(f.propMap.get('MTS_RECORD_DELETE_ENABLED'),'false',
  'never enable irreversible deletion');
 const again=f.ctx.mtsUnifiedInstall_();
 assert.equal(again.configured,true);
 assert.equal(f.created.length,4,'idempotent installation');
 assert.deepEqual(f.calls.filter(x=>x==='cycle'),[],
  'installing a schedule never runs the pipeline');
});
test('legacy migration only removes known triggers and duplicate owned poll trigger',()=>{
 const f=fixture({existing:[
  'mtsAutoDaily','mtsCycleScheduled','mtsRecordingScheduleMorning',
  'mtsRecordingScheduleAfternoon','mtsRecordingSchedulePoll',
  'mtsRecordingSchedulePoll','unrelatedUserJob'
 ]});
 f.ctx.mtsUnifiedInstall_();
 assert.equal(f.ctx.mtsUnifiedSnapshot_().configured,true);
 assert.deepEqual(f.triggers.map(t=>t.handler).sort(),[
  'mtsRecordingSchedulePoll','mtsUnifiedAfternoon','mtsUnifiedMorning','mtsMonitorDaily','unrelatedUserJob'
 ].sort());
 assert.deepEqual(f.deleted.sort(),[
  'mtsAutoDaily','mtsCycleScheduled','mtsRecordingScheduleMorning',
  'mtsRecordingScheduleAfternoon','mtsRecordingSchedulePoll'
 ].sort());
});
test('missing credentials or paused cycle blocks all changes before trigger manipulation',()=>{
 for(const properties of [
  {MTS_MASTER_SHEET:''},{MTS_TOKEN:''},{MTS_YANDEX_TOKEN:''},
  {MTS_CYCLE_PAUSED:'true'}
 ]){
  const f=fixture({properties,existing:['mtsAutoDaily']});
  assert.throws(()=>f.ctx.mtsUnifiedInstall_());
  assert.deepEqual(f.deleted,[]);
  assert.deepEqual(f.created,[]);
  assert.equal(f.triggers.length,1);
  assert.equal(f.propMap.get('MTS_RECORD_DELETE_ENABLED'),'false');
 }
});
test('trigger creation failure rolls back newly created triggers and leaves flags disabled',()=>{
 const f=fixture({failCreation:true});
 assert.throws(()=>f.ctx.mtsUnifiedInstall_(),/Cannot create/);
 assert.deepEqual(f.triggers,[]);
 assert.equal(f.propMap.get('MTS_AUTO_ENABLED'),undefined);
});
test('the scheduling handlers skip weekends, nights, and disabled gates',()=>{
 const night=fixture({hour:18}),weekend=fixture({weekday:false});
 assert.equal(night.ctx.mtsUnifiedMorning().skipped,true);
 assert.equal(weekend.ctx.mtsUnifiedAfternoon().skipped,true);
 assert.equal(night.calls.length,0);
 const off=fixture();
 assert.equal(off.ctx.mtsUnifiedMorning().skipped,true);
 off.ctx.mtsUnifiedInstall_();
 assert.equal(off.ctx.mtsUnifiedMorning().mode,'scheduled');
 assert.equal(off.ctx.mtsUnifiedAfternoon().mode,'scheduled');
 assert.equal(off.calls.filter(x=>x==='cycle').length,2);
});
test('setup menu confirmation stops before any change; status exposes only settings names',()=>{
 const f=fixture();
 f.ui.confirmResult='NO';
 f.ctx.mtsUnifiedSetupFromMenu();
 assert.equal(f.triggers.length,0);
 assert.equal(f.calls.length,0);
 f.ctx.mtsUnifiedStatusFromMenu();
 const report=f.dialogs.at(-1)[0];
 assert.match(report,/ТРЕБУЕТ ПРОВЕРКИ/);
 assert.doesNotMatch(report,/secret-token|secret-yandex/);
});
test('disable leaves unknown user triggers untouched and never deletes meeting or MTS recordings',()=>{
 const f=fixture({existing:['unrelatedUserJob']});
 f.ctx.mtsUnifiedInstall_();
 f.ctx.mtsUnifiedDisableFromMenu();
 assert.equal(f.triggers.length,1);
 assert.equal(f.triggers[0].handler,'unrelatedUserJob');
 for(const name of ['MTS_AUTO_ENABLED','MTS_RECORD_SCHEDULE_ENABLED','MTS_CYCLE_SCHEDULE_ENABLED'])
  assert.equal(f.propMap.get(name),'false');
 assert.equal(f.propMap.get('MTS_RECORD_DELETE_ENABLED'),'false');
});
test('every menu action has exactly one home and resolves to real GAS function',()=>{
 const dir=path.join(__dirname,'../src');
 const menu=fs.readFileSync(path.join(dir,'Menu.js'),'utf8');
 const entries=[...menu.matchAll(/\.addItem\([^\n]*?,\s*'([a-zA-Z]\w+)'\)/g)].map(m=>m[1]);
 const funcs=new Map();
 for(const file of fs.readdirSync(dir).filter(f=>/\.(?:js|gs)$/i.test(f))){
  const s=fs.readFileSync(path.join(dir,file),'utf8');
  for(const m of s.matchAll(/\bfunction\s+([a-zA-Z]\w+)\s*\(/g)){
    const list=funcs.get(m[1])||[];
    list.push(file);funcs.set(m[1],list);
  }
 }
 assert.ok(entries.length>=55,'all old tasks should be represented');
 assert.equal(new Set(entries).size,entries.length,'no menu function appears in two sections');
 for(const fn of entries)assert.ok(funcs.has(fn),'unknown menu function: '+fn);
 const automation=menu.slice(menu.indexOf("const automation="),menu.indexOf("const repair="));
 assert.match(automation,/mtsCycleShowStatus/);
 assert.match(automation,/mtsCycleRunFromMenu/);
 assert.doesNotMatch(automation,/mtsPartnersApplySelected|mtsBulkConvertSelected|mtsUnifiedSetupFromMenu|mtsDispatchOpen/);
 const settings=menu.slice(menu.indexOf('const settings='),menu.indexOf('const diagnostics='));
 assert.match(settings,/mtsRecLayoutSetupFromMenu/);
 assert.match(settings,/mtsUnifiedStatusFromMenu/);
 assert.match(settings,/mtsUnifiedSetupFromMenu/);
 assert.match(settings,/mtsDispatchOpen/);
 assert.doesNotMatch(settings,/mtsBulkCreateSelected|mtsRecDeleteSelected/);
});

test('disabling scheduled meeting cycles does not recreate or remove triggers',()=>{
  const f=fixture({meetingsEnabled:false});
  f.ctx.mtsUnifiedInstall_();
  assert.equal(f.ctx.mtsUnifiedMorning().skipped,true);
  assert.equal(f.ctx.mtsUnifiedAfternoon().skipped,true);
  assert.equal(f.triggers.length,4);
  assert.equal(f.calls.filter(x=>x==='cycle').length,0);
});
