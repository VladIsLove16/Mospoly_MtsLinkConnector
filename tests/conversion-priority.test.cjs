'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');
const source=fs.readFileSync(path.join(__dirname,'../src/ConversionPriority.js'),'utf8');
function fixture(){
 const props=new Map(),posts=[],ctx=vm.createContext({
  PropertiesService:{getScriptProperties:()=>({getProperty:k=>props.get(k),setProperty:(k,v)=>props.set(k,v),deleteProperty:k=>props.delete(k)})},
  mtsOrgQueueId_:v=>/^[1-9]\d*$/.test(String(v||''))?String(v):'',
  mtsArchiveMetaError_:e=>e.message,
  mtsOrgCancelRemoteState_:()=> 'waiting',
  mtsOrgCancelOne_:(_b,j)=>{posts.push(j.id);return {kind:'canceled'};},
  mtsRecPostRejection_:()=>({kind:'busy'}),mtsRecRejectionNote_:()=> 'limit',
  mtsRoomsItems_:x=>x, mtsRoomsApi_:(method,p)=>{if(method==='post'){posts.push(p);return {id:99};}return [];}
 });
 vm.runInContext(source,ctx);
 ctx.mtsPriorityLocal_=(_b,j)=>{if(j.rid==='777')throw Error('not in register');return {name:'МТС Архив записей'};};
 ctx.mtsPriorityVerify_=()=>({});
 ctx.mtsPrioritySyncNew_=(_b,s,j)=>ctx.mtsPriorityPut_(s,j,'restored','synced');
 return {ctx,posts};
}
const item=(id,rid,state='waiting')=>({id,state,fileSystem:{user:{id:5,email:'owner@example.test'},createAt:'2026-12-03T10:00:00Z'},recordFile:{id:rid,eventSession:{id:50}}});
test('snapshot excludes processing and commission; unregistered waiting stays untouched',()=>{
 const f=fixture(),s={run:'run',commission:[{rid:'300'}],jobs:[]};
 const history=[item(1,100),item(2,200,'processing'),item(3,300),item(4,777)];
 f.ctx.mtsPrioritySnapshot_({},s,history);
 assert.deepEqual(Array.from(s.jobs),['1','4']);assert.equal(s.skipped,1);
 for(const id of s.jobs)f.ctx.mtsPriorityCancel_({},s,f.ctx.mtsPriorityJob_(s,id),history);
 assert.deepEqual(f.posts,['1']);assert.equal(f.ctx.mtsPriorityJob_(s,'1').phase,'canceled');
});
test('waiting that changed to processing is not canceled',()=>{
 const f=fixture(),s={run:'r',commission:[],jobs:[]};
 const h=[item(1,100)];f.ctx.mtsPrioritySnapshot_({},s,h);
 f.ctx.mtsOrgCancelRemoteState_=()=> 'processing';
 f.ctx.mtsPriorityCancel_({},s,f.ctx.mtsPriorityJob_(s,'1'),h);
 assert.equal(f.posts.length,0);assert.equal(f.ctx.mtsPriorityJob_(s,'1').phase,'skipped');
});
test('confirmed canceled record is requeued once; ambiguous POST is never resent',()=>{
 const f=fixture(),s={run:'r'},j={id:'1',rid:'100',sid:'50',ownerId:'5',phase:'canceled'};
 f.ctx.mtsOrgCancelRemoteState_=()=> 'canceled';
 f.ctx.mtsPriorityRestoreOne_({},s,j,[]);
 assert.equal(j.newId,'99');assert.equal(j.phase,'restored');assert.equal(f.posts.length,1);
 const unknown={...j,newId:'',phase:'restore_sent'};
 assert.throws(()=>f.ctx.mtsPriorityRestoreOne_({},s,unknown,[]),/повтор POST запрещён/);
 assert.equal(f.posts.length,1);
});
test('priority barrier blocks other conversion paths until done',()=>{
 const f=fixture(),s={run:'r',phase:'commission'};
 f.ctx.mtsPrioritySave_(s);assert.throws(()=>f.ctx.mtsPriorityGuard_(),/перестановка/);
 s.phase='done';f.ctx.mtsPrioritySave_(s);assert.doesNotThrow(()=>f.ctx.mtsPriorityGuard_());
});

test('orchestration waits for all commission jobs before restoring old queue',()=>{
 const f=fixture(),ctx=f.ctx,events=[],s={run:'x',phase:'prepare',commissionId:'1',jobs:[],commission:[{rid:'300'}]};
 const sh={getSheetId:()=>1},book={getSheetByName:()=>sh};
 ctx.mtsPriorityReport_=()=>{};ctx.mtsPriorityClean_=()=>{};
 ctx.mtsArchiveExpRemote_=()=>[];
 ctx.mtsPriorityPrepare_=(_b,_sh,state)=>{events.push('prepare');state.phase='cancel';state.jobs=['1'];ctx.mtsPriorityPut_(state,{id:'1'},'planned','');};
 ctx.mtsPriorityCancel_=(_b,state,j)=>{events.push('cancel');ctx.mtsPriorityPut_(state,j,'canceled','');};
 ctx.mtsPrioritySubmitCommission_=()=>{events.push('commission deferred');};
 ctx.mtsPriorityRestoreOne_=(_b,state,j)=>{events.push('restore');ctx.mtsPriorityPut_(state,j,'restored','');};
 ctx.mtsPriorityFinish_=(_b,_sh,state)=>{events.push('done');state.phase='done';};
 ctx.mtsPriorityRun_(book,s);
 assert.deepEqual(events,['prepare','cancel','commission deferred']);assert.equal(s.phase,'commission');
 ctx.mtsPrioritySubmitCommission_=(_b,_sh,state)=>{events.push('commission accepted');state.phase='restore';};
 ctx.mtsPriorityRun_(book,s);
 assert.deepEqual(events,['prepare','cancel','commission deferred','commission accepted','restore','done']);
});
test('failed commission preflight pauses before cancellation',()=>{
 const f=fixture(),ctx=f.ctx,s={run:'x',phase:'prepare',commissionId:'1',jobs:[],commission:[]};
 ctx.mtsPriorityPrepare_=()=>{throw Error('ambiguous link');};
 ctx.mtsPriorityReport_=()=>{};ctx.mtsPriorityClean_=()=>{};
 ctx.mtsPriorityCancel_=()=>{throw Error('must never reach cancel');};
 ctx.mtsPriorityRun_({getSheetByName:()=>({getSheetId:()=>1})},s);
 assert.equal(s.phase,'prepare');assert.equal(s.paused,true);assert.match(s.error,/ambiguous/);assert.equal(f.posts.length,0);
});

test('selected waiting jobs stay queued; only earlier unselected waiting are displaced',()=>{
 const f=fixture(),h=[
  item(1,101),item(2,102),item(3,103),item(4,104),item(5,105),item(6,106,'processing')
 ];
 const targets=[{id:'2',rid:'102',sid:'50'},{id:'4',rid:'104',sid:'50'}];
 const s={run:'selected',mode:'queue',commission:[],targets,jobs:[]};
 f.ctx.mtsPrioritySnapshot_({},s,h);
 assert.deepEqual(Array.from(s.jobs),['1','3']);
 for(const id of s.jobs)f.ctx.mtsPriorityCancel_({},s,f.ctx.mtsPriorityJob_(s,id),h);
 assert.deepEqual(f.posts,['1','3']);
});
test('already first and processing selected jobs require no cancellation',()=>{
 const f=fixture(),h=[item(1,101),item(2,102),item(3,103,'processing')];
 assert.equal(f.ctx.mtsPriorityQueueBlockers_(h,[{id:'1',rid:'101',sid:'50'}]).length,0);
 assert.equal(f.ctx.mtsPriorityQueueBlockers_(h,[{id:'3',rid:'103',sid:'50'}]).length,0);
 assert.throws(()=>f.ctx.mtsPriorityQueueBlockers_(h,[{id:'2',rid:'999',sid:'50'}]),/другой записи/);
});
test('selected mode immediately restores without submitting new commission jobs',()=>{
 const f=fixture(),ctx=f.ctx,events=[],s={run:'x',mode:'queue',phase:'prepare',commission:[],targets:[],jobs:[]};
 const book={getSheetByName:()=>null};
 ctx.mtsPriorityReport_=()=>{};ctx.mtsPriorityClean_=()=>{};ctx.mtsArchiveExpRemote_=()=>[];
 ctx.mtsPrioritySnapshot_=(_b,state)=>{state.phase='cancel';state.jobs=['1'];ctx.mtsPriorityPut_(state,{id:'1'},'planned','');};
 ctx.mtsPriorityCancel_=(_b,state,j)=>{events.push('cancel');ctx.mtsPriorityPut_(state,j,'canceled','');};
 ctx.mtsPrioritySubmitCommission_=()=>{throw Error('unexpected commission submission');};
 ctx.mtsPriorityRestoreOne_=(_b,state,j)=>{events.push('restore');ctx.mtsPriorityPut_(state,j,'restored','');};
 ctx.mtsPriorityFinish_=(_b,_sh,state)=>{events.push('done');state.phase='done';};
 ctx.mtsPriorityRun_(book,s);
 assert.deepEqual(events,['cancel','restore','done']);
});

test('priority commission dispatch tries remaining records after organization quota, without prematurely restoring displaced jobs',()=>{
 const f=fixture(),ctx=f.ctx,attempts=[];
 const s={run:'priority',phase:'commission',commission:[{rid:'101'},{rid:'102'},{rid:'103'}]};
 ctx.mtsArchiveExpRemote_=()=>[];
 ctx.mtsPriorityCommissionContext_=(_sh,item)=>item;
 ctx.mtsCommissionCheck_=()=>({kind:'missing'});
 ctx.mtsRecRetryVerifySource_=()=>{};
 ctx.mtsCommissionSubmit_=(_book,_c,item)=>{attempts.push(item.rid);return item.rid==='101'?{kind:'deferred',reason:'organization'}:{kind:'started',id:item.rid+'9'};};
 ctx.mtsPrioritySubmitCommission_({}, {},s,Date.now()+10000);
 assert.deepEqual(attempts,['101','102','103']);assert.equal(s.phase,'commission');
 assert.equal(s.commission.filter(x=>x.phase==='accepted').length,2);
});
