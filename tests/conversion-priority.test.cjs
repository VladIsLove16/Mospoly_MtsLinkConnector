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
