'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');
const source=name=>fs.readFileSync(path.join(__dirname,'../src/'+name),'utf8');
function fixture(){
  const p=new Map(),events=[],posts=[];let held=false,locked=false,active=[],old={},files=[{id:7}],response={id:100};
  const ctx=vm.createContext({
    PropertiesService:{getScriptProperties:()=>({getProperty:k=>p.get(k),setProperty:(k,v)=>p.set(k,v),deleteProperty:k=>p.delete(k)})},
    LockService:{getDocumentLock:()=>({tryLock:()=>{if(held||locked)return false;held=true;return true;},releaseLock:()=>{held=false;}})},
    mtsRoomsListAll_:()=>{assert.equal(held,true);if(active instanceof Error)throw active;return active;},
    mtsRoomsApi_:(_m,route)=>{assert.equal(held,true);assert.match(route,/records\/conversions\/\d+/);return old;},
    mtsCommissionAttachmentGet_:()=>files,
    mtsRecPostRejection_:(e,rid)=>e.mtsConflictIds?{kind:'existing',id:e.mtsConflictIds.conversionId}:e.httpCode===429?{kind:'rate'}:{kind:'unknown'},
    mtsAuditWrite_:(...a)=>events.push(a),Utilities:{getUuid:()=> 'uuid'},Logger:{log(){}}
  });
  vm.runInContext(source('ConversionGate.js'),ctx);
  ctx.mtsConversionGateScope_=()=>({ids:new Set(['1']),emails:new Set(['managed@example.org']),records:new Set()});
  const item=(id,rid=7,state='waiting')=>({id,state,recordFile:{id:rid,eventSession:{id:9}}});
  const run=(route='records/7/conversions',opts={})=>ctx.mtsConversionGateSubmit_(route,{quality:'720'},opts,o=>{assert.equal(held,true);assert.equal(o.retry429,false);posts.push(route);assert.equal(JSON.parse(p.get('MTS_CONVERSION_GATE_V1:7')).phase,'sent');if(response instanceof Error)throw response;return response;});
  return {ctx,p,events,posts,item,run,setActive:x=>active=x,setOld:x=>old=x,setFiles:x=>files=x,setResponse:x=>response=x,lock:()=>locked=true};
}
test('distinct active conversions of the same original record block every route without hiding real jobs',()=>{
  const f=fixture();f.setActive([f.item(1),f.item(2,7,'processing'),f.item(3)]);
  assert.throws(()=>f.run(),/несколько активных конвертаций/);
  assert.throws(()=>f.run('eventsessions/9/records/conversions',{recordId:'7',sessionId:'9'}),/несколько активных/);
  assert.equal(f.posts.length,0);
  assert.equal(f.events.filter(a=>a[3]==='критический конфликт').length,2);
});
test('single active conversion, repeated list row, and another owner do not result in POST',()=>{
  const f=fixture(),a=f.item(42);
  f.setActive([a,a,f.item(43,8)]);
  assert.throws(()=>f.run(),e=>e.mtsConflictIds.conversionId==='42');
  assert.equal(f.posts.length,0);
  assert.equal(JSON.parse(f.p.get('MTS_CONVERSION_GATE_V1:7')).id,'42');
});
test('accepted ID prevents re-submission even when remote queue is not yet consistent',()=>{
  const f=fixture();assert.equal(f.run().id,100);
  f.setOld({id:100,state:'waiting'});assert.throws(()=>f.run(),/не подтверждено/);
  assert.equal(f.posts.length,1);
  f.setOld({id:100,state:'completed'});assert.throws(()=>f.run(),/не подтверждено/);
  f.setOld({id:100,state:'canceled'});f.setResponse({id:101});assert.equal(f.run().id,101);
  assert.equal(f.posts.length,2);
});
test('unknown outcome survives restart and cannot be resent even with empty remote list',()=>{
  const f=fixture();f.setResponse(Error('timeout'));assert.throws(()=>f.run(),/timeout/);
  assert.equal(JSON.parse(f.p.get('MTS_CONVERSION_GATE_V1:7')).phase,'sent');
  f.setResponse({id:101});assert.throws(()=>f.run(),/неизвестен/);assert.equal(f.posts.length,1);
  f.setActive([f.item(102)]);assert.throws(()=>f.run(),e=>e.mtsConflictIds.conversionId==='102');
  assert.equal(f.posts.length,1);
});
test('definite rate refusal permits a later attempt, but failing queue read or lock never sends a POST',()=>{
  const f=fixture();const e=Error('rate');e.httpCode=429;f.setResponse(e);
  assert.throws(()=>f.run(),/rate/);assert.equal(f.p.size,0);
  f.setActive(Error('502'));assert.throws(()=>f.run(),/502/);assert.equal(f.posts.length,1);
  f.setActive([]);f.lock();assert.throws(()=>f.run(),/занят/);assert.equal(f.posts.length,1);
});
test('session route is bound to the exact single source recording',()=>{
  const f=fixture();const route='eventsessions/9/records/conversions';
  assert.throws(()=>f.run(route),/точного ID/);
  f.setFiles([{id:7},{id:8}]);assert.throws(()=>f.run(route,{recordId:'7',sessionId:'9'}),/одну исходную/);
  f.setFiles([{id:7}]);assert.equal(f.run(route,{recordId:'7',sessionId:'9'}).id,100);
  assert.equal(f.posts.length,1);
});
test('the common API client never bypasses the gate for either conversion POST route',()=>{
  const calls=[];const c=vm.createContext({mtsPriorityGuard_:()=>{},mtsConversionGateSubmit_:(...a)=>{calls.push(a[0]);return {id:1};}});
  vm.runInContext(source('MtsApi.js'),c);
  c.mtsRoomsApi_('post','records/7/conversions',{});c.mtsRoomsApi_('post','eventsessions/9/records/conversions',{},{recordId:'7',sessionId:'9'});
  assert.deepEqual(calls,['records/7/conversions','eventsessions/9/records/conversions']);
  c.mtsConversionGateSubmit_=undefined;
  assert.throws(()=>c.mtsRoomsApi_('post','records/7/conversions',{}),/шлюз конвертации недоступен/);
});

test('total cap counts waiting plus processing across managed accounts and deduplicates API rows',()=>{
 const f=fixture(),jobs=Array.from({length:10},(_,i)=>({...f.item(200+i,300+i,i<3?'processing':'waiting'),fileSystem:{user:{id:1}}}));
 f.setActive([...jobs,jobs[0]]);
 assert.throws(()=>f.run(),e=>e.mtsGateKind==='capacity'&&e.mtsActiveCount===10);
 assert.equal(f.posts.length,0);
 f.setActive(jobs.slice(0,9));assert.equal(f.run().id,100);
});
test('invisible accepted POST reserves last free slot across distinct record IDs',()=>{
 const f=fixture(),jobs=Array.from({length:9},(_,i)=>f.item(200+i,300+i,i<3?'processing':'waiting'));
 f.setActive(jobs);assert.equal(f.run().id,100);
 f.setOld({id:100,state:'waiting'});assert.throws(()=>f.ctx.mtsConversionGateSubmit_('records/8/conversions',{}, {},()=>{throw Error('must not POST');}),e=>e.mtsGateKind==='capacity');
});
test('known external jobs are not counted, but managed record ID or archive email is',()=>{
 const f=fixture();
 f.ctx.mtsConversionGateScope_=()=>({ids:new Set(['1']),emails:new Set(['archive@example.org']),records:new Set(['500'])});
 const external=Array.from({length:15},(_,i)=>({...f.item(200+i,300+i),user:{id:2,email:'other@example.org'}}));
 const all=[...external,{...f.item(80,500),user:{id:2}},{...f.item(81,501),user:{id:3,email:'archive@example.org'}}];
 const scope=f.ctx.mtsConversionGateScope_();
 const a=f.ctx.mtsConversionGateActive_(all);
 assert.equal(a.filter(j=>f.ctx.mtsConversionGateManaged_(j,scope)).length,2);
 f.setActive(all);assert.equal(f.run().id,100);
});

test('state-only GET frees accepted capacity while preserving the record-level anti-duplicate marker',()=>{
 const f=fixture(),key='MTS_CONVERSION_CAPACITY_V1';
 const reserved={};for(let i=1;i<=10;i++)reserved[String(i+200)]={phase:'accepted',id:String(i+500),at:'2026-12-14'};
 f.p.set(key,JSON.stringify(reserved));f.p.set('MTS_CONVERSION_GATE_V1:201',JSON.stringify({phase:'accepted',id:'501',at:'2026-12-14'}));
 f.setOld({state:'completed',progress:100});
 assert.equal(f.run().id,100);
 assert.deepEqual(Object.keys(JSON.parse(f.p.get(key))),['7']);
 assert.equal(JSON.parse(f.p.get('MTS_CONVERSION_GATE_V1:201')).id,'501');
 assert.ok(f.events.some(a=>a[3]==='сверка лимита'&&a[4].includes('освобождено 10')));
});
test('mismatched or nonterminal status and uncertain POST retain capacity',()=>{
 const f=fixture(),key='MTS_CONVERSION_CAPACITY_V1';
 const reserved={};for(let i=1;i<=9;i++)reserved[String(i+200)]={phase:'accepted',id:String(i+500)};
 reserved['300']={phase:'sent',at:'2026-12-14'};
 f.p.set(key,JSON.stringify(reserved));f.setOld({id:999,state:'completed'});
 assert.throws(()=>f.run(),e=>e.mtsGateKind==='capacity'&&e.mtsActiveCount===10);
 f.setOld({state:'processing'});assert.throws(()=>f.run(),e=>e.mtsGateKind==='capacity');
 f.setOld({state:'completed'});assert.equal(f.run().id,100);
 assert.ok(JSON.parse(f.p.get(key))['300']);
});
test('definite not-ready HTTP 403 releases reservation without marking the POST accepted',()=>{
 const f=fixture(),e=Error('API HTTP 403 [records/7/conversions]: {"error":{"message":"Record File is not ready yet"}}');e.httpCode=403;
 f.setResponse(e);assert.throws(()=>f.run(),/not ready/);
 assert.equal(f.p.size,0);
});
test('temporary GET failure is distinguished from ambiguous POST failure',()=>{
 const f=fixture(),e=Error('HTTP 502');e.httpCode=502;
 f.setActive(e);assert.throws(()=>f.run(),x=>x.mtsGatePreflight===true);
 assert.equal(f.posts.length,0);assert.equal(f.p.size,0);
 const c=vm.createContext({});vm.runInContext(source('MtsApi.js'),c);
 const rejection=c.mtsRecPostRejection_(e,'7');
 assert.equal(rejection.kind,'rate');assert.match(c.mtsRecRejectionNote_(rejection),/не отправлен/);
});
