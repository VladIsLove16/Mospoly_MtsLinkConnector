'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict');
const fs=require('node:fs'),vm=require('node:vm'),path=require('node:path');

const source=fs.readFileSync(path.join(__dirname,'../src/RecordingAutomation.js'),'utf8');

function fixture({alreadyComplete=false,scanComplete=true,added=4}={}){
  const calls=[],logs=[],marks=[];
  let completed=alreadyComplete;
  const ctx=vm.createContext({
    LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock(){}})},
    Logger:{log:s=>logs.push(s)}
  });
  vm.runInContext(source,ctx);
  ctx.mtsAutoIndex_=()=>{calls.push('index');return new Map([['100',{sessionId:'100'}]])};
  ctx.mtsAutoDiscover_=()=>{
    calls.push('discover');
    return {owners:1,checked:1,remote:added,matched:added,added,complete:scanComplete};
  };
  ctx.mtsRecordingDiscoveryCompleted_=()=>completed;
  ctx.mtsRecordingDiscoveryMark_=report=>{
    calls.push('mark');
    marks.push({...report});completed=true;return true;
  };
  ctx.mtsAutoCheckConversions_=()=>{calls.push('check');return {checked:0,done:0}};
  ctx.mtsAutoConvert_=()=>{calls.push('convert');return {started:0}};
  ctx.mtsAutoUpload_=()=>{calls.push('upload');return {uploaded:0}};
  ctx.mtsAutoCheckUploads_=()=>{calls.push('uploadCheck');return {checked:0}};
  ctx.mtsAutoReconcile_=()=>{calls.push('reconcile');return {checked:0,filled:0}};
  ctx.mtsAutoPublishLinks_=()=>{calls.push('publish');return {published:0}};
  ctx.mtsAutoPartnerLinks_=()=>{calls.push('partnerLinks');return {sent:0}};
  const run=opts=>ctx.mtsAutoRecordingsRun_({
    deadline:Date.now()+60000,...opts
  });
  return {run,calls,marks,logs};
}

test('scheduled full cycle marks morning/afternoon scan so fallback avoids duplicates',()=>{
  const f=fixture();
  const first=f.run({scheduled:true});
  assert.equal(first.discover.added,4);
  assert.deepEqual(f.marks.map(m=>m.added),[4]);
  assert.equal(f.calls.filter(x=>x==='discover').length,1);
  const second=f.run({scheduled:true});
  assert.equal(second.discover.skipped,true);
  assert.equal(f.calls.filter(x=>x==='discover').length,1);
});

test('if fallback already checked same slot, full cycle does not search it twice',()=>{
  const f=fixture({alreadyComplete:true});
  const result=f.run({scheduled:true});
  assert.equal(result.discover.skipped,true);
  assert.deepEqual(f.marks,[]);
  assert.equal(f.calls.includes('discover'),false);
  assert.equal(f.calls.includes('check'),true,'conversions still proceed');
});

test('an incomplete scheduled scan remains eligible for automatic continuation',()=>{
  const f=fixture({scanComplete:false});
  const result=f.run({scheduled:true});
  assert.equal(result.discover.complete,false);
  assert.deepEqual(f.marks,[]);
  assert.equal(f.calls.filter(x=>x==='discover').length,1);
  assert.equal(result.pending,true);
});

test('manual full-cycle search always runs even if scheduled slot was complete',()=>{
  const f=fixture({alreadyComplete:true});
  const result=f.run({scheduled:false});
  assert.equal(result.discover.added,4);
  assert.deepEqual(f.marks,[]);
  assert.equal(f.calls.filter(x=>x==='discover').length,1);
});
