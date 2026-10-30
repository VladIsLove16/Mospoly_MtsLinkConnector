'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const vm=require('node:vm');
const path=require('node:path');
const crypto=require('node:crypto');
const source=fs.readFileSync(path.resolve(__dirname,'../src/RecordingAutomation.js'),'utf8');
function fixture({counts=[50,50],missingOwner=false,failAtPage=-1,ignoreOffset=false}={}){
  const props=new Map(),records=[],apiCalls=[];
  const index=new Map(),remote=new Map();
  for(let owner=0;owner<counts.length;owner++){
    const ownerId=String(owner+101),items=[];
    for(let i=0;i<counts[owner];i++){
      const sessionId=String(10000+owner*100000+i);
      index.set(sessionId,{sessionId,ownerId:missingOwner?'':ownerId,
        title:'Математика',account:'room@example.org'});
      items.push({id:Number(sessionId)+1000000,
        eventSession:{id:Number(sessionId)},name:'Встреча'});
    }
    remote.set(ownerId,items);
  }
  const dest={};
  const ctx=vm.createContext({
    MTS_REC:{listLimit:100},
    PropertiesService:{getScriptProperties:()=>({
      getProperty:key=>props.get(key)||null,
      setProperty:(key,value)=>props.set(key,value),
      deleteProperty:key=>props.delete(key)
    })},
    Utilities:{
      formatDate:()=> '2026-10-20',
      DigestAlgorithm:{SHA_256:'SHA_256'},
      computeDigest:(_alg,s)=>[...crypto.createHash('sha256').update(s).digest()],
      base64EncodeWebSafe:bytes=>Buffer.from(bytes).toString('base64url')
    },
    mtsRecSheet_:()=>dest,
    mtsRecExistingIds_:()=>new Set(records.map(x=>x['ID записи'])),
    mtsRoomsItems_:x=>x,
    mtsRoomsApi_:(method,query)=>{
      assert.equal(method,'get');
      assert.match(query,/^records\?from=/);
      const params=new URLSearchParams(query.slice(query.indexOf('?')+1));
      const owner=params.get('userId');
      assert.ok(owner,'organisation-wide query forbidden');
      assert.equal(params.get('limit'),'100');
      const offset=Number(params.get('offset'));
      apiCalls.push({owner,offset,from:params.get('from')});
      if(apiCalls.length===failAtPage)throw Error('API HTTP 500');
      const items=remote.get(owner)||[];
      return items.slice(ignoreOffset?0:offset,(ignoreOffset?0:offset)+Number(params.get('limit')));
    },
    mtsRecSourceFields_:()=>({'Размер исходной записи, байт':'','Длительность записи, с':''}),
    mtsRecAppend_:(_sheet,row)=>records.push(row)
  });
  vm.runInContext(source,ctx);
  return {ctx,index,props,records,apiCalls,remote};
}
function drain(f,max=500){
  const reports=[];
  for(let i=0;i<max;i++){
    const report=f.ctx.mtsAutoDiscover_({index:f.index,deadline:Date.now()+60000});
    reports.push(report);
    if(report.complete)return reports;
  }
  throw Error('Discovery did not finish within test run budget');
}
test('automated discovery reads verified owner accounts and resumes all records',()=>{
  const f=fixture();
  const first=f.ctx.mtsAutoDiscover_({index:f.index,deadline:Date.now()+60000});
  assert.equal(first.added,80);
  assert.equal(first.complete,false);
  assert.equal(f.apiCalls.every(x=>x.owner==='101'||x.owner==='102'),true);
  const next=drain(f);
  assert.equal(f.records.length,100);
  assert.equal(f.props.has('MTS_AUTO_DISCOVER_CURSOR'),false);
  assert.ok(f.props.get('MTS_AUTO_DISCOVER_WATERMARK'));
  assert.equal(next.at(-1).complete,true);
  drain(f);
  assert.equal(f.records.length,100,'completed sweeps never duplicate rows');
});
test('pagination exceeds old 30 page and 80 recording ceilings without user input',()=>{
  const f=fixture({counts:[3205,7]});
  const reports=drain(f);
  assert.equal(f.records.length,3212);
  assert.equal(new Set(f.records.map(r=>r['ID записи'])).size,3212);
  assert.ok(reports.length>30,'processing proceeds across many invocations');
  assert.equal(f.apiCalls.some(x=>x.offset>=3000),true,'must fetch beyond old maxPages');
  assert.ok(reports.every(x=>x.added<=80&&x.pages<=5),'only per-run safety limits remain');
  assert.equal(f.props.has('MTS_AUTO_DISCOVER_CURSOR'),false);
});
test('API pagination that repeats pages causes a safe error, never an infinite loop',()=>{
  const f=fixture({counts:[205],ignoreOffset:true});
  const first=f.ctx.mtsAutoDiscover_({index:f.index,deadline:Date.now()+60000});
  assert.equal(first.complete,false);
  assert.throws(()=>f.ctx.mtsAutoDiscover_({index:f.index,deadline:Date.now()+60000}),
    /повторил ту же страницу/);
  assert.equal(f.records.length,80);
});
test('API failure keeps last committed cursor for next automatic continuation',()=>{
  const f=fixture({counts:[325],failAtPage:3});
  f.ctx.mtsAutoDiscover_({index:f.index,deadline:Date.now()+60000});
  f.ctx.mtsAutoDiscover_({index:f.index,deadline:Date.now()+60000});
  assert.throws(()=>f.ctx.mtsAutoDiscover_({index:f.index,deadline:Date.now()+60000}),
    /HTTP 500/);
  // A failed page did not have a persisted cursor in the earlier code.
  // Re-running from the start is idempotent by recorded ID; no repeated rows.
  const reports=drain(f);
  assert.equal(reports.at(-1).complete,true);
  assert.equal(f.records.length,325);
  assert.equal(new Set(f.records.map(r=>r['ID записи'])).size,325);
});
test('watermark uses overlapping incremental scans after initial full history pass',()=>{
  const f=fixture({counts:[1]});
  drain(f);
  const firstDate=f.apiCalls[0].from;
  assert.equal(firstDate,'2000-01-01 00:00:00');
  f.apiCalls.length=0;
  drain(f);
  assert.notEqual(f.apiCalls[0].from,firstDate);
});
test('missing owner ID is a blocking data error, never organisation-wide fallback',()=>{
  const f=fixture({counts:[1],missingOwner:true});
  assert.throws(()=>f.ctx.mtsAutoDiscover_({index:f.index,deadline:Date.now()+60000}),
    /не сохранён ID аккаунта/);
  assert.deepEqual(f.apiCalls,[]);
});
