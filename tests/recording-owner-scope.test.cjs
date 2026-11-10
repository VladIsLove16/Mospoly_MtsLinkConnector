'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const vm=require('node:vm');
const path=require('node:path');
const crypto=require('node:crypto');
const source=fs.readFileSync(path.resolve(__dirname,'../src/RecordingAutomation.js'),'utf8');
function fixture({counts=[50,50],missingOwner=false}={}){
  const props=new Map(),records=[],apiCalls=[];
  const index=new Map();
  for(let owner=0;owner<counts.length;owner++)
    for(let i=0;i<counts[owner];i++){
      const sessionId=String(10000+owner*1000+i);
      index.set(sessionId,{sessionId,ownerId:missingOwner?'':String(owner+101),
        title:'Математика',account:'room@example.org'});
    }
  const dest={};
  const ctx=vm.createContext({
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
    mtsRecAllRecords_:(_from,ownerId)=>{
      apiCalls.push(ownerId);
      assert.notEqual(ownerId,null,'organisation-wide records query is forbidden');
      return [...index.values()].filter(x=>x.ownerId===ownerId).map(x=>({
        id:Number(x.sessionId)+100000,eventSession:{id:Number(x.sessionId)},name:'Встреча'
      }));
    },
    mtsRecSourceFields_:()=>({'Размер исходной записи, байт':'','Длительность записи, с':''}),
    mtsRecAppend_:(_sheet,row)=>records.push(row)
  });
  vm.runInContext(fs.readFileSync(path.resolve(__dirname,'../src/RecordingOwners.js'),'utf8'),ctx,
    {filename:'src/RecordingOwners.js'});
  vm.runInContext(source,ctx);
  return {ctx,index,props,records,apiCalls};
}
test('automated discovery reads only verified owner accounts and eventually all 100 records',()=>{
  const f=fixture();
  const first=f.ctx.mtsAutoDiscover_({index:f.index,deadline:Date.now()+60000});
  assert.equal(first.added,80);
  assert.equal(first.complete,false);
  assert.equal(f.apiCalls.every(x=>x==='101'||x==='102'),true);
  const second=f.ctx.mtsAutoDiscover_({index:f.index,deadline:Date.now()+60000});
  assert.equal(second.added,20);
  assert.equal(second.complete,true);
  assert.equal(f.records.length,100);
  assert.equal(f.props.has('MTS_AUTO_DISCOVER_CURSOR'),false);
  f.ctx.mtsAutoDiscover_({index:f.index,deadline:Date.now()+60000});
  assert.equal(f.records.length,100);
});
test('missing owner ID is a blocking data error, never organisation-wide fallback',()=>{
  const f=fixture({counts:[1],missingOwner:true});
  assert.throws(()=>f.ctx.mtsAutoDiscover_({index:f.index,deadline:Date.now()+60000}),
    /не сохранён ID аккаунта/);
  assert.deepEqual(f.apiCalls,[]);
});
