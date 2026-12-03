'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');
const source=fs.readFileSync(path.join(__dirname,'../src/OrganizationConversionCancel.js'),'utf8');
function fixture(states,failPost=false){
 const calls=[],writes=[];
 const ctx=vm.createContext({
  mtsRoomsApi_:(method,p,payload,opts)=>{calls.push([method,p,opts?.retry429]);if(method==='post'){if(failPost)throw Error('timeout');return {};}return {state:states.shift()};},
  mtsArchiveMetaError_:e=>e.message,
  SpreadsheetApp:{flush(){}},
  mtsOrgQueueId_:v=>/^[1-9]\d*$/.test(String(v||''))?String(v):''
 });
 vm.runInContext(source,ctx);
 ctx.mtsOrgCancelLocalRows_=()=>[];
 ctx.mtsOrgCancelMark_=()=>writes.push('canceled');
 return {ctx,calls,writes};
}
const job={id:'123',rid:'456',sid:'789',state:'waiting'};
const history=[{id:123,state:'waiting',recordFile:{id:456,eventSession:{id:789}}}];
test('cancel only exact selected waiting conversion, verify actual canceled, no retry',()=>{
 const f=fixture(['waiting','waiting','canceled']);
 assert.equal(f.ctx.mtsOrgCancelOne_({},job,history).kind,'canceled');
 assert.deepEqual(f.calls,[['get','records/conversions/123',undefined],['get','records/conversions/123',undefined],['post','convertedrecords/123/cancel',false],['get','records/conversions/123',undefined]]);
 assert.deepEqual(f.writes,['canceled']);
});
test('waiting that became processing is skipped; processing command is separate',()=>{
 const f=fixture(['waiting','processing']);
 assert.equal(f.ctx.mtsOrgCancelOne_({},job,history).kind,'skip');
 assert.equal(f.calls.some(x=>x[0]==='post'),false);
 const p=fixture(['processing','processing','canceled']);
 assert.equal(p.ctx.mtsOrgCancelOne_({},{...job,state:'processing'},[{...history[0],state:'processing'}]).kind,'canceled');
});
test('wrong record ID and unknown cancel never claim success or retry',()=>{
 const f=fixture(['waiting','waiting','waiting'],true);
 assert.equal(f.ctx.mtsOrgCancelOne_({},{...job,rid:'999'},history).kind,'skip');
 assert.equal(f.calls.length,0);
 assert.equal(f.ctx.mtsOrgCancelOne_({},job,history).kind,'unknown');
 assert.equal(f.calls.filter(x=>x[0]==='post').length,1);
 assert.equal(f.writes.length,0);
});
