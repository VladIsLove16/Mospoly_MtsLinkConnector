'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict'),fs=require('node:fs'),vm=require('node:vm'),path=require('node:path');
const source=fs.readFileSync(path.join(__dirname,'../src/RecordingRecovery.js'),'utf8');
function fixture(status='canceled',note=''){
 const values={'ID записи':'100','ID сессии':'200','ID конвертации':status==='canceled'?'300':'','Статус конвертации':status,'Комментарий':note},props=new Map(),posts=[];
 const c={get:k=>values[k]||'',set:(k,v)=>{values[k]=String(v);}},book={getId:()=> 'book',getSheetByName:()=>null};
 const ctx=vm.createContext({PropertiesService:{getScriptProperties:()=>({getProperty:k=>props.get(k),setProperty:(k,v)=>props.set(k,v)})},SpreadsheetApp:{flush(){}},
  mtsRecRetryOptional_:()=>'',mtsRecRetryLocalUnique_:()=>{},mtsRecRetryVerifySource_:()=>true,mtsArchiveExpOwner_:()=> '5',mtsRoomsItems_:x=>x,
  mtsRoomsApi_:(method,p)=>{if(method==='post'){posts.push(p);return {id:301};}if(p==='eventsessions/200')return {id:200};if(p==='records/conversions/300')return {state:'canceled'};return [];},
  mtsRecPostRejection_:()=>({kind:'unknown'}),mtsRecRejectionNote_:()=> 'quota'});
 vm.runInContext(source,ctx);const auto={index:new Map([['200',{sessionId:'200',ownerId:'5'}]]),deadline:Date.now()+10000};
 return {ctx,c,book,auto,posts,values,run:(manual=false,h=[])=>ctx.mtsRecoveryOne_(book,c,auto,manual,h),due(){const s=ctx.mtsRecoveryState_(book,'100');s.nextAt=0;ctx.mtsRecoverySave_(book,'100',s);}};
}
test('first cancellation schedules one retry; a second cancellation is manual',()=>{
 const f=fixture();assert.equal(f.run().scheduled,true);assert.equal(f.posts.length,0);f.due();
 assert.equal(f.run().started,true);assert.equal(f.values['ID конвертации'],'301');
 f.values['Статус конвертации']='canceled';assert.equal(f.run().manual,true);
 assert.equal(f.run().manual,true);assert.equal(f.posts.length,1);
});
test('explicit not-ready refusal may retry, unknown POST only reconciles',()=>{
 const f=fixture('Ошибка запуска — проверить вручную','API HTTP 403 [records/100/conversions]: {"message":"Record File is not ready yet"}');
 assert.equal(f.run(true).started,true);
 const g=fixture('Ошибка запуска — проверить вручную','Gateway timeout');
 assert.equal(g.run(true).manual,true);assert.equal(g.posts.length,0);
 const h=fixture('Ошибка запуска — проверить вручную','Gateway timeout');
 assert.equal(h.run(true,[{id:301,state:'waiting',recordFile:{id:100,eventSession:{id:200}}}]).adopted,true);
 assert.equal(h.posts.length,0);
});
test('operator cancellation is never automatically requeued; exact conflicting session blocks',()=>{
 const f=fixture('canceled','Отменено оператором через очередь МТС, ID 300');
 assert.equal(f.run().skipped,true);assert.equal(f.posts.length,0);
 assert.equal(f.run(true,[{id:300,state:'canceled',recordFile:{id:100,eventSession:{id:999}}}]).manual,true);assert.equal(f.posts.length,0);
});
test('uncertain retry is not sent twice, even on manual request',()=>{
 const f=fixture();f.ctx.mtsRoomsApi_=(method,p)=>{if(method==='post'){f.posts.push(p);throw Error('timeout');}return p==='eventsessions/200'?{id:200}:p==='records/conversions/300'?{state:'canceled'}:[];};
 assert.equal(f.run(true).scheduled,true);f.due();
 assert.equal(f.run(true).manual,true);assert.equal(f.posts.length,1);
});
test('quota refusal remains pending, no successful retry budget consumed',()=>{
 const f=fixture();f.ctx.mtsRoomsApi_=(method,p)=>{if(method==='post'){f.posts.push(p);throw Error('quota');}return p==='eventsessions/200'?{id:200}:p==='records/conversions/300'?{state:'canceled'}:[];};
 f.ctx.mtsRecPostRejection_=()=>({kind:'organization'});
 assert.equal(f.run(true).deferred,true);assert.equal(f.ctx.mtsRecoveryState_(f.book,'100').phase,'observed');assert.equal(f.values['Статус конвертации'],'canceled');
});

test('manual recovery cannot resend an uncertain request even after a previous known refusal',()=>{
 const f=fixture('Ошибка запуска — проверить вручную','API HTTP 403 [records/100/conversions]: {"message":"Record File is not ready yet"}');
 f.ctx.mtsRoomsApi_=(method,p)=>{if(method==='post'){f.posts.push(p);throw Error('timeout');}return p==='eventsessions/200'?{id:200}:[];};
 assert.equal(f.run(true).scheduled,true);
 f.due();assert.equal(f.run(true).manual,true);
 assert.equal(f.run(true).manual,true);assert.equal(f.posts.length,1);
});
