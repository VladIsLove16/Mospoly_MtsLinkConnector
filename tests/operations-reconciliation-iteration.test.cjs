'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');
function ctx(files,extra={}){
 const c=vm.createContext(extra);
 for(const f of files)vm.runInContext(fs.readFileSync(path.join(__dirname,'../src',f),'utf8'),c);
 return c;
}
test('queue drift is not proof of terminal conversion; stale snapshots are ignored',()=>{
 const c=ctx(['OperationsMonitor.js']);
 assert.match(c.mtsMonitorQueueMismatch_(new Map(),'processing','1','2','3'),/адресный GET/);
 assert.equal(c.mtsMonitorQueueMismatch_(null,'processing','1','2','3'),'');
 assert.match(c.mtsMonitorQueueMismatch_(new Map([['1',{rid:'9',sid:'3'}]]),'waiting','1','2','3'),/другой записи/);
 assert.equal(c.mtsMonitorQueueMismatch_(new Map([['1',{rid:'2',sid:'3'}]]),'waiting','1','2','3'),'');
});
test('tracked lock never grants a busy lock or clears another marker',()=>{
 const p=new Map(),props={getProperty:k=>p.get(k),setProperty:(k,v)=>p.set(k,v),deleteProperty:k=>p.delete(k)};
 let busy=false,releases=0;
 const c=ctx(['OperationsMonitor.js'],{PropertiesService:{getScriptProperties:()=>props},Utilities:{getUuid:()=> 't',formatDate:()=> 'now'},LockService:{getScriptLock:()=>({tryLock:()=>!busy,releaseLock:()=>releases++})}});
 const l=c.mtsTrackedScriptLock_('Архив');assert.equal(l.tryLock(1),true);
 busy=true;assert.equal(c.mtsTrackedScriptLock_('Другая').tryLock(1),false);
 assert.match(c.mtsTrackedLockMessage_(),/Архив/);
 l.releaseLock();assert.equal(releases,1);assert.equal(p.size,0);
});
test('secondary worker cannot update an ID linked to another record in the queue',()=>{
 const values={'ID записи':'2','ID сессии':'3','ID конвертации':'1'};
 let refreshed=0;
 const c=ctx(['RecordingAutomation.js'],{mtsRecContext_:()=>({get:k=>values[k]}),mtsRecRetryLocalUnique_:()=>{},mtsRecRefresh_:()=>{refreshed++;}});
 assert.throws(()=>c.mtsSecondaryReconcileOne_({},{name:'МТС Архив записей',sh:{},row:2,rid:'2',sid:'3',id:'1',conflict:true},[]),/другой записью/);
 assert.equal(refreshed,0);
});
function retryFixture(unknown){
 const p=new Map(),props={getProperty:k=>p.get(k),setProperty:(k,v)=>p.set(k,v)},book={getId:()=> 'book',getSheetByName:()=>null};
 const values={'ID записи':'2','ID сессии':'3','ID конвертации':'1','Статус конвертации':'canceled'};
 const row={get:k=>values[k]||'',set:(k,v)=>values[k]=v};let posts=0;
 const c=ctx(['CommissionRecordings.js'],{PropertiesService:{getScriptProperties:()=>props},SpreadsheetApp:{flush:()=>{}},
  mtsRecRetryOptional_:(c,k)=>c.get(k),mtsRecRetryLocalUnique_:()=>{},mtsArchiveExpState_:()=>null,mtsArchiveExpActive_:()=>false,mtsRecRetryVerifySource_:()=>{},
  mtsRoomsItems_:x=>x,mtsRecTimingStart_:()=>{},mtsArchiveMetaError_:e=>e.message,
  mtsRecPostRejection_:()=>({kind:'unknown'}),mtsRoomsApi_:(method,route)=>{if(method==='post'){posts++;if(unknown)throw Error('timeout');return {id:4};}return route==='records/conversions/1'?{state:'canceled'}:[];}});
 c.mtsCommissionRemember_(book,'2','3','1');
 return {c,book,row,values,posts:()=>posts};
}
test('commission canceled retry retains old ID until new ID is confirmed',()=>{
 const f=retryFixture(false);
 assert.equal(f.c.mtsCommissionRetryCanceled_(f.book,f.row,'1',[]).id,'4');
 assert.equal(f.values['ID конвертации'],'4');assert.equal(f.values['Статус конвертации'],'waiting');assert.equal(f.posts(),1);
});
test('commission retry with unknown POST result is reconciled, never resubmitted',()=>{
 const f=retryFixture(true);
 assert.equal(f.c.mtsCommissionRetryCanceled_(f.book,f.row,'1',[]).kind,'deferred');
 assert.equal(f.values['ID конвертации'],'1');
 assert.equal(f.c.mtsCommissionRetryCanceled_(f.book,f.row,'1',[]).kind,'deferred');assert.equal(f.posts(),1);
});
