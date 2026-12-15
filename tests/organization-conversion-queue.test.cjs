'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');
const source=fs.readFileSync(path.join(__dirname,'../src/OrganizationConversionQueue.js'),'utf8');
const item=(id,state,owner=42,progress=0)=>({id,state,progress,fileSystem:{createAt:'2026-12-03T10:00:00+03:00',user:{id:owner,email:'account'+owner+'@example.test'}},recordFile:{id:1000+id,eventSession:{id:2000+id,name:'=notAFormula'}}});
function fixture(){
 const ctx=vm.createContext({mtsRecTimingIso_:v=>v?new Date(v).toISOString():'',
   mtsRecTimingMoscow_:()=> '10:00:00',mtsRecTimingText_:ms=>ms===10800000?'03:00:00':'',Utilities:{formatDate:()=> '03.12.2026 10:00:00'}});
 vm.runInContext(source,ctx);return ctx;
}
test('queue counts real statuses, deduplicates conversion IDs and groups all API users',()=>{
 const ctx=fixture(),m=ctx.mtsOrgQueueModel_([item(1,'waiting'),item(2,'processing',42,30),item(3,'processing',43,80),item(4,'completed'),item(1,'waiting'),item(5,'other',null)]);
 assert.equal(m.total,4);assert.equal(m.processing,2);assert.equal(m.waiting,1);assert.equal(m.other,1);
 assert.equal(m.duplicates,1);assert.equal(m.groups[0].total,2);
 assert.equal(m.groups[0].processing,1);assert.equal(m.groups[0].waiting,1);
 assert.equal(m.rows[0].state,'processing');assert.equal(m.rows[0].progress,30);
 const grid=ctx.mtsOrgQueueGrid_(m,'2026-12-03T10:00:00Z',4,'2026-09-05');
 assert.equal(grid[1][1],2);assert.equal(grid[1][3],1);assert.equal(grid[1][9],4);
 assert.equal(grid[6][1],"'=notAFormula");
 assert.equal(grid[6][7],30);assert.equal(grid[6][10],'');assert.equal(grid[6][11],'');
 assert.equal(grid[6][0],'account42@example.test');
 assert.equal(grid[6][17],'2');
 assert.throws(()=>ctx.mtsOrgQueueModel_([item(1,'waiting'),item(1,'processing')]),/изменился/);
 assert.throws(()=>ctx.mtsOrgQueueModel_([{state:'waiting'}]),/ID/);
});
test('failed remote read preserves prior snapshot and reports staleness',()=>{
 const ctx=fixture(),writes=[];
 ctx.mtsRoomsListAll_=()=>{throw Error('API unavailable');};
 ctx.mtsArchiveMetaError_=e=>e.message;
 const sh={getLastRow:()=>10,getRange:(r,c)=>({getDisplayValue:()=> 'МТС — очередь конвертаций (API)',setValue:v=>writes.push([r,c,v])})};
 assert.throws(()=>ctx.mtsOrgQueueRefresh_({},sh,{peak:3}),/API unavailable/);
 assert.deepEqual(writes,[[4,2,'Не обновлено: API unavailable']]);
});

test('enriches exact source identity without changing live queue counts or issuing POST',()=>{
 const ctx=fixture(),calls=[],cache=new Map();
 ctx.CacheService={getScriptCache:()=>({get:k=>cache.get(k),put:(k,v)=>cache.set(k,v)})};
 ctx.mtsRoomsApi_=(method,path)=>{calls.push([method,path]);return {id:1001,eventSession:{id:2001,name:'Subject',description:'Teacher'},name:'Original record',createdAt:'2025-10-25T10:00:00Z'};};
 ctx.mtsRecSourceFields_=()=>({'Длительность записи, с':7200,'Размер исходной записи, байт':10000000,'МТС: просмотр записи':''});
 ctx.mtsRecViewerFind_=(rid,sid,date)=>{assert.equal(rid,'1001');assert.equal(sid,'2001');return {url:'https://my.mts-link.ru/10/20/record-new/30/record-file/1001'};};
 ctx.mtsRecDurationDisplay_=()=> '02:00:00';
 ctx.mtsRecMegabytes_=()=>10;
 ctx.mtsArchiveMetaError_=e=>e.message;
 const book={getSheetByName:()=>null};
 const m=ctx.mtsOrgQueueModel_([item(1,'waiting')]);
 ctx.mtsOrgQueueEnrich_(book,m);
 assert.equal(m.waiting,1);assert.equal(m.rows[0].duration,'02:00:00');
 assert.equal(m.rows[0].teacher,'Teacher');
 assert.equal(m.rows[0].link,'https://my.mts-link.ru/10/20/record-new/30/record-file/1001');
 assert.deepEqual(calls,[['get','fileSystem/file/1001']]);
 const next=ctx.mtsOrgQueueModel_([item(1,'processing')]);
 ctx.mtsOrgQueueEnrich_(book,next);assert.equal(next.processing,1);assert.equal(calls.length,1);
});

test('recording date normalizes ISO offsets and UTC to the existing Moscow date display',()=>{
 const ctx=vm.createContext({Utilities:{formatDate:(d,tz,fmt)=>{
   assert.equal(tz,'Europe/Moscow');assert.equal(fmt,'yyyy-MM-dd HH:mm:ss');
   return new Date(d.getTime()+10800000).toISOString().slice(0,19).replace('T',' ');
 }}});
 vm.runInContext(fs.readFileSync(path.join(__dirname,'../src/RecordingTiming.js'),'utf8'),ctx);
 vm.runInContext(source,ctx);
 assert.equal(ctx.mtsOrgQueueRecordDate_('2026-11-17T21:41:27+0300'),'2026-11-17 21:41:27');
 assert.equal(ctx.mtsOrgQueueRecordDate_('2026-11-17T18:41:27Z'),'2026-11-17 21:41:27');
 assert.equal(ctx.mtsOrgQueueRecordDate_('2026-11-17 21:41:27'),'2026-11-17 21:41:27');
 assert.equal(ctx.mtsOrgQueueRecordDate_(''),'');
});

test('monitor lease releases the shared ScriptLock before network or sheet work and serializes monitor executions',()=>{
 const c=fixture(),p=new Map();let held=false,n=0;
 c.PropertiesService={getScriptProperties:()=>({getProperty:k=>p.get(k),setProperty:(k,v)=>p.set(k,v),deleteProperty:k=>p.delete(k)})};
 c.LockService={getScriptLock:()=>({tryLock:()=>{if(held)return false;held=true;return true;},releaseLock:()=>{held=false;}})};
 c.Utilities.getUuid=()=>String(++n);
 const lease=c.mtsOrgQueueClaim_();assert.ok(lease);assert.equal(held,false);
 assert.equal(c.mtsOrgQueueClaim_(),null);
 held=true;assert.equal(c.mtsOrgQueueClaim_(),null);held=false;
 c.mtsOrgQueueRelease_(lease);assert.equal(c.mtsOrgQueueLeaseActive_(),false);
 const next=c.mtsOrgQueueClaim_();c.mtsOrgQueueRelease_(lease);assert.equal(c.mtsOrgQueueLeaseActive_(),true);
 c.mtsOrgQueueRelease_(next);
});
test('automatic monitor performs GET and its own snapshot writes outside shared lock; no register synchronization',()=>{
 const c=fixture(),p=new Map();let held=false;const calls=[];
 c.PropertiesService={getScriptProperties:()=>({getProperty:k=>p.get(k),setProperty:(k,v)=>p.set(k,v),deleteProperty:k=>p.delete(k)})};
 c.LockService={getScriptLock:()=>({tryLock:()=>{if(held)return false;held=true;return true;},releaseLock:()=>{held=false;}})};
 c.Utilities.getUuid=()=> 'lease';
 p.set('MTS_ORG_QUEUE_V1',JSON.stringify({bookId:'book',sheetId:'sheet',triggerUid:'trigger',peak:0}));
 const sh={};c.SpreadsheetApp={openById:()=>({}),flush:()=>assert.equal(held,false)};
 c.mtsOrgQueueFind_=()=>sh;
 c.mtsRoomsListAll_=()=>{assert.equal(held,false);calls.push('GET');return [item(1,'waiting')];};
 c.mtsProcTimingLedger_=()=>{assert.equal(held,false);calls.push('ledger');};
 c.mtsProcTimingSync_=()=>{throw Error('register synchronization forbidden');};
 c.mtsOrgQueueEnrich_=()=>{assert.equal(held,false);calls.push('enrich');};
 c.mtsOrgQueueWrite_=()=>{assert.equal(held,false);calls.push('snapshot');};
 assert.equal(c.mtsOrgQueueTick({triggerUid:'trigger'}).waiting,1);
 assert.deepEqual(calls,['GET','ledger','enrich','snapshot']);assert.equal(c.mtsOrgQueueLeaseActive_(),false);
});
