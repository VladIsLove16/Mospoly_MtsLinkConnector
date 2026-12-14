'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict'),fs=require('node:fs'),vm=require('node:vm'),path=require('node:path');
const src=fs.readFileSync(path.join(__dirname,'../src/MeetingReplace.js'),'utf8');
function fixture(){const ctx=vm.createContext({mtsRoomsItems_:x=>x,mtsWorkHistoryLocalDay_:s=>s.slice(0,10)});vm.runInContext(src,ctx);return ctx;}
test('inventory scans short pages and matches only the exact sessions independent of owner',()=>{
 const c=fixture(),calls=[],r=(id,sid,extra={})=>({id,eventSession:{id:sid},createAt:'2026-11-07 15:00:00',...extra});
 const batches=[[r('1','10'),r('2','99')],[r('3','20'),r('4','10',{isDeleted:true})],[]];
 const result=c.mtsMeetingReplaceInventory_('2026-10-20','2026-12-14',new Map([['10',{}],['20',{}]]),Date.now()+10000,(method,route)=>{calls.push(route);return batches.shift();});
 assert.deepEqual(Array.from(result,x=>x.id),['1','3']);
 assert.deepEqual(calls.map(x=>x.match(/offset=(\d+)/)[1]),['0','2','4']);
 assert.ok(calls.every(x=>!x.includes('userId')));
});
test('repeated IDs, expired budget, malformed dates cannot be mistaken for a full inventory',()=>{
 const c=fixture(),r={id:'1',eventSession:{id:'10'},createAt:'2026-11-07'};
 assert.throws(()=>c.mtsMeetingReplaceInventory_('2026-10-20','2026-12-14',new Map([['10',{}]]),Date.now()+10000,()=>[r]),/Повторный/);
 assert.throws(()=>c.mtsMeetingReplaceInventory_('2026-10-20','2026-12-14',new Map(),0,()=>{throw Error('not called');}),/лимит времени/);
 assert.throws(()=>c.mtsMeetingReplaceDate_('2026-02-31'),/Дата/);
 assert.equal(c.mtsMeetingReplaceDate_('2026-10-20'),'2026-10-20');
});
test('owner is verified from members, never inferred from link alias',()=>{
 const c=fixture(),found={eventId:'123',id:'456',createdByUser:{id:'789'},link:'https://my.mts-link.ru/j/555/123/session/456'};
 c.mtsBulkMatchMeeting_=()=>({meeting:found});c.mtsRoomsApi_=()=>({id:'123',createUserId:'789',name:'КАСОД'});
 const index={byEvent:new Map([['123',[found]]])};
 const m=c.mtsMeetingReplaceResolve_('https://my.mts-link.ru/j/111/123',index,new Map([['789',{email:'owner@example.com'}]]));
 assert.equal(m.ownerEmail,'owner@example.com');assert.equal(m.sessionId,'456');
 assert.throws(()=>c.mtsMeetingReplaceResolve_('x',index,new Map()),/аккаунт/);
 c.mtsRoomsApi_=()=>({id:'123',createUserId:'999'});assert.throws(()=>c.mtsMeetingReplaceResolve_('x',index,new Map([['789',{email:'owner@example.com'}]])),/различаются/);
});
