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

test('batch append preserves deduplication, viewer collisions and exact size/duration displays',()=>{
 const c=fixture();
 c.mtsRoomsNormalize_=x=>String(x).toLowerCase();
 c.mtsRecTeacherValue_=x=>x;
 c.MTS_REC_MB_PAIRS=[['Размер исходной записи, байт','Размер исходной записи, МБ']];
 c.mtsRecMegabytes_=x=>x/1000000;c.mtsRecDurationDisplay_=x=>'00:01:00';
 const h=['Дисциплина','Преподаватель','Аккаунт','ID сессии','ID записи','Дата записи','Название записи','Статус конвертации','Размер исходной записи, байт','Длительность записи, с','МТС: просмотр записи','Комментарий','Размер исходной записи, МБ','Длительность записи'];
 const r=(id,url)=>({id,sid:'10',name:'=bad',date:'2026-11-07',fields:{'Размер исходной записи, байт':1000000,'Длительность записи, с':60,'МТС: просмотр записи':url}});
 const result=c.mtsMeetingReplaceBatchRows_(h,[r('1','url1'),r('2','url2'),r('3','url2'),r('4','url4')],new Set(['1']),{title:'subject',description:'teacher'},new Map([['10',{ownerEmail:'a@b.c',eventId:'100'}]]),new Map([['url4','99']]));
 assert.equal(result.length,3);assert.equal(result[0][6],"'=bad");assert.equal(result[0][10],'url2');assert.equal(result[1][10],'');assert.equal(result[2][10],'');assert.equal(result[0][12],1);assert.equal(result[0][13],'00:01:00');
});
test('long scan and apply are distinct HTML callbacks, with no suspended modal prompt',()=>{
 const html=fs.readFileSync(path.join(__dirname,'../src/MeetingReplaceDialog.html'),'utf8');
 assert.doesNotMatch(src,/ui\.(?:prompt|alert)\(/);
 assert.match(html,/mtsMeetingReplacePrepare/);assert.match(html,/mtsMeetingReplaceScan/);assert.match(html,/mtsMeetingReplaceApply/);
 const scan=src.slice(src.indexOf('function mtsMeetingReplaceScan('),src.indexOf('function mtsMeetingReplaceSafe_'));
 assert.doesNotMatch(scan,/SpreadsheetApp\./);
});
