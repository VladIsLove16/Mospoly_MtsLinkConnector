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

test('HTTP 502 at a nonzero offset rescans smaller nonoverlapping periods without losing or doubling records',()=>{
 const c=fixture(),calls=[],r=(id,sid='10')=>({id,eventSession:{id:sid},createAt:'2026-11-07 15:00:00'});
 const data={
  '2026-11-01/2026-11-04/0':[r('1')],
  '2026-11-01/2026-11-02/0':[r('1')],
  '2026-11-01/2026-11-02/1':[],
  '2026-11-03/2026-11-04/0':[r('2'),r('3','99')],
  '2026-11-03/2026-11-04/2':[]
 };
 const result=c.mtsMeetingReplaceInventory_('2026-11-01','2026-11-04',new Map([['10',{}]]),Date.now()+10000,(_method,route)=>{
  const q=new URLSearchParams(route.split('?')[1]),key=[q.get('from').slice(0,10),q.get('to').slice(0,10),q.get('offset')].join('/');
  calls.push(key);assert.equal(q.get('limit'),'250');
  if(key==='2026-11-01/2026-11-04/1')throw Error('API HTTP 502 [records]: <!DOCTYPE html>');
  assert.ok(Object.hasOwn(data,key),key);return data[key];
 },()=>{throw Error('unexpected sleep');});
 assert.deepEqual(Array.from(result,x=>x.id),['1','2']);
 assert.deepEqual(calls,['2026-11-01/2026-11-04/0','2026-11-01/2026-11-04/1','2026-11-01/2026-11-02/0','2026-11-01/2026-11-02/1','2026-11-03/2026-11-04/0','2026-11-03/2026-11-04/2']);
});
test('single-day transient error retries the identical page; persistent failure is not a successful empty inventory',()=>{
 const c=fixture(),calls=[],delays=[],r={id:'1',eventSession:{id:'10'},createAt:'2026-11-07'};
 const result=c.mtsMeetingReplaceInventory_('2026-11-07','2026-11-07',new Map([['10',{}]]),Date.now()+10000,(_method,q)=>{
  calls.push(q);if(calls.length===1)return [r];if(calls.length===2)throw Error('API HTTP 502: <html>');return [];
 },ms=>delays.push(ms));
 assert.deepEqual(Array.from(result,x=>x.id),['1']);assert.equal(calls[1],calls[2]);assert.deepEqual(delays,[1000]);
 assert.throws(()=>c.mtsMeetingReplaceInventory_('2026-11-07','2026-11-07',new Map(),Date.now()+10000,()=>{throw Error('API HTTP 502: <html>');},()=>{}),e=>/HTTP 502.*2026-11-07.*смещение 0.*ссылка не заменена/.test(e.message)&&!e.message.includes('<html>'));
});
test('scan checkpoints complete weekly ranges and only enters ready after the last interval',()=>{
 const c=fixture(),calls=[];
 let p={phase:'scan',from:'2026-10-20',to:'2026-10-29',old:{sessionId:'10'},next:{sessionId:'20'},existing:['1']};
 c.mtsMeetingReplaceLoad_=(_token,phase)=>{assert.equal(p.phase,phase);return JSON.parse(JSON.stringify(p));};
 c.mtsMeetingReplaceSave_=(_token,value)=>{p=JSON.parse(JSON.stringify(value));};
 c.mtsRecSourceFields_=()=>({});
 c.mtsMeetingReplaceInventory_=(a,b)=>{calls.push([a,b]);return [{id:String(calls.length),eventSession:{id:calls.length===1?'10':'20'},createAt:a}];};
 const first=c.mtsMeetingReplaceScan('token');
 assert.equal(first.pending,true);assert.equal(first.checkedThrough,'2026-10-26');assert.equal(p.phase,'scan');
 assert.equal(p.nextDay,'2026-10-27');
 const final=c.mtsMeetingReplaceScan('token');
 assert.equal(final.pending,undefined);assert.equal(final.old,1);assert.equal(final.replacement,1);assert.equal(final.missing,1);assert.equal(p.phase,'ready');
 assert.deepEqual(calls,[['2026-10-20','2026-10-26'],['2026-10-27','2026-10-29']]);
});

function auditFixture(rows,initialWidth=26){
 const c=fixture(),writes=[];let width=initialWidth,frozen=0,flushes=0,created=0;
 const sh={
  getLastRow:()=>rows.length,getMaxColumns:()=>width,
  insertColumnsAfter:(at,count)=>{assert.equal(at,width);width+=count;},
  getRange:(row,col,n,m)=>({getDisplayValues:()=>Array.from({length:n},(_,i)=>Array.from({length:m},(_,j)=>rows[row+i-1]?.[col+j-1]??'')),
   setValues:values=>{writes.push({row,col,values});for(let i=0;i<n;i++){rows[row+i-1]??=[];for(let j=0;j<m;j++)rows[row+i-1][col+j-1]=values[i][j];}}}),
  setFrozenRows:n=>{frozen=n;}
 };
 c.SpreadsheetApp={flush:()=>{flushes++;}};
 const book={getSheetByName:()=>sh,insertSheet:()=>{created++;return sh;}};
 return {c,sh,book,writes,rows,stats:()=>({width,frozen,flushes,created})};
}
test('existing empty replacement journal is initialized automatically after a failed header write',()=>{
 const f=auditFixture([]);
 assert.equal(f.c.mtsMeetingReplaceAudit_(f.book),f.sh);
 assert.equal(f.rows[0][0],'Время');assert.equal(f.rows[0][16],'Статус');
 assert.equal(f.rows[0][19],'Прежний ownerId');assert.equal(f.rows[0].length,20);
 assert.equal(f.stats().frozen,1);assert.equal(f.stats().flushes,1);assert.equal(f.stats().created,0);
});
test('partial empty journal header is repaired and a legacy populated journal keeps its history',()=>{
 const f=auditFixture([['Время','Лист']]);
 f.c.mtsMeetingReplaceAudit_(f.book);
 const legacy=Array.from(f.rows[0]).slice(0,17),entry=['2026-12-14','Лист',7];
 const old=auditFixture([legacy,entry],17);
 old.c.mtsMeetingReplaceAudit_(old.book);
 assert.deepEqual(old.rows[1],entry);
 assert.equal(old.rows[0][19],'Прежний ownerId');assert.equal(old.stats().width,20);
 assert.equal(old.writes.length,1);assert.equal(old.writes[0].col,18);
});
test('nonempty unknown replacement journal is never overwritten',()=>{
 const f=auditFixture([['Время','Неизвестный'],['existing','data']]);
 assert.throws(()=>f.c.mtsMeetingReplaceAudit_(f.book),/столбец 2.*История не изменена/);
 assert.equal(f.writes.length,0);assert.deepEqual(f.rows,[['Время','Неизвестный'],['existing','data']]);
});
