'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict');
const fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');
const source=fs.readFileSync(path.join(__dirname,'../src/RecordingAccessAuto.js'),'utf8');
const automation=fs.readFileSync(path.join(__dirname,'../src/RecordingAutomation.js'),'utf8');
function fixture({disabled=false,failCode=0,unknown=false,wrongOwner=false}={}){
 const flag='MTS_RECORD_ACCESS_AUTO_NEW',column='МТС: доступ к онлайн-записи';
 const props=new Map(disabled?[[flag,'false']]:[]),calls=[],audits=[],rows=[['ID записи','ID сессии'],['999','7001']];
 let flushes=0;
 const sh={getName:()=> 'МТС Записи',getLastColumn:()=>rows[0].length,getMaxColumns:()=>20,
   getLastRow:()=>rows.length,getRange:(row,col,n=1,w=1)=>{
     const get=(r,c)=>String(rows[r-1]?.[c-1]??'');
     const range={getDisplayValues:()=>Array.from({length:n},(_,i)=>Array.from({length:w},(_,j)=>get(row+i,col+j))),
       getDisplayValue:()=>get(row,col),setValue:v=>{rows[row-1][col-1]=v;return range;},setFontWeight:()=>range};
     return range;
   }};
 const meeting={sessionId:'7001',ownerId:'101',title:'Тест',account:'room@example.edu'};
 const rec={id:1001,eventSession:{id:7001,createUser:{id:101}}};
 const index=new Map([['7001',meeting]]);
 const ctx=vm.createContext({
   MTS_REC:{sheetName:'МТС Записи'},MTS_RECORD_ACCESS:{policy:'memberships'},
   mtsRecAccessProps_:()=>({getProperty:k=>props.get(k)||null}),
   mtsRecColumns_:()=>Object.fromEntries(rows[0].map((h,i)=>[h,i+1])),mtsRoomsNormalize_:v=>v,
   mtsRecAccessVerifiedIndex_:()=>({index,issues:new Map()}),
   mtsRecAccessRemote_:()=>new Map([['7001',{createdByUser:{id:wrongOwner?102:101}}]]),
   mtsRecAccessRemoteIssue_:(m,remote)=>String(remote.get(m.sessionId).createdByUser.id)!==m.ownerId?'Владелец не совпадает':'',
   mtsRecAccessAudit_:(...args)=>audits.push(args),
   SpreadsheetApp:{flush:()=>{flushes++;}},Utilities:{getUuid:()=> 'uuid'},
   mtsRoomsApi_:(method,route,payload)=>{
      assert.equal(method,'put');assert.equal(route,'records/1001');assert.ok(flushes);
      assert.equal(rows.at(-1)[2],'Отправлено — проверить');
      assert.deepEqual({...payload},{isViewable:'true',viewAccess:'memberships'});
      calls.push(route);
      if(failCode||unknown){const e=Error('failed');if(failCode)e.httpCode=failCode;throw e;}
      return {};
   },Logger:{log:()=>{}},
   PropertiesService:{getScriptProperties:()=>({getProperty:k=>props.get(k)||null,setProperty:(k,v)=>props.set(k,v),deleteProperty:k=>props.delete(k)})}
 });
 vm.runInContext(source,ctx);
 const init=()=>ctx.mtsRecAccessAutoInit_(sh);
 const add=a=>{rows.push(['1001','7001','Ожидает выдачи прав']);ctx.mtsRecAccessAutoRegister_(a,'1001','7001');};
 const apply=(a,item=rec)=>ctx.mtsRecAccessAutoApply_(a,item,meeting,Date.now()+60000);
 return {ctx,rows,props,calls,audits,init,add,apply,rec,meeting,sh,index,column};
}
test('automatic rights persist marker before PUT, apply by exact record ID, never retry successful rows',()=>{
 const f=fixture(),a=f.init();f.add(a);f.apply(a);
 assert.equal(f.rows.at(-1)[2],'Применено');assert.deepEqual(f.calls,['records/1001']);
 assert.equal(f.rows[1][2],undefined,'old rows not modified');
 f.apply(f.init());assert.equal(f.calls.length,1);
});
test('ambiguous errors never resend and explicit off does not create columns',()=>{
 const f=fixture({unknown:true}),a=f.init();f.add(a);f.apply(a);
 assert.equal(f.rows.at(-1)[2],'Отправлено — проверить');
 f.apply(f.init());assert.equal(f.calls.length,1);
 const off=fixture({disabled:true});assert.equal(off.init(),null);assert.equal(off.rows[0].length,2);
});
test('wrong owner, wrong record identity and duplicate IDs cannot trigger PUT',()=>{
 const f=fixture({wrongOwner:true}),a=f.init();f.add(a);f.apply(a);assert.equal(f.calls.length,0);
 const d=fixture(),b=d.init();d.add(b);d.rows.push(['1001','7001','Ожидает выдачи прав']);
 d.apply(d.init());assert.equal(d.calls.length,0);
 const i=fixture(),c=i.init();i.add(c);i.apply(c,{id:1001,eventSession:{id:7002}});assert.equal(i.calls.length,0);
});
test('a new record already reported memberships needs no PUT',()=>{
 const f=fixture(),a=f.init();f.add(a);f.apply(a,{...f.rec,isViewable:true,viewAccess:'memberships'});
 assert.equal(f.rows.at(-1)[2],'Применено');assert.equal(f.calls.length,0);
});
test('ordinary scheduled discovery passes exact record to auto rights, leaves existing entries alone',()=>{
 const f=fixture(),c=f.ctx;
 c.Utilities.formatDate=()=> '2026-11-25';
 c.Utilities.computeDigest=()=>[1];c.Utilities.base64EncodeWebSafe=()=> 'digest';
 c.Utilities.DigestAlgorithm={SHA_256:'sha'};
 c.mtsRecSheet_=()=>f.sh;c.mtsRecExistingIds_=()=>new Set(f.rows.slice(1).map(r=>r[0]));
 c.mtsRecAllRecords_=()=>[{id:999,eventSession:{id:7001}},f.rec];
 c.mtsRecSourceFields_=()=>({});c.mtsRecAppend_=(sh,r)=>f.rows.push([r['ID записи'],r['ID сессии'],r[f.column]]);
 vm.runInContext(automation,c);
 const out=c.mtsAutoDiscover_({index:f.index,scheduled:true,deadline:Date.now()+60000});
 assert.equal(out.added,1);assert.equal(out.accessApplied,1);assert.deepEqual(f.calls,['records/1001']);
 assert.equal(f.rows[1][2],undefined);
 const next=c.mtsAutoDiscover_({index:f.index,scheduled:true,deadline:Date.now()+60000});
 assert.equal(next.added,0);assert.equal(f.calls.length,1);
});
