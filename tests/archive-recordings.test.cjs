'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs'),vm=require('node:vm'),path=require('node:path');
const src=fs.readFileSync(path.join(__dirname,'../src/ArchiveRecordings.js'),'utf8');
function fixture({pages=[],props={},disks={}}={}){
 const calls=[];
 const ctx=vm.createContext({
   MTS_REC:{headers:['ID записи','ID сессии'],sheetName:'МТС Записи'},
   MTS_YD:{columns:['Яндекс: статус']},
   mtsRoomsItems_:x=>x,
   mtsRoomsApi_:(method,route)=>{calls.push({method,route});return pages.shift()||[];},
   mtsRecSourceFields_:r=>({'Длительность записи, с':r.duration||'','Размер исходной записи, байт':r.size||'','МТС: просмотр записи':''}),
   mtsRecDurationDisplay_:s=>s?String(s):'',
   mtsRecMegabytes_:b=>b?b/1e6:'',
   PropertiesService:{getScriptProperties:()=>({getProperty:k=>props[k]})},
   mtsYdRequest_:(method,route,params,accepted,token)=>{
      calls.push({method,route,token});assert.ok(token);return disks[token];
   }
 });
 vm.runInContext(src,ctx);
 return {ctx,calls};
}
const owner={id:'42',email:'archive@example.org'};
test('strict inclusive dates and exact account lookup',()=>{
 const {ctx}=fixture();
 assert.equal(ctx.mtsArchiveDate_('01.12.2026'),'2026-12-01');
 assert.throws(()=>ctx.mtsArchiveDate_('31.11.2026'));
 assert.throws(()=>ctx.mtsArchiveDate_('2026-2-1'));
 assert.equal(ctx.mtsArchiveOwner_([owner],'ARCHIVE@example.org').id,'42');
 assert.throws(()=>ctx.mtsArchiveOwner_([owner],'other'));
});
test('search is limited to account and both dates; includes records without session',()=>{
 const {ctx,calls}=fixture({pages:[[{
   id:1,createAt:'2026-11-01 09:00:00'
 },{id:2,createAt:'2026-11-30 20:00:00',isDeleted:true}]]});
 const rows=ctx.mtsArchiveSearch_(owner,'01.11.2026','30.11.2026');
 assert.equal(rows.length,1);
 assert.equal(rows[0].id,1);
 const q=new URLSearchParams(calls[0].route.split('?')[1]);
 assert.equal(q.get('userId'),'42');
 assert.equal(q.get('from'),'2026-11-01 00:00:00');
 assert.equal(q.get('to'),'2026-11-30 23:59:59');
 assert.equal(calls[0].method,'get');
});
test('pagination does not silently omit or repeat records',()=>{
 const full=Array.from({length:500},(_,i)=>({id:i+1,createAt:'2026-11-02'}));
 const f=fixture({pages:[full,[{id:501,createAt:'2026-11-02'}]]});
 assert.equal(f.ctx.mtsArchiveSearch_(owner,'2026-11-01','2026-11-30').length,501);
 assert.match(f.calls[1].route,/offset=500$/);
 const dup=fixture({pages:[full,full]});
 assert.throws(()=>dup.ctx.mtsArchiveSearch_(owner,'2026-11-01','2026-11-30'),/повтор ID/);
 const outside=fixture({pages:[[{id:1,createAt:'2026-10-31'}]]});
 assert.throws(()=>outside.ctx.mtsArchiveSearch_(owner,'2026-11-01','2026-11-30'),/период/);
});
test('inventory does not infer a one-off type, event ID or conversion from record URL',()=>{
 const {ctx}=fixture();
 const r=ctx.mtsArchiveRow_({id:123,name:'=formula',eventSession:{id:99,createUser:{id:44,email:'a@b.c'}}},
  owner,new Map(),new Set(['123']),'stamp');
 assert.equal(r['Тип встречи'],'Не определён');
 assert.equal(r['ID мероприятия'],'');
 assert.equal(r['Статус конвертации'],'Не проверена');
 assert.equal(r['Есть в МТС Записи'],'Да');
 assert.equal(r['Название записи'],"'=formula");
 assert.equal(r['ID исходного аккаунта'],'42');
 assert.equal(r['ID владельца по API'],'44');
 const p=ctx.mtsArchiveRow_({id:123,eventSession:{id:99}},owner,new Map([['99',{eventId:88}]]),new Set(),'stamp');
 assert.equal(p['Тип встречи'],'Постоянная');
 assert.equal(p['ID мероприятия'],'88');
});
test('archive disk never falls back to primary and checks separate user identity',()=>{
 const p={MTS_YANDEX_TOKEN:'main',MTS_ARCHIVE_YANDEX_TOKEN:'other',MTS_ARCHIVE_YANDEX_FOLDER:'disk:/Archive'};
 const f=fixture({props:p,disks:{other:{user:{uid:'2',login:'archive'},total_space:10,used_space:3},main:{user:{uid:'1'}}}});
 assert.equal(f.ctx.mtsArchiveYdCheck_().verified,true);
 assert.equal(f.calls[0].token,'other');
 assert.equal(f.calls[1].token,'main');
 assert.ok(f.calls.every(x=>x.method==='get'));
 const missing=fixture({props:{...p,MTS_ARCHIVE_YANDEX_TOKEN:''}});
 assert.throws(()=>missing.ctx.mtsArchiveYdCheck_(),/MTS_ARCHIVE_YANDEX_TOKEN/);
 assert.equal(missing.calls.length,0);
 const same=fixture({props:{...p,MTS_ARCHIVE_YANDEX_TOKEN:'main'}});
 assert.throws(()=>same.ctx.mtsArchiveYdCheck_(),/совпадает/);
 const sameUser=fixture({props:p,disks:{other:{user:{uid:'1'}},main:{user:{uid:'1'}}}});
 assert.throws(()=>sameUser.ctx.mtsArchiveYdCheck_(),/одному Яндекс Диску/);
});
