'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs'),vm=require('node:vm'),path=require('node:path');
const src=fs.readFileSync(path.join(__dirname,'../src/ArchiveRecordings.js'),'utf8');
function fixture({pages=[],props={},disks={},resource=null}={}){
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
   mtsYdFolder_:()=>props.MTS_YANDEX_FOLDER||'disk:/Main',
   mtsYdRequest_:(method,route)=>{
      const token=props.MTS_YANDEX_TOKEN;
      calls.push({method,route,token});assert.ok(token);return disks[token];
   },
   mtsYdGetResource_:path=>{
      calls.push({method:'get',route:'/resources',path,token:props.MTS_YANDEX_TOKEN});
      return resource;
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
test('archive folder uses existing token and validates an existing separate directory',()=>{
 const p={MTS_YANDEX_TOKEN:'main',MTS_ARCHIVE_YANDEX_TOKEN:'ignored',MTS_ARCHIVE_YANDEX_FOLDER:'disk:/Archive'};
 const f=fixture({props:p,disks:{main:{user:{login:'main'},total_space:10,used_space:3}},
  resource:{type:'dir',path:'disk:/Archive'}});
 assert.equal(f.ctx.mtsArchiveYdCheck_().folder,'disk:/Archive');
 assert.ok(f.calls.every(x=>x.method==='get'&&x.token==='main'));
 assert.equal(f.calls[1].path,'disk:/Archive');
 const missing=fixture({props:{...p,MTS_ARCHIVE_YANDEX_FOLDER:''}});
 assert.throws(()=>missing.ctx.mtsArchiveYdCheck_(),/MTS_ARCHIVE_YANDEX_FOLDER/);
 assert.equal(missing.calls.length,0);
 for(const folder of ['disk:/Main','disk:/Main/Archive','disk:/','https://disk.yandex.ru/d/foo']){
   const bad=fixture({props:{...p,MTS_ARCHIVE_YANDEX_FOLDER:folder}});
   assert.throws(()=>bad.ctx.mtsArchiveYdCheck_());
   assert.equal(bad.calls.length,0);
 }
});
test('archive folder must already exist and be a directory, with no writes',()=>{
 const props={MTS_YANDEX_TOKEN:'main',MTS_ARCHIVE_YANDEX_FOLDER:'disk:/Archive'};
 for(const resource of [null,{type:'file',path:'disk:/Archive'},{type:'dir',path:'disk:/Else'}]){
   const f=fixture({props,disks:{main:{}},resource});
   assert.throws(()=>f.ctx.mtsArchiveYdCheck_());
   assert.ok(f.calls.every(x=>x.method==='get'));
 }
});
test('archive import preserves the main sheet and deduplicates repeat searches',()=>{
 const {ctx}=fixture();
 ctx.MTS_REC.headers.push('Название записи','Длительность записи, с','Длительность записи','Дата записи','МТС: просмотр записи');
 const sheets=new Map();
 function sheet(name,rows=[]){
   const values=rows.map(r=>r.slice());
   const sh={name,values,getMaxColumns:()=>100,getMaxRows:()=>1000,
     getLastRow:()=>values.length,getLastColumn:()=>values[0]?.length||0,
     setFrozenRows:()=>{},getRange:(row,col,n,w)=>{
       const r={setFontWeight:()=>r,setNumberFormat:()=>r,
         getDisplayValues:()=>Array.from({length:n},(_,i)=>Array.from({length:w},(_,j)=>String(values[row+i-1]?.[col+j-1]??''))),
         setValues:data=>{for(let i=0;i<n;i++){const a=values[row+i-1]||(values[row+i-1]=[]);
           for(let j=0;j<w;j++)a[col+j-1]=data[i][j];}return r;}};
       return r;
     }};
   return sh;
 }
 const main=sheet('МТС Записи',[['ID записи'],['1']]);sheets.set(main.name,main);
 const book={getSheetByName:n=>sheets.get(n)||null,insertSheet:n=>{const sh=sheet(n);sheets.set(n,sh);return sh;}};
 ctx.mtsRecExistingIds_=sh=>{const col=sh.values[0].indexOf('ID записи');return new Set(sh.values.slice(1).map(r=>String(r[col])));};
 ctx.Utilities={formatDate:()=> '2026-12-02 19:00:00'};
 const records=[{id:1,name:'One',duration:60,createAt:'2026-11-01'},{id:2,name:'Two',duration:120,createAt:'2026-11-01'}];
 const a=ctx.mtsArchiveImport_(book,records,owner,new Map());
 assert.equal(a.added,2);assert.equal(a.overlap,1);assert.equal(a.duration,180);
 assert.equal(a.sh.values[1][a.sh.values[0].indexOf('Есть в МТС Записи')],'Да');
 const b=ctx.mtsArchiveImport_(book,records,owner,new Map());
 assert.equal(b.added,0);assert.equal(b.existing,2);
 assert.deepEqual(main.values,[['ID записи'],['1']]);assert.equal(a.sh.values.length,3);
});
