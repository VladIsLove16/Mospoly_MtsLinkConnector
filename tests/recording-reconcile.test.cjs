'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs'),vm=require('node:vm'),path=require('node:path');
function load(names,base={}){
 const ctx=vm.createContext({...base});
 names.forEach(name=>vm.runInContext(fs.readFileSync(path.join(__dirname,'../src/'+name),'utf8'),ctx));
 return ctx;
}
function item(values={}){
 const v={'ID записи':'2132598915','ID сессии':'26589061196',
   'ID конвертации':'2144125565','Дата записи':'2026-10-22 16:08:27',
   'Дисциплина':'Тестовый предмет','Название записи':'',
   'Статус конвертации':'completed','Прогресс конвертации, %':'',
   'МТС: просмотр записи':'','МТС: удаление':'','МТС: удалена, дата':'',
   'Размер исходной записи, байт':'','Длительность записи, с':'',
   'Размер исходной записи, МБ':'','Размер MP4, байт':'',
   'Размер MP4, МБ':'','MP4 ссылка':'',
   'Яндекс: статус':'Загружено','Яндекс: путь':'disk:/MTS-Link-Recordings/test_2132598915.mp4',
   'Яндекс: операция':'','Яндекс: ссылка':'',
   'Яндекс: размер, байт':'74924714','Яндекс: размер, МБ':'',
   'Яндекс: открыть файл':'',...values};
 return {v,get:name=>String(v[name]??''),set:(name,value)=>{
   v[name]=String(value);
   if(name==='Размер исходной записи, байт')v['Размер исходной записи, МБ']=String(Number(value)/1000000);
   if(name==='Размер MP4, байт')v['Размер MP4, МБ']=String(Number(value)/1000000);
   if(name==='Яндекс: размер, байт')v['Яндекс: размер, МБ']=String(Number(value)/1000000);
 }};
}
test('existing completed recording receives missing MTS viewer, duration, MP4, and private Yandex link',()=>{
 const calls=[];
 const ctx=load(['Config.js','Recordings.js','StorageYandex.js','RecordingReconcile.js'],{
   mtsRoomsNormalize_:x=>String(x).trim().toLowerCase(),
   mtsRoomsItems_:x=>x,
   mtsRoomsApi_:(method,uri)=>{
     assert.equal(method,'get');calls.push(uri);
     if(uri.startsWith('records?'))return [{id:2132598915,
       eventSession:{id:26589061196},
       name:'Управление программными проектами',
       link:'https://events.webinar.ru/s/room/record-new/2132598915',
       size:12000000,duration:2700}];
     if(uri==='fileSystem/file/2144125565')return {size:74924714,downloadUrl:'https://events-storage.webinar.ru/api-storage/download/example.mp4'};
     throw Error('Unexpected API '+uri);
   }
 });
 const c=item();
 const a=ctx.mtsRecReconcileOne_(c);
 assert.ok(a.filled>=7);
 assert.equal(c.get('МТС: просмотр записи'),'https://events.webinar.ru/s/room/record-new/2132598915');
 assert.match(c.get('Яндекс: открыть файл'),/^https:\/\/disk.yandex.ru\/client\/disk/);
 assert.equal(c.get('Размер MP4, байт'),'74924714');
 assert.equal(c.get('Длительность записи, с'),'2700');
 assert.equal(c.get('Прогресс конвертации, %'),'100');
 assert.equal(c.get('Яндекс: статус'),'Загружено');
 assert.equal(c.get('Яндекс: ссылка'),'');
 const count=calls.length;
 const again=ctx.mtsRecReconcileOne_(c);
 assert.equal(again.filled,0,'second pass makes no changes');
 assert.equal(calls.length,count,'no repeat MTS/Yandex remote lookup for completed fields');
});
test('preserves deliberate deletion marker and never recreates MTS viewer link',()=>{
 const ctx=load(['Config.js','Recordings.js','StorageYandex.js','RecordingReconcile.js'],{
  mtsRoomsNormalize_:x=>String(x).trim().toLowerCase(),
  mtsRoomsApi_:()=>{throw Error('Should not lookup deleted original');}
 });
 const c=item({'МТС: просмотр записи':'Удалена','МТС: удаление':'Удалена',
    'Размер MP4, байт':'74924714','Размер исходной записи, байт':'12000000',
    'Длительность записи, с':'200','Название записи':'Есть'});
 ctx.mtsRecReconcileOne_(c);
 assert.equal(c.get('МТС: просмотр записи'),'Удалена');
});
test('failed remote Yandex lookup never claims a missing file was uploaded',()=>{
 const ctx=load(['Config.js','Recordings.js','StorageYandex.js','RecordingReconcile.js'],{
  mtsRoomsNormalize_:x=>String(x).trim().toLowerCase(),
  mtsRoomsItems_:x=>x,
  mtsRoomsApi_:(method,uri)=>uri.startsWith('records?')?[{id:2132598915,eventSession:{id:26589061196}}]:
    {size:74924714,downloadUrl:'https://events.webinar.ru/test.mp4'},
  PropertiesService:{getScriptProperties:()=>({getProperty:()=>''})}
 });
 ctx.mtsYdGetResource_=()=>{throw Error('Яндекс API HTTP 500');};
 const c=item({'Яндекс: статус':'','Яндекс: путь':'','Размер MP4, байт':'74924714',
 'Название записи':'Есть','Длительность записи, с':'100',
 'Размер исходной записи, байт':'123','МТС: просмотр записи':'https://events.webinar.ru/record-new/1'});
 const r=ctx.mtsRecReconcileOne_(c);
 assert.equal(c.get('Яндекс: статус'),'');
 assert.equal(c.get('Яндекс: путь'),'');
 assert.match(r.errors.join(' '),/HTTP 500/);
});
test('selected link repair handles only first 10 and reports remainder without failing',()=>{
 const rows=Array.from({length:12},(_,i)=>item({'ID записи':String(i+100)}));
 const alerts=[],touched=[];
 const sh={getName:()=> 'МТС Записи'};
 const ctx=load(['Config.js','Recordings.js','RecordingReconcile.js'],{
  mtsRoomsNormalize_:x=>String(x).trim().toLowerCase(),
  SpreadsheetApp:{getActiveSheet:()=>sh,getUi:()=>({alert:x=>alerts.push(x)})},
  mtsRoomsError_:e=>{throw e}
 });
 ctx.mtsRecSheet_=()=>sh;
 ctx.mtsYdEnsureColumns_=()=>{};
 ctx.mtsBulkRows_=()=>Array.from({length:12},(_,i)=>i+2);
 ctx.mtsBulkLock_=fn=>fn();
 ctx.mtsRecContext_=(_sh,row)=>rows[row-2];
 ctx.mtsRecReconcileOne_=c=>{touched.push(c.get('ID записи'));return {filled:1,errors:[],missing:[]};};
 ctx.mtsRecRefreshViewerLinksSelected();
 assert.deepEqual(touched,Array.from({length:10},(_,i)=>String(i+100)));
 assert.match(alerts.at(-1),/Осталось за пределом 10 строк: 2/);
});
test('bulk conversion and Yandex checks each take first 10 selected rows',()=>{
 const src=fs.readFileSync(path.join(__dirname,'../src/BulkOperations.js'),'utf8');
 const names=['Дисциплина','ID конвертации','Статус конвертации','Яндекс: статус'];
 const selected=Array.from({length:12},(_,i)=>i+2);
 const journal=selected.map((_,i)=>({'ID конвертации':String(1000+i),
   'Статус конвертации':'completed','Яндекс: статус':'Загружено'}));
 const sh={getLastRow:()=>13,getRange:(r,col,height)=>({getDisplayValues:()=>
   Array.from({length:height},(_,i)=>[String(journal[r-2+i][names[col-1]]??'')])})};
 const messages=[],touched=[];
 const ctx=vm.createContext({
  MTS_BULK:{maxRunMs:180000,maxCheck:25},
  SpreadsheetApp:{getUi:()=>({alert:(label,msg)=>messages.push(msg),ButtonSet:{OK:'OK'}})},
  mtsRoomsNormalize_:v=>String(v).trim().toLowerCase(),
  mtsRecColumns_:()=>Object.fromEntries(names.map((n,i)=>[n.toLowerCase(),i+1])),
  mtsRecContext_:(_,row)=>({get:name=>journal[row-2][name]||'',set:()=>{}}),
  mtsRecProgressIndex_:()=>new Map(),mtsYdEnsureColumns_:()=>{},
  mtsRoomsError_:e=>{throw e}
 });
 vm.runInContext(src,ctx);
 ctx.mtsBulkRecordingRows_=()=>({sh,rows:selected,issues:[]});
 ctx.mtsBulkLock_=fn=>fn();
 ctx.mtsRecReconcileOne_=c=>{touched.push(c.get('ID конвертации'));return {filled:0,errors:[],missing:[]};};
 ctx.mtsBulkCheckSelected();
 assert.deepEqual(touched.map(Number),Array.from({length:10},(_,i)=>1000+i));
 assert.match(messages.at(-1),/Осталось за пределом 10 строк: 2/);
 touched.length=0;
 ctx.mtsBulkCheckYandexSelected();
 assert.equal(touched.length,10);
 assert.match(messages.at(-1),/Осталось за пределом 10 строк: 2/);
});
