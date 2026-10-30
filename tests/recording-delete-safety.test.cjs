'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs'),vm=require('node:vm'),path=require('node:path');
const source=fs.readFileSync(path.join(__dirname,'../src/RecordingDelete.js'),'utf8');
function fixture(overrides={},config={}) {
 const v={'ID записи':'2132598915','ID сессии':'26589061196',
   'ID конвертации':'2144125565','Дата записи':'2026-10-22 16:08:27',
   'Дисциплина':'Управление программными проектами','Название записи':'Название',
   'МТС: просмотр записи':'https://events.webinar.ru/room/record-new/2132598915',
   'МТС: удаление':'','МТС: удалена, дата':'',
   'Статус конвертации':'completed','Яндекс: статус':'Загружено',
   'Размер MP4, байт':'74924714','Яндекс: размер, байт':'74924714',
   'Яндекс: путь':'disk:/MTS-Link-Recordings/Управление программными проектами_2132598915.mp4',
   'Яндекс: открыть файл':'https://disk.yandex.ru/client/disk/path',
   ...overrides};
 const events=[],deleted=[],logs=[],alerts=[];
 const ctx=vm.createContext({
   MTS_ROOMS:{api:'https://userapi.mts-link.ru/v3/'},
   PropertiesService:{getScriptProperties:()=>({getProperty:key=>
     key==='MTS_RECORD_DELETE_ENABLED'?config.flag??'true':''})},
   mtsRoomsToken_:()=> 'SECRET',
   mtsRoomsApi_:(method,uri)=>{
     events.push([method,uri]);
     if(uri.startsWith('converted-records?')){
       const original=config.conversionMismatch?'999':v['ID записи'];
       return [{id:Number(v['ID конвертации']),state:'completed',
         recordFile:{id:Number(original),eventSession:{id:Number(v['ID сессии'])}}}];
     }
     if(uri.startsWith('fileSystem/file/'))return {size:Number(v['Размер MP4, байт'])};
     throw Error('Unexpected MTS URI '+uri);
   },
   mtsRoomsItems_:x=>x,
   mtsRecLookupOnline_:c=>config.missingOnline?null:
     {id:Number(c.get('ID записи')),eventSession:{id:Number(c.get('ID сессии'))}},
   mtsYdFolder_:()=> 'disk:/MTS-Link-Recordings',
   mtsYdPrivateLink_:str=>str.startsWith('disk:/')?'https://disk.yandex.ru/client/disk/path':'',
   mtsYdGetResource_:()=>config.missingResource?null:{
     type:'file',size:config.resourceSize??74924714,
     created:new Date(Date.now()-(config.archiveAgeDays??9)*86400000).toISOString()
   },
   mtsCycleLog_:(_run,_stage,status,detail)=>{
     logs.push({status,detail});return !config.failAudit;
   },
   mtsRecContext_:()=>({row:2,get:name=>String(v[name]??''),set:(name,value)=>{v[name]=value;}}),
   Utilities:{getUuid:()=> 'test-run',formatDate:()=> '2026-10-29'},
   SpreadsheetApp:{flush:()=>events.push(['flush']),
     getActiveSheet:()=>({getName:()=> 'МТС Записи'}),
     getUi:()=>({ButtonSet:{YES_NO:1,OK_CANCEL:2},Button:{YES:1,OK:1},
       alert:(...args)=>{alerts.push(args);return 1;},
       prompt:()=>({getSelectedButton:()=>1,getResponseText:()=> 'УДАЛИТЬ '+v['ID записи']})})},
   LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock:()=>{}})},
   UrlFetchApp:{fetch:(url,opts)=>{
     deleted.push({url,opts,preStatus:v['МТС: удаление']});
     if(config.networkFailure)throw Error('network failure');
     return {getResponseCode:()=>config.deleteStatus??204};
   }},
 });
 vm.runInContext(source,ctx);
 const c={row:2,get:name=>String(v[name]??''),set:(name,value)=>{v[name]=value;}};
 return {ctx,c,v,events,deleted,logs,alerts};
}
test('only after 7-day verified archive and two confirmations DELETE exactly one record once',()=>{
 const f=fixture();
 const plan=f.ctx.mtsRecDeletePreflight_(f.c);
 const result=f.ctx.mtsRecDeleteApply_({},2,plan);
 assert.equal(result.recordId,'2132598915');
 assert.equal(f.deleted.length,1);
 assert.equal(f.deleted[0].url,'https://userapi.mts-link.ru/v3/records/2132598915');
 assert.equal(f.deleted[0].opts.method,'delete');
 assert.equal(f.deleted[0].opts.followRedirects,false);
 assert.equal(f.deleted[0].preStatus,'Удаление отправлено — проверить');
 assert.equal(f.v['МТС: просмотр записи'],'Удалена');
 assert.equal(f.v['МТС: удаление'],'Удалена');
 assert.match(f.v['МТС: удалена, дата'],/^\d{4}-/);
 assert.equal(f.v['Яндекс: статус'],'Загружено');
 assert.equal(f.v['Яндекс: путь'],'disk:/MTS-Link-Recordings/Управление программными проектами_2132598915.mp4');
 assert.deepEqual(f.logs.map(x=>x.status),['ПЕРЕД УДАЛЕНИЕМ','УДАЛЕНА']);
 assert.throws(()=>f.ctx.mtsRecDeleteApply_({},2,plan),/Повторять DELETE нельзя/);
 assert.equal(f.deleted.length,1);
});
test('blocks deletion without enabled property, fresh file, good resource or matching conversion',()=>{
 for(const config of [
    {flag:'false'},{archiveAgeDays:2},{missingResource:true},
    {resourceSize:1},{conversionMismatch:true},{missingOnline:true},{failAudit:true}
 ]){
   const f=fixture({},config);
   if(config.failAudit){
     const p=f.ctx.mtsRecDeletePreflight_(f.c);
     assert.throws(()=>f.ctx.mtsRecDeleteApply_({},2,p),/обязательную запись/);
   }else assert.throws(()=>f.ctx.mtsRecDeletePreflight_(f.c));
   assert.equal(f.deleted.length,0,JSON.stringify(config));
 }
});
test('failed or indeterminate DELETE is never retried and original viewer is preserved',()=>{
 for(const cfg of [{networkFailure:true},{deleteStatus:500},{deleteStatus:429}]){
   const f=fixture({},cfg),p=f.ctx.mtsRecDeletePreflight_(f.c);
   assert.throws(()=>f.ctx.mtsRecDeleteApply_({},2,p),/Исход удаления неизвестен/);
   assert.equal(f.deleted.length,1);
   assert.equal(f.v['МТС: удаление'],'Удаление отправлено — проверить');
   assert.match(f.v['МТС: просмотр записи'],/^https:\/\//);
   assert.equal(f.v['Яндекс: статус'],'Загружено');
   assert.throws(()=>f.ctx.mtsRecDeleteApply_({},2,p),/Повторять DELETE нельзя/);
   assert.equal(f.deleted.length,1);
   assert.equal(f.logs.at(-1).status,'ИСХОД НЕИЗВЕСТЕН');
 }
});
test('preflight refuses missing status, byte mismatch, unexpected disk path and already-deleted rows',()=>{
 for(const changes of [
   {'Статус конвертации':'waiting'},
   {'Яндекс: статус':'Ошибка загрузки'},
   {'Яндекс: размер, байт':'74924713'},
   {'Яндекс: путь':'disk:/PrivateElsewhere/file.mp4'},
   {'МТС: просмотр записи':'Удалена'},
   {'МТС: удаление':'Удаление отправлено — проверить'},
   {'ID конвертации':''}
 ]){
   const f=fixture(changes);
   assert.throws(()=>f.ctx.mtsRecDeletePreflight_(f.c));
   assert.equal(f.deleted.length,0);
 }
});
test('separate destructive menu action is present and not invoked by scheduler',()=>{
 const menu=fs.readFileSync(path.join(__dirname,'../src/Menu.js'),'utf8');
 const schedule=fs.readFileSync(path.join(__dirname,'../src/RecordingSchedule.js'),'utf8');
 assert.match(menu,/mtsRecDeleteSelected/);
 assert.doesNotMatch(schedule,/mtsRecDeleteSelected|mtsRecDeleteApply_|mtsRecDeleteCallOnce_/);
});
