'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict');
const fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');
const src=name=>fs.readFileSync(path.join(__dirname,'../src/'+name),'utf8');

function fixture({status='Повтор конвертации',remoteState='canceled',
  anotherOwnerBusy=false,postFails=false,selected=[2]}={}){
 const fields=['ID записи','ID сессии','ID конвертации','Статус конвертации',
   'Дата записи','Прогресс конвертации, %','Комментарий',
   'Размер исходной записи, байт','MP4 ссылка','Яндекс: путь',
   'Яндекс: операция','Яндекс: статус'];
 const values=[{
   'ID записи':'1001','ID сессии':'7001',
   'ID конвертации':status==='Найдена, не конвертирована'?'':'9001',
   'Статус конвертации':status,'Дата записи':'2026-11-12 12:00:00',
   'Комментарий':'', 'MP4 ссылка':'','Яндекс: путь':'',
   'Яндекс: операция':'','Яндекс: статус':''}];
 if(anotherOwnerBusy)values.push({
   'ID записи':'1002','ID сессии':'7001','ID конвертации':'9002',
   'Статус конвертации':'waiting','Дата записи':'2026-11-12 12:00:00'
 });
 const calls=[],dialogs=[],events=[];
 const sheet={
   getName:()=> 'МТС Записи',
   getLastRow:()=>values.length+1,
   getLastColumn:()=>fields.length,
   getRange:(r,col,n=1,w=1)=>({
     getDisplayValues:()=>Array.from({length:n},(_,i)=>
       Array.from({length:w},(_,j)=>String(values[r-2+i]?.[fields[col-1+j]]||'')))
   })
 };
 const ui={Button:{YES:'YES'},ButtonSet:{YES_NO:'YN',OK:'OK'},
   alert:(...args)=>{dialogs.push(args);return 'YES';}};
 const old={id:9001,state:remoteState,
   recordFile:{id:1001,eventSession:{id:7001}}};
 const remote=status==='Найдена, не конвертирована'?[]:[old];
 if(anotherOwnerBusy)remote.push({id:9002,state:'waiting',
   recordFile:{id:1002,eventSession:{id:7001}}});
 let fail=postFails;
 const ctx=vm.createContext({
   SpreadsheetApp:{
     getActiveSheet:()=>sheet,getActiveSpreadsheet:()=>({}),
     getActiveRangeList:()=>({getRanges:()=>selected.map(row=>({
       getRow:()=>row,getLastRow:()=>row
     }))}),
     getUi:()=>ui,flush:()=>{}
   },
   MTS_REC:{sheetName:'МТС Записи'},
   MTS_REC_RETRY_PENDING:'Повтор конвертации',
   mtsRoomsNormalize_:v=>String(v).trim().toLowerCase(),
   mtsRecSheet_:()=>sheet,
   mtsRecColumns_:()=>Object.fromEntries(fields.map((field,i)=>[field.toLowerCase(),i+1])),
   mtsRecContext_:(_sheet,row)=>({
     sh:sheet,row,
     get:key=>String(values[row-2]?.[key]??''),
     set:(key,val)=>{values[row-2][key]=String(val);}
   }),
   mtsRoomsListAll_:endpoint=>{
     calls.push({method:'list',endpoint});
     if(endpoint==='eventsessions/endless')return [{
       id:7001,createdByUser:{id:270}
     }];
     if(endpoint.startsWith('converted-records?from='))return remote;
     throw Error('Unexpected list endpoint '+endpoint);
   },
   mtsRoomsApi_:(method,endpoint,body)=>{
     calls.push({method,endpoint,body});
     if(method==='get'&&endpoint==='records/conversions/9001')return old;
     if(method==='post'&&endpoint==='records/1001/conversions'){
       if(fail){fail=false;throw Error('MTS API timeout');}
       return {id:9003};
     }
     throw Error('Unexpected API '+method+' '+endpoint);
   },
   mtsRecSizeText_:()=> '0 МБ',
   mtsRecFillSourceInfo_:()=>{},
   mtsRecordingAuditEvent_:(...args)=>events.push(args),
   LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock(){}})},
   Logger:{log:()=>{}},
   Utilities:{sleep:()=>{}},
   mtsRoomsError_:e=>{throw e;}
 });
 vm.runInContext(src('BulkOperations.js'),ctx,{filename:'BulkOperations.js'});
 vm.runInContext(src('RecordingRetryCanceled.js'),ctx,{filename:'RecordingRetryCanceled.js'});
 return {ctx,values,calls,dialogs,events};
}

test('manual Selected launches operator-approved canceled retry once even with preserved old ID',()=>{
 const f=fixture();
 f.ctx.mtsBulkConvertSelected();
 assert.equal(f.values[0]['Статус конвертации'],'waiting');
 assert.equal(f.values[0]['ID конвертации'],'9003');
 assert.equal(f.calls.filter(c=>c.method==='post').length,1);
 assert.match(f.values[0]['Комментарий'],/старый ID 9001/);
 assert.ok(f.dialogs.some(args=>args[0]==='Очередь конвертации'&&
   args[1].includes('Новых запусков: 1')));
});

test('manual retry refuses old conversion that is no longer canceled, with a clear explanation',()=>{
 const f=fixture({remoteState:'completed'});
 f.ctx.mtsBulkConvertSelected();
 assert.equal(f.calls.filter(c=>c.method==='post').length,0);
 assert.equal(f.values[0]['Статус конвертации'],'Повтор конвертации');
 const report=f.dialogs.at(-1)[1];
 assert.match(report,/Пропущено: 1/);
 assert.match(report,/Строка 2/);
 assert.match(report,/больше не подтверждает canceled/);
});

test('manual retry does not bypass owner serialization or change an unrelated waiting row',()=>{
 const f=fixture({anotherOwnerBusy:true});
 const before=JSON.stringify(f.values[1]);
 f.ctx.mtsBulkConvertSelected();
 assert.equal(f.calls.filter(c=>c.method==='post').length,0);
 assert.equal(f.values[0]['Статус конвертации'],'Повтор конвертации');
 assert.equal(JSON.stringify(f.values[1]),before);
 assert.match(f.dialogs.at(-1)[1],/у владельца уже выполняется/);
});

test('unknown outcome leaves a non-retryable manual-check marker; no double POST',()=>{
 const f=fixture({postFails:true});
 f.ctx.mtsBulkConvertSelected();
 assert.equal(f.calls.filter(c=>c.method==='post').length,1);
 assert.equal(f.values[0]['Статус конвертации'],'Ошибка запуска — проверить вручную');
 assert.equal(f.values[0]['ID конвертации'],'');
 assert.match(f.values[0]['Комментарий'],/исход нового POST неизвестен/);
 f.ctx.mtsBulkConvertSelected();
 assert.equal(f.calls.filter(c=>c.method==='post').length,1,
   'second manual Selected may not resend an ambiguous POST');
 assert.match(f.dialogs.at(-1)[1],/статус «Ошибка запуска — проверить вручную»/);
});

test('ordinary newly discovered recording can be manually converted without saved schedule window',()=>{
 const f=fixture({status:'Найдена, не конвертирована'});
 f.ctx.mtsBulkConvertSelected();
 assert.equal(f.calls.filter(c=>c.method==='post').length,1);
 assert.equal(f.values[0]['Статус конвертации'],'waiting');
 assert.equal(f.values[0]['ID конвертации'],'9003');
});

test('selected conversion without confirmed session owner reports why it skipped',()=>{
 const f=fixture({status:'Найдена, не конвертирована'});
 f.values[0]['ID сессии']='9999';
 f.ctx.mtsBulkConvertSelected();
 assert.equal(f.calls.filter(c=>c.method==='post').length,0);
 assert.match(f.dialogs.at(-1)[1],/не удалось подтвердить владельца ID сессии 9999/);
});
