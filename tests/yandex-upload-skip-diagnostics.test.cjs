'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs'),vm=require('node:vm'),path=require('node:path');
const source=fs.readFileSync(path.resolve(__dirname,'../src/BulkOperations.js'),'utf8');

function fixture(states) {
  const alerts=[],uploads=[],errors=[];
  const rows=new Map(states.map((v,i)=>[i+2,{...v}]));
  const ui={ButtonSet:{OK:'OK'},alert:(label,message)=>alerts.push({label,message})};
  const sandbox={
    SpreadsheetApp:{getUi:()=>ui},
    mtsRoomsError_:e=>errors.push(String(e)),
    mtsYdEnsureColumns_:()=>{},
    mtsYdSubmit_:(c,quiet)=>{assert.equal(quiet,true);uploads.push(c.get('ID записи'));},
  };
  const ctx=vm.createContext(sandbox);
  vm.runInContext(source,ctx);
  ctx.mtsBulkRecordingRows_=()=>({sh:{},rows:[...rows.keys()],issues:[]});
  ctx.mtsBulkConfirm_=()=>true;
  ctx.mtsBulkLock_=fn=>fn();
  ctx.mtsRecContext_=(_sh,row)=>({get:name=>String(rows.get(row)[name]??'')});
  return {ctx,rows,alerts,uploads,errors};
}
test('reports operation-backed skip while uploading another completed row',()=>{
  const f=fixture([
    {'ID записи':'2132598915','Статус конвертации':'completed','Яндекс: статус':'В процессе',
      'Яндекс: операция':'https://cloud-api.yandex.net/v1/disk/operations/secret-operation-id'},
    {'ID записи':'2134732151','Статус конвертации':'completed',
      'Яндекс: статус':'','Яндекс: операция':'','Яндекс: ссылка':''}
  ]);
  f.ctx.mtsBulkUploadSelected();
  assert.deepEqual(f.uploads,['2134732151']);
  assert.equal(f.errors.length,0);
  const report=f.alerts.at(-1).message;
  assert.match(report,/Отправлено на Диск: 1/);
  assert.match(report,/Пропущено: 1/);
  assert.match(report,/Строка 2, запись 2132598915: уже сохранён ID операции/);
  assert.doesNotMatch(report,/secret-operation-id/);
});
test('reports each status guard rather than only counting skipped rows',()=>{
  const f=fixture([
    {'ID записи':'101','Статус конвертации':'waiting'},
    {'ID записи':'102','Статус конвертации':'completed','Яндекс: статус':'Ошибка загрузки'},
    {'ID записи':'103','Статус конвертации':'completed','Яндекс: ссылка':'https://disk.yandex.ru/hidden'},
    {'ID записи':'104','Статус конвертации':'completed','Яндекс: статус':'Нестандартное состояние'}
  ]);
  f.ctx.mtsBulkUploadSelected();
  assert.deepEqual(f.uploads,[]);
  const r=f.alerts.at(-1).message;
  assert.match(r,/Пропущено: 4/);
  assert.match(r,/конвертация ещё не завершена/);
  assert.match(r,/предыдущая загрузка не удалась/);
  assert.match(r,/ссылка Яндекс Диска/);
  assert.match(r,/поле «Яндекс: статус» заполнено/);
  assert.doesNotMatch(r,/disk.yandex.ru/);
  assert.doesNotMatch(r,/Нестандартное состояние/);
});
test('empty Yandex fields and completed status do not produce a skip',()=>{
  const f=fixture([{'ID записи':'105','Статус конвертации':'completed',
    'Яндекс: путь':'disk:/MTS-Link-Recordings/test_105.mp4'}]);
  f.ctx.mtsBulkUploadSelected();
  assert.deepEqual(f.uploads,['105']);
  assert.match(f.alerts[0].message,/Отправлено на Диск: 1/);
  assert.match(f.alerts[0].message,/Пропущено: 0/);
});
