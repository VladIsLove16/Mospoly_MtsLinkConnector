'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict');
const fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');
function fixture(){
  const v={'ID записи':'101','Статус конвертации':'completed',
    'Яндекс: статус':'Ошибка загрузки',
    'Яндекс: путь':'disk:/Private/test.mp4',
    'Яндекс: операция':'https://cloud-api.yandex.net/v1/disk/operations/test',
    'Яндекс: ошибка':'Операция Яндекс Диска завершилась с ошибкой.'};
  const messages=[],called=[];
  const row={get:key=>String(v[key]??''),set:(key,value)=>{v[key]=String(value);}};
  const ctx=vm.createContext({
    SpreadsheetApp:{getUi:()=>({alert:(_title,msg)=>messages.push(msg),ButtonSet:{OK:'OK'}})},
    mtsRoomsError_:e=>{throw e},
    mtsYdEnsureColumns_:()=>{},
    mtsRoomsNormalize_:value=>String(value||'').toLowerCase().trim()
  });
  vm.runInContext(fs.readFileSync(path.join(__dirname,'../src/BulkOperations.js'),'utf8'),ctx);
  ctx.mtsBulkRecordingRows_=()=>({sh:{},rows:[2],issues:[]});
  ctx.mtsBulkLock_=fn=>fn();
  ctx.mtsRecContext_=()=>row;
  ctx.mtsRecReconcileOne_=()=>({filled:0,errors:[],missing:[]});
  ctx.mtsYdCheck_=()=>{called.push('check');v['Яндекс: ошибка']='Операция failed: REMOTE_SOURCE_403';return 'Ошибка загрузки';};
  ctx.mtsYdProbeFailedSource_=()=>{called.push('head');v['Яндекс: ошибка']+=' | Проверка источника: HEAD HTTP 403';};
  ctx.mtsBulkRecordingStatusTotals_=()=>({uploaded:0,completed:1,unconverted:0});
  return {ctx,v,messages,called};
}
test('selected Yandex check explicitly inspects a terminal failed row, not just reconciliation',()=>{
  const f=fixture();
  f.ctx.mtsBulkCheckYandexSelected();
  assert.deepEqual(f.called,['check','head']);
  assert.match(f.messages.at(-1),/Проверено неудачных загрузок: 1/);
  assert.match(f.messages.at(-1),/REMOTE_SOURCE_403/);
  assert.match(f.messages.at(-1),/HEAD HTTP 403/);
  assert.match(f.messages.at(-1),/Проверено незавершённых загрузок: 0/);
});
test('when the failed operation is verified as uploaded no old failure is reported',()=>{
  const f=fixture();
  f.ctx.mtsYdCheck_=()=>{f.called.push('check');f.v['Яндекс: статус']='Загружено';return 'Загружено';};
  f.ctx.mtsBulkCheckYandexSelected();
  assert.deepEqual(f.called,['check']);
  assert.match(f.messages.at(-1),/Новых подтверждений загрузки: 1/);
  assert.doesNotMatch(f.messages.at(-1),/REMOTE_SOURCE_403/);
});
