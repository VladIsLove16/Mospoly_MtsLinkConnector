'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');
const source=name=>fs.readFileSync(path.join(__dirname,'../src/'+name),'utf8');
test('commission transfer creates only configured subfolder, never falls back to default or accepts another path',()=>{
  const calls=[],props=new Map([['MTS_YANDEX_FOLDER','disk:/Выгрузки осень']]);
  const ctx=vm.createContext({PropertiesService:{getScriptProperties:()=>({getProperty:k=>props.get(k)})},SpreadsheetApp:{flush(){}}});
  vm.runInContext(source('StorageYandex.js'),ctx);vm.runInContext(source('CommissionYandex.js'),ctx);
  const v={'ID записи':'123','Дисциплина':'Комиссия','ID конвертации':'456','Статус конвертации':'completed','Размер MP4, байт':'100'};
  const c={sh:{getName:()=> 'Комиссионные записи'},get:k=>v[k]||'',set:(k,x)=>v[k]=String(x)};
  ctx.mtsYdGetResource_=p=>{calls.push(['get',p]);return p==='disk:/Выгрузки осень'?{type:'dir'}:null;};
  ctx.mtsYdEnsureFolder_=p=>calls.push(['mkdir',p]);
  ctx.mtsYdSource_=()=> 'https://example.test/temporary.mp4';
  ctx.mtsYdRequest_=(m,p,args)=>{calls.push([m,p,args.path]);return {href:'https://cloud-api.yandex.net/v1/disk/operations/op-1'};};
  assert.equal(ctx.mtsYdDestination_(c),'disk:/Выгрузки осень/Комиссионные записи/Комиссия_123.mp4');
  v['Яндекс: путь']='disk:/Выгрузки осень/bad.mp4';
  assert.throws(()=>ctx.mtsYdSubmit_(c,true),/не совпадает/);assert.equal(calls.length,0);
  v['Яндекс: путь']='';ctx.mtsYdSubmit_(c,true);
  assert.deepEqual(calls,[['get','disk:/Выгрузки осень'],['mkdir','disk:/Выгрузки осень/Комиссионные записи'],['get','disk:/Выгрузки осень/Комиссионные записи/Комиссия_123.mp4'],['post','/resources/upload','disk:/Выгрузки осень/Комиссионные записи/Комиссия_123.mp4']]);
  assert.equal(v['Яндекс: статус'],'В процессе');
  assert.throws(()=>ctx.mtsYdConfirmFile_(c,{type:'file',size:99}),/Несовпадение/);
  ctx.mtsYdConfirmFile_(c,{type:'file',size:100});assert.equal(v['Яндекс: статус'],'Загружено');
  props.delete('MTS_YANDEX_FOLDER');assert.throws(()=>ctx.mtsYdDestination_(c),/не настроена/);
});
test('commission polling only transfers explicitly approved matching sources, verifies identity and skips unready rows',()=>{
  const headers=['МТС: исходная ссылка','Яндекс: запрос загрузки','Статус конвертации','ID записи','ID сессии','ID конвертации','Яндекс: статус','Яндекс: путь','Яндекс: операция','Яндекс: ссылка','Яндекс: ошибка'];
  const values=[
    ['source1','source1','completed','1','11','111','','','','',''],
    ['source2','source2','canceled','2','22','222','','','','',''],
    ['changed','source3','completed','3','33','333','','','','',''],
    ['source4','','completed','4','44','444','','','','',''],
    ['source5','source5','completed','5','55','555','В процессе','disk:/target/5','','',''],
    ['source6','source6','completed','6','66','666','Загружено','disk:/target/6','','','']
  ];
  const sh={getName:()=> 'Комиссионные записи',getLastRow:()=>values.length+1,getLastColumn:()=>headers.length,getRange:()=>({getDisplayValues:()=>values.map(v=>v.slice())})};
  const book={getSheetByName:n=>n===sh.getName()?sh:null};
  const calls=[],props=new Map();
  const ctx=vm.createContext({
    PropertiesService:{getScriptProperties:()=>({getProperty:k=>props.get(k),setProperty:(k,v)=>props.set(k,v)})},
    mtsRoomsNormalize_:x=>x,mtsRecColumns_:()=>Object.fromEntries(headers.map((h,i)=>[h,i+1])),
    mtsRecContext_:(_sh,row)=>({sh,row,get:h=>values[row-2][headers.indexOf(h)]||'',set:(h,v)=>values[row-2][headers.indexOf(h)]=v}),
    mtsYdEnsureColumns_:()=>{},mtsCommissionSource_:c=>c.get('МТС: исходная ссылка'),
    mtsCommissionId_:x=>/^\d+$/.test(x),mtsRecRetryLocalUnique_:()=>{},
    mtsCommissionBinding_:(_b,r)=>r==='1'?'11:111':r==='5'?'55:555':'',
    mtsArchiveExpRemote_:()=>{throw Error('must not fetch history if binding confirmed');},
    mtsYdAssertContextPath_:()=>{},mtsYdSafeFailureText_:x=>String(x),
    mtsYdSubmit_:c=>{calls.push('submit '+c.row);c.set('Яндекс: статус','В процессе');},
    mtsYdCheck_:c=>{calls.push('check '+c.row);c.set('Яндекс: статус','Загружено');return 'Загружено';}
  });
  vm.runInContext(source('CommissionYandex.js'),ctx);
  assert.equal(ctx.mtsCommissionYdPending_(book),true);
  const r=ctx.mtsCommissionYdRun_(book,Date.now()+100000);
  assert.equal(r.submitted,1);assert.equal(r.confirmed,1);
  assert.deepEqual(calls,['check 6','submit 2']);
  ctx.mtsCommissionYdRun_(book,Date.now()+100000);
  assert.equal(calls.filter(x=>x.startsWith('submit')).length,1);
});
