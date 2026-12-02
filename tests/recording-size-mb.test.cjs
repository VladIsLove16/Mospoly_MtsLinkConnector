'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const path=require('node:path');
const vm=require('node:vm');

class Sheet {
  constructor(name,rows) {
    this.name=name;this.rows=rows.map(r=>r.slice());this.hidden=new Set();this.formats=new Map();
  }
  getName(){return this.name;}
  getLastRow(){return this.rows.length;}
  getLastColumn(){return Math.max(1,...this.rows.map(r=>r.length));}
  getMaxRows(){return 100;}
  getMaxColumns(){return 100;}
  insertColumnAfter(){}
  setFrozenRows(){}
  hideColumns(c){this.hidden.add(c);}
  appendRow(values){this.rows.push(values.slice());}
  getRange(row,col,height=1,width=1){
    const sh=this;
    return {
      getDisplayValue(){return String(sh.rows[row-1]?.[col-1]??'');},
      getValues(){return Array.from({length:height},(_,i)=>
        Array.from({length:width},(_,j)=>sh.rows[row+i-1]?.[col+j-1]??''));},
      getDisplayValues(){return this.getValues().map(row=>row.map(v=>String(v)));},
      setValue(v){while(sh.rows.length<row)sh.rows.push([]);sh.rows[row-1][col-1]=v;return this;},
      setValues(values){values.forEach((v,i)=>v.forEach((n,j)=>{
        while(sh.rows.length<row+i)sh.rows.push([]);
        sh.rows[row+i-1][col+j-1]=n;
      }));return this;},
      setNumberFormat(v){sh.formats.set(col,v);return this;},
      setFontWeight(){return this;}
    };
  }
}
function fixture() {
  const sandbox={mtsRoomsNormalize_:v=>String(v||'').toLowerCase().trim()};
  const ctx=vm.createContext(sandbox);
  for(const filename of ['Config.js','Recordings.js','StorageYandex.js'])
    vm.runInContext(fs.readFileSync(path.resolve(__dirname,'../src/'+filename),'utf8'),ctx);
  const oldHeaders=['Дисциплина','Аккаунт','ID сессии','ID записи','Дата записи',
    'Название записи','Статус конвертации','ID конвертации','MP4 ссылка',
    'Размер MP4, байт','Google Drive','Комментарий',
    'Длительность записи, с','Размер исходной записи, байт','Прогресс конвертации, %'];
  const oldRow=['Алгебра','room@example.org','90','100','','','waiting','200','',
    33554432,'','',3600,12582912,47];
  const sh=new Sheet('МТС Записи',[oldHeaders,oldRow]);
  sandbox.SpreadsheetApp={getActiveSpreadsheet:()=>({
    getSheetByName:name=>name==='МТС Записи'?sh:null
  })};
  return {ctx,sh};
}
test('old byte columns are retained but hidden; existing sizes become MB',()=>{
  const {ctx,sh}=fixture();
  ctx.mtsRecSheet_();
  const map=ctx.mtsRecColumns_(sh);
  assert.equal(sh.rows[1][map['размер исходной записи, мб']-1],12.582912);
  assert.equal(sh.rows[1][map['размер mp4, мб']-1],33.554432);
  assert.equal(sh.rows[1][map['размер исходной записи, байт']-1],12582912);
  assert.equal(sh.rows[1][map['размер mp4, байт']-1],33554432);
  assert.ok(sh.hidden.has(map['размер исходной записи, байт']));
  assert.ok(sh.hidden.has(map['размер mp4, байт']));
  assert.equal(sh.formats.get(map['размер mp4, мб']),'0.00');
  const count=sh.getLastColumn();
  ctx.mtsRecSheet_();
  assert.equal(sh.getLastColumn(),count,'must not duplicate size columns on rerun');
  assert.equal(sh.rows[1][map['размер mp4, мб']-1],33.554432);
});
test('new values update MB mirrors without rounding internal bytes',()=>{
  const {ctx,sh}=fixture();ctx.mtsRecSheet_();
  const c=ctx.mtsRecContext_(sh,2),map=ctx.mtsRecColumns_(sh);
  c.set('Размер исходной записи, байт',1200001);
  c.set('Размер MP4, байт',10000001);
  assert.equal(sh.rows[1][map['размер исходной записи, байт']-1],1200001);
  assert.equal(sh.rows[1][map['размер исходной записи, мб']-1],1.200001);
  assert.equal(sh.rows[1][map['размер mp4, мб']-1],10.000001);
  ctx.mtsRecAppend_(sh,{'ID записи':'101','Размер исходной записи, байт':4000000,
    'Размер MP4, байт':1500000});
  assert.equal(sh.rows[2][map['размер исходной записи, мб']-1],4);
  assert.equal(sh.rows[2][map['размер mp4, мб']-1],1.5);
  assert.equal(sh.rows[2][map['размер mp4, байт']-1],1500000);
});
test('Yandex historical and new upload sizes display MB but verify exact bytes',()=>{
  const {ctx,sh}=fixture();ctx.mtsRecSheet_();
  const nextCol=sh.getLastColumn();
  sh.rows[0][nextCol]='Яндекс: размер, байт';
  sh.rows[1][nextCol]=51234567;
  ctx.mtsYdEnsureColumns_(sh);
  const map=ctx.mtsRecColumns_(sh);
  assert.equal(sh.rows[1][map['яндекс: размер, мб']-1],51.234567);
  assert.ok(sh.hidden.has(map['яндекс: размер, байт']));
  const c=ctx.mtsRecContext_(sh,2);
  c.set('Размер MP4, байт',33554432);
  ctx.mtsYdConfirmFile_(c,{type:'file',size:33554432});
  assert.equal(sh.rows[1][map['яндекс: размер, байт']-1],33554432);
  assert.equal(sh.rows[1][map['яндекс: размер, мб']-1],33.554432);
  assert.equal(c.get('Яндекс: статус'),'Загружено');
  assert.throws(()=>ctx.mtsYdConfirmFile_(c,{type:'file',size:33554431}),/Несовпадение размера/);
});


test('legacy raw duration seconds are mirrored to HH:MM:SS once, without rewriting raw values',()=>{
  const {ctx,sh}=fixture();ctx.mtsRecSheet_();
  const map=ctx.mtsRecColumns_(sh);
  assert.equal(sh.rows[1][map['длительность записи, с']-1],3600);
  assert.equal(sh.rows[1][map['длительность записи']-1],'01:00:00');
  assert.ok(sh.hidden.has(map['длительность записи, с']));
  const size=sh.getLastColumn();
  ctx.mtsRecSheet_();
  assert.equal(sh.getLastColumn(),size);
  assert.equal(sh.rows[1][map['длительность записи']-1],'01:00:00');
});
test('new and updated source durations display HH:MM:SS even when longer than 24h',()=>{
  const {ctx,sh}=fixture();ctx.mtsRecSheet_();
  const map=ctx.mtsRecColumns_(sh);
  const c=ctx.mtsRecContext_(sh,2);
  c.set('Длительность записи, с',90061);
  assert.equal(c.get('Длительность записи'),'25:01:01');
  assert.equal(c.get('Длительность записи, с'),'90061');
  ctx.mtsRecAppend_(sh,{'ID записи':'987',
    'Длительность записи, с':3671.25});
  assert.equal(sh.rows[2][map['длительность записи']-1],'01:01:11');
  assert.equal(sh.rows[2][map['длительность записи, с']-1],3671.25);
  assert.equal(ctx.mtsRecDurationDisplay_(null),'');
  assert.equal(ctx.mtsRecDurationDisplay_(''),'');
  assert.equal(ctx.mtsRecDurationDisplay_('not a duration'),'');
});
test('UTC conversion tracking columns are text formatted and hidden',()=>{
  const {ctx,sh}=fixture();ctx.mtsRecSheet_();
  const map=ctx.mtsRecColumns_(sh);
  for(const name of ['конвертация: начало utc','конвертация: завершение utc']){
    assert.ok(sh.hidden.has(map[name]));
    assert.equal(sh.formats.get(map[name]),'@');
  }
  assert.ok(sh.hidden.has(map['конвертация: источник времени']));
  assert.ok(map['время конвертации']);
});
