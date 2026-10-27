'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const path=require('node:path');
const vm=require('node:vm');
const source=fs.readFileSync(path.resolve(__dirname,'../src/TestSetup.js'),'utf8');

function fixture({existing={},master=''}={}){
  const sheets=new Map(),props=new Map();
  if(master)props.set('MTS_MASTER_SHEET',master);
  const makeSheet=(name,initial)=>{
    let headers=initial?initial.slice():[];
    return {
      getName:()=>name,getLastRow:()=>headers.length?1:0,
      getLastColumn:()=>Math.max(1,headers.length),getMaxColumns:()=>26,
      insertColumnsAfter:()=>{throw Error('Unexpected columns insertion');},
      getRange:()=>({
        getDisplayValues:()=>[headers.concat(Array(30).fill(''))],
        setValues:values=>{headers=values[0].slice();return {setFontWeight:()=>{}};}
      }),
      setFrozenRows:()=>{},
      getHeaders:()=>headers.slice()
    };
  };
  for(const [name,headers]of Object.entries(existing))sheets.set(name,makeSheet(name,headers));
  const book={
    getSheetByName:name=>sheets.get(name)||null,
    insertSheet:name=>{if(sheets.has(name))throw Error('Duplicate sheet');const sh=makeSheet(name);sheets.set(name,sh);return sh;}
  };
  const ctx=vm.createContext({
    SpreadsheetApp:{getActiveSpreadsheet:()=>book},
    PropertiesService:{getScriptProperties:()=>({
      getProperty:key=>props.get(key)||null,
      setProperty:(key,value)=>props.set(key,value)
    })},
    mtsRoomsNormalize_:x=>String(x||'').trim().toLowerCase(),
    MTS_ROOMS:{columns:['дисциплина','преподаватель','почта преподавателя',
      'почта менеджеров преподавателя','ссылка','дата создания','аккаунт']},
    MTS_ACCOUNTS:{headers:['Имя в МТС Линк','Email','ID аккаунта','Использовать','Постоянных встреч']},
    MTS_REC:{headers:['Дисциплина','Аккаунт','ID сессии','ID записи']}
  });
  vm.runInContext(source,ctx);
  return {ctx,sheets,props};
}

test('test-sheet setup creates five empty tabs and safely repeats without changes',()=>{
  const f=fixture();
  const first=f.ctx.mtsTestPrepareSheets_();
  assert.equal(first.created.length,5);
  assert.deepEqual([...f.sheets.keys()],['МТС Тест','МТС Аккаунты','МТС Партнёры','МТС Записи','МТС Журнал']);
  assert.equal(f.props.get('MTS_MASTER_SHEET'),'МТС Тест');
  assert.equal(f.sheets.get('МТС Тест').getHeaders().at(-1),'ID связи');
  const snapshot=[...f.sheets.values()].map(s=>s.getHeaders());
  const second=f.ctx.mtsTestPrepareSheets_();
  assert.equal(second.created.length,0);
  assert.equal(second.existing.length,5);
  assert.deepEqual([...f.sheets.values()].map(s=>s.getHeaders()),snapshot);
});
test('wrong header aborts before creating any other tab',()=>{
  const f=fixture({existing:{'МТС Записи':['Неверный заголовок']}});
  assert.throws(()=>f.ctx.mtsTestPrepareSheets_(),/другими заголовками/);
  assert.deepEqual([...f.sheets.keys()],['МТС Записи']);
  assert.equal(f.props.has('MTS_MASTER_SHEET'),false);
});
test('configured production-like master blocks all sheet creation',()=>{
  const f=fixture({master:'Дисциплины'});
  assert.throws(()=>f.ctx.mtsTestPrepareSheets_(),/отдельный проект Apps Script/);
  assert.equal(f.sheets.size,0);
  assert.equal(f.props.get('MTS_MASTER_SHEET'),'Дисциплины');
});
