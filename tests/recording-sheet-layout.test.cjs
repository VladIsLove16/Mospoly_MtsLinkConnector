'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');

class Sheet {
  constructor(columns){
    this.columns=columns.map(c=>({...c,hidden:!!c.hidden}));
    this.moves=[];this.frozenColumns=2;this.frozenRows=1;this.widths=new Map();this.formats=new Map();
  }
  getLastColumn(){return this.columns.length;}
  getLastRow(){return 3;}
  getMaxRows(){return 30;}
  getFrozenColumns(){return this.frozenColumns;}
  setFrozenColumns(n){this.frozenColumns=n;}
  setFrozenRows(n){this.frozenRows=n;}
  hideColumns(i){this.columns[i-1].hidden=true;}
  showColumns(i){this.columns[i-1].hidden=false;}
  isColumnHiddenByUser(i){return this.columns[i-1].hidden;}
  setColumnWidth(i,w){this.widths.set(i,w);}
  getRange(row,col){
    return {
      col,
      getDisplayValues:()=>[this.columns.map(x=>x.heading)],
      setFontWeight:()=>{},
      setNumberFormat:format=>{this.formats.set(col,format);}
    };
  }
  moveColumns(range,destination){
    assert.equal(this.frozenColumns,0,'moves happen with frozen boundary removed');
    const from=range.col-1,to=destination-1;
    assert.ok(from>=0&&from<this.columns.length);
    const [moved]=this.columns.splice(from,1);
    this.columns.splice(to,0,moved);
    this.moves.push({from:from+1,to:destination});
  }
}
function setup(){
  const ctx=vm.createContext({mtsRoomsNormalize_:v=>String(v||'').trim().toLowerCase()});
  for(const file of ['Config.js','StorageYandex.js','RecordingSheetLayout.js'])
    vm.runInContext(fs.readFileSync(path.join(__dirname,'../src',file),'utf8'),ctx);
  const m=(s)=>vm.runInContext(s,ctx);
  const visible=Array.from(m('MTS_REC_LAYOUT.visible'));
  const technical=Array.from(m('MTS_REC_LAYOUT.hidden'));
  const all=Array.from(m('MTS_REC.headers')).concat(Array.from(m('MTS_YD.columns')));
  const normalized=all.map(x=>x.toLowerCase());
  assert.equal(new Set(normalized).size,all.length,'test expects no repeated system headers');
  assert.deepEqual(all.slice().sort(),visible.concat(technical).slice().sort(),'layout covers ALL actual connector headers');
  const extra=['Моя метка',''];
  const columns=all.concat(extra).map((heading,i)=>({
    heading,recordA:'A-'+i,recordB:i===1?'=SUM(A2:A3)':'B-'+i,
    note:'Note for '+heading,hyperlink:'https://example.invalid/'+i,hidden:i%3===0
  }));
  // Reverse is always a permutation; i*7 mod N fails when N is divisible by 7.
  const shuffle=Array.from({length:columns.length},(_,i)=>columns.length-1-i);
  const sh=new Sheet(shuffle.map(i=>columns[i]));
  const ui={ButtonSet:{YES_NO:'YN'},Button:{YES:'YES'},alerts:[],
    alert:(...args)=>{ui.alerts.push(args);return args.length>1?'YES':undefined;}};
  let added=0;
  Object.assign(ctx,{
    mtsRecColumns_:sheet=>Object.fromEntries(sheet.columns.map((c,i)=>[c.heading.toLowerCase().trim(),i+1])),
    mtsRecSheet_:()=>{added++;return sh;},
    mtsYdEnsureColumns_:()=>{},
    mtsRoomsError_:e=>{throw e;},
    LockService:{getDocumentLock:()=>({tryLock:()=>true,releaseLock:()=>{}})},
    SpreadsheetApp:{
      getUi:()=>ui,
      getActiveSpreadsheet:()=>({getSheetByName:()=>sh}),
      setActiveSheet:()=>{}
    }
  });
  return {ctx,sh,ui,columns,visible,technical,extra,get added(){return added;}};
}
test('reorders actual columns and preserves every cell, hyperlink, formula and note',()=>{
  const f=setup();
  const initial=f.sh.columns.map(x=>({...x}));
  const result=f.ctx.mtsRecLayoutArrange_(f.sh);
  assert.ok(result.moved>0);
  const final=f.sh.columns;
  // Preserve user-added columns in their ORIGINAL relative order, even
  // if the mock starts with a reversed/shuffled sheet.
  const extras=initial.map(x=>x.heading).filter(x=>f.extra.includes(x));
  assert.deepEqual(final.map(x=>x.heading),f.visible.concat(f.technical,extras));
  assert.equal(final.length,initial.length);
  for(const original of initial){
    const after=final.find(x=>x.heading===original.heading && x.recordA===original.recordA);
    assert.ok(after,'column with unchanged values still exists');
    for(const field of ['heading','recordA','recordB','note','hyperlink'])
      assert.equal(after[field],original[field],field+' must survive column movement');
  }
  assert.equal(f.sh.frozenColumns,2);
  assert.equal(f.sh.frozenRows,1);
  for(const heading of ['Размер исходной записи, МБ','Размер MP4, МБ','Яндекс: размер, МБ']){
    const col=final.findIndex(x=>x.heading===heading)+1;
    assert.equal(f.sh.formats.get(col),'0.00',heading+' must always display decimal MB');
  }
  f.visible.forEach((_,i)=>assert.equal(final[i].hidden,false));
  f.technical.forEach((_,i)=>assert.equal(final[i+f.visible.length].hidden,true));
  for(const heading of f.extra)
    assert.equal(final.find(x=>x.heading===heading).hidden,initial.find(x=>x.heading===heading).hidden,'user column visibility remains unchanged');
});
test('setup is idempotent and only re-applies visibility, without moving data',()=>{
  const f=setup();
  f.ctx.mtsRecLayoutArrange_(f.sh);
  const before=f.sh.moves.length;
  const res=f.ctx.mtsRecLayoutArrange_(f.sh);
  assert.equal(res.moved,0);
  assert.equal(f.sh.moves.length,before);
  assert.equal(res.extra,2);
});
test('duplicate headings are rejected before moving any columns',()=>{
  const f=setup();
  f.sh.columns[4].heading=f.sh.columns[1].heading;
  assert.throws(()=>f.ctx.mtsRecLayoutArrange_(f.sh),/Повторяющийся заголовок/);
  assert.equal(f.sh.moves.length,0);
  assert.equal(f.sh.frozenColumns,2);
});
test('declining confirmation leaves layout and columns untouched',()=>{
  const f=setup();
  const before=f.sh.columns.map(c=>c.heading);
  f.ui.alert=(...args)=>{f.ui.alerts.push(args);return 'NO';};
  f.ctx.mtsRecLayoutSetupFromMenu();
  assert.equal(f.added,0);
  assert.deepEqual(f.sh.columns.map(c=>c.heading),before);
  assert.equal(f.sh.moves.length,0);
});
test('menu action uses confirmation and does not call external recording or disk APIs',()=>{
  const f=setup();
  Object.assign(f.ctx,{
    mtsRoomsApi_:()=>{throw Error('Unexpected MTS request');},
    mtsYdRequest_:()=>{throw Error('Unexpected Yandex request');}
  });
  f.ctx.mtsRecLayoutSetupFromMenu();
  assert.equal(f.added,1);
  assert.ok(f.ui.alerts[0][0].includes('Настроить лист'));
  assert.ok(f.ui.alerts.at(-1)[0].includes('Перемещено столбцов'));
});
test('command is available from recordings menu',()=>{
  const source=fs.readFileSync(path.join(__dirname,'../src/Menu.js'),'utf8');
  assert.match(source,/Настроить лист «МТС Записи» \(порядок и видимость\)', 'mtsLogged_mtsRecLayoutSetupFromMenu'/);
});

test('all registers share requested process order; commission source is not mislabelled as online recording',()=>{
 const f=setup(),normal=f.ctx.mtsRecLayoutForSheet_(f.sh);
 const expected=['МТС: просмотр записи','Длительность записи','Статус конвертации','Прогресс конвертации, %','Конвертация: начало МСК','Время конвертации','Размер исходной записи, МБ','Размер MP4, МБ','Яндекс: открыть файл','Яндекс: статус'];
 assert.deepEqual(Array.from(normal.visible.slice(5,15)),expected);
 const commission={getName:()=> 'Комиссионные записи'};
 const c=f.ctx.mtsRecLayoutForSheet_(commission);
 assert.deepEqual(Array.from(c.visible.slice(5,15)),expected.map(h=>h==='МТС: просмотр записи'?'МТС: исходная ссылка':h.replace(/^Яндекс:/,'Облако Mail:')));
 assert.ok(c.extraVisible.includes('МТС: просмотр записи'));
 const names=Array.from(c.visible).concat(Array.from(c.hidden),Array.from(c.extraVisible));
 const sh=new Sheet(names.slice().reverse().map(heading=>({heading,recordA:'value:'+heading})));
 sh.getName=()=> 'Комиссионные записи';
 f.ctx.mtsRecLayoutArrange_(sh);
 assert.deepEqual(sh.columns.slice(0,c.visible.length).map(x=>x.heading),Array.from(c.visible));
 assert.equal(sh.columns.find(x=>x.heading==='МТС: исходная ссылка').recordA,'value:МТС: исходная ссылка');
 assert.equal(sh.columns.find(x=>x.heading==='МТС: просмотр записи').hidden,false);
});

test('three-sheet setup creates missing columns, normalizes known headings, preserves legacy fields and is repeatable',()=>{
 const f=setup(),names=['МТС Записи','МТС Архив записей','Комиссионные записи'];
 const mk=(name,headings)=>{
   const sh=new Sheet(headings.map(heading=>({heading,recordA:'value:'+heading})));
   sh.getName=()=>name;
   let capacity=headings.length;
   sh.getMaxColumns=()=>capacity;
   sh.insertColumnsAfter=(at,n)=>{assert.equal(at,capacity);capacity+=n;};
   const range=sh.getRange.bind(sh);
   sh.getRange=(row,col,n,width)=>{
     const r=range(row,col);
     r.setValue=value=>{assert.equal(row,1);sh.columns[col-1].heading=value;return r;};
     r.setValues=values=>{
       assert.equal(row,1);assert.equal(values.length,1);assert.equal(values[0].length,width);
       for(let i=0;i<width;i++){
         assert.ok(col+i<=capacity);assert.equal(sh.columns[col+i-1],undefined);
         sh.columns[col+i-1]={heading:values[0][i],hidden:false};
       }
       return r;
     };
     return r;
   };
   return sh;
 };
 const sheets=[
   mk(names[0],['Дисциплина','ID записи','Моя метка']),
   mk(names[1],f.visible.concat(f.technical).filter(h=>h!=='Конвертация: начало МСК').map(h=>h==='Дата записи'?' Дата записи ':h)),
   mk(names[2],['МТС: исходная ссылка','Ссылка из старого листа','Конвертация: начало МСК'])
 ];
 const backfills=[];
 let released=0;
 Object.assign(f.ctx,{
   LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock:()=>{released++;}})},
   mtsArchiveLayout_:sh=>f.ctx.mtsRecLayoutArrange_(sh),
   mtsRecTimingMoscowBackfill_:sh=>backfills.push(sh.getName())
 });
 f.ctx.SpreadsheetApp.getActiveSpreadsheet=()=>({getSheetByName:n=>sheets.find(sh=>sh.getName()===n)});
 const result=f.ctx.mtsRecLayoutAllFromMenu();
 assert.deepEqual(Array.from(result.sheets),names);
 for(const sh of sheets){
   const layout=f.ctx.mtsRecLayoutForSheet_(sh);
   assert.deepEqual(sh.columns.slice(0,layout.visible.length).map(x=>x.heading),Array.from(layout.visible));
 }
 assert.equal(sheets[1].columns.find(x=>x.heading==='Дата записи').recordA,'value: Дата записи ');
 assert.equal(sheets[2].columns.find(x=>x.heading==='Ссылка из старого листа').recordA,'value:Ссылка из старого листа');
 assert.equal(sheets[2].columns.find(x=>x.heading==='МТС: исходная ссылка').recordA,'value:МТС: исходная ссылка');
 assert.equal(sheets[2].columns.find(x=>x.heading==='Конвертация: начало МСК').recordA,'value:Конвертация: начало МСК');
 assert.ok(!backfills.includes(names[2]));
 const before=sheets.map(sh=>sh.moves.length);
 f.ctx.mtsRecLayoutAllFromMenu();
 assert.deepEqual(sheets.map(sh=>sh.moves.length),before);
 assert.equal(released,2);
 // A duplicate in the last sheet must block changes to all earlier sheets.
 sheets[0].columns.find(x=>x.heading==='Комментарий').heading='Пользовательская заметка';
 sheets[2].columns.push({heading:' ID записи '});
 assert.throws(()=>f.ctx.mtsRecLayoutAllFromMenu(),/Комиссионные записи: Повторяющийся заголовок/);
 assert.equal(sheets[0].columns.some(x=>x.heading==='Комментарий'),false);
 assert.equal(released,3);
});
