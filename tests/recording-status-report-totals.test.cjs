'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs'),vm=require('node:vm'),path=require('node:path');
const source=fs.readFileSync(path.resolve(__dirname,'../src/BulkOperations.js'),'utf8');

function fixture(entries,selection,opts={}) {
  // Deliberately simulate columns after custom layout, with both status
  // columns far apart. Hidden columns are readable by header, not by index.
  const headings=['Дисциплина','Яндекс: статус','ID записи','ID конвертации',
    'Яндекс: путь','Статус конвертации'];
  const rows=entries.map((row,i)=>({
    'Дисциплина':'Предмет '+(i+1),
    'ID записи':String(i+100),
    'ID конвертации':String(i+200),
    'Яндекс: путь':'',
    'Яндекс: статус':'',
    'Статус конвертации':'',
    ...row
  }));
  const alerts=[],refreshCalls=[],checkCalls=[];
  const sh={
    getLastRow:()=>rows.length+1,
    getRange:(r,c,n)=>({
      getDisplayValues:()=>Array.from({length:n},(_,i)=>
        [String(rows[r+i-2][headings[c-1]]??'')])
    })
  };
  const sandbox={
    MTS_BULK:{maxCheck:20,maxRunMs:60000},
    SpreadsheetApp:{getUi:()=>({alert:(label,message)=>alerts.push({label,message}),ButtonSet:{OK:'OK'}})},
    mtsBulkRecordingRows_:()=>({sh,rows:selection,issues:[]}),
    mtsBulkLock_:fn=>fn(),
    mtsRecColumns_:()=>Object.fromEntries(headings.map((key,i)=>[key.toLowerCase(),i+1])),
    mtsRoomsNormalize_:name=>String(name).trim().toLowerCase(),
    mtsRecContext_:(_sh,r)=>({
      get:name=>String(rows[r-2][name]??''),
      set:(name,value)=>{rows[r-2][name]=String(value);}
    }),
    mtsRecProgressIndex_:()=>new Map(),
    mtsRecRefresh_:c=>{
      refreshCalls.push(c.get('ID записи'));
      c.set('Статус конвертации','completed');
      return 'completed';
    },
    mtsYdEnsureColumns_:()=>{},
    mtsRecReconcileOne_:c=>{
      if(c.get('Яндекс: путь')&&c.get('Яндекс: статус')==='В процессе'){
        checkCalls.push(c.get('ID записи'));
        c.set('Яндекс: статус','Загружено');
        return {filled:1,errors:[],missing:[]};
      }
      return {filled:0,errors:[],missing:[]};
    },
    mtsYdCheck_:c=>{
      checkCalls.push(c.get('ID записи'));
      c.set('Яндекс: статус','Загружено');
      return 'Загружено';
    },
    mtsRoomsError_:e=>{throw e;}
  };
  const ctx=vm.createContext(sandbox);
  vm.runInContext(source,ctx);
  // The source declares these helpers as functions, so replace their
  // implementation AFTER evaluation to use the in-memory test sheet.
  ctx.mtsBulkRecordingRows_=()=>({sh,rows:selection,issues:[]});
  ctx.mtsBulkLock_=fn=>fn();
  return {ctx,sh,rows,alerts,refreshCalls,checkCalls};
}

test('finished MP4 remains counted when the checker has no new work',()=>{
  const f=fixture([
    {'Статус конвертации':'completed','Яндекс: статус':'Загружено'},
    {'Статус конвертации':'completed','Яндекс: статус':'Загружено'}
  ],[2,3]);
  f.ctx.mtsBulkCheckSelected();
  assert.deepEqual(f.refreshCalls,[],'no repeat external checks of completed conversions');
  const report=f.alerts.at(-1).message;
  assert.match(report,/Новых готовых MP4: 0/);
  assert.match(report,/Всего готовых MP4 в выборке \(по таблице\): 2/);
  assert.match(report,/Ожидают конвертации в выборке \(по таблице\): 0/);
});
test('finished Yandex uploads remain counted even when API polling does nothing',()=>{
  const f=fixture([
    {'Статус конвертации':'completed','Яндекс: статус':'Загружено',
      'Яндекс: путь':'disk:/MTS-Link-Recordings/a.mp4'},
    {'Статус конвертации':'completed','Яндекс: статус':'Загружено',
      'Яндекс: путь':'disk:/MTS-Link-Recordings/b.mp4'}
  ],[2,3]);
  f.ctx.mtsBulkCheckYandexSelected();
  assert.deepEqual(f.checkCalls,[],'no repeat remote calls for already-confirmed uploads');
  const report=f.alerts.at(-1).message;
  assert.match(report,/Новых подтверждений загрузки: 0/);
  assert.match(report,/Всего загружено на Яндекс в выборке \(по таблице\): 2/);
  assert.match(report,/Всего готовых MP4 в выборке \(по таблице\): 2/);
});
test('new confirmations count in both this run and accumulated totals',()=>{
  const f=fixture([
    {'Статус конвертации':'completed','Яндекс: статус':'Загружено',
      'Яндекс: путь':'disk:/folder/a.mp4'},
    {'Статус конвертации':'processing','Яндекс: статус':'В процессе',
      'Яндекс: путь':'disk:/folder/b.mp4'},
    {'Статус конвертации':'Найдена, не конвертирована'},
    {'Статус конвертации':'completed'}
  ],[2,3,4,5]);
  f.ctx.mtsBulkCheckSelected();
  assert.deepEqual(f.refreshCalls,['101','102']);
  const report1=f.alerts.at(-1).message;
  assert.match(report1,/Новых готовых MP4: 2/);
  assert.match(report1,/Всего готовых MP4 в выборке \(по таблице\): 4/);
  f.ctx.mtsBulkCheckYandexSelected();
  assert.deepEqual(f.checkCalls,['101'],'conversion check already reconciled Yandex');
  const report2=f.alerts.at(-1).message;
  assert.match(report2,/Новых подтверждений загрузки: 0/);
  assert.match(report2,/Всего загружено на Яндекс в выборке \(по таблице\): 2/);
});
test('counts only selected recording rows, not all rows in the journal',()=>{
  const f=fixture([
    {'Статус конвертации':'completed','Яндекс: статус':'Загружено'},
    {'Статус конвертации':'Найдена, не конвертирована'},
    {'Статус конвертации':'completed','Яндекс: статус':'Загружено'}
  ],[3]);
  const totals=f.ctx.mtsBulkRecordingStatusTotals_({sh:f.sh,rows:[3]});
  assert.equal(totals.completed,0);
  assert.equal(totals.uploaded,0);
  assert.equal(totals.unconverted,1);
});
