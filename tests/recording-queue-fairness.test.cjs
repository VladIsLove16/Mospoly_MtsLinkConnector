'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const vm=require('node:vm'),fs=require('node:fs'),path=require('node:path');
const file=(name)=>fs.readFileSync(path.join(__dirname,'../src/'+name),'utf8');

test('conversion scheduler probes busy owner then scans past its first ten recordings',()=>{
  const props=new Map(),calls=[],rows=[],index=new Map(),busyOwner='501';
  for(let i=0;i<20;i++){
    const owner=i<10?busyOwner:String(600+i-10);
    const session=String(200+i);
    const id=String(1000+i);
    rows.push({'ID записи':id,'ID сессии':session,
      'Статус конвертации':'Найдена, не конвертирована',
      'Дата записи':'2026-10-29 12:00:00','ID конвертации':''});
    index.set(session,{sessionId:session,ownerId:owner});
  }
  const headers=['ID записи','ID сессии','Статус конвертации','Дата записи','ID конвертации'];
  const sh={
    getLastRow:()=>rows.length+1,getLastColumn:()=>headers.length,
    getRange:()=>({getDisplayValues:()=>rows.map(row=>headers.map(name=>row[name]||''))})
  };
  const api={
    getProperty:key=>props.get(key)||'',setProperty:(key,value)=>props.set(key,value),
    deleteProperty:key=>props.delete(key)
  };
  const ctx=vm.createContext({
    PropertiesService:{getScriptProperties:()=>api},
    mtsRecSheet_:()=>sh,
    mtsRecColumns_:()=>Object.fromEntries(headers.map((x,i)=>[x.toLowerCase(),i+1])),
    mtsRoomsNormalize_:name=>String(name).trim().toLowerCase(),
    mtsRecContext_:(_sh,row)=>({
      row,get:name=>String(rows[row-2][name]??''),
      set:(name,value)=>{rows[row-2][name]=String(value);}
    }),
    mtsBulkRemoteConversions_:()=>({conversions:new Map(),busy:new Set([busyOwner])}),
    mtsRecFillSourceInfo_:()=>{},
    mtsRoomsApi_:(method,uri)=>{
      assert.equal(method,'post');
      calls.push(uri);
      if(uri==='records/1000/conversions')throw Object.assign(Error('{"currentConversionID":900,"recordFileId":777}'),{httpCode:409});
      return {id:9000+calls.length};
    },
    SpreadsheetApp:{flush:()=>{}}
  });
  const mock=ctx.mtsRoomsApi_;
  vm.runInContext(file('MtsApi.js'),ctx);ctx.mtsRoomsApi_=mock;
  vm.runInContext(file('RecordingAutomation.js'),ctx);
  const report=ctx.mtsAutoConvert_({index,deadline:Date.now()+60000});
  assert.equal(report.started,10,'ten independent owners start despite blocked first ten rows');
  assert.equal(calls.length,11);
  assert.deepEqual(calls.map(uri=>Number(/records\/(\d+)\/conversions/.exec(uri)[1])),
    [1000,...Array.from({length:10},(_,i)=>1010+i)]);
  assert.equal(rows[0]['Статус конвертации'],'Ожидает лимита МТС');
  assert.equal(rows.slice(0,10).every(row=>row['ID конвертации']===''),true);
  assert.ok(Number(props.get('MTS_AUTO_CONVERT_CURSOR'))>0,
    'cursor moves to a new starting row for next invocation');
  // A later probe for the same owner is accepted despite the remote busy flag.
  const second=ctx.mtsAutoConvert_({index,deadline:Date.now()+60000});
  assert.equal(second.started,1);
  assert.equal(calls.at(-1),'records/1001/conversions');
  assert.equal(rows[1]['Статус конвертации'],'waiting');
});

function checksFixture(total=63){
  const state=new Map(),created=[],deleted=[],touched=[],logs=[];
  const recs=Array.from({length:total},(_,i)=>({
    'ID записи':String(i+100),
    'ID конвертации':String(i+200),
    'Статус конвертации':'completed',
    'Яндекс: статус':'Загружено','Яндекс: путь':'disk:/Private/'+i+'.mp4'
  }));
  const triggers=[];
  const api={
    getProjectTriggers:()=>triggers.slice(),
    deleteTrigger:t=>{
      deleted.push(t.handler);
      const idx=triggers.indexOf(t);if(idx>=0)triggers.splice(idx,1);
    },
    newTrigger:handler=>({
      timeBased(){return this;},after(n){assert.equal(n,60000);return this;},
      create(){
        created.push(handler);
        const t={handler,getHandlerFunction(){return this.handler;}};
        triggers.push(t);return t;
      }
    })
  };
  const propApi={
    getProperty:key=>state.get(key)||'',
    setProperty:(key,value)=>state.set(key,value),
    deleteProperty:key=>state.delete(key)
  };
  const sh={getLastRow:()=>total+1};
  const ctx=vm.createContext({
    PropertiesService:{getScriptProperties:()=>propApi},ScriptApp:api,
    LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock:()=>{}})},
    Logger:{log:line=>logs.push(line)},
    mtsRecSheet_:()=>sh,mtsYdEnsureColumns_:()=>{},
    mtsRecContext_:(_sh,row)=>({
      row,get:name=>String(recs[row-2][name]??''),
      set:(name,value)=>{recs[row-2][name]=String(value);}
    }),
    mtsRecProgressIndex_:()=>new Map(),
    mtsRecRefresh_:()=>{throw Error('Completed conversion must not restart')},
    mtsRecReconcileOne_:c=>{touched.push(c.row);return {filled:0,errors:[],missing:[]}},
    mtsBulkLock_:fn=>fn(),mtsBulkReport_:()=>{},mtsRoomsError_:e=>{throw e;}
  });
  vm.runInContext(file('BulkOperations.js'),ctx);
  // Override the module's own UI reporter after VM evaluation. Background
  // continuations are verified through the script logger instead.
  ctx.mtsBulkReport_=()=>{};
  return {ctx,recs,touched,created,deleted,state,triggers,logs};
}
test('check conversions — whole sheet visits all 63 rows using three automatic runs',()=>{
  const f=checksFixture();
  const first=f.ctx.mtsBulkCheckAll();
  assert.equal(first.processed,25);
  assert.equal(first.complete,false);
  assert.equal(f.state.get('MTS_BULK_ALL_CONVERSION_NEXT_ROW'),'27');
  assert.deepEqual(f.created,['mtsBulkCheckAllContinue']);
  assert.equal(f.ctx.mtsBulkCheckAllContinue().processed,25);
  const last=f.ctx.mtsBulkCheckAllContinue();
  assert.equal(last.processed,13);
  assert.equal(last.complete,true);
  assert.equal(f.state.has('MTS_BULK_ALL_CONVERSION_NEXT_ROW'),false);
  assert.equal(f.triggers.length,0);
  assert.deepEqual(f.touched,Array.from({length:63},(_,i)=>i+2));
});
test('check Yandex — whole sheet automatically visits all rows, not first ten',()=>{
  const f=checksFixture();
  assert.equal(f.ctx.mtsBulkCheckYandexAll().processed,25);
  assert.equal(f.ctx.mtsBulkCheckYandexAllContinue().processed,25);
  assert.equal(f.ctx.mtsBulkCheckYandexAllContinue().processed,13);
  assert.deepEqual(f.touched,Array.from({length:63},(_,i)=>i+2));
  assert.equal(f.triggers.length,0);
  assert.equal(f.state.has('MTS_BULK_ALL_YANDEX_NEXT_ROW'),false);
});
test('orphaned background continuation never starts a new sweep',()=>{
  const f=checksFixture();
  const result=f.ctx.mtsBulkCheckAllContinue();
  assert.equal(result.skipped,true);
  assert.deepEqual(f.touched,[]);
  assert.equal(f.triggers.length,0);
});
