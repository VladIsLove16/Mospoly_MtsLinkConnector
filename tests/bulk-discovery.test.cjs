'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const vm=require('node:vm');
const path=require('node:path');
const crypto=require('node:crypto');

const source=fs.readFileSync(path.resolve(__dirname,'../src/BulkOperations.js'),'utf8');

function fixture({count=80,owners=4,apiTime=0}={}) {
  const notes=new Map(), records=[], reports=[], apiCalls=[], properties=new Map();
  let tick=0;
  for(let row=2;row<count+2;row++) {
    const owner=100+Math.floor((row-2)/(count/owners));
    const session=1000+row;
    const link='https://my.mts-link.ru/j/room/'+(5000+row)+'/session/'+session;
    notes.set(row,{ownerId:String(owner),sessionId:String(session),link,ownerEmail:'room@example.org'});
  }
  const sh={
    getName:()=> 'Дисциплины',getSheetId:()=>7,
    getRange:(row,col)=>({row,col})
  };
  const ui={
    ButtonSet:{YES_NO:'YES_NO',OK:'OK'},Button:{YES:'YES'},
    alert:(title,message,kind)=>{
      reports.push({title,message});
      return kind==='YES_NO'?'YES':null;
    }
  };
  const props={
    getProperty:key=>properties.get(key)||null,
    setProperty:(key,value)=>properties.set(key,value),
    deleteProperty:key=>properties.delete(key)
  };
  const ctx=vm.createContext({
    Date:{now:()=>tick},
    SpreadsheetApp:{
      getActiveSheet:()=>sh,
      getActiveSpreadsheet:()=>({getId:()=> 'spreadsheet-1'}),
      getActiveRangeList:()=>({getRanges:()=>[{getRow:()=>2,getLastRow:()=>count+1}]}),
      getUi:()=>ui
    },
    MTS_REC:{sheetName:'МТС Записи'},
    mtsRoomsHeaderMap_:()=>({'дисциплина':[1],'ссылка':[2]}),
    mtsRoomsRow_:(_sh,row)=>({
      row,title:'Дисциплина '+row,link:notes.get(row).link,account:'room@example.org'
    }),
    mtsRoomsReadState_:cell=>notes.get(cell.row),
    mtsRecFromDate_:()=> '2026-01-01 00:00:00',
    mtsRecSheet_:()=>({name:'МТС Записи'}),
    mtsRecExistingIds_:()=>new Set(records.map(r=>r['ID записи'])),
    mtsRecAppend_:(_sh,record)=>records.push(record),
    mtsRecAllRecords_:(_from,owner)=>{
      apiCalls.push(owner);tick+=apiTime;
      return [...notes.values()].filter(x=>x.ownerId===owner).map(x=>({
        id:Number(x.sessionId)+10000,eventSession:{id:Number(x.sessionId)},name:'Запись'
      }));
    },
    mtsRoomsError_:e=>{throw e;},
    LockService:{getDocumentLock:()=>({tryLock:()=>true,releaseLock:()=>{}})},
    PropertiesService:{getScriptProperties:()=>props},
    Utilities:{
      DigestAlgorithm:{SHA_256:'SHA_256'},
      computeDigest:(_alg,s)=>[...crypto.createHash('sha256').update(s).digest()],
      base64EncodeWebSafe:bytes=>Buffer.from(bytes).toString('base64url')
    }
  });
  vm.runInContext(source,ctx,{filename:'src/BulkOperations.js'});
  return {ctx,records,reports,apiCalls,properties};
}

test('80 selected rows are all processed, not silently truncated at 50',()=>{
  const f=fixture({count:80,owners:4});
  f.ctx.mtsBulkDiscoverSelected();
  assert.equal(f.records.length,80);
  assert.equal(f.apiCalls.length,4);
  assert.match(f.reports.at(-1).message,/Обработано встреч всего: 80 из 80/);
  assert.equal(f.properties.size,0);
});
test('time limit stores progress and the next invocation resumes with remaining owners',()=>{
  const f=fixture({count:80,owners:4,apiTime:100000});
  f.ctx.mtsBulkDiscoverSelected();
  assert.equal(f.records.length,40);
  assert.equal(f.apiCalls.length,2);
  assert.match(f.reports.at(-1).message,/40 из 80/);
  assert.equal(f.properties.size,1);
  f.ctx.mtsBulkDiscoverSelected();
  assert.equal(f.records.length,80);
  assert.equal(f.apiCalls.length,4);
  assert.match(f.reports.at(-1).message,/80 из 80/);
  assert.equal(f.properties.size,0);
  // New full pass must be idempotent: records are not appended twice.
  f.ctx.mtsBulkDiscoverSelected();
  assert.equal(f.records.length,80);
});
