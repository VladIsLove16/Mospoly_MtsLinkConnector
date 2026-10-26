'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const vm=require('node:vm');
const path=require('node:path');

const source=fs.readFileSync(path.resolve(__dirname,'../src/AccountRegistry.js'),'utf8');

function context(extra={}) {
  const c=vm.createContext({
    MTS_ROOMS:{standardLimit:10},
    ...extra
  });
  vm.runInContext(source,c,{filename:'src/AccountRegistry.js'});
  return c;
}
function register(rows) {
  const values=[['email','userId','активен','обновлено','статус'],...rows];
  return {
    getLastColumn:()=>5, getLastRow:()=>values.length,
    getRange:(row,col,count=1,width=1)=>({
      getDisplayValues:()=>values.slice(row-1,row-1+count).map(r=>r.slice(col-1,col-1+width))
    })
  };
}
test('uses only active saved user IDs and preserves exact email mapping',()=>{
  const sh=register([
    ['room270@example.org','1029','да','','OK'],
    ['room271@example.org','1030','нет','','OK'],
    ['room272@example.org','1031','да','','OK']
  ]);
  const c=context({SpreadsheetApp:{getActiveSpreadsheet:()=>({getSheetByName:()=>sh})}});
  const allowed=c.mtsAccountsAllowed_();
  assert.deepEqual(Array.from(allowed,x=>x.email),['room270@example.org','room272@example.org']);
  assert.deepEqual(Array.from(allowed,x=>x.id),['1029','1031']);
});
test('does not silently allow an active email without a verified ID',()=>{
  const sh=register([['missing@example.org','','да','','Не найден']]);
  const c=context({SpreadsheetApp:{getActiveSpreadsheet:()=>({getSheetByName:()=>sh})}});
  assert.throws(()=>c.mtsAccountsAllowed_(),/не имеет корректного userId/);
});
test('rejects ambiguous user ID reuse',()=>{
  const sh=register([
    ['one@example.org','1029','да','','OK'],
    ['two@example.org','1029','да','','OK']
  ]);
  const c=context({SpreadsheetApp:{getActiveSpreadsheet:()=>({getSheetByName:()=>sh})}});
  assert.throws(()=>c.mtsAccountsAllowed_(),/Один userId назначен разным email/);
});
test('resolves organization members by email, detecting duplicate or conflicting IDs',()=>{
  const c=context();
  const mapping=c.mtsAccountsMembersByEmail_([
    {id:1029,email:'ROOM270@example.org'},{id:1030,email:'room271@example.org'}
  ]);
  assert.equal(mapping.get('room270@example.org'),'1029');
  assert.throws(()=>c.mtsAccountsMembersByEmail_([
    {id:1029,email:'a@example.org'},{id:1030,email:'a@example.org'}
  ]),/разные userId/);
});
test('chooses exactly the account specified in the row',()=>{
  const c=context();
  const snapshot={
    rooms:[{id:'1029',email:'room270@example.org'},{id:'1030',email:'room271@example.org'}],
    counts:new Map([['1029',9],['1030',0]]), registry:true
  };
  assert.equal(c.mtsAccountsChooseOwner_(snapshot,{account:'ROOM270@example.org'},null).id,'1029');
  assert.equal(c.mtsAccountsChooseOwner_(snapshot,{account:''},null).id,'1029');
  assert.throws(()=>c.mtsAccountsChooseOwner_(snapshot,{account:'outsider@example.org'},null),/отсутствует/);
  snapshot.counts.set('1029',10);
  assert.throws(()=>c.mtsAccountsChooseOwner_(snapshot,{account:'room270@example.org'},null),/достиг лимита/);
  assert.equal(c.mtsAccountsChooseOwner_(snapshot,{account:''},null).id,'1030');
  assert.throws(()=>c.mtsAccountsChooseOwner_(snapshot,{account:'room270@example.org'},{ownerId:'1030'}),/отличается/);
  assert.equal(c.mtsAccountsChooseOwner_(snapshot,{account:''},{ownerId:'1030'}).id,'1030');
});
test('absent registry returns null and retains legacy room discovery',()=>{
  const c=context({SpreadsheetApp:{getActiveSpreadsheet:()=>({getSheetByName:()=>null})}});
  assert.equal(c.mtsAccountsAllowed_(),null);
});

test('legacy room selection stays unchanged before the registry is created',()=>{
  const c=context();
  const snapshot={
    rooms:[{id:'1029',email:'room270@example.org'},{id:'1030',email:'room271@example.org'}],
    counts:new Map([['1029',0],['1030',0]]),registry:false
  };
  assert.equal(c.mtsAccountsChooseOwner_(snapshot,{account:'unassigned@example.org'},null).id,'1029');
});

test('existing meeting must belong to an allowed user ID and matching row email',()=>{
  const c=context();
  const allowed=[{id:'1029',email:'room270@example.org'}];
  assert.doesNotThrow(()=>c.mtsAccountsAssertOwner_(1029,'room270@example.org',allowed));
  assert.throws(()=>c.mtsAccountsAssertOwner_(1030,'room271@example.org',allowed),/отсутствует/);
  assert.throws(()=>c.mtsAccountsAssertOwner_(1029,'outsider@example.org',allowed),/не совпадает/);
});
