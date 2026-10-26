'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const path=require('node:path');
const vm=require('node:vm');
const source=fs.readFileSync(path.resolve(__dirname,'../src/Meetings.js'),'utf8');
function fixture(allowed,master=''){
  const props=new Map();
  if(allowed)props.set('MTS_ALLOWED_OWNER_EMAILS',allowed);
  if(master)props.set('MTS_MASTER_SHEET',master);
  const ctx=vm.createContext({
    PropertiesService:{getScriptProperties:()=>({getProperty:key=>props.get(key)||null})},
    mtsRoomsNormalize_:v=>String(v||'').toLowerCase().trim().replace(/ё/g,'е'),
    MTS_ROOMS:{firstRoom:270,lastRoom:350,standardLimit:10},
    mtsRoomsListAll_:route=>route==='organization/members'?[
      {id:1,email:'test@example.org',nickname:'Комната 270'},
      {id:2,email:'prod@example.org',nickname:'Комната 271'},
      {id:3,email:'special@example.org',nickname:'Тестовый организатор'}
    ]:[
      {createdByUser:{id:2}}
    ]
  });
  vm.runInContext(source,ctx);
  return ctx;
}
test('pilot allowlist accepts a test owner outside numbered rooms and hides other owners',()=>{
  const f=fixture('special@example.org');
  const snapshot=f.mtsRoomsSnapshot_();
  assert.equal(snapshot.rooms.length,1);
  assert.equal(snapshot.rooms[0].email,'special@example.org');
  assert.equal(f.mtsRoomsChooseOwner_(snapshot,{row:2,account:'special@example.org'},null).id,3);
  assert.equal(f.mtsRoomsChooseOwner_(snapshot,{row:2,account:'Тестовый организатор'},null).id,3);
  assert.throws(()=>f.mtsRoomsChooseOwner_(snapshot,{row:3,account:'prod@example.org'},null),
    /не найден .*среди разрешённых/);
});
test('account can be a verified room name, and ambiguous/mismatching names fail closed',()=>{
  const f=fixture(null);
  const snapshot=f.mtsRoomsSnapshot_();
  assert.equal(f.mtsRoomsChooseOwner_(snapshot,{row:2,account:'Комната 271'},null).id,2);
  assert.throws(()=>f.mtsRoomsChooseOwner_(snapshot,{row:2,account:'Несуществующая комната'},null),
    /не найден .*среди разрешённых/);
  assert.throws(()=>f.mtsRoomsChooseOwner_(snapshot,{row:2,account:'Комната 270'},
    {ownerId:'2'}),/не совпадает/);
});
test('test master refuses meeting-owner selection without explicit account allowlist',()=>{
  const f=fixture(null,'МТС Тест');
  assert.throws(()=>f.mtsRoomsSnapshot_(),/обязательно задайте MTS_ALLOWED_OWNER_EMAILS/);
});
