'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const path=require('node:path');
const vm=require('node:vm');

function scenario(records){
  const props=new Map(),created=[];
  const rows=records.map(d=>({...d}));
  const headings=['дисциплина','преподаватель','почта преподавателя',
    'почта менеджеров преподавателя','ссылка','дата создания','аккаунт','партнер'];
  const sh={
    getLastRow:()=>rows.length+1,
    getRange:(row,col)=>({getDisplayValue:()=>col===8?rows[row-2].partner:rows[row-2].link||''})
  };
  const map=Object.fromEntries(headings.map((name,i)=>[name,[i+1]]));
  const ctx=vm.createContext({
    mtsAutoMaster_:()=>sh,
    mtsRoomsHeaderMap_:()=>map,
    mtsRoomsRow_:(_sheet,row)=>({row,...rows[row-2]}),
    mtsRoomsNormalize_:x=>String(x||'').toLowerCase().trim(),
    mtsRoomsSnapshot_:()=>({counts:new Map()}),
    mtsRoomsChooseOwner_:()=>({id:'room1'}),
    mtsRoomsReadState_:()=>null,
    mtsRoomsCreateRow_:(_sheet,data)=>{created.push(data.row);rows[data.row-2].link='https://example.test/'+data.row;return true;},
    PropertiesService:{getScriptProperties:()=>({
      getProperty:k=>props.get(k)||'',setProperty:(k,v)=>props.set(k,v)
    })},
    LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock(){}})}
  });
  vm.runInContext(fs.readFileSync(path.resolve(__dirname,'../src/MeetingAutomation.js'),'utf8'),ctx);
  return {ctx,created,rows};
}
const row=(partner,subject,managerEmails=['manager@example.edu'])=>({
  partner,title:subject,description:'Иванов',teacherEmails:['teacher@example.edu'],
  managerEmails,link:''
});
test('missing manager emails do not block automatic creation',()=>{
  const f=scenario([
    row('Кодерлайн','Алгоритмы',[]),
    row('Кодерлайн','Физика'),
    row('Другой партнёр','Физика')
  ]);
  const result=f.ctx.mtsAutoCreateMeetingsBatch_();
  assert.equal(result.created,3);
  assert.deepEqual(f.created,[2,3,4]);
  assert.equal(result.warnings.length,0);
  assert.equal(result.issues.length,0);
  assert.equal(result.scanned,3);
});
test('duplicate discipline/teacher within one partner does not block an unrelated partner',()=>{
  const f=scenario([
    row('Кодерлайн','Алгоритмы'),
    row('Кодерлайн','Алгоритмы'),
    row('Другой партнёр','Алгоритмы')
  ]);
  const result=f.ctx.mtsAutoCreateMeetingsBatch_();
  assert.equal(result.created,1);
  assert.deepEqual(f.created,[4]);
  assert.equal(result.warnings.length,2);
  assert.equal(result.issues.length,0);
});

test('automatic creation is time-limited, not limited to four meetings',()=>{
  const f=scenario(Array.from({length:15},(_,i)=>row('Кодерлайн','Дисциплина '+i)));
  const result=f.ctx.mtsAutoCreateMeetingsBatch_();
  assert.equal(result.created,15);
  assert.equal(result.scanned,15);
});
test('automatic cycle honors its remaining scan budget',()=>{
  const f=scenario(Array.from({length:8},(_,i)=>row('Кодерлайн','Дисциплина '+i)));
  const result=f.ctx.mtsAutoCreateMeetingsBatch_({maxScan:3});
  assert.equal(result.scanned,3);
  assert.equal(result.created,3);
  const two=f.ctx.mtsAutoCreateMeetingsBatch_({maxScan:5});
  assert.equal(two.scanned,5);
  assert.equal(two.created,5);
  assert.deepEqual(f.created,[2,3,4,5,6,7,8,9]);
});

test('shared partner worker uses same duplicate protection and explicit scope',()=>{
 const f=scenario([row('A','Алгоритмы'),row('A','Алгоритмы'),row('B','Алгоритмы'),row('A','Физика')]);
 const r=f.ctx.mtsAutoCreateMeetingsBatch_({partnerName:'A',startRow:2,maxScan:4});
 assert.deepEqual(f.created,[5]);assert.equal(r.warnings.length,2);
});
