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
test('incomplete partner row is skipped but later complete rows are created automatically',()=>{
  const f=scenario([
    row('Кодерлайн','Алгоритмы',[]),
    row('Кодерлайн','Физика'),
    row('Другой партнёр','Физика')
  ]);
  const result=f.ctx.mtsAutoCreateMeetingsBatch_();
  assert.equal(result.created,2);
  assert.deepEqual(f.created,[3,4]);
  assert.equal(result.warnings.length,1);
  assert.match(result.warnings[0],/Строка 2.*почта менеджеров/);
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
