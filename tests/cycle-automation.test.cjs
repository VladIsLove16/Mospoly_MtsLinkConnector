'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const path=require('node:path');
const vm=require('node:vm');
const source=fs.readFileSync(path.resolve(__dirname,'../src/CycleAutomation.js'),'utf8');

function fixture({failUpdate=false,meetingDetails=true,meetingParticipants=false}={}){
  const props=new Map(),triggers=[],log=[],calls=[];
  if(meetingDetails)props.set('MTS_AUTO_MEETING_DETAILS','true');
  if(meetingParticipants)props.set('MTS_AUTO_MEETING_PARTICIPANTS','true');
  let uuid=0,creates=0,updates=0,records=0,fail=failUpdate;
  const reportSheet={
    getRange:()=>({setValues:()=>{},getDisplayValues:()=>[['Время','ID запуска','Этап','Результат','Сообщение']]}),
    setFrozenRows:()=>{},
    appendRow:values=>log.push(values)
  };
  const book={
    getSheetByName:name=>name==='МТС Журнал'?reportSheet:null,
    insertSheet:()=>reportSheet
  };
  const scriptApp={
    getProjectTriggers:()=>triggers,
    deleteTrigger:t=>triggers.splice(triggers.indexOf(t),1),
    newTrigger:name=>({
      timeBased(){return this;},after(){return this;},everyDays(){return this;},
      atHour(){return this;},inTimezone(){return this;},
      create(){triggers.push({getHandlerFunction:()=>name});}
    })
  };
  const propsApi={
    getProperty:key=>props.get(key)||null,
    setProperty:(key,value)=>props.set(key,value),
    deleteProperty:key=>props.delete(key)
  };
  const ctx=vm.createContext({
    PropertiesService:{getScriptProperties:()=>propsApi},
    LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock:()=>{}})},
    Utilities:{getUuid:()=>String(++uuid)},
    SpreadsheetApp:{getActiveSpreadsheet:()=>book,getUi:()=>({
      alert:()=>null
    })},
    ScriptApp:scriptApp,
    Logger:{log:()=>{}},
    mtsAutoMaster_:()=>({getName:()=>'Дисциплины',getLastRow:()=>81}),
    mtsRoomsListAll_:route=>route==='organization/members'?[{id:101,email:'test@example.org'}]:[],
    mtsAccountsSelected_:members=>{
      calls.push('accounts-preflight');return [{id:members[0].id,email:members[0].email}];
    },
    mtsRoomsHeaderMap_:()=>Object.fromEntries(
      ['дисциплина','преподаватель','почта преподавателя',
        'почта менеджеров преподавателя','ссылка','дата создания','аккаунт']
        .map((x,i)=>[x,[i+1]])),
    mtsPartnerRun_:opts=>{
      calls.push(opts.dryRun?'partners-preview':'partners-apply');
      return {total:80,conflicts:[],next:null,applied:80,created:0,scanned:80};
    },
    mtsAutoCreateMeetingsBatch_:()=>{
      creates++;calls.push('create');
      return {scanned:creates===1?4:80,created:creates===1?4:0,issues:[]};
    },
    mtsMeetingBulk_:()=>{
      calls.push('update');updates++;
      if(fail){fail=false;throw Error('API temporarily unavailable');}
      return {scanned:8,changed:2,nextRow:updates===1?10:null,errors:[]};
    },
    mtsAutoRecordingsRun_:()=>{
      calls.push('recordings');records++;
      return {pending:records===1,discover:{added:3},conversions:{started:0},
        uploads:{uploaded:0}};
    }
  });
  vm.runInContext(source,ctx);
  return {ctx,props,triggers,calls,log};
}

test('full cycle resumes four independent stages, without replaying completed writes',()=>{
  const f=fixture();
  const one=f.ctx.mtsCycleRun_({mode:'manual'});
  assert.equal(one.status,'pending');
  assert.equal(one.stage,'create');
  assert.equal(f.triggers.length,1);
  const two=f.ctx.mtsCycleContinue();
  assert.equal(two.stage,'update');
  const three=f.ctx.mtsCycleContinue();
  assert.equal(three.stage,'recordings');
  const four=f.ctx.mtsCycleContinue();
  assert.equal(four.status,'complete');
  assert.equal(f.triggers.length,0);
  assert.equal(f.calls.filter(x=>x==='partners-apply').length,1);
  assert.equal(f.calls.filter(x=>x==='create').length,2);
  assert.equal(f.calls.filter(x=>x==='update').length,2);
  assert.equal(f.calls.filter(x=>x==='recordings').length,2);
  assert.equal(f.log.some(row=>row[2]==='цикл'&&row[3]==='завершён'),true);
  assert.equal(JSON.parse(f.props.get('MTS_CYCLE_STATE_V1')).stage,4);
});
test('failed stage keeps its checkpoint for recovery, earlier stages are not repeated',()=>{
  const f=fixture({failUpdate:true});
  f.ctx.mtsCycleRun_({mode:'manual'});
  assert.throws(()=>f.ctx.mtsCycleContinue(),/API temporarily unavailable/);
  const failed=JSON.parse(f.props.get('MTS_CYCLE_STATE_V1'));
  assert.equal(failed.stage,2);
  assert.equal(failed.status,'error');
  f.ctx.mtsCycleRun_({mode:'manual'});
  assert.equal(f.calls.filter(x=>x==='partners-apply').length,1);
  assert.equal(f.calls.filter(x=>x==='create').length,2);
  assert.equal(f.calls.filter(x=>x==='update').length,2);
});
test('daily handler is disabled until all schedule switches are explicitly enabled',()=>{
  const f=fixture();
  assert.equal(f.ctx.mtsCycleScheduled().skipped,true);
  assert.equal(f.calls.length,0);
  for(const key of ['MTS_AUTO_ENABLED','MTS_CYCLE_SCHEDULE_ENABLED',
    'MTS_AUTO_PARTNERS','MTS_AUTO_CREATE_MEETINGS','MTS_AUTO_UPDATE_MEETINGS',
    'MTS_AUTO_RECORDINGS'])f.props.set(key,'true');
  assert.equal(f.ctx.mtsCycleScheduled().status,'pending');
  assert.equal(f.calls.includes('partners-apply'),true);
});
test('pause blocks writes, preserves checkpoint and cancels pending continuation',()=>{
  const f=fixture();
  f.ctx.mtsCycleRun_({mode:'manual'});
  f.ctx.mtsCyclePause();
  assert.equal(f.triggers.length,0);
  const before=f.calls.length;
  assert.equal(f.ctx.mtsCycleRun_({mode:'manual'}).skipped,true);
  assert.equal(f.calls.length,before);
  assert.equal(JSON.parse(f.props.get('MTS_CYCLE_STATE_V1')).stage,1);
});

test('legacy automatic update switch alone does not authorize meeting changes',()=>{
 const f=fixture({meetingDetails:false,meetingParticipants:false});
 const stage=f.ctx.mtsCycleStage_('update',Date.now()+60000,'scheduled',{});
 assert.equal(stage.complete,true);
 assert.match(stage.detail,/разрешений нет/);
 assert.equal(f.calls.filter(x=>x==='update').length,0);
});
test('separately authorized meeting types each get a resumable stage with no repeats',()=>{
 const f=fixture({meetingDetails:true,meetingParticipants:true});
 const state={};
 const one=f.ctx.mtsCycleStage_('update',Date.now()+60000,'scheduled',state);
 assert.equal(one.complete,false);
 assert.deepEqual(JSON.parse(JSON.stringify(state.meetingUpdate)),
   {details:false,participants:false});
 const two=f.ctx.mtsCycleStage_('update',Date.now()+60000,'scheduled',state);
 assert.equal(two.complete,true);
 assert.deepEqual(JSON.parse(JSON.stringify(state.meetingUpdate)),
   {details:true,participants:true});
 assert.equal(f.calls.filter(x=>x==='update').length,3);
 const again=f.ctx.mtsCycleStage_('update',Date.now()+60000,'scheduled',state);
 assert.equal(again.complete,true);
 assert.equal(f.calls.filter(x=>x==='update').length,3);
});

test('full cycle waits on shared partner jobs and does not run separate global synchronization',()=>{
 const f=fixture();let pending=1;
 f.ctx.mtsPartnerEntries_=()=>[{partnerId:'a'}];
 f.ctx.mtsPartnerOnboardQueueCycle_=()=>[{id:'j',partnerId:'a',name:'A'}];
 f.ctx.mtsPartnerOnboardCycleProgress_=()=>({pending,errors:0,paused:0,done:pending?0:1});
 const state={};
 assert.equal(f.ctx.mtsCycleStage_('partners',Date.now()+60000,'scheduled',state).complete,false);
 pending=0;assert.equal(f.ctx.mtsCycleStage_('partners',Date.now()+60000,'scheduled',state).complete,true);
 assert.equal(f.calls.includes('partners-apply'),false);
 f.ctx.mtsAutoCreateMeetingsBatch_=opts=>{assert.deepEqual(Array.from(opts.excludePartners),['A']);return {scanned:80,created:0,issues:[]};};
 assert.equal(f.ctx.mtsCycleStage_('create',Date.now()+60000,'scheduled',state).complete,true);
});
