/* Run locally from repository root: node --test tests/safety.test.cjs */
'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

function load(relPath, globals={}) {
  const file = path.resolve(__dirname,'..',relPath);
  const context = vm.createContext({Utilities:{sleep(){}},Logger:{log(){}},...globals});
  vm.runInContext(fs.readFileSync(file,'utf8'),context,{filename:file});
  return context;
}
function meetingFixture(status='ACTIVE',propagates=false) {
  const session={name:'Математика',description:'Петров',status};
  const participants=[
    {id:1,email:'old@example.edu',role:'ADMIN'},
    {id:2,email:'manager@example.edu',role:'ADMIN'}
  ];
  const calls=[];
  const api=(method,route,payload)=>{
    calls.push({method,route,payload});
    if(method==='get'&&route==='eventsessions/42')return {...session};
    if(method==='get'&&route==='organization/events/11')return {name:session.name};
    if(method==='put'&&route==='organization/events/11') {
      if(propagates)Object.assign(session,payload);
      return {};
    }
    if(method==='put'&&route==='eventsessions/42'){Object.assign(session,payload);return {};}
    if(method==='post'&&route==='eventsessions/42/register'){
      participants.push({id:3,email:payload.email,role:payload.role});
      return {};
    }
    if(method==='post'&&route==='participations/delete'){
      const index=participants.findIndex(p=>p.id===payload['participationIds[0]']);
      if(index>=0)participants.splice(index,1);
      return {count:1};
    }
    if(method==='put'&&route==='eventsessions/42/records')return {};
    throw Error('Unexpected API call: '+method+' '+route);
  };
  return {session,participants,calls,api,list:()=>participants.map(p=>({...p}))};
}
function updateOpts(f) {
  return {
    eventId:11,sessionId:42,title:'Высшая математика',description:'Иванов',
    teachers:['new@example.edu'],managers:['manager@example.edu'],
    previousTeachers:['old@example.edu'],removeFormerTeachers:true,
    allowRecordAccess:true,api:f.api,participants:f.list
  };
}
test('dry-run does not write to MTS Link',()=>{
  const c=load('src/MeetingUpdate.js'),fixture=meetingFixture();
  const out=c.mtsUpdateMeeting({...updateOpts(fixture),dryRun:true});
  assert.equal(out.updateDetails,true);
  assert.equal(out.addAdmins.length,1);
  assert.equal(out.removeFormerTeachers.length,1);
  assert.equal(fixture.calls.filter(c=>!['get'].includes(c.method)).length,0);
});
test('active meeting invites new teacher, protects manager, removes only former teacher',()=>{
  const c=load('src/MeetingUpdate.js'),f=meetingFixture();
  const out=c.mtsUpdateMeeting({...updateOpts(f),dryRun:false});
  assert.equal(out.dryRun,false);
  assert.equal(f.session.name,'Высшая математика');
  assert.equal(f.participants.some(p=>p.email==='new@example.edu'&&p.role==='ADMIN'),true);
  assert.equal(f.participants.some(p=>p.email==='manager@example.edu'),true);
  assert.equal(f.participants.some(p=>p.email==='old@example.edu'),false);
  const invite=f.calls.find(c=>c.method==='post'&&c.route.includes('/register'));
  assert.equal(invite.payload.sendEmail,'true');
});
test('idle meeting fails before modifying participants when details are not propagated',()=>{
  const c=load('src/MeetingUpdate.js'),f=meetingFixture('IDLE',false);
  assert.throws(()=>c.mtsUpdateMeeting({...updateOpts(f),dryRun:false}),/не подтверждены/);
  assert.equal(f.participants.length,2);
  assert.equal(f.calls.some(c=>c.method==='post'),false);
});
test('daily recording job requires two explicit switches',()=>{
  const props=new Map([['MTS_AUTO_ENABLED','true']]);
  const ctx=load('src/RecordingAutomation.js',{
    PropertiesService:{getScriptProperties:()=>({getProperty:k=>props.get(k)||''})}
  });
  assert.equal(ctx.mtsAutoDaily().skipped,true);
});
test('recording job is disabled when global switch is absent',()=>{
  const props=new Map([['MTS_AUTO_RECORDINGS','true']]);
  const ctx=load('src/RecordingAutomation.js',{
    PropertiesService:{getScriptProperties:()=>({getProperty:k=>props.get(k)||''})}
  });
  assert.equal(ctx.mtsAutoDaily().skipped,true);
});
test('recording source contains no destructive MTS record deletion API call',()=>{
  const source=fs.readFileSync(path.resolve(__dirname,'../src/RecordingAutomation.js'),'utf8');
  assert.doesNotMatch(source,/mtsRoomsApi_\(\s*['"]delete['"]\s*,\s*['"]records/);
});

test('creating a permanent meeting never changes recording access',()=>{
  const apiCalls=[];
  let state=null,visibleLink='',account='';
  const linkCell={setValue:v=>{visibleLink=v;}};
  const accountCell={setValue:v=>{account=v;}};
  const dateCell={setValue:()=>({setNumberFormat:()=>{}})};
  const sh={getRange:(_row,col)=>col===2?linkCell:col===3?accountCell:dateCell};
  const ctx=load('src/Meetings.js',{
    SpreadsheetApp:{flush:()=>{}},
    mtsRoomsReadState_:()=>state,
    mtsRoomsSaveState_:(_cell,s)=>{state={...s};},
    mtsRoomsApi_:(method,route)=>{
      apiCalls.push(method+' '+route);
      if(method==='post'&&route==='events')return {eventId:100,link:'https://mts-link.ru/j/room'};
      if(method==='post'&&route==='events/100/sessions')
        return {eventSessionId:200,link:'https://my.mts-link.ru/j/room/100/session/200'};
      throw Error('Unexpected API call '+method+' '+route);
    },
    mtsRoomsListAll_:route=>route==='eventsessions/endless'
      ?[{id:200,createdByUser:{id:1029}}]:[],
    mtsRoomsParticipants_:()=>[]
  });
  const data={row:72,title:'Математика',description:'Иванов',emails:[],
    teacherEmails:[],managerEmails:[]};
  const map={'ссылка':[2],'аккаунт':[3],'дата создания':[4]};
  const room={id:1029,email:'room270@example.org',number:270};
  assert.equal(ctx.mtsRoomsCreateRow_(sh,data,map,room,null),true);
  assert.equal(state.sessionId,'200');
  assert.match(visibleLink,/session\/200/);
  assert.equal(account,'room270@example.org');
  assert.equal(apiCalls.some(x=>x.includes('/records')),false);
  // Simulate a previously created session with ID kept in the cell note:
  // retry finalization without any creation or recording API call.
  visibleLink='';
  const previous={...state};
  apiCalls.length=0;
  assert.equal(ctx.mtsRoomsCreateRow_(sh,data,map,room,previous),false);
  assert.match(visibleLink,/session\/200/);
  assert.deepEqual(apiCalls,[]);
});
test('meeting reconciliation ignores legacy record-access flag',()=>{
  const c=load('src/MeetingUpdate.js'),f=meetingFixture();
  const out=c.mtsUpdateMeeting({...updateOpts(f),dryRun:false});
  assert.equal(out.dryRun,false);
  assert.equal(f.calls.some(x=>x.route.endsWith('/records')),false);
});
