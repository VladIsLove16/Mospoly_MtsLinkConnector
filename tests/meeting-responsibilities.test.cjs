'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict');
const fs=require('node:fs'),vm=require('node:vm'),path=require('node:path');
const src=name=>fs.readFileSync(path.resolve(__dirname,'../src/'+name),'utf8');

function updateFixture(){
 const session={name:'Старое название',description:'Старое описание',status:'ACTIVE'};
 const members=[{id:1,email:'old.teacher@example.org',role:'ADMIN'}];
 const calls=[];
 const api=(method,endpoint,body)=>{
   calls.push({method,endpoint,body});
   if(method==='get'&&endpoint==='eventsessions/100')return {...session};
   if(method==='get'&&endpoint==='organization/events/200')return {};
   if(method==='put'&&endpoint==='organization/events/200')return {};
   if(method==='put'&&endpoint==='eventsessions/100'){
     session.name=body.name;session.description=body.description;return {};
   }
   if(method==='post'&&endpoint==='eventsessions/100/register'){
     members.push({id:2,email:body.email,role:body.role});return {};
   }
   if(method==='post'&&endpoint==='participations/delete'){
     const index=members.findIndex(x=>String(x.id)===String(body['participationIds[0]']));
     if(index>=0)members.splice(index,1);return {};
   }
   throw Error('Unexpected API '+method+' '+endpoint);
 };
 let reads=0;
 const participants=()=>{reads++;return members.map(x=>({...x}));};
 const ctx=vm.createContext({});
 vm.runInContext(src('MeetingUpdate.js'),ctx);
 return {ctx,session,members,calls,api,participants,get reads(){return reads;}};
}
function invoke(f,other={}){
 return f.ctx.mtsUpdateMeeting({
  sessionId:100,eventId:200,title:'Новое название',
  description:'Новое описание',teachers:['new.teacher@example.org'],
  previousTeachers:['old.teacher@example.org'],managers:[],
  removeFormerTeachers:true,sendInvitation:true,dryRun:false,
  api:f.api,participants:f.participants,...other
 });
}
test('metadata operation changes title/description but never lists or modifies participants',()=>{
 const f=updateFixture();
 const result=invoke(f,{changeDetails:true,changeParticipants:false});
 assert.equal(result.updateDetails,true);
 assert.equal(f.session.name,'Новое название');
 assert.equal(f.session.description,'Новое описание');
 assert.equal(f.reads,0,'details must not even load participant list');
 assert.equal(f.members.length,1);
 assert.equal(f.calls.filter(x=>x.method==='post').length,0);
 assert.equal(f.calls.filter(x=>x.endpoint.includes('participations')).length,0);
 assert.equal(result.addAdmins.length,0);
 assert.equal(result.removeFormerTeachers.length,0);
});
test('participant operation changes ONLY roles/teachers, never event title or description',()=>{
 const f=updateFixture();
 const result=invoke(f,{changeDetails:false,changeParticipants:true});
 assert.equal(result.updateDetails,false);
 assert.equal(f.session.name,'Старое название');
 assert.equal(f.session.description,'Старое описание');
 assert.equal(f.calls.filter(x=>x.endpoint==='organization/events/200').length,0);
 assert.equal(f.calls.filter(x=>x.method==='put').length,0);
 assert.deepEqual(f.members.map(m=>m.email),['new.teacher@example.org']);
 assert.ok(f.calls.some(x=>x.endpoint==='eventsessions/100/register'&&
   x.body.role==='ADMIN'));
 assert.ok(f.calls.some(x=>x.endpoint==='participations/delete'));
});
test('read-only preview identifies missing ADMIN without any API mutations',()=>{
 const f=updateFixture();
 const report=invoke(f,{dryRun:true,changeDetails:true,changeParticipants:true});
 assert.equal(report.updateDetails,true);
 assert.deepEqual(Array.from(report.addAdmins),['new.teacher@example.org']);
 assert.deepEqual(Array.from(report.removeFormerTeachers),['old.teacher@example.org']);
 assert.ok(f.calls.every(x=>x.method==='get'));
 assert.equal(f.members.length,1);
});
test('bulk audit reports exact missing email; details and participants state stay separate',()=>{
 const props=new Map(),calls=[],saves=[];
 const persisted={title:'Старое название',description:'Старое описание',
   sessionId:'100',eventId:'200',link:'https://mts.example.test/123',
   teacherEmails:['old.teacher@example.org'],managerEmails:[]};
 const sh={getName:()=> 'Дисциплины',getLastRow:()=>2,
   getRange:(_row)=>({})};
 const ui={Button:{YES:'YES'},ButtonSet:{YES_NO:'YN'},
   alert:()=> 'YES'};
 const ctx=vm.createContext({
   PropertiesService:{getScriptProperties:()=>({
     getProperty:key=>props.get(key)||'',
     setProperty:(key,val)=>props.set(key,String(val)),deleteProperty:key=>props.delete(key)
   })},
   SpreadsheetApp:{getActiveSpreadsheet:()=>({getActiveSheet:()=>sh}),
     getActiveSheet:()=>sh,getUi:()=>ui},
   LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock(){}})},
   mtsRoomsHeaderMap_:()=>({'ссылка':[1],'дисциплина':[2]}),
   mtsRoomsRow_:()=>({title:'Новое название',description:'Новое описание',
     link:'https://mts.example.test/123',
     teacherEmails:['new.teacher@example.org'],managerEmails:[]}),
   mtsRoomsReadState_:()=>persisted,
   mtsBulkCanonicalLink_:value=>value,
   mtsBulkRows_:()=>[2],
   mtsRoomsSaveState_:(_cell,state)=>saves.push({...state,
     teacherEmails:[...state.teacherEmails]}),
   mtsUpdateMeeting:input=>{
     calls.push(input);
     return {updateDetails:input.changeDetails,
       addAdmins:input.changeParticipants?['new.teacher@example.org']:[],
       promoteAdmins:[],removeFormerTeachers:input.changeParticipants?['old.teacher@example.org']:[],
       warnings:[]};
   },
   Logger:{log:()=>{}}
 });
 vm.runInContext(src('MeetingBulkUpdate.js'),ctx);
 const report=ctx.mtsMeetingBulk_({scope:'selected',task:'audit',dryRun:true});
 assert.equal(saves.length,0);
 assert.equal(calls[0].dryRun,true);
 assert.match(ctx.mtsMeetingReport_(report),/Отсутствуют в МТС: преподаватель new\.teacher@example\.org/);
 assert.match(ctx.mtsMeetingReport_(report),/Строка 2/);
 const details=ctx.mtsMeetingBulk_({scope:'selected',task:'details',dryRun:false});
 assert.equal(details.changed,1);
 assert.equal(calls[1].changeParticipants,false);
 assert.deepEqual(persisted.teacherEmails,['old.teacher@example.org']);
 assert.equal(persisted.title,'Новое название');
 persisted.title='Старое название';
 ctx.mtsMeetingBulk_({scope:'selected',task:'participants',dryRun:false});
 assert.equal(calls[2].changeDetails,false);
 assert.equal(persisted.title,'Старое название');
 assert.deepEqual(persisted.teacherEmails,['new.teacher@example.org']);
 assert.equal(saves.length,2);
});
