'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict');
const fs=require('node:fs'),vm=require('node:vm'),path=require('node:path');
const adminSource=fs.readFileSync(path.join(__dirname,'../src/MeetingAdmins.js'),'utf8');
const meetingsSource=fs.readFileSync(path.join(__dirname,'../src/Meetings.js'),'utf8');

function fixture({count=2,selected=[2,3],noAdmins=false,remoteOverride=null,apiFails=false}={}){
  const rows=Array.from({length:count},(_,i)=>{
    const sessionId=String(100+i),eventId=String(200+i);
    return {
      title:'Дисциплина '+(i+1),link:'https://my.mts-link.ru/j/meet/'+eventId,
      teacherEmails:['teacher'+i+'@example.org'],
      managerEmails:i%2?[]:['manager'+i+'@example.org'],
      account:'room270@example.org',
      state:{sessionId,eventId,ownerId:'270',
        link:'https://my.mts-link.ru/j/meet/'+eventId}
    };
  });
  const data=rows.map((r,i)=>({
    id:100+i,eventId:200+i,link:r.link,
    createdByUser:{id:270}
  }));
  const participants=new Map();
  for(let i=0;i<count;i++)participants.set(String(100+i),
    !noAdmins&&i===1?[{id:9000,email:'teacher1@example.org',role:'ADMIN'}]:[]);
  const audits=[],remoteCalls=[],alerts=[],triggers=[],props=new Map();
  let failApi=apiFails,clock=0,uid=1;
  const ui={
    Button:{YES:'YES',NO:'NO'},ButtonSet:{YES_NO:'YES_NO',OK:'OK'},
    response:'YES',alert:(...args)=>{alerts.push(args);return ui.response;}
  };
  const master={
    getName:()=> 'Занятия',getSheetId:()=>777,
    getLastRow:()=>rows.length+1,
    getRange:(r,c)=>{
      if(c!==2||!rows[r-2])throw Error('Unexpected range '+r+'/'+c);
      return {state:rows[r-2].state};
    }
  };
  const script={
    getProjectTriggers:()=>triggers.slice(),
    deleteTrigger:t=>{const i=triggers.indexOf(t);if(i>=0)triggers.splice(i,1);},
    newTrigger:handler=>({
      timeBased(){return this;},after(n){assert.equal(n,60000);return this;},
      create(){triggers.push({getHandlerFunction:()=>handler});return this;}
    })
  };
  const ctx=vm.createContext({
    SpreadsheetApp:{getActiveSheet:()=>master,getUi:()=>ui},
    LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock(){}})},
    ScriptApp:script,
    PropertiesService:{getScriptProperties:()=>({
      getProperty:key=>props.get(key)||'',
      setProperty:(key,v)=>props.set(key,String(v)),
      deleteProperty:key=>props.delete(key)
    })},
    Logger:{log:()=>{}},Utilities:{getUuid:()=>String(uid++),sleep:()=>{}},
    mtsMeetingMaster_:()=>master,
    mtsRoomsHeaderMap_:()=>({'ссылка':[2],'дисциплина':[1]}),
    mtsBulkRows_:()=>selected,
    mtsRoomsRow_:(_s,r)=>rows[r-2],
    mtsRoomsReadState_:cell=>cell.state,
    mtsBulkCanonicalLink_:value=>String(value||'').trim().toLowerCase().split('?')[0].replace(/\/+$/,''),
    mtsRoomsListAll_:endpoint=>{
      assert.equal(endpoint,'eventsessions/endless');
      remoteCalls.push({method:'get',endpoint});
      if(failApi)throw Error('MTS API unavailable');
      return remoteOverride||data;
    },
    mtsRoomsParticipants_:id=>(participants.get(String(id))||[]).map(p=>({...p})),
    mtsRoomsApi_:(method,endpoint,payload)=>{
      remoteCalls.push({method,endpoint,payload});
      if(method==='post'&&/\/register$/.test(endpoint)){
        const id=endpoint.split('/')[1],arr=participants.get(id)||[];
        arr.push({id:10000+remoteCalls.length,email:payload.email,role:'ADMIN'});
        participants.set(id,arr);
        return {};
      }
      if(method==='put'&&endpoint==='participations/update'){
        for(const ps of participants.values())
          for(const p of ps)if(p.id===payload['participationIds[0]'])
            p.role=payload.role;
        return {};
      }
      throw Error('Forbidden API mutation '+method+' '+endpoint);
    },
    mtsAuditWrite_:(...args)=>{audits.push(args);return true;}
  });
  vm.runInContext(meetingsSource,ctx,{filename:'Meetings.js'});
  vm.runInContext(adminSource,ctx,{filename:'MeetingAdmins.js'});
  return {ctx,rows,data,participants,audits,remoteCalls,alerts,triggers,props,ui,master,
    fail:flag=>failApi=flag};
}
const actions=f=>f.remoteCalls.filter(c=>c.method==='post'||c.method==='put');

test('selected command invites teacher/manager as ADMIN without changing event, owner, link or title',()=>{
  const f=fixture();
  const before=JSON.stringify(f.rows);
  const result=f.ctx.mtsMeetingAdminsSelected();
  assert.equal(result.complete,true);
  assert.equal(result.stats.changed,1);
  assert.equal(result.stats.unchanged,1);
  assert.equal(result.stats.errors,0);
  assert.equal(f.participants.get('100').filter(p=>p.role==='ADMIN').length,2);
  assert.equal(actions(f).length,2);
  assert.ok(actions(f).every(c=>c.method==='post'&&/\/register$/.test(c.endpoint)));
  assert.equal(JSON.stringify(f.rows),before,'master sheet and note remain untouched');
  assert.ok(f.audits.some(a=>a[5]==='Добавление администратора'&&a[3]==='готово'));
  assert.equal(f.props.size,0);
});
test('existing participant is promoted while current admins are kept; no removal',()=>{
  const f=fixture({count:1});
  f.participants.get('100').push(
    {id:9999,email:'teacher0@example.org',role:'USER'},
    {id:9998,email:'untouched@example.org',role:'ADMIN'});
  const result=f.ctx.mtsMeetingAdminsSelected();
  assert.equal(result.stats.changed,1);
  assert.equal(actions(f).filter(x=>x.method==='put').length,1);
  assert.equal(actions(f).filter(x=>x.method==='post').length,1);
  assert.equal(f.participants.get('100').find(p=>p.id===9999).role,'ADMIN');
  assert.equal(f.participants.get('100').find(p=>p.id===9998).role,'ADMIN');
  assert.ok(actions(f).every(x=>!x.endpoint.includes('delete')));
});
test('missing or mismatched saved binding, remote event and owner refuse to touch participants',()=>{
  const f=fixture({count:4});
  f.rows[0].state=null;
  f.data[1].eventId=99999;
  f.rows[2].state.ownerId='666';
  f.rows[3].state.link='https://different.example/meeting';
  const result=f.ctx.mtsMeetingAdminsAll();
  assert.equal(result.complete,true);
  assert.equal(result.stats.errors,4);
  assert.equal(actions(f).length,0);
  assert.equal(f.audits.filter(x=>x[3]==='ошибка').length,4);
});
test('blank link or no configured teacher/manager is skipped safely',()=>{
  const f=fixture({count:2});
  f.rows[0].link='';
  f.rows[1].teacherEmails=[];
  const result=f.ctx.mtsMeetingAdminsAll();
  assert.equal(result.stats.skipped,2);
  assert.equal(result.stats.changed,0);
  assert.equal(actions(f).length,0);
});
test('all-sheet mode continues across 27 rows without repeated invitations',()=>{
  const f=fixture({count:27,noAdmins:true});
  const first=f.ctx.mtsMeetingAdminsAll();
  assert.equal(first.complete,false);
  assert.equal(first.processed,12);
  assert.equal(f.triggers.length,1);
  assert.equal(f.props.has('MTS_MEETING_ADMINS_V1'),true);
  const second=f.ctx.mtsMeetingAdminsContinue();
  assert.equal(second.complete,false);
  assert.equal(second.processed,12);
  assert.equal(f.triggers.length,1);
  const third=f.ctx.mtsMeetingAdminsContinue();
  assert.equal(third.complete,true);
  assert.equal(third.processed,3);
  assert.equal(f.triggers.length,0);
  assert.equal(f.props.has('MTS_MEETING_ADMINS_V1'),false);
  assert.equal(third.stats.changed,27);
  assert.equal(actions(f).length,41);
  assert.equal(f.audits.filter(x=>x[3]==='завершено').length,1);
  const again=f.ctx.mtsMeetingAdminsAll();
  assert.equal(again.complete,false);
  assert.equal(again.stats.unchanged,12);
  assert.equal(actions(f).length,41,'repeating is idempotent');
});
test('selected mode also continues safely across batches using original selected row set',()=>{
  const f=fixture({count:27,selected:Array.from({length:27},(_,i)=>i+2),noAdmins:true});
  f.ctx.mtsMeetingAdminsSelected();
  assert.equal(f.triggers.length,1);
  const state=JSON.parse(f.props.get('MTS_MEETING_ADMINS_V1'));
  assert.equal(state.mode,'selected');
  assert.equal(state.rows.length,27);
  f.ctx.mtsMeetingAdminsContinue();
  const last=f.ctx.mtsMeetingAdminsContinue();
  assert.equal(last.complete,true);
  assert.equal(last.stats.changed,27);
});
test('cancel does nothing and creates no background trigger',()=>{
  const f=fixture();
  f.ui.response='NO';
  assert.equal(f.ctx.mtsMeetingAdminsSelected(),undefined);
  assert.equal(actions(f).length,0);
  assert.equal(f.props.size,0);
  assert.equal(f.triggers.length,0);
});
test('MTS API outage retains checkpoint without continuing unsafely',()=>{
  const f=fixture({count:25,apiFails:true});
  const result=f.ctx.mtsMeetingAdminsAll();
  assert.equal(result.error,true);
  assert.equal(f.triggers.length,0);
  const original=JSON.parse(f.props.get('MTS_MEETING_ADMINS_V1'));
  assert.equal(original.next,2);
  f.fail(false);
  const resumed=f.ctx.mtsMeetingAdminsAll();
  assert.equal(resumed.processed,12);
  assert.equal(resumed.next,14);
  assert.equal(f.triggers.length,1);
  assert.equal(actions(f).length,17,'one teacher was already an ADMIN');
});
