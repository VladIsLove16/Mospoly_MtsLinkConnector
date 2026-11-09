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
  const audits=[],remoteCalls=[],alerts=[],prompts=[],triggers=[],props=new Map();
  let failApi=apiFails,clock=0,uid=1;
  const ui={
    Button:{YES:'YES',NO:'NO',OK:'OK',CANCEL:'CANCEL'},
    ButtonSet:{YES_NO:'YES_NO',OK:'OK',OK_CANCEL:'OK_CANCEL'},
    response:'YES',promptButton:'OK',email:'sole.admin@example.org',
    prompt:(...args)=>{prompts.push(args);return {
      getSelectedButton:()=>ui.promptButton,
      getResponseText:()=>ui.email
    };},
    alert:(...args)=>{alerts.push(args);return ui.response;}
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
  return {ctx,rows,data,participants,audits,remoteCalls,alerts,prompts,triggers,props,ui,master,
    fail:flag=>failApi=flag};
}
const actions=f=>f.remoteCalls.filter(c=>c.method==='post'||c.method==='put');

test('selected command adds ONLY the single email from prompt, never teacher/manager emails',()=>{
  const f=fixture();
  const before=JSON.stringify(f.rows);
  const result=f.ctx.mtsMeetingAdminsSelected();
  assert.equal(result.complete,true);
  assert.equal(result.stats.changed,2);
  assert.equal(result.stats.unchanged,0);
  assert.equal(result.stats.errors,0);
  assert.equal(f.prompts.length,1);
  assert.equal(f.participants.get('100').filter(p=>p.role==='ADMIN').length,1);
  assert.equal(f.participants.get('101').filter(p=>p.role==='ADMIN').length,2);
  assert.equal(actions(f).length,2);
  assert.ok(actions(f).every(c=>c.method==='post'&&/\/register$/.test(c.endpoint)));
  assert.ok(actions(f).every(c=>c.payload.email==='sole.admin@example.org'));
  assert.ok(!f.participants.get('100').some(p=>/teacher|manager/.test(p.email)),
    'no teacher/manager is invited even when present in the sheet');
  assert.equal(JSON.stringify(f.rows),before,'main sheet and link note remain untouched');
  assert.ok(f.audits.some(a=>a[5]==='Добавление администратора'&&a[3]==='готово'));
  assert.equal(f.props.size,0);
  assert.ok(f.alerts[0].join(' ').includes('ТОЛЬКО sole.admin@example.org'));
});

test('existing single participant is promoted without touching teacher, manager or other admins',()=>{
  const f=fixture({count:1,selected:[2]});
  f.participants.get('100').push(
    {id:9999,email:'sole.admin@example.org',role:'USER'},
    {id:9998,email:'untouched@example.org',role:'ADMIN'});
  const result=f.ctx.mtsMeetingAdminsSelected();
  assert.equal(result.stats.changed,1);
  assert.equal(actions(f).filter(x=>x.method==='put').length,1);
  assert.equal(actions(f).filter(x=>x.method==='post').length,0);
  assert.equal(f.participants.get('100').find(p=>p.id===9999).role,'ADMIN');
  assert.equal(f.participants.get('100').find(p=>p.id===9998).role,'ADMIN');
  assert.ok(actions(f).every(x=>!x.endpoint.includes('delete')));
});

test('missing or mismatched saved binding, remote event or owner refuse every mutation',()=>{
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

test('absence of teacher/manager columns or values never blocks the one chosen admin',()=>{
  const f=fixture({count:2});
  f.rows[0].link='';
  f.rows[1].teacherEmails=[];
  f.rows[1].managerEmails=[];
  const result=f.ctx.mtsMeetingAdminsAll();
  assert.equal(result.stats.skipped,1);
  assert.equal(result.stats.changed,1);
  assert.deepEqual(actions(f).filter(c=>c.method==='post').map(c=>c.payload.email),
    ['sole.admin@example.org']);
});

test('all-sheet mode continues for 27 rows with one email and no repeated invitations',()=>{
  const f=fixture({count:27,noAdmins:true});
  const first=f.ctx.mtsMeetingAdminsAll();
  assert.equal(first.complete,false);
  assert.equal(first.processed,12);
  assert.equal(f.triggers.length,1);
  assert.equal(f.triggers[0].getHandlerFunction(),'mtsMeetingSingleAdminContinue');
  assert.equal(f.props.has('MTS_MEETING_SINGLE_ADMIN_V1'),true);
  assert.equal(JSON.parse(f.props.get('MTS_MEETING_SINGLE_ADMIN_V1')).email,
    'sole.admin@example.org');
  const second=f.ctx.mtsMeetingSingleAdminContinue();
  assert.equal(second.complete,false);
  assert.equal(second.processed,12);
  assert.equal(f.triggers.length,1);
  const third=f.ctx.mtsMeetingSingleAdminContinue();
  assert.equal(third.complete,true);
  assert.equal(third.processed,3);
  assert.equal(f.triggers.length,0);
  assert.equal(f.props.has('MTS_MEETING_SINGLE_ADMIN_V1'),false);
  assert.equal(third.stats.changed,27);
  assert.equal(actions(f).length,27);
  assert.ok(actions(f).every(c=>c.payload.email==='sole.admin@example.org'));
  assert.equal(f.audits.filter(x=>x[3]==='завершено').length,1);
  const again=f.ctx.mtsMeetingAdminsAll();
  assert.equal(again.complete,false);
  assert.equal(again.stats.unchanged,12);
  assert.equal(actions(f).length,27,'repeating is idempotent');
});

test('selected mode preserves email and original selected rows on continuation',()=>{
  const f=fixture({count:27,selected:Array.from({length:27},(_,i)=>i+2),noAdmins:true});
  f.ctx.mtsMeetingAdminsSelected();
  assert.equal(f.triggers.length,1);
  const state=JSON.parse(f.props.get('MTS_MEETING_SINGLE_ADMIN_V1'));
  assert.equal(state.mode,'selected');
  assert.equal(state.rows.length,27);
  assert.equal(state.email,'sole.admin@example.org');
  f.ui.email='different.person@example.org';
  f.ctx.mtsMeetingSingleAdminContinue();
  const last=f.ctx.mtsMeetingSingleAdminContinue();
  assert.equal(last.complete,true);
  assert.equal(last.stats.changed,27);
  assert.equal(f.prompts.length,1,'no prompt on background continuations');
  assert.ok(actions(f).every(c=>c.payload.email==='sole.admin@example.org'));
});

test('cancelling email entry or confirmation creates no operation or trigger',()=>{
  const f=fixture();
  f.ui.promptButton='CANCEL';
  assert.equal(f.ctx.mtsMeetingAdminsSelected(),undefined);
  assert.equal(actions(f).length,0);
  assert.equal(f.props.size,0);
  assert.equal(f.triggers.length,0);

  const g=fixture();
  g.ui.response='NO';
  assert.equal(g.ctx.mtsMeetingAdminsSelected(),undefined);
  assert.equal(actions(g).length,0);
  assert.equal(g.props.size,0);
  assert.equal(g.triggers.length,0);
});

test('multiple addresses, empty email and malformed input are rejected before any write',()=>{
  for(const email of ['', 'first@example.org, second@example.org',
    'first@example.org;second@example.org','person name@example.org','notanemail']){
    const f=fixture();
    f.ui.email=email;
    assert.equal(f.ctx.mtsMeetingAdminsSelected(),undefined,email);
    assert.equal(actions(f).length,0,email);
    assert.equal(f.props.size,0,email);
    assert.equal(f.triggers.length,0,email);
    assert.match(String(f.alerts.at(-1)[0]),/Неверный email/,email);
  }
});

test('legacy multi-email continuation cannot run after new code is deployed',()=>{
  const f=fixture({count:1,selected:[2]});
  f.props.set('MTS_MEETING_ADMINS_V1',JSON.stringify({
    mode:'all',next:2,lastRow:2,runId:'unsafe-legacy-job'
  }));
  f.triggers.push({getHandlerFunction:()=> 'mtsMeetingAdminsContinue'});
  const stopped=f.ctx.mtsMeetingAdminsContinue();
  assert.equal(stopped.skipped,true);
  assert.equal(stopped.legacyQueueCancelled,true);
  assert.equal(f.props.has('MTS_MEETING_ADMINS_V1'),false);
  assert.equal(f.triggers.length,0);
  assert.equal(actions(f).length,0);
});

test('new single-admin job cancels any old multi-email queue ONLY after confirmation',()=>{
  const f=fixture({count:1,selected:[2]});
  f.props.set('MTS_MEETING_ADMINS_V1','legacy');
  f.triggers.push({getHandlerFunction:()=> 'mtsMeetingAdminsContinue'});
  f.ui.response='NO';
  f.ctx.mtsMeetingAdminsSelected();
  assert.equal(f.props.has('MTS_MEETING_ADMINS_V1'),true);
  assert.equal(f.triggers.length,1);
  f.ui.response='YES';
  const result=f.ctx.mtsMeetingAdminsSelected();
  assert.equal(result.complete,true);
  assert.equal(f.props.has('MTS_MEETING_ADMINS_V1'),false);
  assert.equal(f.triggers.length,0);
  assert.equal(actions(f).length,1);
  assert.equal(actions(f)[0].payload.email,'sole.admin@example.org');
});

test('MTS API outage saves original single email and checkpoint for safe retry',()=>{
  const f=fixture({count:25,apiFails:true});
  const result=f.ctx.mtsMeetingAdminsAll();
  assert.equal(result.error,true);
  assert.equal(f.triggers.length,0);
  const original=JSON.parse(f.props.get('MTS_MEETING_SINGLE_ADMIN_V1'));
  assert.equal(original.next,2);
  assert.equal(original.email,'sole.admin@example.org');
  f.fail(false);
  f.ui.email='other@example.org';
  const resumed=f.ctx.mtsMeetingAdminsAll();
  assert.equal(resumed.processed,12);
  assert.equal(resumed.next,14);
  assert.equal(f.triggers.length,1);
  assert.equal(f.prompts.length,1,'resume does not request or switch the email');
  assert.equal(actions(f).length,12);
  assert.ok(actions(f).every(c=>c.payload.email==='sole.admin@example.org'));
});
