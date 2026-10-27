'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const vm=require('node:vm');
const path=require('node:path');

const code=fs.readFileSync(path.resolve(__dirname,'../src/MeetingDelete.js'),'utf8');
const email='personal@example.org';
const url=(event,session)=>`https://my.mts-link.ru/j/room/${event}/session/${session}`;

function fixture({count=2,sourceCount=count,auditOk=true,active=false,
  staleBinding=false,verifyFails=false}={}){
  const sessions=Array.from({length:count},(_,i)=>({
    id:500+i,eventId:600+i,status:active?'START':'IDLE',
    link:url(600+i,500+i),createdByUser:{id:i<sourceCount?1:270}
  }));
  const rows=Array.from({length:count},(_,i)=>({
    account:i<sourceCount?email:'room270@example.org',
    link:sessions[i].link,date:'2026-10-27',note:'',
    state:{title:'Дисциплина '+i,ownerId:String(i<sourceCount?1:270),
      sessionId:String(500+i),eventId:String(staleBinding?999:600+i),
      link:sessions[i].link}
  }));
  const calls=[],journal=[];
  const sh={
    getSheetId:()=>7,getLastRow:()=>count+1,
    getRange:(r,c)=>{
      const x=rows[r-2];
      assert.ok(x);
      if(c===2)return{
        getDisplayValue:()=>x.link,getState:()=>x.state,
        setNote:v=>{x.note=v;},clearContent:()=>{x.link='';}
      };
      if(c===3)return{getDisplayValue:()=>x.account,clearContent:()=>{x.account='';}};
      if(c===4)return{clearContent:()=>{x.date='';}};
      throw Error('Unexpected column '+c);
    }
  };
  const ctx=vm.createContext({
    Date,SpreadsheetApp:{getActiveSheet:()=>sh},
    LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock:()=>{}})},
    Utilities:{sleep:()=>{},getUuid:()=> 'uuid-1'},
    mtsMeetingMaster_:()=>sh,
    mtsRoomsHeaderMap_:()=>({'ссылка':[2],'аккаунт':[3],'дата создания':[4]}),
    mtsBulkRows_:()=>Array.from({length:count},(_,i)=>i+2),
    mtsRoomsCell_:(sh,r,c)=>sh.getRange(r,c).getDisplayValue(),
    mtsRoomsReadState_:cell=>cell.getState(),
    mtsRoomsListAll_:route=>{
      calls.push({type:'list',route});
      if(route==='organization/members')return[
        {id:1,email},{id:270,email:'room270@example.org'}
      ];
      if(route==='eventsessions/endless')return sessions;
      throw Error('Unexpected read '+route);
    },
    mtsRoomsApi_:(method,route)=>{
      calls.push({type:'api',method,route});
      if(!verifyFails){
        const id=Number(/eventsessions\/(\d+)/.exec(route)[1]);
        const idx=sessions.findIndex(m=>m.id===id);
        if(idx>=0)sessions.splice(idx,1);
      }
      return {};
    },
    mtsAccountsMembers_:members=>({byEmail:new Map(members.map(m=>[m.email,m]))}),
    mtsBulkMeetingIndex_:meetings=>({byId:new Map(meetings.map(m=>[String(m.id),m]))}),
    mtsBulkMatchMeeting_:(link,index)=>{
      const m=/\/session\/(\d+)/.exec(link);
      return {meeting:m?index.byId.get(m[1])||null:null,reason:'не найдена'};
    },
    mtsBulkCanonicalLink_:v=>String(v||'').toLowerCase().replace(/\/+$/,''),
    mtsCycleLog_:(state,step,status,detail)=>{
      journal.push({state,step,status,detail});return auditOk;
    }
  });
  vm.runInContext(code,ctx);
  return {ctx,rows,sessions,calls,journal};
}

test('delete preview does not mutate API and targets exact owner',()=>{
  const f=fixture({count:3,sourceCount:1});
  const plan=f.ctx.mtsDeletePlan_({scope:'all',sourceEmail:email});
  assert.equal(plan.eligible,1);
  assert.equal(plan.skipped,2);
  assert.equal(f.calls.some(x=>x.type==='api'),false);
});

test('successful deletion removes only the verified session and preserves audit note',()=>{
  const f=fixture({count:1});
  const plan=f.ctx.mtsDeletePlan_({scope:'selected',sourceEmail:email});
  const result=f.ctx.mtsDeleteApply_(plan);
  assert.equal(result.deleted,1);
  assert.equal(f.rows[0].link,'');
  assert.equal(f.rows[0].account,'');
  assert.equal(f.rows[0].date,'');
  assert.match(f.rows[0].note,/MTS_DELETED_V1/);
  assert.match(f.rows[0].note,/500/);
  assert.deepEqual(f.calls.filter(x=>x.type==='api').map(x=>[x.method,x.route]),
    [['delete','eventsessions/500?sendEmail=false']]);
  assert.deepEqual(f.journal.map(x=>x.status),['ПЕРЕД УДАЛЕНИЕМ','УДАЛЕНО']);
  assert.equal(f.calls.some(x=>x.route&&/records/.test(x.route)),false);
});

test('unavailable audit blocks the DELETE request',()=>{
  const f=fixture({auditOk:false});
  const plan=f.ctx.mtsDeletePlan_({scope:'selected',sourceEmail:email});
  const result=f.ctx.mtsDeleteApply_(plan);
  assert.equal(result.deleted,0);
  assert.match(result.error,/резервную запись/);
  assert.equal(f.calls.some(x=>x.type==='api'),false);
  assert.equal(f.rows[0].link,url(600,500));
});

test('active meeting and unverified note are rejected before any deletion',()=>{
  for(const opts of [{active:true},{staleBinding:true}]){
    const f=fixture(opts);
    assert.throws(()=>f.ctx.mtsDeletePlan_({scope:'selected',sourceEmail:email}));
    assert.equal(f.calls.some(x=>x.type==='api'),false);
  }
});

test('all-sheet deletion handles at most five sessions per manual invocation',()=>{
  const f=fixture({count:8});
  const plan=f.ctx.mtsDeletePlan_({scope:'all',sourceEmail:email});
  assert.equal(plan.eligible,8);
  assert.equal(plan.candidates.length,5);
});

test('if API deletion cannot be verified, table link and history stay untouched',()=>{
  const f=fixture({count:1,verifyFails:true});
  const plan=f.ctx.mtsDeletePlan_({scope:'selected',sourceEmail:email});
  const result=f.ctx.mtsDeleteApply_(plan);
  assert.equal(result.deleted,0);
  assert.match(result.error,/не подтвердил/);
  assert.equal(f.rows[0].link,url(600,500));
  assert.equal(f.rows[0].account,email);
});
