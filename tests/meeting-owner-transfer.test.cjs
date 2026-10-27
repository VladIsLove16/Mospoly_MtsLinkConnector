'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const vm=require('node:vm');
const path=require('node:path');

const source=fs.readFileSync(path.resolve(__dirname,'../src/MeetingOwnerTransfer.js'),'utf8');
const personal='personal@example.org';
const link=(eventId,sessionId)=>
  `https://my.mts-link.ru/j/example/${eventId}/session/${sessionId}`;

function fixture({count=2,personalCount=count,fullFirst=false,brokenLink=false,
  staleBinding=false,missingSource=false,multipleSessions=false}={}){
  const accounts=[
    {id:1,email:personal,nickname:'Личный'},
    {id:270,email:'room270@example.org',nickname:'Комната 270'},
    {id:271,email:'room271@example.org',nickname:'Комната 271'}
  ];
  const data=Array.from({length:count},(_,i)=>({
    id:100+i,eventId:200+i,link:link(200+i,100+i),
    createdByUser:{id:i<personalCount?1:270}
  }));
  if(missingSource)accounts.shift();
  if(fullFirst)for(let i=0;i<10;i++)data.push({id:1000+i,eventId:2000+i,
    link:link(2000+i,1000+i),createdByUser:{id:270}});
  if(multipleSessions)data.push({id:999,eventId:200,
    link:link(200,999),createdByUser:{id:1}});
  const rows=Array.from({length:count},(_,i)=>({
    account:i<personalCount?personal:'room270@example.org',
    link:link(200+i,100+i),
    state:{title:'Дисциплина '+i,ownerId:String(i<personalCount?1:270),
      ownerEmail:i<personalCount?personal:'room270@example.org',
      sessionId:String(100+i),eventId:String(staleBinding&&i===0?999:200+i),
      link:link(200+i,100+i),teacherEmails:['teacher@example.org']}
  }));
  const calls=[];
  const sheet={
    getSheetId:()=>5,getLastRow:()=>count+1,
    getRange:(r,c)=>{
      const x=rows[r-2];
      assert.ok(x,'Unexpected row '+r);
      return c===2?{
        getDisplayValue:()=>x.link,
        getState:()=>x.state,
        setState:v=>{x.state=v;}
      }:c===3?{
        getDisplayValue:()=>x.account,
        setValue:v=>{x.account=v;}
      }:(()=>{throw Error('Unexpected column '+c);})();
    }
  };
  const normalize=v=>String(v||'').toLowerCase().replace(/\/+$/,'');
  const ctx=vm.createContext({
    SpreadsheetApp:{getActiveSheet:()=>sheet},
    LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock:()=>{}})},
    Utilities:{sleep:()=>{}},
    MTS_ROOMS:{standardLimit:10,firstRoom:270,lastRoom:350},
    mtsMeetingMaster_:()=>sheet,
    mtsRoomsHeaderMap_:()=>({'ссылка':[2],'аккаунт':[3]}),
    mtsBulkRows_:()=>Array.from({length:count},(_,i)=>i+2),
    mtsRoomsCell_:(s,r,c)=>s.getRange(r,c).getDisplayValue(),
    mtsRoomsReadState_:cell=>cell.getState(),
    mtsRoomsSaveState_:(cell,s)=>cell.setState(s),
    mtsRoomsListAll_:route=>{
      calls.push({type:'list',route});
      return route==='organization/members'?accounts:data;
    },
    mtsRoomsApi_:(method,route,payload)=>{
      calls.push({type:'api',method,route,payload});
      if(method!=='put'||!/\/move$/.test(route))throw Error('Unexpected HTTP call');
      const eventId=Number(route.split('/')[2]);
      for(const item of data)if(item.eventId===eventId){
        item.createdByUser={id:Number(payload.userId)};
        if(brokenLink)item.link=link(9000,item.id);
      }
      return {};
    },
    mtsAccountsMembers_:members=>({
      byEmail:new Map(members.map(m=>[m.email,m]))
    }),
    mtsAccountsSelected_:()=>[
      {id:'271',email:'room271@example.org',number:271},
      {id:'270',email:'room270@example.org',number:270}
    ],
    mtsAccountsCount_:meetings=>{
      const counts=new Map();
      meetings.forEach(m=>{
        const key=String(m.createdByUser.id);
        counts.set(key,(counts.get(key)||0)+1);
      });
      return counts;
    },
    mtsBulkMeetingIndex_:meetings=>({byId:new Map(meetings.map(m=>[String(m.id),m]))}),
    mtsBulkMatchMeeting_:(url,index)=>{
      const id=/\/session\/(\d+)/.exec(url);
      const meeting=id&&index.byId.get(id[1]);
      return {meeting:meeting||null,reason:'не найдена'};
    },
    mtsBulkCanonicalLink_:normalize
  });
  vm.runInContext(source,ctx);
  return {ctx,calls,rows,data};
}

test('planning is read-only and chooses lowest numbered free room',()=>{
  const f=fixture();
  const plan=f.ctx.mtsTransferOwnerPlan_({scope:'selected',sourceEmail:personal});
  assert.equal(plan.candidates.length,2);
  assert.deepEqual(Array.from(plan.candidates,x=>x.target.number),[270,270]);
  assert.equal(f.calls.some(x=>x.type==='api'),false);
  assert.equal(f.rows[0].account,personal);
});

test('transfer verifies ownership and unchanged link before updating local owner',()=>{
  const f=fixture();
  const plan=f.ctx.mtsTransferOwnerPlan_({scope:'selected',sourceEmail:personal});
  const result=f.ctx.mtsTransferOwnerApply_(plan);
  assert.equal(result.moved,2);
  assert.equal(result.error,'');
  assert.equal(f.rows[0].account,'room270@example.org');
  assert.equal(f.rows[0].state.ownerId,'270');
  assert.equal(f.rows[0].state.teacherEmails[0],'teacher@example.org');
  assert.equal(f.rows[0].link,link(200,100));
  assert.equal(f.calls.filter(x=>x.type==='api').length,2);
  assert.equal(f.calls.some(x=>x.route&&/records/.test(x.route)),false);
});

test('a full 270 room is skipped and next free 271 chosen',()=>{
  const f=fixture({count:1,fullFirst:true});
  const plan=f.ctx.mtsTransferOwnerPlan_({scope:'all',sourceEmail:personal});
  assert.equal(plan.candidates[0].target.number,271);
});

test('only meetings of the explicitly named original owner are planned',()=>{
  const f=fixture({count:4,personalCount:2});
  const plan=f.ctx.mtsTransferOwnerPlan_({scope:'all',sourceEmail:personal});
  assert.equal(plan.eligible,2);
  assert.equal(plan.skipped,2);
});

test('changed link after API move stops batch; local state is preserved',()=>{
  const f=fixture({brokenLink:true});
  const plan=f.ctx.mtsTransferOwnerPlan_({scope:'selected',sourceEmail:personal});
  const result=f.ctx.mtsTransferOwnerApply_(plan);
  assert.equal(result.moved,0);
  assert.equal(result.attempted,1);
  assert.match(result.error,/новую ссылку/);
  assert.equal(f.rows[0].account,personal);
  assert.equal(f.rows[0].state.ownerId,'1');
});

test('unknown former owner or conflicting binding never triggers a move',()=>{
  for(const scenario of [{missingSource:true},{staleBinding:true},{multipleSessions:true}]){
    const f=fixture(scenario);
    assert.throws(()=>f.ctx.mtsTransferOwnerPlan_({scope:'selected',sourceEmail:personal}));
    assert.equal(f.calls.some(x=>x.type==='api'),false);
  }
});
