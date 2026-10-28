'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const vm=require('node:vm');
const path=require('node:path');

const source=fs.readFileSync(path.resolve(__dirname,'../src/MeetingOwnerTransfer.js'),'utf8');
const personal='personal@example.org';
const legacy='old-room@example.org';
const link=(eventId,sessionId)=>
  `https://my.mts-link.ru/j/example/${eventId}/session/${sessionId}`;

function fixture({count=2,personalCount=count,fullFirst=false,brokenLink=false,brokenEvent=false,
  staleBinding=false,missingSource=false,multipleSessions=false,
  otherDisabledCount=0,sourceFlag='Нет',unconfirmedSource=false,
  staleLocalOwner=false,partnerWriteFails=false}={}){
  const accounts=[
    {id:1,email:personal,nickname:'Личный'},
    {id:2,email:legacy,nickname:'Старая комната'},
    {id:270,email:'room270@example.org',nickname:'Комната 270'},
    {id:271,email:'room271@example.org',nickname:'Комната 271'}
  ];
  const ownerFor=i=>i<personalCount?{id:1,email:personal}:
    i<personalCount+otherDisabledCount?{id:2,email:legacy}:
    {id:270,email:'room270@example.org'};
  const data=Array.from({length:count},(_,i)=>({
    id:100+i,eventId:200+i,link:link(200+i,100+i),
    createdByUser:{id:ownerFor(i).id}
  }));
  if(missingSource)accounts.shift();
  if(fullFirst)for(let i=0;i<10;i++)data.push({id:1000+i,eventId:2000+i,
    link:link(2000+i,1000+i),createdByUser:{id:270}});
  if(multipleSessions)data.push({id:999,eventId:200,
    link:link(200,999),createdByUser:{id:1}});
  const rows=Array.from({length:count},(_,i)=>({
    account:staleLocalOwner&&i===0?'stale-account@example.org':ownerFor(i).email,
    link:link(200+i,100+i),
    state:{title:'Дисциплина '+i,ownerId:String(ownerFor(i).id),
      ownerEmail:ownerFor(i).email,
      sessionId:String(100+i),eventId:String(staleBinding&&i===0?999:200+i),
      link:link(200+i,100+i),teacherEmails:['teacher@example.org']}
  }));
  const registry=[
    {row:2,email:personal,id:unconfirmedSource?'999':'1',
      use:sourceFlag==='Да',raw:['',personal,'1',sourceFlag]},
    ...(otherDisabledCount?[{row:3,email:legacy,id:'2',use:false,
      raw:['',legacy,'2','Нет']}]:[]),
    {row:4,email:'room270@example.org',id:'270',use:true,
      raw:['','room270@example.org','270','Да']},
    {row:5,email:'room271@example.org',id:'271',use:true,
      raw:['','room271@example.org','271','Да']}
  ];
  const calls=[],dialogs=[];
  const partnerWriter={fails:partnerWriteFails};
  const historyRows=[];
  const history={
    getLastRow:()=>historyRows.length,
    getRange:(r,c,n=1,w=1)=>({
      setValues:v=>{historyRows[r-1]=v[0].slice();},
      getDisplayValues:()=>Array.from({length:n},(_,i)=>
        Array.from({length:w},(_,j)=>historyRows[r+i-1]?.[c+j-1]||'')),
      setValue:v=>{historyRows[r-1][c-1]=v;}
    }),
    appendRow:v=>historyRows.push(v.slice())
  };
  const ui={
    ButtonSet:{YES_NO:'YES_NO'},Button:{YES:'YES',NO:'NO'},
    prompt:()=>{throw Error('Transfer must not ask for an owner email');},
    alert:(...args)=>{dialogs.push(args);
      return args[0]==='Повторить передачу ссылок партнёрам'?'YES':'NO';}
  };
  const sheet={
    getSheetId:()=>5,getLastRow:()=>count+1,
    getRange:(r,c)=>{
      const x=rows[r-2];
      assert.ok(x,'Unexpected row '+r);
      return c===2?{
        getDisplayValue:()=>x.link,
        getState:()=>x.state,
        setState:v=>{x.state=v;},
        setValue:v=>{x.link=v;}
      }:c===3?{
        getDisplayValue:()=>x.account,
        setValue:v=>{x.account=v;}
      }:(()=>{throw Error('Unexpected column '+c);})();
    }
  };
  const normalize=v=>String(v||'').toLowerCase().replace(/\/+$/,'');
  const ctx=vm.createContext({
    SpreadsheetApp:{getActiveSheet:()=>sheet,getUi:()=>ui,
      getActiveSpreadsheet:()=>({getSheetByName:n=>n==='МТС История ссылок'?history:null,
        insertSheet:n=>{assert.equal(n,'МТС История ссылок');return history;}})},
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
        if(brokenEvent)item.eventId=9000;
      }
      return {};
    },
    mtsAccountsMembers_:members=>({
      byEmail:new Map(members.map(m=>[m.email,m]))
    }),
    mtsRoomsNormalize_:v=>String(v||'').trim().toLowerCase(),
    mtsAccountsRead_:()=>({rows:registry}),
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
    mtsBulkMeetingIndex_:meetings=>({
      byId:new Map(meetings.map(m=>[String(m.id),m])),
      byEvent:new Map(meetings.filter(m=>m.eventId!=null)
        .map(m=>String(m.eventId)).map(id=>[id,meetings.filter(m=>String(m.eventId)===id)]))
    }),
    mtsBulkMatchMeeting_:(url,index)=>{
      const id=/\/session\/(\d+)/.exec(url);
      const meeting=id&&index.byId.get(id[1]);
      return {meeting:meeting||null,reason:'не найдена'};
    },
    mtsBulkCanonicalLink_:normalize,
    mtsPartnerReplaceLinkForRow_:(sh,row,oldLink,newLink)=>{
      calls.push({type:'partner',row,oldLink,newLink});
      if(partnerWriter.fails)throw Error('Нет прав записи в Excel');
      return {updated:true};
    }
  });
  vm.runInContext(source,ctx);
  return {ctx,calls,rows,data,registry,dialogs,historyRows,partnerWriter};
}

test('planning is read-only and chooses lowest numbered free room',()=>{
  const f=fixture();
  const plan=f.ctx.mtsTransferOwnerPlan_({scope:'selected'});
  assert.equal(plan.candidates.length,2);
  assert.deepEqual(Array.from(plan.candidates,x=>x.target.number),[270,270]);
  assert.equal(f.calls.some(x=>x.type==='api'),false);
  assert.equal(f.rows[0].account,personal);
});

test('transfer verifies ownership and unchanged link before updating local owner',()=>{
  const f=fixture();
  const plan=f.ctx.mtsTransferOwnerPlan_({scope:'selected'});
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
  const plan=f.ctx.mtsTransferOwnerPlan_({scope:'all'});
  assert.equal(plan.candidates[0].target.number,271);
});

test('automatically finds all disabled owners but skips allowed accounts',()=>{
  const f=fixture({count:4,personalCount:2,otherDisabledCount:1});
  const plan=f.ctx.mtsTransferOwnerPlan_({scope:'all'});
  assert.equal(plan.eligible,3);
  assert.equal(plan.skipped,1);
  assert.equal(plan.disabledOwners,2);
  assert.deepEqual(Array.from(plan.candidates,x=>x.sourceEmail),
    [personal,personal,legacy]);
  const result=f.ctx.mtsTransferOwnerApply_(plan);
  assert.equal(result.moved,3);
  assert.equal(f.rows[3].account,'room270@example.org');
});

test('a blank or enabled Use flag never authorizes moving its meetings',()=>{
  for(const sourceFlag of ['','Да']){
    const f=fixture({count:1,sourceFlag});
    assert.throws(()=>f.ctx.mtsTransferOwnerPlan_({scope:'all'}),
      /нет аккаунтов с «Использовать» = Нет/);
    assert.equal(f.calls.some(x=>x.type==='api'),false);
  }
});

test('menu previews all disabled accounts without an email prompt or API mutation',()=>{
  const f=fixture({count:3,personalCount:1,otherDisabledCount:1});
  f.ctx.mtsTransferOwnerPrompt_('all');
  assert.equal(f.dialogs.length,1);
  assert.match(f.dialogs[0][1],/personal@example\.org/);
  assert.match(f.dialogs[0][1],/old-room@example\.org/);
  assert.equal(f.calls.some(x=>x.type==='api'),false);
});

test('changing account permission after preview cancels before any API request',()=>{
  const f=fixture();
  const plan=f.ctx.mtsTransferOwnerPlan_({scope:'all'});
  f.registry[0].raw[3]='Да';
  f.registry[0].use=true;
  assert.throws(()=>f.ctx.mtsTransferOwnerApply_(plan),/нет аккаунтов/);
  assert.equal(f.calls.some(x=>x.type==='api'),false);
});

test('unconfirmed disabled owner ID fails before any write',()=>{
  const f=fixture({unconfirmedSource:true});
  assert.throws(()=>f.ctx.mtsTransferOwnerPlan_({scope:'selected'}),
    /не подтверждён/);
  assert.equal(f.calls.some(x=>x.type==='api'),false);
});

test('only ten meetings are planned per run and already transferred rows are skipped',()=>{
  const f=fixture({count:12});
  const plan=f.ctx.mtsTransferOwnerPlan_({scope:'all'});
  assert.equal(plan.eligible,12);
  assert.equal(plan.candidates.length,10);
  const result=f.ctx.mtsTransferOwnerApply_(plan);
  assert.equal(result.moved,10);
  assert.equal(result.remaining,2);
  const next=f.ctx.mtsTransferOwnerPlan_({scope:'all'});
  assert.equal(next.candidates.length,2);
});

test('changed API link after move updates master and partner and records old URL',()=>{
  const f=fixture({brokenLink:true});
  const plan=f.ctx.mtsTransferOwnerPlan_({scope:'selected'});
  const result=f.ctx.mtsTransferOwnerApply_(plan);
  assert.equal(result.moved,2);
  assert.equal(result.attempted,2);
  assert.equal(result.error,'');
  assert.equal(result.warnings.length,2);
  assert.match(result.warnings[0],/ссылка обновлена/);
  assert.equal(f.rows[0].account,'room270@example.org');
  assert.equal(f.rows[0].state.ownerId,'270');
  assert.equal(f.rows[0].state.ownerEmail,'room270@example.org');
  assert.equal(f.rows[0].link,link(9000,100));
  assert.equal(f.rows[0].state.link,link(9000,100));
  assert.equal(f.calls.filter(x=>x.type==='partner').length,2);
  assert.equal(f.historyRows.length,3);
  assert.equal(f.historyRows[1][5],link(200,100));
  assert.equal(f.historyRows[1][6],link(9000,100));
  assert.equal(f.historyRows[1][9],'Готово');
});

test('changed event ID after API move blocks local ownership update',()=>{
  const f=fixture({brokenEvent:true});
  const plan=f.ctx.mtsTransferOwnerPlan_({scope:'selected'});
  const result=f.ctx.mtsTransferOwnerApply_(plan);
  assert.equal(result.moved,0);
  assert.equal(result.attempted,1);
  assert.match(result.error,/изменился eventId/);
  assert.equal(f.rows[0].account,personal);
  assert.equal(f.rows[0].state.ownerId,'1');
});

test('recovers previously transferred owner and changed link without another move',()=>{
  const f=fixture({count:1,brokenLink:true});
  f.ctx.mtsRoomsApi_('put','organization/events/200/move',{userId:'270'});
  const originalPutCount=f.calls.filter(x=>x.type==='api').length;
  const plan=f.ctx.mtsTransferRecoverPlan_('selected');
  assert.equal(plan.candidates.length,1);
  assert.equal(f.rows[0].state.ownerId,'1');
  const result=f.ctx.mtsTransferRecoverApply_(plan);
  assert.equal(result.recovered,1);
  assert.equal(result.warnings.length,1);
  assert.equal(f.rows[0].account,'room270@example.org');
  assert.equal(f.rows[0].state.ownerId,'270');
  assert.equal(f.rows[0].link,link(9000,100));
  assert.equal(f.historyRows[1][9],'Готово');
  assert.equal(f.calls.filter(x=>x.type==='partner').length,1);
  assert.equal(f.ctx.mtsTransferRecoverPlan_('selected').candidates.length,0);
  assert.equal(f.calls.filter(x=>x.type==='api').length,originalPutCount,
    'recovery must not call PUT /move');
});

test('API owner replaces a stale local owner before moving to an allowed room',()=>{
  const f=fixture({count:1,staleLocalOwner:true});
  const plan=f.ctx.mtsTransferOwnerPlan_({scope:'selected'});
  assert.equal(plan.candidates.length,1);
  assert.equal(plan.candidates[0].sourceEmail,personal);
  const result=f.ctx.mtsTransferOwnerApply_(plan);
  assert.equal(result.moved,1);
  assert.equal(f.rows[0].account,'room270@example.org');
  assert.equal(f.rows[0].state.ownerId,'270');
});

test('failure to update partner leaves new master URL and a history entry for repair',()=>{
  const f=fixture({count:1,brokenLink:true,partnerWriteFails:true});
  const plan=f.ctx.mtsTransferOwnerPlan_({scope:'selected'});
  const result=f.ctx.mtsTransferOwnerApply_(plan);
  assert.equal(result.moved,0);
  assert.match(result.error,/Нет прав записи в Excel/);
  assert.equal(f.rows[0].link,link(9000,100));
  assert.equal(f.rows[0].account,'room270@example.org');
  assert.equal(f.historyRows[1][9],'Требуется исправление');
  f.partnerWriter.fails=false;
  f.ctx.mtsTransferRetryLinkHistory();
  assert.equal(f.historyRows[1][9],'Готово',JSON.stringify(f.dialogs));
  assert.equal(f.calls.filter(x=>x.type==='api').length,1,
    'retry only delivers link and never repeats the MTS /move request');
});

test('recovery completes a partial Sheets write when state was saved but account was not',()=>{
  const f=fixture({count:1});
  f.ctx.mtsRoomsApi_('put','organization/events/200/move',{userId:'270'});
  f.rows[0].state.ownerId='270';
  const result=f.ctx.mtsTransferRecoverApply_(f.ctx.mtsTransferRecoverPlan_('selected'));
  assert.equal(result.recovered,1);
  assert.equal(f.rows[0].account,'room270@example.org');
});

test('recovery refuses mismatched meeting IDs and never issues an API move',()=>{
  const f=fixture({count:1,staleBinding:true});
  f.ctx.mtsRoomsApi_('put','organization/events/200/move',{userId:'270'});
  const before=f.calls.filter(x=>x.type==='api').length;
  assert.throws(()=>f.ctx.mtsTransferRecoverPlan_('selected'),/ID сохранённой встречи/);
  assert.equal(f.rows[0].account,personal);
  assert.equal(f.calls.filter(x=>x.type==='api').length,before);
});

test('unknown former owner or conflicting binding never triggers a move',()=>{
  for(const scenario of [{missingSource:true},{staleBinding:true},{multipleSessions:true}]){
    const f=fixture(scenario);
    assert.throws(()=>f.ctx.mtsTransferOwnerPlan_({scope:'selected'}));
    assert.equal(f.calls.some(x=>x.type==='api'),false);
  }
});
