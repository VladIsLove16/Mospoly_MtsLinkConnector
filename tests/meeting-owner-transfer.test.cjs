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

function fixture({count=2,personalCount=count,fullFirst=false,brokenLink=false,
  cosmeticLink=false,brokenEvent=false,
  staleBinding=false,missingSource=false,multipleSessions=false,
  otherDisabledCount=0,sourceFlag='Нет',unconfirmedSource=false,
  staleLocalOwner=false,partnerWriteFails=false,partnerWriteFailRow=0,
  apiFailureEvent=0,legacyHistory=false,badStateRow=0,selectedRows=null}={}){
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
  const calls=[],dialogs=[],audit=[];
  const partnerWriter={fails:partnerWriteFails};
  const historyRows=[];
  if(legacyHistory){
    historyRows.push(['Время','Строка','Партнёр','eventId','sessionId','Старая ссылка',
      'Новая ссылка','Старый владелец','Новый владелец','Статус','Комментарий']);
    historyRows.push(['прошлая дата',40,'Партнёр',999,999,link(999,999),
      link(9000,999),personal,'room270@example.org','Готово','']);
  }
  const history={
    getLastRow:()=>historyRows.length,
    getRange:(r,c,n=1,w=1)=>({
      setValues:v=>v.forEach((values,i)=>{
        const existing=historyRows[r+i-1]||[];
        values.forEach((value,j)=>{existing[c+j-1]=value;});
        historyRows[r+i-1]=existing;
      }),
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
        getState:()=>{if(r===badStateRow)throw Error('Повреждено примечание');return x.state;},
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
    mtsAuditWrite_:(...args)=>{audit.push(args);return true;},
    MTS_ROOMS:{standardLimit:10,firstRoom:270,lastRoom:350},
    mtsMeetingMaster_:()=>sheet,
    mtsRoomsHeaderMap_:()=>({'ссылка':[2],'аккаунт':[3]}),
    mtsBulkRows_:()=>selectedRows||Array.from({length:count},(_,i)=>i+2),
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
      if(eventId===apiFailureEvent)throw Error('API временно недоступен');
      for(const item of data)if(item.eventId===eventId){
        item.createdByUser={id:Number(payload.userId)};
        if(brokenLink)item.link=link(9000,item.id);
        if(cosmeticLink)item.link=link(item.eventId,item.id)+'?owner='+payload.userId;
        if(brokenEvent)item.eventId=9000;
      }
      return {};
    },
    mtsAccountsMembers_:members=>({
      byEmail:new Map(members.map(m=>[m.email,m])),
      byId:new Map(members.map(m=>[String(m.id),m]))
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
      if(partnerWriter.fails||row===partnerWriteFailRow)throw Error('Нет прав записи в Excel');
      return {updated:true};
    }
  });
  vm.runInContext(source,ctx);
  return {ctx,calls,rows,data,registry,dialogs,historyRows,partnerWriter,audit};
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
  assert.equal(f.historyRows.length,3,'every confirmed move is audited');
  assert.equal(f.historyRows[0][11],'Изменилась ли ссылка');
  assert.equal(f.historyRows[1][11],'Нет');
  assert.equal(f.historyRows[2][11],'Нет');
  assert.equal(f.historyRows[1][9],'Готово');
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

test('all selected meetings are attempted in one run, even beyond ten',()=>{
  const f=fixture({count:12});
  const plan=f.ctx.mtsTransferOwnerPlan_({scope:'selected'});
  assert.equal(plan.candidates.length,12);
  const result=f.ctx.mtsTransferOwnerApply_(plan);
  assert.equal(result.moved,12);
  assert.equal(result.attempted,12);
  assert.equal(result.remaining,0);
  assert.equal(f.calls.filter(x=>x.type==='api').length,12);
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
  assert.equal(f.historyRows[1][11],'Да');
});

test('URL-only query change is marked Да despite unchanged meeting identity',()=>{
  const f=fixture({count:1,cosmeticLink:true});
  const result=f.ctx.mtsTransferOwnerApply_(f.ctx.mtsTransferOwnerPlan_({scope:'selected'}));
  assert.equal(result.moved,1);
  assert.equal(result.errors.length,0);
  assert.equal(f.rows[0].state.eventId,'200');
  assert.equal(f.rows[0].state.sessionId,'100');
  assert.equal(f.rows[0].link,link(200,100)+'?owner=270');
  assert.equal(f.historyRows[1][11],'Да');
  assert.equal(f.historyRows[1][5],link(200,100));
  assert.equal(f.historyRows[1][6],link(200,100)+'?owner=270');
  assert.equal(f.calls.filter(x=>x.type==='partner').length,1);
});

test('changed event ID after API move blocks local ownership update',()=>{
  const f=fixture({brokenEvent:true});
  const plan=f.ctx.mtsTransferOwnerPlan_({scope:'selected'});
  const result=f.ctx.mtsTransferOwnerApply_(plan);
  assert.equal(result.moved,0);
  assert.equal(result.attempted,2);
  assert.match(result.error,/изменился eventId/);
  assert.equal(f.rows[0].account,personal);
  assert.equal(f.rows[0].state.ownerId,'1');
});

test('unusable selected rows are warned about without blocking safe rows',()=>{
  const f=fixture({count:3,staleBinding:true});
  const plan=f.ctx.mtsTransferOwnerPlan_({scope:'selected'});
  assert.equal(plan.issues.length,1);
  assert.match(plan.issues[0],/Строка 2/);
  assert.equal(plan.candidates.length,2);
  const result=f.ctx.mtsTransferOwnerApply_(plan);
  assert.equal(result.moved,2);
  assert.equal(result.attempted,2);
  assert.equal(f.rows[0].account,personal);
  assert.equal(f.rows[1].account,'room270@example.org');
  assert.equal(f.rows[2].account,'room270@example.org');
});

test('malformed metadata in one selected row does not block the other rows',()=>{
  const f=fixture({count:3,badStateRow:3});
  const plan=f.ctx.mtsTransferOwnerPlan_({scope:'selected'});
  assert.equal(plan.issues.length,1);
  assert.match(plan.issues[0],/Строка 3: ошибка проверки/);
  const result=f.ctx.mtsTransferOwnerApply_(plan);
  assert.equal(result.moved,2);
  assert.equal(result.attempted,2);
  assert.equal(f.rows[2].account,'room270@example.org');
});

test('API failure of one selected meeting does not stop the others',()=>{
  const f=fixture({count:3,apiFailureEvent:201});
  const result=f.ctx.mtsTransferOwnerApply_(f.ctx.mtsTransferOwnerPlan_({scope:'selected'}));
  assert.equal(result.attempted,3);
  assert.equal(result.moved,2);
  assert.equal(result.errors.length,1);
  assert.match(result.error,/Строка 3: API временно недоступен/);
  assert.equal(f.rows[2].account,'room270@example.org');
  assert.equal(f.calls.filter(x=>x.type==='api').length,3);
});

test('partner error is recorded and next selected meeting still moves',()=>{
  const f=fixture({count:3,brokenLink:true,partnerWriteFailRow:3});
  const result=f.ctx.mtsTransferOwnerApply_(f.ctx.mtsTransferOwnerPlan_({scope:'selected'}));
  assert.equal(result.attempted,3);
  assert.equal(result.moved,2);
  assert.equal(result.errors.length,1);
  assert.equal(f.rows[2].account,'room270@example.org');
  assert.equal(f.historyRows.length,4);
  assert.equal(f.historyRows[2][9],'Требуется исправление');
  assert.equal(f.historyRows[3][9],'Готово');
  assert.equal(f.historyRows[2][11],'Да');
});

test('existing eleven-column history gains the change indicator without losing rows',()=>{
  const f=fixture({count:1,legacyHistory:true});
  const result=f.ctx.mtsTransferOwnerApply_(f.ctx.mtsTransferOwnerPlan_({scope:'selected'}));
  assert.equal(result.moved,1);
  assert.equal(f.historyRows[0][11],'Изменилась ли ссылка');
  assert.equal(f.historyRows[1][11],'Да','old history contained only changed links');
  assert.equal(f.historyRows[2][11],'Нет');
  assert.equal(f.historyRows[1][9],'Готово');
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
  const plan=f.ctx.mtsTransferRecoverPlan_('selected');
  assert.equal(plan.candidates.length,0);
  assert.match(plan.issues[0],/ID сохранённой встречи/);
  assert.equal(f.rows[0].account,personal);
  assert.equal(f.calls.filter(x=>x.type==='api').length,before);
});

test('unknown former owner or conflicting binding never triggers a move',()=>{
  const absent=fixture({missingSource:true});
  assert.throws(()=>absent.ctx.mtsTransferOwnerPlan_({scope:'selected'}));
  assert.equal(absent.calls.some(x=>x.type==='api'),false);
  for(const scenario of [{staleBinding:true},{multipleSessions:true}]){
    const f=fixture(scenario);
    const plan=f.ctx.mtsTransferOwnerPlan_({scope:'selected'});
    assert.equal(plan.issues.length,1);
    assert.equal(plan.candidates.length,1);
    assert.equal(f.calls.some(x=>x.type==='api'),false);
  }
});

test('confirmed owner moves mirror status and link-change result into shared journal',()=>{
  const f=fixture({count:2,brokenLink:true});
  const result=f.ctx.mtsTransferOwnerApply_(f.ctx.mtsTransferOwnerPlan_({scope:'selected'}));
  assert.equal(result.moved,2);
  assert.equal(f.historyRows.length,3,'technical history retained');
  assert.equal(f.audit.length,2,'one row-level journal event per confirmed move');
  assert.deepEqual(f.audit.map(x=>x[2]),['перенос владельца','перенос владельца']);
  assert.deepEqual(f.audit.map(x=>x[3]),['готово','готово']);
  assert.ok(f.audit.every(x=>x[5]==='Перенос владельца'));
  assert.match(f.audit[0][4],/Строка 2.*ссылка изменилась: Да/);
  assert.equal(f.audit[0][8],'МТС История ссылок');
});
test('failed owner move gets explicit journal reason even when history entry was never created',()=>{
  const f=fixture({count:1,apiFailureEvent:200});
  const result=f.ctx.mtsTransferOwnerApply_(f.ctx.mtsTransferOwnerPlan_({scope:'selected'}));
  assert.equal(result.moved,0);
  assert.equal(f.historyRows.length,0,'failed API transfer is not a confirmed history entry');
  assert.equal(f.audit.length,1);
  assert.equal(f.audit[0][3],'ошибка');
  assert.match(f.audit[0][4],/API временно недоступен/);
});
test('partner link delivery failure remains repairable in history and has a single journal event',()=>{
  const f=fixture({count:1,brokenLink:true,partnerWriteFails:true});
  const result=f.ctx.mtsTransferOwnerApply_(f.ctx.mtsTransferOwnerPlan_({scope:'selected'}));
  assert.equal(result.moved,0);
  assert.equal(f.historyRows[1][9],'Требуется исправление');
  assert.equal(f.audit.length,1,'no duplicate logging from nested transfer layers');
  assert.equal(f.audit[0][3],'ошибка');
  assert.match(f.audit[0][4],/Нет прав записи в Excel/);
});


test('partner-link history retry supports selected master rows independently from all',()=>{
  const f=fixture({count:3,brokenLink:true,partnerWriteFails:true,
    selectedRows:[3]});
  const plan=f.ctx.mtsTransferOwnerPlan_({scope:'all'});
  const original=f.ctx.mtsTransferOwnerApply_(plan);
  assert.equal(original.attempted,3);
  assert.equal(f.historyRows.length,4);
  assert.ok(f.historyRows.slice(1).every(r=>r[9]==='Требуется исправление'));
  const before=f.calls.filter(x=>x.type==='api').length;
  f.partnerWriter.fails=false;
  const one=f.ctx.mtsTransferRetryLinkHistorySelected();
  assert.equal(one.scope,'selected');
  assert.equal(one.attempted,1);
  assert.equal(one.updated,1);
  assert.equal(f.historyRows[1][9],'Требуется исправление');
  assert.equal(f.historyRows[2][9],'Готово');
  assert.equal(f.historyRows[3][9],'Требуется исправление');
  assert.equal(f.calls.filter(x=>x.type==='api').length,before);
  const all=f.ctx.mtsTransferRetryLinkHistoryAll();
  assert.equal(all.scope,'all');
  assert.equal(all.attempted,2);
  assert.equal(all.updated,2);
  assert.ok(f.historyRows.slice(1).every(r=>r[9]==='Готово'));
  assert.equal(f.calls.filter(x=>x.type==='api').length,before,
    'neither retry may call MTS move again');
});

test('selected history retry rejects selection on a different sheet',()=>{
  const f=fixture({count:1,brokenLink:true,partnerWriteFails:true,
    selectedRows:[2]});
  f.ctx.mtsTransferOwnerApply_(f.ctx.mtsTransferOwnerPlan_({scope:'all'}));
  assert.equal(f.historyRows[1][9],'Требуется исправление');
  f.ctx.SpreadsheetApp.getActiveSheet=()=>({getSheetId:()=>99});
  f.partnerWriter.fails=false;
  assert.throws(()=>f.ctx.mtsTransferRetryLinkHistorySelected(),/основной лист/);
  assert.equal(f.historyRows[1][9],'Требуется исправление');
  assert.equal(f.calls.filter(x=>x.type==='partner').length,1);
});

test('manual transfer works without any disabled owner and only moves selected rows',()=>{
  const f=fixture({count:2,sourceFlag:'Да',selectedRows:[2]});
  const p=f.ctx.mtsTransferOwnerPlan_({scope:'selected',mode:'manual'});
  assert.equal(p.candidates.length,1);
  assert.equal(p.candidates[0].target.number,270);
  assert.equal(f.calls.filter(x=>x.type==='api').length,0);
  assert.equal(f.ctx.mtsTransferOwnerApply_(p).moved,1);
  assert.equal(f.rows[0].account,'room270@example.org');
  assert.equal(f.rows[1].account,personal);
  assert.equal(f.calls.filter(x=>x.type==='partner').length,0,'unchanged link never writes partner file');
  assert.equal(f.historyRows[1][11],'Нет');
});
test('manual transfer skips the current allowed account and chooses the next available one',()=>{
  const f=fixture({count:1,personalCount:0,sourceFlag:'Да'});
  const p=f.ctx.mtsTransferOwnerPlan_({scope:'selected',mode:'manual'});
  assert.equal(p.candidates[0].sourceId,'270');
  assert.equal(p.candidates[0].target.number,271);
  assert.equal(f.ctx.mtsTransferOwnerApply_(p).moved,1);
  assert.equal(f.rows[0].state.ownerId,'271');
});
test('manual transfer cannot operate on all rows or on unconfirmed owners',()=>{
  const f=fixture({count:1,missingSource:true,sourceFlag:'Да'});
  assert.throws(()=>f.ctx.mtsTransferOwnerPlan_({scope:'all',mode:'manual'}),/только для выделенных/);
  const p=f.ctx.mtsTransferOwnerPlan_({scope:'selected',mode:'manual'});
  assert.equal(p.candidates.length,0);
  assert.match(p.issues[0],/владелец не подтверждён/);
  assert.equal(f.calls.filter(x=>x.type==='api').length,0);
});
test('manual transfer skips same owner when no alternative has capacity',()=>{
  const f=fixture({count:1,personalCount:0,sourceFlag:'Да'});
  for(let i=0;i<10;i++)f.data.push({id:900+i,eventId:1900+i,
    link:link(1900+i,900+i),createdByUser:{id:271}});
  const p=f.ctx.mtsTransferOwnerPlan_({scope:'selected',mode:'manual'});
  assert.equal(p.candidates.length,0);
  assert.match(p.issues[0],/нет другого разрешённого аккаунта/);
});
test('manual transfer uses existing link-change handling only if API changes the URL',()=>{
  const f=fixture({count:1,sourceFlag:'Да',cosmeticLink:true});
  const p=f.ctx.mtsTransferOwnerPlan_({scope:'selected',mode:'manual'});
  assert.equal(f.ctx.mtsTransferOwnerApply_(p).moved,1);
  assert.equal(f.calls.filter(x=>x.type==='partner').length,1);
  assert.equal(f.historyRows[1][11],'Да');
});
test('manual confirmation is canceled when actual owner changes after preview',()=>{
  const f=fixture({count:1,sourceFlag:'Да'});
  const p=f.ctx.mtsTransferOwnerPlan_({scope:'selected',mode:'manual'});
  f.data[0].createdByUser={id:270};
  assert.throws(()=>f.ctx.mtsTransferOwnerApply_(p),/Список встреч изменился/);
  assert.equal(f.calls.filter(x=>x.type==='api').length,0);
});

test('recovery fixes stale owner regardless of account flags without a move or partner write',()=>{
  const f=fixture({count:1,sourceFlag:'Да'});
  f.data[0].createdByUser={id:2};
  const p=f.ctx.mtsTransferRecoverPlan_('selected');
  assert.equal(p.candidates.length,1);
  assert.equal(p.candidates[0].target.email,legacy);
  assert.equal(f.rows[0].state.ownerId,'1');
  const result=f.ctx.mtsTransferRecoverApply_(p);
  assert.equal(result.recovered,1);
  assert.equal(f.rows[0].state.ownerId,'2');
  assert.equal(f.rows[0].state.ownerEmail,legacy);
  assert.equal(f.rows[0].account,legacy);
  assert.equal(f.rows[0].link,link(200,100));
  assert.equal(f.rows[0].state.teacherEmails[0],'teacher@example.org');
  assert.equal(f.calls.filter(x=>x.type==='api'||x.type==='partner').length,0);
  assert.equal(f.historyRows[1][11],'Нет');
  assert.match(f.audit[0][4],/запрос переноса не отправлялся/);
  assert.equal(f.ctx.mtsTransferRecoverPlan_('selected').candidates.length,0);
});
test('recovery repairs only selected rows even when other rows also have stale metadata',()=>{
  const f=fixture({count:2,sourceFlag:'Да',selectedRows:[2]});
  f.data.forEach(x=>x.createdByUser={id:271});
  assert.equal(f.ctx.mtsTransferRecoverApply_(f.ctx.mtsTransferRecoverPlan_('selected')).recovered,1);
  assert.equal(f.rows[1].account,personal);
  assert.equal(f.ctx.mtsTransferRecoverApply_(f.ctx.mtsTransferRecoverPlan_('all')).recovered,1);
  assert.equal(f.rows[1].state.ownerId,'271');
  assert.equal(f.calls.filter(x=>x.type==='api'||x.type==='partner').length,0);
});
test('recovery isolates malformed notes and unverified actual owners',()=>{
  const f=fixture({count:3,sourceFlag:'Да',badStateRow:3});
  f.data[0].createdByUser={id:270};
  f.data[2].createdByUser={id:987};
  const p=f.ctx.mtsTransferRecoverPlan_('all');
  assert.equal(p.candidates.length,1);
  assert.equal(p.issues.length,2);
  assert.equal(f.ctx.mtsTransferRecoverApply_(p).recovered,1);
  assert.equal(f.rows[2].account,personal);
});
test('general recovery copies verified owner and API URL locally without move or partner write',()=>{
  const f=fixture({count:1,sourceFlag:'Да'});
  f.data[0].createdByUser={id:270};
  f.data[0].link=link(9000,100);
  const p=f.ctx.mtsTransferRecoverPlan_('selected');
  assert.equal(p.candidates.length,1);
  assert.equal(p.candidates[0].localOnly,true);
  assert.equal(f.rows[0].link,link(200,100));
  const result=f.ctx.mtsTransferRecoverApply_(p);
  assert.equal(result.recovered,1);
  assert.equal(f.rows[0].account,'room270@example.org');
  assert.equal(f.rows[0].state.ownerId,'270');
  assert.equal(f.rows[0].link,link(9000,100));
  assert.equal(f.rows[0].state.link,link(9000,100));
  assert.equal(f.historyRows[1][11],'Да');
  assert.equal(f.historyRows[1][9],'Готово');
  assert.equal(f.calls.filter(x=>x.type==='api'||x.type==='partner').length,0);
  assert.equal(f.ctx.mtsTransferRecoverPlan_('selected').candidates.length,0);
});
test('recovery refuses a new API link that points to a different session',()=>{
  const f=fixture({count:2,sourceFlag:'Да'});
  f.data[0].createdByUser={id:270};
  f.data[0].link=link(200,101);
  const p=f.ctx.mtsTransferRecoverPlan_('selected');
  assert.equal(p.candidates.length,0);
  assert.match(p.issues[0],/новая ссылка API не подтверждает/);
  assert.equal(f.calls.filter(x=>x.type==='api'||x.type==='partner').length,0);
});
test('recovery aborts if the verified owner changes after confirmation',()=>{
  const f=fixture({count:1,sourceFlag:'Да'});
  f.data[0].createdByUser={id:270};
  const p=f.ctx.mtsTransferRecoverPlan_('selected');
  f.data[0].createdByUser={id:271};
  assert.throws(()=>f.ctx.mtsTransferRecoverApply_(p),/Владельцы изменились/);
  assert.equal(f.rows[0].account,personal);
});
test('recovery processes the whole sheet in repeatable ten-row packages',()=>{
  const f=fixture({count:12,sourceFlag:'Да'});
  f.data.forEach(x=>x.createdByUser={id:270});
  const p=f.ctx.mtsTransferRecoverPlan_('all');
  assert.equal(p.candidates.length,10);
  assert.equal(p.remaining,2);
  assert.equal(f.ctx.mtsTransferRecoverApply_(p).recovered,10);
  assert.equal(f.ctx.mtsTransferRecoverApply_(f.ctx.mtsTransferRecoverPlan_('all')).recovered,2);
  assert.equal(f.ctx.mtsTransferRecoverPlan_('all').candidates.length,0);
});
