'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict');
const fs=require('node:fs'),vm=require('node:vm'),path=require('node:path'),crypto=require('node:crypto');
const source=fs.readFileSync(path.join(__dirname,'../src/RecordingOwners.js'),'utf8');
const histHeader=['Время','Строка','Партнёр','eventId','sessionId',
  'Старая ссылка','Новая ссылка','Старый владелец','Новый владелец','Статус'];
function move(owner='old@example.org',session='1001',event='5001',status='Готово'){
  return ['2026-11-01',2,'',event,session,'old','new',owner,'new@example.org',status];
}
function fixture({history=[move()],members=[{id:202,email:'old@example.org'},
  {id:101,email:'new@example.org'}],oldRecords=null,owners=null,apiFailure=false}={}){
  const rows=[histHeader,...history],state=new Map(),added=[],apiCalls=[],
    triggers=[],logs=[],alerts=[],audits=[],books=[];
  const archive=oldRecords||new Map([['202',[
    {id:2301,eventSession:{id:1001},createAt:'2026-10-23T10:00:00Z',name:'Запись 23-го'},
    {id:2302,eventSession:{id:9999},createAt:'2026-10-23T10:00:00Z',name:'Чужая встреча'}
  ]]]);
  const current=owners||new Map([['1001',{
    sessionId:'1001',eventId:'5001',ownerId:'101',account:'new@example.org',
    title:'Постоянная встреча',link:'https://mts-link.ru/example'
  }]]);
  state.set('MTS_RECORDS_FROM','2026-09-01');
  const histSheet={getLastRow:()=>rows.length,
    getDataRange:()=>({getDisplayValues:()=>rows})};
  const book={getSheetByName:name=>name==='МТС История ссылок'?histSheet:null};
  const ui={ButtonSet:{YES_NO:'YES_NO',OK:'OK'},Button:{YES:'YES',NO:'NO'},
    response:'YES',alert:(...args)=>{alerts.push(args);return ui.response;}};
  const sandbox={
    SpreadsheetApp:{getActiveSpreadsheet:()=>book,getUi:()=>ui},
    mtsAutoIndex_:()=>current,
    mtsRoomsListAll_:route=>{apiCalls.push(['members',route]);assert.equal(route,'organization/members');return members;},
    mtsRecAllRecords_:(from,ownerId)=>{
      apiCalls.push(['records',from,ownerId]);
      assert.match(String(ownerId),/^\d+$/,'historical searches must be owner-scoped');
      if(apiFailure&&ownerId==='202')throw Error('API 403 access restricted');
      return archive.get(String(ownerId))||[];
    },
    mtsRecSheet_:()=>({}),mtsRecExistingIds_:()=>new Set(added.map(x=>x['ID записи'])),
    mtsRecAppend_:(_sheet,value)=>{added.push(value);},
    mtsRecSourceFields_:()=>({'Длительность записи, с':1000}),
    Logger:{log:x=>logs.push(x)},
    Utilities:{
      DigestAlgorithm:{SHA_256:'SHA_256'},
      computeDigest:(_alg,txt)=>[...crypto.createHash('sha256').update(txt).digest()],
      base64EncodeWebSafe:bytes=>Buffer.from(bytes).toString('base64url'),
      getUuid:()=>String(Math.random()),
      formatDate:()=> '2025-11-10'
    },
    PropertiesService:{getScriptProperties:()=>({
      getProperty:key=>state.get(key)||'',
      setProperty:(key,value)=>state.set(key,String(value)),
      deleteProperty:key=>state.delete(key)
    })},
    LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock:()=>{}})},
    ScriptApp:{
      getProjectTriggers:()=>triggers.slice(),
      deleteTrigger:t=>{const i=triggers.indexOf(t);if(i>=0)triggers.splice(i,1);},
      newTrigger:handler=>({
        timeBased(){return this;},
        after(n){assert.equal(n,60000);return this;},
        create(){triggers.push({getHandlerFunction:()=>handler});return this;}
      })
    },
    mtsAuditWrite_:(...args)=>{audits.push(args);return true;}
  };
  const ctx=vm.createContext(sandbox);
  vm.runInContext(source,ctx,{filename:'RecordingOwners.js'});
  return {ctx,state,added,apiCalls,alerts,audits,triggers,ui,rows,current,
    key:'MTS_RECORD_HISTORY_RECOVERY_V1'};
}
test('one-off command looks up only former owner and exact session; not current owner or other meetings',()=>{
  const f=fixture();
  f.state.set('MTS_AUTO_ENABLED','true'); // unrelated to this manual operation
  const result=f.ctx.mtsRecHistoricalFromMenu();
  assert.equal(result.complete,true);
  assert.equal(result.totals.added,1);
  assert.equal(result.totals.remote,2);
  assert.equal(result.totals.matched,1);
  assert.deepEqual(f.added.map(x=>x['ID записи']),['2301']);
  assert.equal(f.added[0]['Аккаунт'],'old@example.org');
  assert.equal(f.added[0]['Дата записи'],'2026-10-23T10:00:00Z');
  assert.deepEqual(f.apiCalls.filter(x=>x[0]==='records').map(x=>x[2]),['202']);
  assert.equal(f.triggers.length,0);
  assert.equal(f.state.has(f.key),false);
  assert.equal(f.state.get('MTS_AUTO_ENABLED'),'true','automatic settings must be unchanged');
  assert.ok(f.audits.some(x=>x[5]==='Поиск архивных записей'));
  const again=f.ctx.mtsRecHistoricalFromMenu();
  assert.equal(again.totals.added,0);
  assert.equal(f.added.length,1,'rerun must not duplicate old records');
});
test('unfinished transfers, mismatched sessions and events never authorize old-owner access',()=>{
  const f=fixture({history:[
    move('old@example.org','1001','5001','Ошибка'),
    move('old@example.org','1001','9999'),
    move('old@example.org','9999','5001')
  ]});
  const result=f.ctx.mtsRecHistoricalFromMenu();
  assert.equal(result.error,true);
  assert.equal(f.apiCalls.filter(x=>x[0]==='records').length,0);
});
test('history email must be independently resolved in organization members',()=>{
  const f=fixture({members:[{id:101,email:'new@example.org'}]});
  const plan=f.ctx.mtsRecHistoricalPlan_();
  assert.equal(plan.groups.length,0);
  assert.deepEqual(Array.from(plan.unavailable),['old@example.org']);
  const result=f.ctx.mtsRecHistoricalFromMenu();
  assert.equal(result.skipped,true);
  assert.equal(f.apiCalls.filter(x=>x[0]==='records').length,0);
  assert.match(f.alerts.at(-1).join(' '),/old@example.org/);
});
test('a current account owner is never scanned by the one-time historical command',()=>{
  const f=fixture({members:[{id:101,email:'old@example.org'}]});
  assert.equal(f.ctx.mtsRecHistoricalPlan_().groups.length,0);
  assert.equal(f.ctx.mtsRecHistoricalFromMenu().skipped,true);
  assert.equal(f.apiCalls.filter(x=>x[0]==='records').length,0);
});
test('two old owner accounts and repeated transfers scan both accounts only once',()=>{
  const f=fixture({history:[
    move(),move(),move('older@example.org')
  ],members:[{id:202,email:'old@example.org'},{id:303,email:'older@example.org'}],
    oldRecords:new Map([
      ['202',[{id:2301,eventSession:{id:1001}}]],
      ['303',[{id:2301,eventSession:{id:1001}},{id:2303,eventSession:{id:1001}}]]
    ])});
  const result=f.ctx.mtsRecHistoricalFromMenu();
  assert.equal(result.complete,true);
  assert.equal(result.totals.ownersChecked,2);
  assert.equal(result.totals.added,2);
  assert.equal(result.totals.existing,1);
  assert.deepEqual(f.apiCalls.filter(x=>x[0]==='records').map(x=>x[2]),['202','303']);
});
test('a time budget stops between records and dedicated continuation completes all history',()=>{
  const files=Array.from({length:17},(_,i)=>({id:2301+i,eventSession:{id:1001}}));
  const f=fixture({oldRecords:new Map([['202',files]])});
  let now=0;
  f.ctx.mockClock=()=>{now+=17000;return now;};
  vm.runInContext('Date.now=mockClock',f.ctx);
  let first=f.ctx.mtsRecHistoricalFromMenu();
  assert.equal(first.complete,false);
  assert.ok(first.totals.added>0&&first.totals.added<17);
  assert.equal(f.triggers.length,1);
  let iterations=0;
  while(!first.complete&&iterations++<20)first=f.ctx.mtsRecHistoricalContinue();
  assert.equal(first.complete,true);
  assert.equal(first.totals.added,17);
  assert.equal(f.added.length,17);
  assert.equal(f.triggers.length,0);
  assert.equal(f.state.has(f.key),false);
});
test('API failure retains owner checkpoint and creates no retry loop',()=>{
  const f=fixture({apiFailure:true});
  const result=f.ctx.mtsRecHistoricalFromMenu();
  assert.equal(result.error,true);
  assert.equal(f.state.has(f.key),true);
  assert.equal(f.triggers.length,0);
  assert.equal(f.added.length,0);
});
test('manual cancellation leaves data and cursor untouched',()=>{
  const f=fixture();f.ui.response='NO';
  assert.equal(f.ctx.mtsRecHistoricalFromMenu(),undefined);
  assert.equal(f.added.length,0);
  assert.equal(f.state.has(f.key),false);
  assert.equal(f.apiCalls.filter(x=>x[0]==='records').length,0);
});
test('custom history date is used as API from; no automatic eight-day window',()=>{
  const f=fixture();
  f.state.set('MTS_RECORDS_FROM','2026-01-01');
  f.ctx.mtsRecHistoricalFromMenu();
  assert.equal(f.apiCalls.find(x=>x[0]==='records')[1],'2026-01-01 00:00:00');
});
test('scheduled discovery never invokes historical recovery or reads its cursor',()=>{
  const ordinary=fs.readFileSync(path.join(__dirname,'../src/RecordingAutomation.js'),'utf8');
  const schedule=fs.readFileSync(path.join(__dirname,'../src/RecordingSchedule.js'),'utf8');
  assert.doesNotMatch(ordinary,/mtsRecHistorical|mtsRecDiscoverySources_/);
  assert.doesNotMatch(schedule,/mtsRecHistorical|mtsRecDiscoverySources_/);
  assert.doesNotMatch(
    fs.readFileSync(path.join(__dirname,'../src/BulkOperations.js'),'utf8'),
    /mtsRecHistorical|mtsRecDiscoverySources_/);
});
