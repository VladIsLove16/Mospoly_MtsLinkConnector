'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const vm=require('node:vm');
const path=require('node:path');
const sources=['Accounts.js','Meetings.js'].map(name=>
  fs.readFileSync(path.resolve(__dirname,'../src/'+name),'utf8')).join('\n');

function fixture({rows=[['Тестовый организатор','','','Да','']],members,meetings,
  master='МТС Тест'}={}){
  let currentRows=rows.map(r=>r.slice());
  const props=new Map([['MTS_MASTER_SHEET',master]]);
  const headings=['Имя в МТС Линк','Email','ID аккаунта','Использовать','Постоянных встреч'];
  const updates=[];
  const roster=members||[
    {id:1,email:'room270@example.org',nickname:'Комната 270'},
    {id:2,email:'room271@example.org',nickname:'Комната 271'},
    {id:3,email:'special@example.org',nickname:'Тестовый организатор'}
  ];
  const sessions=meetings||[{createdByUser:{id:3}},{createdByUser:{id:2}}];
  const sheet={
    getLastRow:()=>currentRows.length+1,getLastColumn:()=>5,getMaxColumns:()=>26,getMaxRows:()=>1000,
    getRange:(row,col,n=1,m=1)=>({
      getDisplayValue:()=>String((row===1?headings:currentRows[row-2]||[])[col-1]??''),
      setValue:value=>{currentRows[row-2][col-1]=String(value);},
      getDisplayValues:()=>Array.from({length:n},(_,i)=>{
        const values=row+i===1?headings:currentRows[row+i-2]||['','','','',''];
        return Array.from({length:m},(_,j)=>String(values[col+j-1]??''));
      }),
      setNumberFormat:()=>{},
      setValues:matrix=>{
        updates.push({row,col,values:matrix});
        matrix.forEach((line,i)=>{
          const idx=row+i-2;
          if(idx<0)throw Error('Cannot rewrite headers');
          if(!currentRows[idx])currentRows[idx]=['','','','',''];
          line.forEach((v,j)=>{currentRows[idx][col+j-1]=String(v);});
        });
        return {setFontWeight:()=>{}};
      }
    })
  };
  const calls=[];
  const ctx=vm.createContext({
    SpreadsheetApp:{getActiveSpreadsheet:()=>({
      getSheetByName:name=>name==='МТС Аккаунты'?sheet:null
    })},
    LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock:()=>{}})},
    PropertiesService:{getScriptProperties:()=>({
      getProperty:key=>props.get(key)||null,setProperty:(k,v)=>props.set(k,v)
    })},
    MTS_ROOMS:{standardLimit:10},
    mtsRoomsNormalize_:v=>String(v||'').toLowerCase().replace(/ё/g,'е')
      .replace(/\s+/g,' ').trim(),
    mtsRoomsListAll_:route=>{
      calls.push(route);
      return route==='organization/members'?roster:sessions;
    }
  });
  vm.runInContext(sources,ctx);
  return {ctx,rows:()=>currentRows,calls,updates};
}

test('user enters MTS Link display name; refresh resolves email and ID automatically',()=>{
  const f=fixture();
  const result=f.ctx.mtsAccountsRefresh_();
  assert.equal(result.updated,1);
  assert.deepEqual(f.rows()[0],['Тестовый организатор','special@example.org','3','Да','1']);
  assert.equal(f.rows().length,1); // refresh does not add unrelated accounts
  const snapshot=f.ctx.mtsRoomsSnapshot_();
  assert.equal(snapshot.rooms.length,1);
  assert.equal(snapshot.rooms[0].email,'special@example.org');
  assert.equal(f.ctx.mtsRoomsChooseOwner_(snapshot,{row:2,account:'Тестовый организатор'},null).id,'3');
  assert.throws(()=>f.ctx.mtsRoomsChooseOwner_(snapshot,{row:3,account:'Комната 270'},null),
    /не найден .*среди разрешённых/);
  assert.equal(f.ctx.mtsAccountsRefresh_().updated,1);
  assert.equal(f.rows()[0][3],'Да');
});
test('email-only account is resolved and the display name is filled by refresh',()=>{
  const f=fixture({rows:[['','room270@example.org','','Да','']]});
  assert.equal(f.ctx.mtsAccountsRefresh_().updated,1);
  assert.deepEqual(f.rows()[0],['Комната 270','room270@example.org','1','Да','0']);
  assert.equal(f.ctx.mtsRoomsSnapshot_().rooms[0].id,'1');
});
test('same or missing display names do not prevent distinct email accounts',()=>{
  const members=[
    {id:7,email:'first@example.org',nickname:'Совпадающее имя'},
    {id:8,email:'second@example.org',nickname:'Совпадающее имя'},
    {id:9,email:'third@example.org',nickname:''}
  ];
  const f=fixture({members,rows:[
    ['Совпадающее имя','first@example.org','','Да',''],
    ['Совпадающее имя','second@example.org','','Да',''],
    ['','third@example.org','','Нет','']
  ],meetings:[]});
  assert.equal(f.ctx.mtsAccountsRefresh_().updated,3);
  assert.deepEqual(f.rows().map(r=>r[2]),['7','8','9']);
  assert.deepEqual(f.rows().map(r=>r[0]),
    ['Совпадающее имя','Совпадающее имя','third@example.org']);
  assert.equal(f.ctx.mtsRoomsSnapshot_().rooms.length,2);
});
test('empty rows and stray flags without email/name are skipped safely',()=>{
  const f=fixture({rows:[
    ['','','','',''],
    ['','room270@example.org','','Да',''],
    ['','','','Нет','0'],
    ['','','','','']
  ],meetings:[]});
  assert.equal(f.ctx.mtsAccountsRefresh_().updated,1);
  assert.equal(f.ctx.mtsRoomsSnapshot_().rooms.length,1);
  assert.equal(f.rows()[0][0],'');
  assert.equal(f.rows()[2][3],'Нет');
});
test('account selection is disabled without a checked row, irrespective of old script property',()=>{
  const f=fixture({rows:[['Комната 270','room270@example.org','1','Нет','0']]});
  assert.throws(()=>f.ctx.mtsRoomsSnapshot_(),/нет строк с «Использовать» = Да/);
});
test('unknown or ambiguous name-only rows are reported but valid email rows update',()=>{
  const ambiguous=[
    {id:1,email:'first@example.org',nickname:'Совпадающий аккаунт'},
    {id:2,email:'second@example.org',nickname:'Совпадающий аккаунт'},
    {id:3,email:'third@example.org',nickname:'Уникальный аккаунт'}
  ];
  const f=fixture({rows:[
    ['Совпадающий аккаунт','','','Да',''],
    ['Не существует','','','Да',''],
    ['','third@example.org','','Да','']
  ],members:ambiguous,meetings:[]});
  const result=f.ctx.mtsAccountsRefresh_();
  assert.equal(result.updated,1);
  assert.equal(result.eligible,1);
  assert.equal(result.warnings.length,2);
  assert.match(result.warnings[0],/неоднозначно/);
  assert.match(result.warnings[1],/не найден по имени/);
  assert.deepEqual(f.rows()[0],['Совпадающий аккаунт','','','Да','']);
  assert.deepEqual(f.rows()[1],['Не существует','','','Да','']);
  assert.deepEqual(f.rows()[2],['Уникальный аккаунт','third@example.org','3','Да','0']);
  // An ambiguous, unverified owner still cannot create a meeting.
  assert.throws(()=>f.ctx.mtsRoomsSnapshot_(),/неоднозначно/);
});
test('stale account ID is rejected, never silently replaced',()=>{
  const f=fixture({rows:[['Тестовый организатор','special@example.org','999','Да','0']]});
  assert.throws(()=>f.ctx.mtsAccountsRefresh_(),/не совпадает с сохранённым ID/);
  assert.equal(f.updates.length,0);
});
test('duplicate email or missing verified ID cannot authorize creation',()=>{
  const f=fixture({rows:[
    ['Тестовый организатор','special@example.org','3','Да','1'],
    ['Другое имя','special@example.org','','Нет','']
  ]});
  assert.throws(()=>f.ctx.mtsRoomsSnapshot_(),/Повторяющийся email/);
  const noId=fixture({rows:[['Тестовый организатор','','','Да','']]});
  assert.throws(()=>noId.ctx.mtsRoomsSnapshot_(),/не подтверждён/);
});
test('add-only function skips full and already registered rooms, then appends next available',()=>{
  const f=fixture({rows:[['Комната 270','room270@example.org','1','Нет','0']],
    meetings:Array.from({length:10},()=>({createdByUser:{id:1}}))});
  const members=f.ctx.mtsRoomsListAll_('organization/members');
  const counts=f.ctx.mtsAccountsCount_(f.ctx.mtsRoomsListAll_('eventsessions/endless'));
  const first=f.ctx.mtsAccountsAppendFirstFree_(members,counts);
  assert.equal(first.number,271);
  assert.deepEqual(f.rows()[1],['Комната 271','room271@example.org','2','Да','0']);
  assert.equal(f.ctx.mtsAccountsAppendFirstFree_(members,counts),null);
});
test('production may auto-add first free room only when current authorized accounts have no capacity',()=>{
  const full=Array.from({length:10},()=>({createdByUser:{id:3}}));
  const f=fixture({rows:[['Тестовый организатор','special@example.org','3','Да','10']],
    meetings:full,master:'Дисциплины'});
  const snapshot=f.ctx.mtsRoomsSnapshot_({allowNew:true});
  const next=f.ctx.mtsRoomsChooseOwner_(snapshot,{row:2,account:''},null);
  assert.equal(next.number,270);
  assert.equal(f.rows().length,2);
  assert.equal(f.rows()[1][3],'Да');
  assert.equal(snapshot.rooms.length,2);
  const test=fixture({rows:[['Тестовый организатор','special@example.org','3','Да','10']],
    meetings:full,master:'МТС Тест'});
  const protectedSnapshot=test.ctx.mtsRoomsSnapshot_({allowNew:true});
  assert.throws(()=>test.ctx.mtsRoomsChooseOwner_(protectedSnapshot,
    {row:2,account:''},null),/нет свободного разрешённого аккаунта/);
  assert.equal(test.rows().length,1);
});

test('creating a confirmed meeting updates only its owner usage in MTS Accounts',()=>{
  const f=fixture({
    rows:[['Комната 270','room270@example.org','1','Да','0'],
          ['Комната 271','room271@example.org','2','Нет','1']],
    meetings:[{createdByUser:{id:1}},{createdByUser:{id:1}},
      {createdByUser:{id:2}}]
  });
  const ok=f.ctx.mtsAccountsRefreshCreatedOwner_({id:'1',email:'room270@example.org'});
  assert.equal(ok,true);
  assert.equal(f.rows()[0][4],'2');
  assert.equal(f.rows()[0][3],'Да');
  assert.equal(f.rows()[1][4],'1');
  assert.equal(f.rows()[1][3],'Нет');
  assert.equal(f.ctx.mtsAccountsRefreshCreatedOwner_({id:'1',email:'room270@example.org'}),true);
  assert.equal(f.rows()[0][4],'2','idempotent authoritative count');
});
test('count refresh never assigns an unverified account and corrects an inflated old usage',()=>{
  const f=fixture({rows:[['Комната 270','room270@example.org','1','Да','5']],
    meetings:[{createdByUser:{id:1}}]});
  assert.throws(()=>f.ctx.mtsAccountsRefreshCreatedOwner_({id:'1',email:'different@example.org'}),
    /не найденному однозначно/);
  assert.equal(f.rows()[0][4],'5');
  f.ctx.mtsAccountsRefreshCreatedOwner_({id:'1',email:'room270@example.org'});
  assert.equal(f.rows()[0][4],'1','authoritative count replaces an inflated old number');
});

test('numbered room search begins at 1, includes short and long numbers, excludes zero and unsafe numbers',()=>{
  const f=fixture({rows:[],members:[],meetings:[]});
  const members=[351,1,1000,0,9,270].map(n=>({id:n+100,email:'r'+n+'@example.org',nickname:'Комната '+n}));
  members.push({id:999,email:'unsafe@example.org',nickname:'Комната 99999999999999999999'});
  assert.deepEqual(Array.from(f.ctx.mtsRoomsFindMembers_(members),x=>x.number),[1,9,270,351,1000]);
});
test('bulk candidates skip existing disabled and full rooms; append once in numeric order without changing flags',()=>{
  const members=[351,2,1001,1,270].map(n=>({id:n,email:'r'+n+'@example.org',nickname:'Комната '+n}));
  const f=fixture({rows:[['Комната 2','r2@example.org','2','Нет','0']],members,meetings:[]});
  const counts=new Map([['270',10]]);
  const p=f.ctx.mtsAccountsFreeCandidates_(members,counts);
  assert.deepEqual(Array.from(p.candidates,x=>x.number),[1,351,1001]);
  const a=f.ctx.mtsAccountsAppendCandidates_(p.sh,p.candidates);
  assert.equal(a.length,3);assert.equal(f.updates.length,1);
  assert.deepEqual(f.rows().map(r=>r[3]),['Нет','Да','Да','Да']);
  assert.deepEqual(f.rows().map(r=>r[2]),['2','1','351','1001']);
  assert.equal(f.ctx.mtsAccountsFreeCandidates_(members,counts).candidates.length,0);
});
test('bulk add limits and explicit all validate input',()=>{
  const f=fixture();
  assert.equal(f.ctx.mtsAccountsBulkCount_('3'),3);
  assert.equal(f.ctx.mtsAccountsBulkCount_(' все '),Infinity);
  for(const n of ['0','-1','1.5','2e2','999999999999999999999',''])
    assert.throws(()=>f.ctx.mtsAccountsBulkCount_(n),/положительное/);
});
test('unrefreshed small room name reserves its account',()=>{
  const members=[{id:1,email:'r1@example.org',nickname:'Комната 001'},{id:2,email:'r2@example.org',nickname:'Комната 2'}];
  const f=fixture({rows:[['Комната 1','','','Нет','']],members,meetings:[]});
  assert.equal(f.ctx.mtsAccountsAppendFirstFree_(members,new Map()).number,2);
});

test('unrelated duplicate numbered rooms do not block verified owner, even when automatically selecting',()=>{
 const members=[
  {id:1,email:'one@example.org',nickname:'Комната 1'},
  {id:2,email:'two@example.org',name:'Комната',secondName:'01'},
  {id:3,email:'three@example.org',nickname:'Комната 3'}
 ];
 const f=fixture({members,rows:[['Комната 3','three@example.org','3','Да','9']],meetings:[{id:100,createdByUser:{id:3}}]});
 const snapshot=f.ctx.mtsRoomsSnapshot_();
 assert.equal(f.ctx.mtsRoomsChooseOwner_(snapshot,{row:101,account:''},null).id,'3');
 assert.equal(f.ctx.mtsAccountsRefresh_().countChanged,1);
 assert.equal(f.rows()[0][4],'1');
 const finding=f.ctx.mtsAccountsNameConflicts_();
 assert.equal(finding.total,1);
 assert.match(finding.items[0].detail,/one@example.org \(ID 1\)/);
 assert.match(finding.items[0].detail,/two@example.org \(ID 2\)/);
 assert.equal(f.ctx.mtsAccountsFreeCandidates_(members,new Map()).candidates.length,0);
});
test('both same-number accounts can be authorized explicitly by email, but not by ambiguous name',()=>{
 const members=[{id:1,email:'one@example.org',nickname:'Комната 1'},{id:2,email:'two@example.org',nickname:'Комната 01'}];
 const f=fixture({members,rows:[['Комната 1','one@example.org','','Да',''],['Комната 01','two@example.org','','Да','']],meetings:[]});
 assert.equal(f.ctx.mtsAccountsRefresh_().updated,2);
 const snapshot=f.ctx.mtsRoomsSnapshot_();
 assert.equal(f.ctx.mtsRoomsChooseOwner_(snapshot,{row:2,account:'two@example.org'},null).id,'2');
 assert.throws(()=>f.ctx.mtsRoomsChooseOwner_(snapshot,{row:2,account:'Комната 1'},null),/one@example.org.*two@example.org/);
 assert.throws(()=>f.ctx.mtsAccountsResolve_('Комната 1',members),/неоднозначно.*one@example.org.*two@example.org/);
});
test('manual refresh rewrites counts up and down, includes disabled accounts, and deduplicates exact session IDs',()=>{
 const f=fixture({rows:[['Комната 270','room270@example.org','1','Да','8'],['Комната 271','room271@example.org','2','Нет','0']],
 meetings:[{id:100,createdByUser:{id:1}},{id:100,createdByUser:{id:1}},{id:101,createdByUser:{id:2}},{id:102,createdByUser:{id:2}}]});
 const r=f.ctx.mtsAccountsRefresh_();
 assert.equal(r.countChanged,2);assert.equal(r.totalMeetings,3);
 assert.deepEqual(f.rows().map(x=>[x[3],x[4]]),[['Да','1'],['Нет','2']]);
 assert.equal(f.ctx.mtsAccountsRefresh_().countChanged,0);
 assert.throws(()=>f.ctx.mtsAccountsCount_([{id:100,createdByUser:{id:1}},{id:100,createdByUser:{id:2}}]),/разных владельцев/);
});
test('confirmed creation reuses the owner verification snapshot and corrects old count without extra API calls',()=>{
 const f=fixture({rows:[['Комната 270','room270@example.org','1','Да','15']],
 meetings:[{id:100,createdByUser:{id:1}},{id:101,createdByUser:{id:1}}]});
 const snapshot=f.ctx.mtsRoomsVerifyOwner_('101','1');
 const n=f.calls.length;
 assert.equal(f.ctx.mtsAccountsRefreshCreatedOwner_({id:'1',email:'room270@example.org'},snapshot),true);
 assert.equal(f.calls.length,n);
 assert.equal(f.rows()[0][4],'2');
});
