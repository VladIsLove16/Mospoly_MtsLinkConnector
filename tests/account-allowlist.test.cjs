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
    getLastRow:()=>currentRows.length+1,getLastColumn:()=>5,getMaxColumns:()=>26,
    getRange:(row,col,n=1,m=1)=>({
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
      getProperty:key=>props.get(key)||null
    })},
    MTS_ROOMS:{firstRoom:270,lastRoom:350,standardLimit:10},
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
test('account selection is disabled without a checked row, irrespective of old script property',()=>{
  const f=fixture({rows:[['Комната 270','room270@example.org','1','Нет','0']]});
  assert.throws(()=>f.ctx.mtsRoomsSnapshot_(),/нет строк с «Использовать» = Да/);
});
test('unknown or ambiguous display names fail before any registry update',()=>{
  const ambiguous=[
    {id:1,email:'first@example.org',nickname:'Совпадающий аккаунт'},
    {id:2,email:'second@example.org',nickname:'Совпадающий аккаунт'}
  ];
  const f=fixture({rows:[['Совпадающий аккаунт','','','Да','']],members:ambiguous});
  assert.throws(()=>f.ctx.mtsAccountsRefresh_(),/неоднозначно/);
  assert.equal(f.updates.length,0);
  assert.deepEqual(f.rows(),[['Совпадающий аккаунт','','','Да','']]);
  const missing=fixture({rows:[['Не существует','','','Да','']]});
  assert.throws(()=>missing.ctx.mtsAccountsRefresh_(),/не найден по имени/);
});
test('stale account ID is rejected, never silently replaced',()=>{
  const f=fixture({rows:[['Тестовый организатор','special@example.org','999','Да','0']]});
  assert.throws(()=>f.ctx.mtsAccountsRefresh_(),/не совпадает с сохранённым ID/);
  assert.equal(f.updates.length,0);
});
test('duplicate owner aliases or missing verified ID cannot authorize creation',()=>{
  const f=fixture({rows:[
    ['Тестовый организатор','special@example.org','3','Да','1'],
    ['Тестовый организатор','','','Нет','']
  ]});
  assert.throws(()=>f.ctx.mtsRoomsSnapshot_(),/Повторяющееся имя/);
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
