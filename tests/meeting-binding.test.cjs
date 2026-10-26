'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const vm=require('node:vm');
const path=require('node:path');

const bulkSource=fs.readFileSync(path.resolve(__dirname,'../src/BulkOperations.js'),'utf8');

function basicContext(extra={}) {
  const ctx=vm.createContext({...extra});
  vm.runInContext(bulkSource,ctx,{filename:'src/BulkOperations.js'});
  return ctx;
}
function meeting(id,eventId,link,owner=270) {
  return {id,eventId,link,createdByUser:{id:owner}};
}

test('parses both legacy webinar.ru and modern mts-link.ru session URLs',()=>{
  const c=basicContext();
  for(const link of [
    'https://events.webinar.ru/room270/12345/session/67890',
    'https://my.mts-link.ru/j/room270/12345/session/67890?utm_source=foo',
    'https://my.mts-link.ru/j/room270/12345/session/67890/'
  ]) {
    const ids=c.mtsBulkLinkIds_(link);
    assert.equal(ids.eventId,'12345');
    assert.equal(ids.sessionId,'67890');
  }
  assert.equal(c.mtsBulkLinkIds_('https://my.mts-link.ru/j/room270'),null);
  assert.equal(c.mtsBulkLinkIds_('https://example.org/12345/session/not-numeric'),null);
});

test('matches two different hosts and aliases by verified sessionId and eventId',()=>{
  const c=basicContext();
  const meetings=[meeting(67890,12345,'https://my.mts-link.ru/j/different-alias/12345/session/67890')];
  const index=c.mtsBulkMeetingIndex_(meetings);
  const result=c.mtsBulkMatchMeeting_('https://events.webinar.ru/room270/12345/session/67890',index);
  assert.equal(result.meeting.id,67890);
  assert.equal(result.reason,'');
});

test('URL landing-page number may differ from authoritative API eventId',()=>{
  const c=basicContext();
  const index=c.mtsBulkMeetingIndex_([
    meeting(67890,12345,'https://my.mts-link.ru/j/room270/12345/session/67890')
  ]);
  const result=c.mtsBulkMatchMeeting_('https://events.webinar.ru/room270/99999/session/67890',index);
  assert.equal(result.meeting.id,67890);
  assert.equal(result.meeting.eventId,12345);
});

test('links without IDs only match an exact canonical API URL',()=>{
  const c=basicContext();
  const index=c.mtsBulkMeetingIndex_([meeting(11,20,'https://my.mts-link.ru/j/special-link')]);
  assert.equal(c.mtsBulkMatchMeeting_('https://my.mts-link.ru/j/special-link/?key=foo',index).meeting.id,11);
  assert.equal(c.mtsBulkMatchMeeting_('https://my.mts-link.ru/j/other-link',index).meeting,null);
});

function runBind({
  count=1, account='room270@university.edu', memberEmail=account, membersError=false,
  oldState=null, linkForRow=null, allowed=null
}={}) {
  const rows=new Map(), calls=[], reports=[], errors=[];
  for(let i=0;i<count;i++) {
    const id=60000+i, eventId=50000+i;
    const link=linkForRow ? linkForRow(i) :
      'https://events.webinar.ru/room270/'+eventId+'/session/'+id;
    rows.set(i+2,{link, note:oldState && i===0?JSON.stringify(oldState):''});
  }
  const meetings=Array.from({length:count},(_,i)=>
    meeting(60000+i,50000+i,
      'https://my.mts-link.ru/j/some-other-alias/'+(50000+i)+'/session/'+(60000+i))
  );
  const sh={
    getName:()=> 'Дисциплины',
    getRange:(row,col)=>{
      assert.equal(col,2);
      const cell=rows.get(row);
      return {getDisplayValue:()=>cell.link,getNote:()=>cell.note,setNote:v=>{cell.note=v;}};
    }
  };
  const ui={
    ButtonSet:{YES_NO:'YES_NO',OK:'OK'},Button:{YES:'YES'},
    alert:(title,message)=>{reports.push({title,message});return title==='Привязка ручных ссылок'?'YES':null;}
  };
  const ctx=basicContext({
    SpreadsheetApp:{
      getActiveSheet:()=>sh,
      getActiveRangeList:()=>({getRanges:()=>[{getRow:()=>2,getLastRow:()=>count+1}]}),
      getUi:()=>ui
    },
    MTS_REC:{sheetName:'МТС Записи'},
    MTS_BULK:null,
    LockService:{getDocumentLock:()=>({tryLock:()=>true,releaseLock:()=>{}})},
    mtsRoomsHeaderMap_:()=>({'дисциплина':[1],'ссылка':[2]}),
    mtsRoomsRow_:(_sh,row)=>({
      title:'Дисциплина '+row,account,
      link:rows.get(row).link
    }),
    mtsRoomsReadState_:cell=>cell.getNote()?JSON.parse(cell.getNote()):null,
    mtsRoomsSaveState_:(cell,state)=>cell.setNote(JSON.stringify(state)),
    mtsRoomsListAll_:route=>{
      calls.push(route);
      if(route==='eventsessions/endless')return meetings;
      if(route==='organization/members'){
        if(membersError)throw Error('API HTTP 403');
        return memberEmail?[{id:270,email:memberEmail}]:[];
      }
      throw Error('Unexpected route: '+route);
    },
    mtsRoomsError_:e=>errors.push(String(e.message || e)),
    ...(allowed ? {mtsAccountsAllowed_:()=>allowed} : {}),
    console:{warn:()=>{}}
  });
  ctx.mtsBulkBindSelected();
  return {rows,calls,reports,errors};
}

test('80 links reuse one organisation meeting list and one members list',()=>{
  const f=runBind({count:80});
  assert.equal(f.errors.length,0);
  assert.deepEqual(f.calls,['eventsessions/endless','organization/members']);
  for(const item of f.rows.values()) {
    const note=JSON.parse(item.note);
    assert.ok(note.sessionId);
    assert.ok(note.eventId);
    assert.equal(note.ownerId,'270');
    assert.equal(note.ownerEmail,'room270@university.edu');
  }
  assert.match(f.reports.at(-1).message,/Привязано: 80/);
});

test('owner email mismatch never writes a binding',()=>{
  const f=runBind({account:'room270@university.edu',memberEmail:'other@university.edu'});
  assert.equal(f.rows.get(2).note,'');
  assert.match(f.reports.at(-1).message,/не совпадает с email владельца/);
});

test('API 403 on organisation members blocks unverifiable owner email',()=>{
  const f=runBind({membersError:true});
  assert.equal(f.rows.get(2).note,'');
  assert.match(f.reports.at(-1).message,/его email не подтверждён API/);
});

test('existing verified binding gets a refreshed link without losing teacher history',()=>{
  const f=runBind({oldState:{
    title:'Математика',ownerId:'270',eventId:'50000',sessionId:'60000',
    link:'https://my.mts-link.ru/j/old/50000/session/60000',
    teacherEmails:['old@university.edu'],imported:true
  }});
  const s=JSON.parse(f.rows.get(2).note);
  assert.equal(s.link,'https://events.webinar.ru/room270/50000/session/60000');
  assert.equal(s.teacherEmails[0],'old@university.edu');
  assert.match(f.reports.at(-1).message,/Обновлено: 1/);
});

test('conflicting stored ID is never overwritten',()=>{
  const f=runBind({oldState:{
    title:'Математика',ownerId:'270',eventId:'99999',sessionId:'60000',
    link:'https://my.mts-link.ru/j/old/99999/session/60000'
  }});
  const s=JSON.parse(f.rows.get(2).note);
  assert.equal(s.eventId,'99999');
  assert.match(f.reports.at(-1).message,/примечание конфликтует с API/);
});

test('rejects unrecognized domains for ID fallback',()=>{
  const c=basicContext();
  const index=c.mtsBulkMeetingIndex_([
    meeting(67890,12345,'https://my.mts-link.ru/j/room270/12345/session/67890')
  ]);
  assert.equal(c.mtsBulkMatchMeeting_('https://fake.example.com/room/12345/session/67890',index).meeting,null);
  assert.equal(c.mtsBulkMatchMeeting_('https://my.mts-link.ru.evil.org/j/room/12345/session/67890',index).meeting,null);
});
test('missing account email prevents unverifiable legacy binding',()=>{
  const f=runBind({account:'',memberEmail:'room270@university.edu'});
  assert.equal(f.rows.get(2).note,'');
  assert.match(f.reports.at(-1).message,/полный email владельца/);
});
test('duplicated session in selected rows is not bound twice',()=>{
  const f=runBind({count:2,linkForRow:()=>'https://events.webinar.ru/room270/50000/session/60000'});
  assert.ok(f.rows.get(2).note);
  assert.equal(f.rows.get(3).note,'');
  assert.match(f.reports.at(-1).message,/дубликат пропущен/);
});

test('saved account registry avoids another members request during binding',()=>{
  const f=runBind({allowed:[{id:'270',email:'room270@university.edu'}]});
  assert.deepEqual(f.calls,['eventsessions/endless']);
  assert.equal(JSON.parse(f.rows.get(2).note).ownerId,'270');
});
test('saved registry rejects meetings created by accounts outside the whitelist',()=>{
  const f=runBind({allowed:[{id:'999',email:'room999@university.edu'}]});
  assert.equal(f.rows.get(2).note,'');
  assert.match(f.reports.at(-1).message,/отсутствует в разрешённых аккаунтах/);
  assert.deepEqual(f.calls,['eventsessions/endless']);
});
