'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict');
const fs=require('node:fs'),vm=require('node:vm'),path=require('node:path'),crypto=require('node:crypto');
const load=n=>fs.readFileSync(path.join(__dirname,'../src/'+n),'utf8');
function fixture({history=[],members=[{id:101,email:'new@example.org'},
  {id:202,email:'old@example.org'}],savedIds=[],withHistory=true}={}){
  const props=new Map(),writes=[],calls=[],oldSession='1001';
  const index=new Map([[oldSession,{
    sessionId:oldSession,eventId:'5001',ownerId:'101',account:'new@example.org',
    recordingOwnerIds:savedIds,title:'Химия'
  }]]);
  const header=['Время','Строка','Партнёр','eventId','sessionId',
    'Старая ссылка','Новая ссылка','Старый владелец','Новый владелец','Статус'];
  const rows=[header,...history];
  const sheet={getLastRow:()=>rows.length,
    getDataRange:()=>({getDisplayValues:()=>rows})};
  const book={getSheetByName:name=>
    name==='МТС История ссылок'&&withHistory?sheet:null};
  const sandbox={
    SpreadsheetApp:{getActiveSpreadsheet:()=>book},
    mtsRoomsListAll_:route=>{
      calls.push(['members',route]);
      assert.equal(route,'organization/members');
      return members;
    },
    PropertiesService:{getScriptProperties:()=>({
      getProperty:key=>props.get(key)||'',
      setProperty:(key,value)=>props.set(key,String(value)),
      deleteProperty:key=>props.delete(key)
    })},
    Utilities:{
      formatDate:()=> '2026-10-20',
      DigestAlgorithm:{SHA_256:'SHA_256'},
      computeDigest:(_alg,s)=>[...crypto.createHash('sha256').update(s).digest()],
      base64EncodeWebSafe:bytes=>Buffer.from(bytes).toString('base64url')
    },
    mtsRecSheet_:()=>({}),mtsRecExistingIds_:()=>new Set(writes.map(x=>x['ID записи'])),
    mtsRecAppend_:(_sh,record)=>writes.push(record),
    mtsRecSourceFields_:()=>({}),
    mtsRecAllRecords_:(_from,ownerId)=>{
      calls.push(['records',ownerId]);
      assert.match(ownerId,/^\d+$/,'no unscoped organisation records calls');
      if(ownerId==='101')return [{id:10101,eventSession:{id:1001},
        name:'Химия 30 октября',createAt:'2026-10-30 10:00:00'}];
      if(ownerId==='202')return [{id:20201,eventSession:{id:1001},
        name:'Химия 23 октября',createAt:'2026-10-23 10:00:00'},
        {id:20202,eventSession:{id:9999},name:'Другая дисциплина'}];
      return [];
    }
  };
  const ctx=vm.createContext(sandbox);
  vm.runInContext(load('RecordingOwners.js'),ctx);
  vm.runInContext(load('RecordingAutomation.js'),ctx);
  return {ctx,index,writes,calls,props};
}
const oldTransfer=(event='5001',session='1001',status='Готово',email='old@example.org')=>
  ['',2,'',event,session,'old-link','new-link',email,'new@example.org',status];

test('completed transfer history recovers old owner without scanning the entire organisation',()=>{
  const f=fixture({history:[oldTransfer()]});
  const src=f.ctx.mtsRecDiscoverySources_(f.index);
  assert.equal(src.historical,1);
  assert.deepEqual([...src.groups.keys()],['101','202']);
  assert.deepEqual([...src.groups.get('202').keys()],['1001']);
  const result=f.ctx.mtsAutoDiscover_({index:f.index,deadline:Date.now()+90000});
  assert.equal(result.complete,true);
  assert.equal(result.added,2);
  assert.equal(result.historical,1);
  assert.deepEqual(f.writes.map(x=>x['ID записи']),['10101','20201']);
  assert.deepEqual(f.calls.filter(x=>x[0]==='records').map(x=>x[1]),['101','202']);
  f.ctx.mtsAutoDiscover_({index:f.index,deadline:Date.now()+90000});
  assert.equal(f.writes.length,2,'repeat scans must not duplicate record IDs');
});

test('incorrect session/event and unfinished transfer are ignored',()=>{
  const f=fixture({history:[
    oldTransfer('9999'),oldTransfer('5001','9999'),
    oldTransfer('5001','1001','Ожидает синхронизации')
  ]});
  const src=f.ctx.mtsRecDiscoverySources_(f.index);
  assert.equal(src.historical,0);
  assert.deepEqual([...src.groups.keys()],['101']);
  assert.equal(f.calls.filter(x=>x[0]==='members').length,0);
});

test('pre-existing transfer notes with numeric history owner IDs work without history sheet',()=>{
  const f=fixture({savedIds:['202','202'],withHistory:false});
  const src=f.ctx.mtsRecDiscoverySources_(f.index);
  assert.equal(src.groups.get('202').size,1);
  const result=f.ctx.mtsAutoDiscover_({index:f.index,deadline:Date.now()+90000});
  assert.equal(result.added,2);
});

test('former owner missing from members produces visible warning; no unscoped fallback',()=>{
  const f=fixture({history:[oldTransfer()],
    members:[{id:101,email:'new@example.org'}]});
  const result=f.ctx.mtsAutoDiscover_({index:f.index,deadline:Date.now()+90000});
  assert.equal(result.added,1);
  assert.equal(result.warnings.length,1);
  assert.match(result.warnings[0],/old@example.org/);
  assert.deepEqual(f.calls.filter(x=>x[0]==='records').map(x=>x[1]),['101']);
});

test('multiple completed transfers recover several historical accounts for same session',()=>{
  const f=fixture({history:[oldTransfer(),oldTransfer('5001','1001','Готово','middle@example.org')],
    members:[{id:101,email:'new@example.org'},{id:202,email:'old@example.org'},
      {id:303,email:'middle@example.org'}]});
  const src=f.ctx.mtsRecDiscoverySources_(f.index);
  assert.equal(src.historical,2);
  assert.deepEqual([...src.groups.keys()],['101','202','303']);
});
