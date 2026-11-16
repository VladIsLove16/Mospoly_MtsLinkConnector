'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict');
const fs=require('node:fs'),vm=require('node:vm'),path=require('node:path');
const crypto=require('node:crypto');
const source=fs.readFileSync(path.join(__dirname,'../src/RecordingRetryCanceledBulk.js'),'utf8');

function fixture({statuses=['canceled','cancelled','canceled','canceled'],
  decline=false,busy=[],block=[],ambiguous=[],httpError={},failLockOn=0}={}){
  const rows=statuses.map((status,i)=>({
    'ID записи':String(100+i),'ID конвертации':String(900+i),
    'ID сессии':String(700+i),'Статус конвертации':status
  }));
  const props=new Map(),calls=[],triggers=[],log=[],alerts=[],audits=[];
  const cols={'id записи':1,'статус конвертации':2};
  let serial=0,lockCalls=0;
  const sh={
    getSheetId:()=>40,getLastRow:()=>rows.length+1,
    getRange:(row,col,n)=>{
      assert.equal(row,2);
      assert.equal(n,rows.length);
      if(col===1)return {getDisplayValues:()=>rows.map(x=>[x['ID записи']])};
      if(col===2)return {getDisplayValues:()=>rows.map(x=>[x['Статус конвертации']])};
      throw Error('Unexpected column '+col);
    }
  };
  const ui={
    Button:{YES:'YES',NO:'NO'},ButtonSet:{YES_NO:'YES_NO',OK:'OK'},
    alert:(...args)=>{
      alerts.push(args);
      return args.at(-1)==='YES_NO'?(decline?'NO':'YES'):'OK';
    }
  };
  const context=vm.createContext({
    MTS_REC:{sheetName:'МТС Записи'},
    PropertiesService:{getScriptProperties:()=>({
      getProperty:key=>props.get(key)||'',
      setProperty:(key,value)=>props.set(key,String(value)),
      deleteProperty:key=>props.delete(key)
    })},
    LockService:{getScriptLock:()=>({tryLock:()=>++lockCalls!==failLockOn,releaseLock(){}})},
    ScriptApp:{
      getProjectTriggers:()=>triggers,
      deleteTrigger:t=>{triggers.splice(triggers.indexOf(t),1);},
      newTrigger:handler=>({timeBased(){return this;},after(ms){this.delay=ms;return this;},
        create(){triggers.push({handler,delay:this.delay,getHandlerFunction(){return this.handler;}});}
      })
    },
    Utilities:{getUuid:()=>String(++serial),DigestAlgorithm:{SHA_256:'SHA_256'},
      computeDigest:(_type,text)=>[...crypto.createHash('sha256').update(text).digest()],
      base64EncodeWebSafe:array=>Buffer.from(array).toString('base64url')},
    mtsRecColumns_:()=>cols,mtsRoomsNormalize_:str=>String(str).toLowerCase(),
    mtsRecSheet_:()=>sh,
    mtsRecContext_:(_sh,row)=>({
      row,sh,get:name=>String(rows[row-2][name]??''),
      set:(name,v)=>{rows[row-2][name]=String(v);}
    }),
    mtsRecRetryStatus_:v=>String(v||'').toLowerCase(),
    mtsRecRetryCheckCanceled_:c=>{
      calls.push(['check',c.row]);
      const error=httpError[c.row];
      if(error){const e=Error('HTTP '+error);e.httpCode=error;throw e;}
      if(busy.includes(c.row))throw Error('У владельца есть другая незавершённая конвертация');
      if(block.includes(c.row))throw Error('МТС больше не подтверждает canceled');
      return {oldId:c.get('ID конвертации'),recordId:c.get('ID записи')};
    },
    mtsRecRetrySubmit_:(c,_verified)=>{
      calls.push(['post',c.row]);
      if(ambiguous.includes(c.row)){
        c.set('Статус конвертации','Ошибка запуска — проверить вручную');
        throw Error('Новый запрос не подтверждён');
      }
      c.set('Статус конвертации','waiting');
      c.set('ID конвертации','9900'+c.row);
      return {started:true,newId:'9900'+c.row};
    },
    mtsRecordingAuditEvent_:(...args)=>audits.push(args),
    mtsAuditWrite_:(...args)=>audits.push(args),
    mtsRecDiagSanitize_:s=>String(s).slice(0,180),
    SpreadsheetApp:{getUi:()=>ui},
    Logger:{log:s=>log.push(s)},
    mtsRoomsError_:e=>{throw e;}
  });
  vm.runInContext(source,context,{filename:'RecordingRetryCanceledBulk.js'});
  return {context,rows,calls,props,triggers,log,alerts,audits,busy,block,ambiguous,httpError};
}
function drain(f,max=20){
  for(let i=0;i<max&&f.props.has('MTS_REC_RETRY_CANCELED_ALL_V1');i++)
    f.context.mtsRecRetryCanceledAllContinue();
  assert.equal(f.props.has('MTS_REC_RETRY_CANCELED_ALL_V1'),false,
    'the approved queue should eventually finish in test');
}
test('one confirmation starts all canceled across multiple automatic invocations',()=>{
  const f=fixture();
  const first=f.context.mtsRecRetryCanceledAll();
  assert.equal(first.complete,false);
  assert.equal(first.stats.started,3,'each GAS worker is bounded');
  assert.equal(f.triggers.length,1);
  drain(f);
  assert.equal(f.calls.filter(x=>x[0]==='post').length,4);
  assert.ok(f.rows.every(x=>x['Статус конвертации']==='waiting'));
  assert.equal(f.triggers.length,0);
  assert.equal(f.alerts.filter(x=>x.at(-1)==='YES_NO').length,1);
  assert.ok(f.audits.some(x=>x[3]==='завершено'));
});
test('a busy owner is deferred until a later automatic pass without POST',()=>{
  const f=fixture({statuses:['canceled','canceled'],busy:[2]});
  f.context.mtsRecRetryCanceledAll();
  assert.deepEqual(f.calls.filter(x=>x[0]==='post').map(x=>x[1]),[3]);
  assert.equal(f.triggers.length,1);
  f.busy.splice(0);
  drain(f);
  assert.equal(f.rows[0]['Статус конвертации'],'waiting');
  assert.equal(f.calls.filter(x=>x[0]==='post').length,2);
});
test('unverified cancellation does not post and is not endlessly rechecked',()=>{
  const f=fixture({statuses:['canceled','canceled'],block:[2]});
  f.context.mtsRecRetryCanceledAll();
  drain(f);
  assert.deepEqual(f.calls.filter(x=>x[0]==='post').map(x=>x[1]),[3]);
  assert.equal(f.calls.filter(x=>x[0]==='check'&&x[1]===2).length,1);
  assert.equal(f.rows[0]['Статус конвертации'],'canceled');
  assert.ok(f.audits.some(x=>x.includes('пропущено')));
});
test('unknown POST result changes status and is never posted twice',()=>{
  const f=fixture({statuses:['canceled','canceled'],ambiguous:[2]});
  f.context.mtsRecRetryCanceledAll();
  drain(f);
  assert.equal(f.calls.filter(x=>x[0]==='post'&&x[1]===2).length,1);
  assert.match(f.rows[0]['Статус конвертации'],/Ошибка запуска/);
  assert.equal(f.calls.filter(x=>x[0]==='post'&&x[1]===3).length,1);
});
test('declining the full-batch confirmation creates no queue or network action',()=>{
  const f=fixture({decline:true});
  f.context.mtsRecRetryCanceledAll();
  assert.equal(f.calls.length,0);
  assert.equal(f.triggers.length,0);
  assert.equal(f.props.size,0);
});
test('stop command removes continuation without canceling launched MP4',()=>{
  const f=fixture();
  f.context.mtsRecRetryCanceledAll();
  assert.equal(f.triggers.length,1);
  const started=f.calls.filter(x=>x[0]==='post').length;
  f.context.mtsRecRetryCanceledAllStop();
  assert.equal(f.triggers.length,0);
  assert.equal(f.props.has('MTS_REC_RETRY_CANCELED_ALL_V1'),false);
  assert.equal(f.context.mtsRecRetryCanceledAllContinue().skipped,true);
  assert.equal(f.calls.filter(x=>x[0]==='post').length,started);
});
test('row identity change stops continuation instead of submitting a different record',()=>{
  const f=fixture();
  f.context.mtsRecRetryCanceledAll();
  const posts=f.calls.filter(x=>x[0]==='post').length;
  f.rows[3]['ID записи']='9999';
  assert.throws(()=>f.context.mtsRecRetryCanceledAllContinue(),/Состав или порядок/);
  assert.equal(f.triggers.length,0);
  assert.equal(f.calls.filter(x=>x[0]==='post').length,posts);
});
test('API HTTP 429 pauses attempts and requires explicit resume',()=>{
  const f=fixture({statuses:['canceled','canceled'],httpError:{2:429}});
  const result=f.context.mtsRecRetryCanceledAll();
  assert.equal(result.paused,true);
  assert.equal(f.triggers.length,0);
  assert.equal(f.calls.filter(x=>x[0]==='post').length,0);
  delete f.httpError[2];
  f.context.mtsRecRetryCanceledAll();
  drain(f);
  assert.equal(f.calls.filter(x=>x[0]==='post').length,2);
});

test('initial queue survives competing GAS script lock and automatically continues',()=>{
  const f=fixture({statuses:['canceled'],failLockOn:2});
  const first=f.context.mtsRecRetryCanceledAll();
  assert.equal(first.queued,true);
  assert.equal(f.calls.length,0);
  assert.equal(f.triggers.length,1);
  assert.equal(f.props.has('MTS_REC_RETRY_CANCELED_ALL_V1'),true);
  drain(f);
  assert.equal(f.calls.filter(x=>x[0]==='post').length,1);
});
