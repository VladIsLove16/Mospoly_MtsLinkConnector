'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict');
const fs=require('node:fs'),vm=require('node:vm'),path=require('node:path');
const code=fs.readFileSync(path.join(__dirname,'../src/YandexArchiveVerification.js'),'utf8');
const HEADINGS=['ID записи','Яндекс: статус','Яндекс: путь',
  'Размер MP4, байт','Яндекс: размер, байт'];
function item(id,status='Загружено',size='4096',override={}){
  return {'ID записи':String(id),'Яндекс: статус':status,
    'Яндекс: путь':'disk:/MTS-Link-Recordings/file_'+id+'.mp4',
    'Размер MP4, байт':String(size),'Яндекс: размер, байт':String(size),...override};
}
function fixture(rows=[item(1)],extras={}){
  const entries=rows.map(r=>({...r})),initial=JSON.stringify(entries);
  const props=new Map(),journal=[],logs=[],alerts=[],requests=[],files=new Map(),
    triggers=[],scripts=[];
  let token='yandex-token-A',folder='disk:/MTS-Link-Recordings',now=1;
  for(const e of entries)files.set(e['Яндекс: путь'],{type:'file',size:4096});
  const sheet={
    getLastRow:()=>entries.length+1,getLastColumn:()=>HEADINGS.length,
    getRange:(row,col,n,width)=>({
      getDisplayValues:()=>Array.from({length:n},(_,i)=>
        Array.from({length:width},(_,j)=>
          String(entries[row+i-2][HEADINGS[col+j-1]]??''))),
      setValues:()=>{throw Error('Must not mutate MTS Записи');},
      setValue:()=>{throw Error('Must not mutate MTS Записи');}
    })
  };
  const ui={
    Button:{YES:'YES',NO:'NO'},ButtonSet:{YES_NO:'YES_NO',OK:'OK'},
    response:'YES',alert:(...args)=>{
      alerts.push(args);return ui.response;
    }
  };
  const lock={tryLock:()=>true,releaseLock:()=>{}};
  const script={
    getProjectTriggers:()=>triggers.slice(),
    deleteTrigger:t=>{const i=triggers.indexOf(t);if(i!==-1)triggers.splice(i,1);},
    newTrigger:handler=>({
      timeBased(){return this;},after(ms){assert.equal(ms,60000);return this;},
      create(){triggers.push({getHandlerFunction:()=>handler});scripts.push(handler);}
    })
  };
  const sandbox={
    Logger:{log:s=>logs.push(s)},
    Utilities:{
      DigestAlgorithm:{SHA_256:'SHA_256'},
      computeDigest:(_,secret)=>{
        // Test only: a deterministic 16-byte fingerprint per token.
        return Array.from({length:32},(_,i)=>secret.charCodeAt(i%secret.length));
      },
      getUuid:()=>String(now++)
    },
    PropertiesService:{getScriptProperties:()=>({
      getProperty:key=>props.get(key)||'',
      setProperty:(key,value)=>props.set(key,String(value)),
      deleteProperty:key=>props.delete(key)
    })},
    LockService:{getScriptLock:()=>lock},
    ScriptApp:script,
    SpreadsheetApp:{getUi:()=>ui},
    mtsRecSheet_:()=>sheet,
    mtsRecColumns_:()=>Object.fromEntries(HEADINGS.map((h,i)=>[h.toLowerCase(),i+1])),
    mtsRoomsNormalize_:s=>String(s||'').trim().toLowerCase(),
    mtsYdToken_:()=>token,
    mtsYdFolder_:()=>folder,
    mtsYdRequest_:(method,endpoint)=>{requests.push([method,endpoint]);
      if(method!=='get'||endpoint!=='/')throw Error('GET root only');
      return {user:{login:'owner'}};
    },
    mtsYdGetResource_:p=>{
      requests.push(['get','/resources',p]);
      const val=files.get(p);
      if(val instanceof Error)throw val;
      return val||null;
    },
    mtsAuditWrite_:(...args)=>{journal.push(args);return true;}
  };
  const ctx=vm.createContext(sandbox);
  vm.runInContext(code,ctx,{filename:'YandexArchiveVerification.js'});
  return {ctx,entries,initial,props,journal,logs,alerts,files,triggers,scripts,
    requests,ui,setToken:value=>token=value,setFolder:value=>folder=value,
    stateKey:'MTS_YD_ARCHIVE_VERIFY_V1'};
}

test('read-only archive scan verifies exact original MP4 size and never edits recording sheet',()=>{
  const f=fixture([item(1),item(2,'Загружено','4096',
    {'Яндекс: размер, байт':'1111'})]);
  const result=f.ctx.mtsYdArchiveVerifyFromMenu();
  assert.equal(result.complete,true);
  assert.equal(result.totals.verified,2);
  assert.equal(result.totals.scanned,2);
  assert.equal(f.props.has(f.stateKey),false);
  assert.equal(JSON.stringify(f.entries),f.initial);
  assert.ok(f.requests.every(x=>x[0]==='get'),'no POST, PUT or DELETE');
  assert.ok(f.journal.some(x=>x[5]==='Проверка архива Яндекс'));
  assert.ok(f.alerts.at(-1).join(' ').includes('подтверждено на новом Диске: 2'));
});

test('missing file, wrong size, unrelated folder and incomplete status are not successes',()=>{
  const f=fixture([
    item(1),item(2),item(3),item(4),item(5,'Ошибка загрузки'),
    item(6,'Загружено','',{'Яндекс: размер, байт':''})
  ]);
  f.files.delete('disk:/MTS-Link-Recordings/file_1.mp4');
  f.files.set('disk:/MTS-Link-Recordings/file_2.mp4',{type:'file',size:123});
  f.entries[2]['Яндекс: путь']='disk:/OTHER/file_3.mp4';
  f.entries[3]['Размер MP4, байт']='';
  f.entries[3]['Яндекс: размер, байт']='';
  f.entries[5]['Размер MP4, байт']='';
  f.entries[5]['Яндекс: размер, байт']='';
  const result=f.ctx.mtsYdArchiveVerifyFromMenu();
  const {totals:t}=result;
  assert.equal(t.scanned,6);
  assert.equal(t.missing,1);
  assert.equal(t.mismatch,1);
  assert.equal(t.outside,1);
  assert.equal(t.invalid,2);
  assert.equal(t.skipped,1);
  assert.equal(t.verified,0);
  assert.equal(f.journal.filter(x=>x[3]==='требует проверки').length,5);
  assert.equal(f.requests.filter(x=>x[1]==='/resources').length,2,
    'bad paths and missing sizes never send a Yandex API request');
});

test('full-sheet verification of 27 rows resumes automatically after the first 25',()=>{
  const f=fixture(Array.from({length:27},(_,i)=>item(i+1)));
  const first=f.ctx.mtsYdArchiveVerifyFromMenu();
  assert.equal(first.complete,false);
  assert.equal(first.totals.scanned,25);
  assert.equal(first.next,27);
  assert.equal(f.triggers.length,1);
  assert.equal(f.triggers[0].getHandlerFunction(),'mtsYdArchiveVerifyContinue');
  const second=f.ctx.mtsYdArchiveVerifyContinue();
  assert.equal(second.complete,true);
  assert.equal(second.totals.verified,27);
  assert.equal(f.triggers.length,0);
  assert.equal(f.props.has(f.stateKey),false);
  assert.equal(JSON.stringify(f.entries),f.initial);
  assert.equal(f.requests.filter(x=>x[1]==='/resources').length,27);
  assert.equal(f.journal.filter(x=>x[3]==='завершено').length,1);
  assert.equal(f.journal.filter(x=>x[3]==='продолжение').length,1);
});

test('HTTP 403 stops automatic continuation and retains cursor for safe manual resume',()=>{
  const f=fixture([item(1),item(2)]);
  const error=Error('No permission');error.httpCode=403;
  f.files.set('disk:/MTS-Link-Recordings/file_1.mp4',error);
  const first=f.ctx.mtsYdArchiveVerifyFromMenu();
  assert.equal(first.blocked,true);
  assert.equal(first.next,2);
  assert.equal(first.totals.scanned,0);
  assert.equal(f.triggers.length,0);
  assert.equal(f.props.has(f.stateKey),true);
  f.files.set('disk:/MTS-Link-Recordings/file_1.mp4',{type:'file',size:4096});
  const result=f.ctx.mtsYdArchiveVerifyFromMenu();
  assert.equal(result.complete,true);
  assert.equal(result.totals.verified,2);
});

test('account/folder switch while verification is in progress starts fresh safely',()=>{
  const f=fixture(Array.from({length:27},(_,i)=>item(i+1)));
  f.ctx.mtsYdArchiveVerifyFromMenu();
  const first=JSON.parse(f.props.get(f.stateKey));
  assert.equal(first.next,27);
  f.setToken('yandex-token-B');
  const result=f.ctx.mtsYdArchiveVerifyFromMenu();
  assert.equal(result.complete,false);
  const second=JSON.parse(f.props.get(f.stateKey));
  assert.equal(second.next,27);
  assert.notEqual(first.fingerprint,second.fingerprint);
  assert.notEqual(first.runId,second.runId);
  assert.equal(second.totals.scanned,25,'old scan counts are not reused with new token');
  assert.equal(f.triggers.length,1,'only one continuation trigger per archive job');
});

test('a user cancel does not start a scan or create any trigger',()=>{
  const f=fixture();
  f.ui.response='NO';
  assert.equal(f.ctx.mtsYdArchiveVerifyFromMenu(),undefined);
  assert.equal(f.journal.length,0);
  assert.equal(f.requests.length,0);
  assert.equal(f.props.size,0);
});
