'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict');
const fs=require('node:fs'),vm=require('node:vm'),path=require('node:path');
const verifyCode=fs.readFileSync(path.join(__dirname,'../src/YandexArchiveVerification.js'),'utf8');
const applyCode=fs.readFileSync(path.join(__dirname,'../src/YandexArchiveApply.js'),'utf8');
const FOLDER='disk:/Выгрузки записей осень 2026';
const OLD='disk:/MTS-Link-Recordings';
const HEADINGS=['ID записи','Яндекс: статус','Яндекс: путь',
  'Размер MP4, байт','Яндекс: размер, байт',
  'Яндекс: открыть файл','Яндекс: ссылка','Яндекс: операция'];
function item(id,status='Загружено',size='4096',override={}){
  return {'ID записи':String(id),'Яндекс: статус':status,
    'Яндекс: путь':OLD+'/Дисциплина_'+id+'.mp4',
    'Размер MP4, байт':String(size),'Яндекс: размер, байт':String(size),
    'Яндекс: открыть файл':'old-private','Яндекс: ссылка':'',
    'Яндекс: операция':'',...override};
}
function fixture(rows=[item(1)],{mutations=false,folder=OLD}={}){
  const entries=rows.map(x=>({...x})),initial=JSON.stringify(entries);
  const props=new Map(),journal=[],logs=[],alerts=[],requests=[],files=new Map(),
    triggers=[],writes=[],events=[];
  let token='yandex-token-A',targetFolder=folder,uid=1;
  files.set(OLD,{type:'dir'});files.set(FOLDER,{type:'dir'});
  for(const entry of entries){
    files.set(entry['Яндекс: путь'],{type:'file',size:4096});
  }
  const sheet={
    getLastRow:()=>entries.length+1,getLastColumn:()=>HEADINGS.length,
    getRange:(row,col,n=1,width=1)=>({
      getDisplayValues:()=>Array.from({length:n},(_,i)=>
        Array.from({length:width},(_,j)=>
          String(entries[row+i-2][HEADINGS[col+j-1]]??''))),
      getDisplayValue:()=>String(entries[row-2][HEADINGS[col-1]]??''),
      setValue:value=>{
        if(!mutations)throw Error('READ-ONLY: recording sheet must not change');
        events.push({event:'write',row,column:HEADINGS[col-1],value});
        writes.push({row,column:HEADINGS[col-1],value});
        entries[row-2][HEADINGS[col-1]]=value;
      },
      setValues:()=>{throw Error('bulk update forbidden');}
    })
  };
  const ui={
    Button:{YES:'YES',NO:'NO'},ButtonSet:{YES_NO:'YES_NO',OK:'OK'},
    response:'YES',
    alert:(...args)=>{alerts.push(args);return ui.response;}
  };
  const script={
    getProjectTriggers:()=>triggers.slice(),
    deleteTrigger:t=>{const i=triggers.indexOf(t);if(i>=0)triggers.splice(i,1);},
    newTrigger:handler=>({
      timeBased(){return this;},
      after(ms){assert.equal(ms,60000);return this;},
      create(){triggers.push({getHandlerFunction:()=>handler});return this;}
    })
  };
  const sandbox={
    Logger:{log:s=>logs.push(s)},
    Utilities:{
      DigestAlgorithm:{SHA_256:'SHA_256'},
      computeDigest:(_,secret)=>Array.from({length:32},(_,i)=>
        secret.charCodeAt(i%secret.length)),
      getUuid:()=>String(uid++)
    },
    PropertiesService:{getScriptProperties:()=>({
      getProperty:k=>props.get(k)||'',
      setProperty:(k,v)=>props.set(k,String(v)),
      deleteProperty:k=>props.delete(k)
    })},
    LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock(){}})},
    ScriptApp:script,
    SpreadsheetApp:{getUi:()=>ui},
    mtsRecSheet_:()=>sheet,
    mtsRecColumns_:()=>Object.fromEntries(HEADINGS.map((h,i)=>[h.toLowerCase(),i+1])),
    mtsRoomsNormalize_:name=>String(name||'').toLowerCase(),
    mtsYdToken_:()=>token,mtsYdFolder_:()=>targetFolder,
    mtsYdPrivateLink_:p=>'https://disk.yandex.ru/client/disk/'+encodeURIComponent(p),
    mtsYdRequest_:(method,endpoint)=>{
      requests.push([method,endpoint]);
      if(method!=='get'||endpoint!=='/')throw Error('only GET root is permitted');
      return {user:{login:'owner'}};
    },
    mtsYdGetResource_:p=>{
      requests.push(['get','/resources',p]);
      const v=files.get(p);if(v instanceof Error)throw v;return v||null;
    },
    mtsAuditWrite_:(...args)=>{
      journal.push(args);events.push({event:'audit',status:args[3],text:args[4]});
      return true;
    }
  };
  const ctx=vm.createContext(sandbox);
  vm.runInContext(verifyCode,ctx,{filename:'YandexArchiveVerification.js'});
  vm.runInContext(applyCode,ctx,{filename:'YandexArchiveApply.js'});
  return {ctx,entries,initial,props,journal,logs,alerts,requests,files,
    triggers,writes,events,ui,setToken:t=>token=t,setFolder:f=>targetFolder=f,
    verifyKey:'MTS_YD_ARCHIVE_VERIFY_V2',reportKey:'MTS_YD_ARCHIVE_VERIFIED_V2',
    applyKey:'MTS_YD_ARCHIVE_APPLY_V1'};
}
const copy=(f,id)=>f.files.set(FOLDER+'/Дисциплина_'+id+'.mp4',{type:'file',size:4096});

test('read-only scan verifies manually moved files in new Cyrillic folder and never edits old paths',()=>{
  const f=fixture([item(1),item(2)],{folder:FOLDER});
  copy(f,1);copy(f,2);
  const r=f.ctx.mtsYdArchiveVerifyFromMenu();
  assert.equal(r.complete,true);
  assert.equal(r.totals.verified,2);
  assert.equal(r.totals.scanned,2);
  assert.equal(JSON.stringify(f.entries),f.initial);
  assert.equal(f.props.has(f.verifyKey),false);
  assert.equal(JSON.parse(f.props.get(f.reportKey)).totals.verified,2);
  assert.ok(f.requests.every(x=>x[0]==='get'),'verify never calls PUT/POST/DELETE');
  assert.ok(f.requests.some(x=>x[2]===FOLDER));
});

test('missing files, differing byte sizes, bad record IDs and incomplete uploads are reported safely',()=>{
  const f=fixture([
    item(1),item(2),item(3,'В процессе'),item(4),
    item(5,'Загружено','',{'Яндекс: размер, байт':''}),
    item(6,'Загружено','4096',{'Яндекс: путь':OLD+'/renamed.mp4'})
  ],{folder:FOLDER});
  f.files.set(FOLDER+'/Дисциплина_2.mp4',{type:'file',size:100});
  copy(f,4);
  const r=f.ctx.mtsYdArchiveVerifyFromMenu();
  assert.equal(r.complete,true);
  assert.equal(r.totals.missing,1);
  assert.equal(r.totals.mismatch,1);
  assert.equal(r.totals.skipped,1);
  assert.equal(r.totals.verified,1);
  assert.equal(r.totals.invalid,2);
  assert.equal(JSON.stringify(f.entries),f.initial);
  assert.equal(f.journal.filter(x=>x[3]==='требует проверки').length,4);
});

test('there is NO 25-row limit: a fast execution processes 86 files at once',()=>{
  const f=fixture(Array.from({length:86},(_,i)=>item(i+1)),{folder:FOLDER});
  for(let i=1;i<=86;i++)copy(f,i);
  const r=f.ctx.mtsYdArchiveVerifyFromMenu();
  assert.equal(r.complete,true);
  assert.equal(r.totals.verified,86);
  assert.equal(r.processed,86);
  assert.equal(f.triggers.length,0);
});

test('time-based deadline saves a cursor and schedules self-continuation until ALL rows finish',()=>{
  const f=fixture(Array.from({length:36},(_,i)=>item(i+1)),{folder:FOLDER});
  for(let i=1;i<=36;i++)copy(f,i);
  let ticks=0;
  f.ctx.testClock=()=>{ticks+=18000;return ticks;};
  vm.runInContext('Date.now=testClock',f.ctx);
  let r=f.ctx.mtsYdArchiveVerifyFromMenu(),runs=1;
  assert.equal(r.complete,false);
  assert.ok(r.totals.scanned>0&&r.totals.scanned<25);
  while(!r.complete&&runs<20){r=f.ctx.mtsYdArchiveVerifyContinue();runs++;}
  assert.equal(r.complete,true);
  assert.equal(r.totals.verified,36);
  assert.equal(f.props.has(f.verifyKey),false);
  assert.equal(f.triggers.length,0);
  assert.ok(runs>2,'real continuation spans multiple separate executions');
});

test('HTTP 403 pauses verification and a manual resume uses the saved cursor',()=>{
  const f=fixture([item(1),item(2)],{folder:FOLDER});
  const err=Error('No access');err.httpCode=403;
  f.files.set(FOLDER+'/Дисциплина_1.mp4',err);copy(f,2);
  const first=f.ctx.mtsYdArchiveVerifyFromMenu();
  assert.equal(first.blocked,true);assert.equal(first.next,2);
  assert.equal(f.triggers.length,0);
  assert.equal(f.props.has(f.verifyKey),true);
  copy(f,1);
  const resumed=f.ctx.mtsYdArchiveVerifyFromMenu();
  assert.equal(resumed.complete,true);
  assert.equal(resumed.totals.verified,2);
});

test('unavailable shared folder is explicitly rejected without treating all files as missing',()=>{
  const f=fixture([item(1)],{folder:FOLDER});
  f.files.delete(FOLDER);
  const r=f.ctx.mtsYdArchiveVerifyFromMenu();
  assert.equal(r.error,true);
  assert.equal(f.requests.filter(x=>x[2]?.endsWith('Дисциплина_1.mp4')).length,0);
  assert.equal(f.props.has(f.verifyKey),true,'resume checkpoint remains');
});

test('token/folder change during scan demands a fresh scan, not reuse of prior results',()=>{
  const f=fixture(Array.from({length:32},(_,i)=>item(i+1)),{folder:OLD});
  let tick=0;f.ctx.testClock=()=>{tick+=20000;return tick;};
  vm.runInContext('Date.now=testClock',f.ctx);
  const first=f.ctx.mtsYdArchiveVerifyFromMenu();
  assert.equal(first.complete,false);
  const prior=JSON.parse(f.props.get(f.verifyKey));
  f.setFolder(FOLDER);
  const second=f.ctx.mtsYdArchiveVerifyFromMenu();
  assert.equal(second.complete,false);
  const current=JSON.parse(f.props.get(f.verifyKey));
  assert.notEqual(prior.runId,current.runId);
  assert.equal(prior.folder,OLD);assert.equal(current.folder,FOLDER);
});

test('cancelled verification performs no API calls or writes',()=>{
  const f=fixture([item(1)],{folder:FOLDER});
  f.ui.response='NO';
  assert.equal(f.ctx.mtsYdArchiveVerifyFromMenu(),undefined);
  assert.equal(f.requests.length,0);
  assert.equal(f.props.size,0);
});

test('apply requires a completed verification AND disabled automation',()=>{
  const f=fixture([item(1)],{folder:FOLDER,mutations:true});
  assert.equal(f.ctx.mtsYdArchiveApplyFromMenu().error,true);
  copy(f,1);
  f.ctx.mtsYdArchiveVerifyFromMenu();
  f.props.set('MTS_AUTO_ENABLED','true');
  assert.equal(f.ctx.mtsYdArchiveApplyFromMenu().error,true);
  assert.equal(f.writes.length,0);
  f.props.set('MTS_AUTO_ENABLED','false');
  const r=f.ctx.mtsYdArchiveApplyFromMenu();
  assert.equal(r.complete,true);assert.equal(r.totals.applied,1);
  assert.equal(f.entries[0]['Яндекс: путь'],FOLDER+'/Дисциплина_1.mp4');
  assert.ok(f.entries[0]['Яндекс: открыть файл'].includes('disk%3A'));
  const prepare=f.events.findIndex(x=>x.event==='audit'&&x.status==='подготовлено');
  const write=f.events.findIndex(x=>x.event==='write');
  assert.ok(prepare>=0&&prepare<write,'old path is audited BEFORE editing sheet');
  assert.ok(f.journal.some(x=>x[3]==='подготовлено'&&x[4].includes(OLD)));
});

test('apply rechecks every file; missing, mismatched, active and public-link records untouched',()=>{
  const f=fixture([
    item(1),item(2),item(3,'В процессе'),item(4),
    item(5,'Загружено','4096',{'Яндекс: ссылка':'https://old.example/public'})
  ],{folder:FOLDER,mutations:true});
  for(let i=1;i<=5;i++)copy(f,i);
  f.ctx.mtsYdArchiveVerifyFromMenu();
  f.files.delete(FOLDER+'/Дисциплина_2.mp4');
  f.files.set(FOLDER+'/Дисциплина_4.mp4',{type:'file',size:123});
  const result=f.ctx.mtsYdArchiveApplyFromMenu();
  assert.equal(result.complete,true);
  assert.equal(result.totals.applied,1);
  assert.equal(result.totals.missing,1);
  assert.equal(result.totals.mismatch,1);
  assert.equal(result.totals.skipped,1);
  assert.equal(result.totals.public,1);
  assert.equal(f.entries[0]['Яндекс: путь'],FOLDER+'/Дисциплина_1.mp4');
  for(let i=1;i<5;i++)
    assert.equal(f.entries[i]['Яндекс: путь'],OLD+'/Дисциплина_'+(i+1)+'.mp4');
});

test('a second apply is idempotent and does not replace public URL',()=>{
  const f=fixture([item(1)],{folder:FOLDER,mutations:true});copy(f,1);
  f.ctx.mtsYdArchiveVerifyFromMenu();
  f.ctx.mtsYdArchiveApplyFromMenu();
  const before=f.writes.length;
  const r=f.ctx.mtsYdArchiveApplyFromMenu();
  assert.equal(r.complete,true);
  assert.equal(r.totals.unchanged,1);
  assert.equal(f.writes.length,before);
});

test('failed journal pre-write prevents any target path update',()=>{
  const f=fixture([item(1)],{folder:FOLDER,mutations:true});copy(f,1);
  f.ctx.mtsYdArchiveVerifyFromMenu();
  f.ctx.mtsAuditWrite_=()=>false;
  const r=f.ctx.mtsYdArchiveApplyFromMenu();
  assert.equal(r.complete,true);
  assert.equal(r.totals.error,1);
  assert.equal(f.writes.length,0);
  assert.equal(f.entries[0]['Яндекс: путь'],OLD+'/Дисциплина_1.mp4');
});

test('apply chunks by elapsed time, resumes automatically and handles every confirmed row',()=>{
  const f=fixture(Array.from({length:38},(_,i)=>item(i+1)),{folder:FOLDER,mutations:true});
  for(let i=1;i<=38;i++)copy(f,i);
  f.ctx.mtsYdArchiveVerifyFromMenu();
  let clock=0;f.ctx.testClock=()=>{clock+=18000;return clock;};
  vm.runInContext('Date.now=testClock',f.ctx);
  let r=f.ctx.mtsYdArchiveApplyFromMenu(),runs=1;
  assert.equal(r.complete,false);
  assert.ok(r.totals.scanned>0&&r.totals.scanned<25);
  while(!r.complete&&runs<30){r=f.ctx.mtsYdArchiveApplyContinue();runs++;}
  assert.equal(r.complete,true);
  assert.equal(r.totals.applied,38);
  assert.equal(f.props.has(f.applyKey),false);
  assert.equal(f.triggers.length,0);
  assert.equal(f.writes.filter(x=>x.column==='Яндекс: путь').length,38);
});

test('apply rejects changed target token after prior verification',()=>{
  const f=fixture([item(1)],{folder:FOLDER,mutations:true});copy(f,1);
  f.ctx.mtsYdArchiveVerifyFromMenu();
  f.setToken('new-token-B');
  assert.equal(f.ctx.mtsYdArchiveApplyFromMenu().error,true);
  assert.equal(f.writes.length,0);
});

test('a new read-only audit cannot invalidate an in-progress apply cursor',()=>{
  const f=fixture([item(1)],{folder:FOLDER,mutations:true});
  copy(f,1);
  f.ctx.mtsYdArchiveVerifyFromMenu();
  f.props.set(f.applyKey,'{"version":1,"runId":"active"}');
  const before=f.props.get(f.reportKey),n=f.requests.length;
  const result=f.ctx.mtsYdArchiveVerifyFromMenu();
  assert.equal(result.error,true);
  assert.equal(f.props.get(f.reportKey),before);
  assert.equal(f.requests.length,n);
});

test('a repeated apply repairs private link after an interrupted partial write',()=>{
  const f=fixture([item(1)],{folder:FOLDER,mutations:true});
  copy(f,1);
  f.ctx.mtsYdArchiveVerifyFromMenu();
  f.ctx.mtsYdArchiveApplyFromMenu();
  f.entries[0]['Яндекс: открыть файл']='stale-private-link';
  const prior=f.writes.filter(x=>x.column==='Яндекс: путь').length;
  const result=f.ctx.mtsYdArchiveApplyFromMenu();
  assert.equal(result.complete,true);
  assert.equal(result.totals.applied,1);
  assert.equal(f.writes.filter(x=>x.column==='Яндекс: путь').length,prior,
    'already correct target path must not be rewritten');
  assert.ok(f.entries[0]['Яндекс: открыть файл'].includes('disk%3A'));
});
