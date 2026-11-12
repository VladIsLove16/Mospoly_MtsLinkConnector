'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict');
const fs=require('node:fs'),path=require('node:path'),vm=require('node:vm'),crypto=require('node:crypto');
const script=fs.readFileSync(path.join(__dirname,'../src/RecordingDiagnostics.js'),'utf8');
const HEADERS=['ID записи','ID конвертации','Статус конвертации',
  'МТС: диагностика','МТС: действие','МТС: проверено'];
const entry=(id,conversion,status,diagnosis='',action='')=>({
  'ID записи':String(id),'ID конвертации':String(conversion||''),
  'Статус конвертации':status,'МТС: диагностика':diagnosis,
  'МТС: действие':action,'МТС: проверено':''
});
class Sheet {
  constructor(items){
    this.rows=[HEADERS.slice(),...items.map(i=>HEADERS.map(h=>String(i[h]||'')))];
    this.writes=[];this.formulas=new Map();this.id=99;
  }
  getSheetId(){return this.id;}
  getLastRow(){return this.rows.length;}
  getLastColumn(){return HEADERS.length;}
  getRange(row,col,height=1,width=1){
    const sh=this;
    return {
      getDisplayValue:()=>String(sh.rows[row-1]?.[col-1]||''),
      getDisplayValues:()=>Array.from({length:height},(_,i)=>
        Array.from({length:width},(_,j)=>String(sh.rows[row+i-1]?.[col+j-1]||''))),
      getFormula:()=>sh.formulas.get(row+':'+col)||'',
      setValue:v=>{
        sh.writes.push({row,col,value:String(v)});
        sh.rows[row-1][col-1]=String(v);
      }
    };
  }
  record(row){return Object.fromEntries(HEADERS.map((h,i)=>[h,this.rows[row-1][i]]));}
}
function fixture({entries=[
  entry(1001,9001,'canceled'),entry(1002,9002,'failed'),
  entry(1003,'','Ошибка запуска — проверить вручную'),
  entry(1004,9004,'completed'),entry(1005,9005,'waiting')
],remote=new Map([
  ['9001',{id:9001,recordFileId:1001,state:'canceled'}],
  ['9002',{id:9002,recordFileId:1002,state:'failed',errorMessage:'Исходник поврежден'}],
  ['9004',{id:9004,recordFileId:1004,state:'completed'}],
  ['9005',{id:9005,recordFileId:1005,state:'waiting'}]
]),apiError=new Map()}={}){
  const sh=new Sheet(entries),props=new Map(),api=[],alerts=[],journal=[],
    events=[],triggers=[];
  const ui={Button:{YES:'YES',NO:'NO'},ButtonSet:{YES_NO:'YN',OK:'OK'},
    reply:'YES',alert:(...args)=>{alerts.push(args);return ui.reply;}};
  const sandbox={
    mtsRoomsNormalize_:s=>String(s).trim().toLowerCase(),
    mtsRecSheet_:()=>sh,
    mtsRecColumns_:sheet=>Object.fromEntries(sheet.rows[0]
      .map((h,i)=>[h.toLowerCase(),i+1])),
    mtsRecContext_:(sheet,row)=>({
      sh:sheet,row,
      get(name){
        const i=HEADERS.indexOf(name);
        if(i<0)throw Error('Unknown '+name);
        return sheet.getRange(row,i+1).getDisplayValue().trim();
      },
      set(name,value){
        const i=HEADERS.indexOf(name);
        if(i<0)throw Error('Unknown '+name);
        sheet.getRange(row,i+1).setValue(value);
      }
    }),
    mtsRoomsApi_:(method,endpoint)=>{
      api.push([method,endpoint]);
      assert.equal(method,'get','diagnostics may never start another conversion');
      assert.match(endpoint,/^records\/conversions\/\d+$/);
      const id=endpoint.split('/').at(-1);
      if(apiError.has(id))throw apiError.get(id);
      if(!remote.has(id))throw Error('Not found');
      return remote.get(id);
    },
    mtsRecordingAuditEvent_:(...args)=>events.push(args),
    mtsAuditWrite_:(...args)=>journal.push(args),
    SpreadsheetApp:{getUi:()=>ui},
    PropertiesService:{getScriptProperties:()=>({
      getProperty:key=>props.get(key)||'',
      setProperty:(key,v)=>props.set(key,String(v)),
      deleteProperty:key=>props.delete(key)
    })},
    Utilities:{
      DigestAlgorithm:{SHA_256:'SHA_256'},
      computeDigest:(_alg,value)=>[...crypto.createHash('sha256').update(value).digest()],
      base64EncodeWebSafe:bytes=>Buffer.from(bytes).toString('base64url'),
      getUuid:()=>'uuid',
      formatDate:()=> '2026-11-12 12:41:00'
    },
    LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock(){}})},
    ScriptApp:{
      getProjectTriggers:()=>triggers.slice(),
      deleteTrigger:t=>{const i=triggers.indexOf(t);if(i>=0)triggers.splice(i,1);},
      newTrigger:handler=>({
        timeBased(){return this;},
        after(ms){assert.equal(ms,60000);return this;},
        create(){triggers.push({getHandlerFunction:()=>handler});}
      })
    },
    Logger:{log:()=>{}}
  };
  const ctx=vm.createContext(sandbox);
  vm.runInContext(script,ctx,{filename:'RecordingDiagnostics.js'});
  return {ctx,sh,api,alerts,journal,events,triggers,props,ui,remote,apiError,
    key:'MTS_REC_DIAGNOSTICS_V1'};
}
test('inline full-sheet diagnosis flags canceled/failed and ambiguous start with no new tab or POST',()=>{
  const f=fixture();
  const original=f.sh.rows.map(row=>row.slice());
  const r=f.ctx.mtsRecDiagFromMenu();
  assert.equal(r.complete,true);
  assert.equal(r.stats.scanned,5);
  assert.equal(r.stats.problems,3);
  assert.equal(r.stats.apiChecked,2);
  assert.equal(r.stats.manual,3);
  assert.equal(r.stats.mismatch,0);
  assert.deepEqual(f.api.map(a=>a[1]),[
    'records/conversions/9001','records/conversions/9002'
  ]);
  assert.match(f.sh.record(2)['МТС: диагностика'],/canceled/);
  assert.equal(f.sh.record(2)['МТС: действие'],'Проверить вручную');
  assert.match(f.sh.record(3)['МТС: диагностика'],/Исходник поврежден/);
  assert.match(f.sh.record(4)['МТС: диагностика'],/Нет числового ID/);
  assert.equal(f.sh.record(5)['МТС: диагностика'],'');
  assert.equal(f.sh.record(6)['МТС: действие'],'');
  for(let i=0;i<original.length;i++)
    for(let j=0;j<3;j++)assert.equal(f.sh.rows[i][j],original[i][j],
      'record IDs, conversion IDs and existing status must stay unchanged');
  assert.ok(f.sh.record(2)['МТС: проверено']);
  assert.equal(f.props.has(f.key),false);
  assert.equal(f.triggers.length,0);
  assert.ok(f.journal.some(e=>e[5]==='Диагностика конвертаций'));
});
test('API completed but local canceled is flagged for status reconciliation, not changed automatically',()=>{
  const f=fixture({entries:[entry(1001,9001,'canceled')],
    remote:new Map([['9001',{id:9001,recordFileId:1001,state:'completed'}]])});
  const r=f.ctx.mtsRecDiagFromMenu();
  assert.equal(r.stats.mismatch,1);
  assert.equal(f.sh.record(2)['Статус конвертации'],'canceled');
  assert.equal(f.sh.record(2)['МТС: действие'],'Проверить конвертацию');
});
test('a wrong record ID in API response is not trusted',()=>{
  const f=fixture({entries:[entry(1001,9001,'failed')],
    remote:new Map([['9001',{id:9001,recordFileId:9999,state:'failed'}]])});
  const r=f.ctx.mtsRecDiagFromMenu();
  assert.equal(r.stats.mismatch,1);
  assert.match(f.sh.record(2)['МТС: диагностика'],/не совпадающую/);
});
test('API 403 stops without retry loop; progress and statuses remain intact',()=>{
  const err=Error('Forbidden');err.httpCode=403;
  const f=fixture({entries:[entry(1001,9001,'canceled'),entry(1002,9002,'failed')],
    apiError:new Map([['9001',err]])});
  const r=f.ctx.mtsRecDiagFromMenu();
  assert.equal(r.complete,false);
  assert.equal(r.blocked,true);
  assert.equal(f.sh.record(2)['МТС: действие'],'');
  assert.equal(f.props.has(f.key),true);
  assert.equal(f.triggers.length,0);
  assert.equal(f.api.length,1);
});
test('temporary API failure remains diagnostic-only and does not trigger conversion retry',()=>{
  const f=fixture({entries:[entry(1001,9001,'canceled')],
    apiError:new Map([['9001',Error('Timeout 503')]])});
  const r=f.ctx.mtsRecDiagFromMenu();
  assert.equal(r.complete,true);
  assert.equal(r.stats.apiError,1);
  assert.equal(f.sh.record(2)['МТС: действие'],'Повторить диагностику');
  assert.equal(f.api.length,1);
  assert.equal(f.sh.record(2)['Статус конвертации'],'canceled');
});
test('idempotent rerun leaves diagnosis unchanged but stamps the check time',()=>{
  const f=fixture();
  f.ctx.mtsRecDiagFromMenu();const before=f.events.length;
  const second=f.ctx.mtsRecDiagFromMenu();
  assert.equal(second.complete,true);
  assert.equal(second.stats.updated,0);
  assert.equal(f.events.length,before);
});
test('existing formula in a diagnosis cell is preserved and failure stops the run',()=>{
  const f=fixture({entries:[entry(1001,9001,'canceled')]});
  f.sh.formulas.set('2:4','=FORMULA()');
  const r=f.ctx.mtsRecDiagFromMenu();
  assert.equal(r.error,true);
  assert.equal(f.sh.record(2)['МТС: диагностика'],'');
  assert.equal(f.sh.record(2)['МТС: действие'],'');
});
test('automatic observation writes canceled without any extra API calls',()=>{
  const f=fixture({entries:[entry(1001,9001,'canceled')]});
  const c=f.ctx.mtsRecContext_(f.sh,2);
  assert.equal(f.ctx.mtsRecDiagObserve_(c,{state:'canceled'}).kind,'manual');
  assert.match(c.get('МТС: диагностика'),/отменена/);
  assert.equal(c.get('МТС: действие'),'Проверить вручную');
  assert.equal(f.api.length,0);
  c.set('Статус конвертации','completed');
  f.ctx.mtsRecDiagObserve_(c,{state:'completed'});
  assert.equal(c.get('МТС: диагностика'),'');
  assert.equal(c.get('МТС: действие'),'');
  assert.equal(f.api.length,0);
});
test('teacher, Yandex and conversion write paths do not call diagnostics as a retry mechanism',()=>{
  for(const file of ['src/Recordings.js','src/RecordingAutomation.js',
    'src/BulkOperations.js']){
    const body=fs.readFileSync(path.join(__dirname,'..',file),'utf8');
    assert.match(body,/mtsRecDiagObserve_/);
  }
  const body=fs.readFileSync(path.join(__dirname,'../src/RecordingDiagnostics.js'),'utf8');
  assert.doesNotMatch(body,/mtsYdSubmit_|records\/.*\/conversions.*post|mtsRecStartConversion\(/);
});
test('long manual diagnosis resumes once via dedicated trigger without skipping records',()=>{
  const entries=Array.from({length:30},(_,i)=>entry(1001+i,9001+i,'canceled'));
  const remote=new Map(entries.map((e,i)=>[
    String(9001+i),{id:9001+i,recordFileId:1001+i,state:'canceled'}
  ]));
  const f=fixture({entries,remote});
  let clock=0;f.ctx.clock=()=>{clock+=15000;return clock;};
  vm.runInContext('Date.now=clock',f.ctx);
  let r=f.ctx.mtsRecDiagFromMenu(),n=0;
  assert.equal(r.complete,false);
  assert.equal(f.triggers.length,1);
  while(!r.complete&&n++<20)r=f.ctx.mtsRecDiagContinue();
  assert.equal(r.complete,true);
  assert.equal(r.stats.scanned,30);
  assert.equal(f.api.length,30);
  assert.equal(f.triggers.length,0);
});
test('cancelled user confirmation does not call API or change cells',()=>{
  const f=fixture();f.ui.reply='NO';
  assert.equal(f.ctx.mtsRecDiagFromMenu(),undefined);
  assert.equal(f.api.length,0);
  assert.equal(f.sh.writes.length,0);
  assert.equal(f.props.has(f.key),false);
});
