'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const path=require('node:path');
const vm=require('node:vm');
const crypto=require('node:crypto');
function fixture({count=24,selected=null,advance=0,failAt=0}={}){
  const props=new Map(),triggers=[],audits=[],created=[],reports=[];
  const headings=['дисциплина','преподаватель','почта преподавателя','почта менеджеров преподавателя','ссылка','дата создания','аккаунт','партнер'];
  const values=Array.from({length:count},(_,i)=>['Дисциплина '+(i+2),'Преподаватель','teacher@example.edu','','','','','Партнёр']);
  let clock=1000000,activeSheet,blocked=false;
  class FakeDate extends Date{static now(){return clock;}}
  const sh={getName:()=> 'Исходный лист',getSheetId:()=>7,getLastRow:()=>values.length+1,getLastColumn:()=>headings.length,
    getRange:(row,col,n=1,m=1)=>({
      getDisplayValues:()=>Array.from({length:n},(_,i)=>(row+i===1?headings:values[row+i-2]||[]).slice(col-1,col-1+m)),
      getDisplayValue:()=>String((row===1?headings:values[row-2]||[])[col-1]||'')
    })
  };
  activeSheet=sh;
  const book={getId:()=> 'book',getSheets:()=>[sh],getActiveSheet:()=>activeSheet};
  const ctx=vm.createContext({
    Date:FakeDate,Logger:{log:()=>{}},
    MTS_ROOMS:{columns:headings.slice(0,7),outputColumns:['ссылка','дата создания','аккаунт']},
    MTS_REC:{sheetName:'МТС Записи'},
    PropertiesService:{getScriptProperties:()=>({getProperty:k=>props.get(k)||null,setProperty:(k,v)=>props.set(k,v),deleteProperty:k=>props.delete(k)})},
    ScriptApp:{getProjectTriggers:()=>triggers.slice(),deleteTrigger:t=>triggers.splice(triggers.indexOf(t),1),
      newTrigger:name=>({timeBased:()=>({after:ms=>({create:()=>{const t={ms,getHandlerFunction:()=>name};triggers.push(t);return t;}})})})},
    SpreadsheetApp:{getActiveSpreadsheet:()=>book,getActiveSheet:()=>activeSheet,openById:id=>{assert.equal(id,'book');return book;}},
    Utilities:{getUuid:()=> 'job-'+clock,DigestAlgorithm:{SHA_256:'sha'},computeDigest:(_a,b)=>crypto.createHash('sha256').update(b).digest(),base64EncodeWebSafe:b=>b.toString('base64url')},
    mtsRoomsSnapshot_:()=>({counts:new Map()}),mtsRoomsChooseOwner_:()=>({id:'owner'}),
    mtsRoomsCreateRow_:(_sh,d)=>{if(d.row===failAt)throw Error('uncertain POST');created.push(d.row);values[d.row-2][4]='https://example.test/'+d.row;values[d.row-2][6]='owner@example.edu';clock+=advance;return true;},
    mtsMeetingCreateMissing_:d=>[!d.title?'дисциплина':null,!d.description?'преподаватель':null,!d.teacherEmails.length?'почта преподавателя':null].filter(Boolean),
    mtsMeetingCreateAudit_:(...a)=>audits.push(a)
  });
  for(const name of ['Sheets.js','BulkOperations.js'])vm.runInContext(fs.readFileSync(path.resolve(__dirname,'../src/'+name),'utf8'),ctx);
  ctx.mtsRoomsReadState_=()=>null;
  ctx.mtsBulkRows_=()=>selected||Array.from({length:count},(_,i)=>i+2);
  ctx.mtsBulkConfirm_=()=>true;
  ctx.mtsBulkUi_=(_a,b)=>reports.push(b);
  ctx.mtsBulkReport_=(_a,b)=>reports.push(b);
  ctx.mtsBulkError_=e=>{throw e;};
  ctx.mtsBulkLock_=fn=>{if(blocked)throw Error('busy');return fn();};
  return {ctx,values,created,props,triggers,reports,audits,
    get job(){return ctx.mtsBulkCreateRead_();},
    switchSheet(){activeSheet={getSheetId:()=>99};},
    block(v){blocked=v;},advance(v){advance=v;}};
}
test('manual creation has no ten-row cap when time remains',()=>{
  const f=fixture({count:24});
  const result=f.ctx.mtsBulkCreateAll();
  assert.equal(result.job.status,'complete');
  assert.equal(f.created.length,24);
  assert.equal(f.triggers.length,0);
  assert.equal(result.stats['Создано'],24);
});
test('time-limited job resumes the original noncontiguous selection on its original sheet',()=>{
  const selected=[2,4,8,11,15,20];
  const f=fixture({selected,advance:100000});
  const one=f.ctx.mtsBulkCreateSelected();
  assert.deepEqual(f.created,[2,4]);
  assert.equal(one.job.status,'pending');
  assert.equal(one.job.cursor,2);
  assert.equal(f.triggers.length,1);
  assert.equal(f.triggers[0].ms,60000);
  f.switchSheet();
  f.ctx.mtsBulkCreateContinue();
  assert.deepEqual(f.created,[2,4,8,11]);
  assert.equal(f.job.cursor,4);
  f.ctx.mtsBulkCreateContinue();
  assert.deepEqual(f.created,selected);
  assert.equal(f.job.status,'complete');
  assert.equal(f.job.stats['Создано'],6);
  assert.equal(f.triggers.length,0);
});
test('lock contention reschedules exactly one continuation without advancing cursor',()=>{
  const f=fixture({advance:100000});
  f.ctx.mtsBulkCreateAll();
  f.block(true);
  assert.equal(f.ctx.mtsBulkCreateContinue().busy,true);
  assert.equal(f.job.cursor,2);
  assert.equal(f.triggers.length,1);
  f.block(false);
  f.advance(0);
  f.ctx.mtsBulkCreateContinue();
  assert.equal(f.job.status,'complete');
});
test('uncertain API error stops and does not schedule another POST',()=>{
  const f=fixture({failAt:4});
  f.ctx.mtsBulkCreateAll();
  assert.deepEqual(f.created,[2,3]);
  assert.equal(f.job.status,'error');
  assert.equal(f.job.cursor,2);
  assert.match(f.job.lastError,/uncertain POST/);
  assert.equal(f.triggers.length,0);
  f.ctx.mtsBulkCreateContinue();
  assert.deepEqual(f.created,[2,3]);
});
test('changed row identity stops continuation instead of creating a different meeting',()=>{
  const f=fixture({advance:100000});
  f.ctx.mtsBulkCreateAll();
  f.values[2][0]='Другая дисциплина';
  f.ctx.mtsBulkCreateContinue();
  assert.equal(f.job.status,'error');
  assert.match(f.job.lastError,/Состав или порядок/);
  assert.deepEqual(f.created,[2,3]);
  assert.equal(f.triggers.length,0);
});
test('pause preserves cursor; resume schedules a single continuation; already filled row is skipped',()=>{
  const f=fixture({advance:100000});
  f.ctx.mtsBulkCreateAll();
  f.ctx.mtsBulkCreatePause_();
  assert.equal(f.triggers.length,0);
  f.ctx.mtsBulkCreateContinue();
  assert.equal(f.job.cursor,2);
  f.values[2][4]='https://example.test/existing';
  f.ctx.mtsBulkCreateResume_();
  assert.equal(f.triggers.length,1);
  f.advance(0);
  f.ctx.mtsBulkCreateContinue();
  assert.equal(f.job.status,'complete');
  assert.equal(f.created.includes(4),false);
  assert.equal(f.job.stats['Уже со ссылкой / пустые'],1);
});
