'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');
const source=name=>fs.readFileSync(path.join(__dirname,'../src/'+name),'utf8');
const ctx=vm.createContext({
  Utilities:{formatDate:(d,_tz,fmt)=>{const s=new Date(d.getTime()+3*3600000).toISOString();return fmt==='yyyy-MM-dd'?s.slice(0,10):s.slice(0,19).replace('T',' ');}},
  mtsRecDurationText_:sec=>String(sec)
});
vm.runInContext(source('RecordingTiming.js')+'\n'+source('WorkloadRegistry.js')+'\n'+source('WorkloadHistory.js'),ctx);
const headers=Array.from(vm.runInContext('MTS_WORKLOAD.headers',ctx)),at=k=>headers.indexOf(k);
const blank=()=>Array(headers.length).fill('');
const job=(id=11,rid=22,state='completed')=>ctx.mtsWorkHistoryJob_({
  id,fileSystem:{createAt:'2026-12-01T10:00:00+03:00',user:{name:'Not lecturer'}},
  convertedAt:'2026-12-01T12:00:00+03:00',state,progress:100,
  recordFile:{id:rid,eventSession:{id:33,name:'Math',description:'Teacher name'}}
},{from:'2026-11-25',to:'2026-12-08'});
const meta={subject:'Math',teacher:'Teacher name',date:'2026-12-01 09:00:00',seconds:5400,size:200,errors:0};
test('window includes today and the last 14 completed Moscow calendar days',()=>{
  const b=ctx.mtsWorkHistoryBounds_(Date.parse('2026-12-08T22:00:00Z'));
  assert.equal(b.from,'2026-11-25');assert.equal(b.to,'2026-12-09');
});
test('job requires original, session and conversion identities; no teacher inference from submitter',()=>{
  const j=job();assert.equal(j.teacher,'Teacher name');
  assert.equal(j.day,'2026-12-01');assert.equal(j.rid,'22');
  assert.equal(ctx.mtsWorkHistoryJob_({id:11,recordFile:{id:22}},{from:'2026-11-25',to:'2026-12-08'}),null);
  assert.equal(ctx.mtsWorkHistoryJob_({id:11,createAt:'2026-12-09T01:00:00Z',recordFile:{id:22,eventSession:{id:33}}},{from:'2026-11-25',to:'2026-12-08'}),null);
});
test('two attempts and replay remain one record; latest status selected; notes reset per window',()=>{
  const note=ctx.mtsWorkHistoryNote_('','run');
  let r=ctx.mtsWorkHistoryApply_(blank(),job(11),note,meta,'run');
  const next=job(12,22,'waiting');next.started='2026-12-02T10:00:00Z';
  r=ctx.mtsWorkHistoryApply_(r,next,note,meta,'run');
  r=ctx.mtsWorkHistoryApply_(r,job(11),note,meta,'run');
  assert.equal(Object.keys(note.jobs).length,2);
  assert.equal(r[at('ID конвертации')],'12');
  assert.equal(r[at('Требуется наша конвертация')],'Нет');
  assert.equal(r[at('Инициатор поручения')],'');
  assert.equal(r[at('Яндекс: открыть файл')],'');
  assert.equal(r[at('Ключ реестра')],'record:22');
  const newNote=ctx.mtsWorkHistoryNote_('MTS_HISTORY_V1:'+JSON.stringify(note),'next');
  assert.equal(Object.keys(newNote.jobs).length,0);
});
test('local source remains authoritative even if history has another conversion ID',()=>{
  const r=blank();r[at('Источник данных')]='МТС Записи';r[at('ID записи')]='22';r[at('ID сессии')]='33';r[at('ID конвертации')]='99';
  r[at('Требуется наша конвертация')]='Да';r[at('Инициатор поручения')]='Григорий Николаевич';r[at('Статус конвертации')]='waiting';
  const n=ctx.mtsWorkHistoryNote_('','run'),out=ctx.mtsWorkHistoryApply_(r,job(),n,meta,'run');
  assert.equal(out[at('ID конвертации')],'99');assert.equal(out[at('Статус конвертации')],'waiting');
  assert.equal(out[at('Длительность записи, с')],5400);assert.equal(out[at('Инициатор поручения')],'Григорий Николаевич');
  assert.equal(Object.keys(n.jobs).length,1);
  r[at('ID сессии')]='44';assert.throws(()=>ctx.mtsWorkHistoryApply_(r,job(),n,meta,'run'),/не совпадает/);
});
test('external history row can be adopted by a later verified local source, with correct ownership classification',()=>{
  const r=ctx.mtsWorkHistoryApply_(blank(),job(),ctx.mtsWorkHistoryNote_('','run'),meta,'run');
  const item={key:'record:22',name:'МТС Записи',number:3,rid:'22',category:'Партнёрские занятия',partner:'РТК ИТ',initiator:'Григорий Николаевич',values:{'Источник данных':'МТС Записи','Требуется наша конвертация':'Да'}};
  const out=ctx.mtsWorkloadMerge_(r,item,'next');
  assert.equal(out[at('Категория')],'Партнёрские занятия');assert.equal(out[at('Требуется наша конвертация')],'Да');
  assert.equal(out[at('Инициатор поручения')],'Григорий Николаевич');
});

test('from-only history scan uses local window and a distinct completed fallback',()=>{
 const s={history:{version:2,from:'2026-11-25',to:'2026-12-08',mode:'all',page:1,seen:0,skipped:0}};
 const b=ctx.mtsWorkHistoryInit_(s);
 assert.equal(ctx.mtsWorkHistoryPath_(b),'converted-records?from=2026-11-25&isUncompleted=true&perPage=25&page=1');
 ctx.mtsWorkHistoryAdvance_(b,[],'');
 assert.equal(b.mode,'completedProbe');assert.equal(b.page,1);assert.equal(b.done,false);
 assert.equal(ctx.mtsWorkHistoryPath_(b),'converted-records?from=2026-11-25&isUncompleted=false&perPage=25&page=1');
 ctx.mtsWorkHistoryAdvance_(b,[],'');assert.equal(b.done,true);
});
test('completed history in the first response does not skip the completed-only pass',()=>{
 const b={mode:'all',page:1,seen:0};
 ctx.mtsWorkHistoryObserve_(b,{state:'completed'},job());
 ctx.mtsWorkHistoryAdvance_(b,[{}],'1');
 assert.equal(b.completed,1);assert.equal(b.valid,1);assert.equal(b.done,false);
 assert.equal(b.mode,'completedProbe');assert.equal(b.page,1);
});
test('zero or partial history cannot be presented as complete coverage',()=>{
 const ids=new Map([['1','22']]),expected=new Set(['1','2']);
 assert.equal(ctx.mtsWorkHistoryCoverage_(expected,new Map(),{valid:0}).status,'Нет подтверждённых данных');
 const result=ctx.mtsWorkHistoryCoverage_(expected,ids,{valid:1});
 assert.equal(result.status,'Неполная история');assert.equal(result.missing,1);
 assert.equal(ctx.mtsWorkHistoryCoverage_(new Set(['1']),ids,{valid:1}).status,'Сверено с локальными ID');
 assert.equal(ctx.mtsWorkHistoryCoverage_(new Set(),ids,{valid:1}).status,'Полнота не проверена');
});
test('coverage dates use Moscow day and distinguish rejected metadata from out-of-window jobs',()=>{
 assert.equal(ctx.mtsWorkHistoryLocalDay_('01.12.2026 10:00:00'),'2026-12-01');
 assert.equal(ctx.mtsWorkHistoryLocalDay_('2026-12-08T22:00:00Z'),'2026-12-09');
 const b={};
 ctx.mtsWorkHistoryObserve_(b,{id:1,state:'completed'},null);
 ctx.mtsWorkHistoryObserve_(b,{id:2,state:'waiting',recordFile:{id:3,eventSession:{id:4}}},null);
 ctx.mtsWorkHistoryObserve_(b,{id:3,state:'completed',createAt:'2026-12-09T00:00:00Z',recordFile:{id:4,eventSession:{id:5}}},null);
 assert.equal(b.diagnostics.missingIdentity,1);assert.equal(b.diagnostics.missingTime,1);assert.equal(b.diagnostics.outsideWindow,1);
});

test('account identity distinguishes configured, related, external and missing accounts',()=>{
 const accounts={valid:true,ids:new Map([['10','own@example.org']]),emails:new Map([['own@example.org','10']]),localIds:new Set(['20']),localEmails:new Set(['related@example.org'])};
 const payload={id:11, fileSystem:{createAt:'2026-12-09T10:00:00+03:00',user:{id:30,email:'fem@example.org'}},state:'waiting',recordFile:{id:22,eventSession:{id:33,name:'Math'}}};
 const bounds={from:'2026-11-25',to:'2026-12-09'};
 const j=ctx.mtsWorkHistoryJob_(payload,bounds,accounts);
 assert.equal(j.accountId,'30');assert.equal(j.accountLabel,'fem@example.org');assert.equal(j.teacher,'');
 const row=ctx.mtsWorkHistoryApply_(blank(),j,ctx.mtsWorkHistoryNote_('','run'),meta,'run');
 assert.equal(row[at('Категория')],'Сторонние аккаунты');
 assert.equal(row[at('Аккаунт конвертации')],'fem@example.org');
 assert.equal(row[at('ID аккаунта конвертации')],'30');
 assert.equal(row[at('Аккаунт')],''); // never assume conversion account is record owner
 assert.equal(row[at('Требуется наша конвертация')],'Нет');
 for(const [user,category] of [
   [{id:10,email:'own@example.org'},'Наш аккаунт вне реестров'],
   [{id:20,email:'related@example.org'},'Связанный аккаунт вне реестров'],
   [{email:'fem@example.org'},'Вне реестров — аккаунт не подтверждён'],
   [{id:30,email:'own@example.org'},'Вне реестров — аккаунт не подтверждён']
 ]){
   payload.fileSystem.user=user;
   const a=ctx.mtsWorkHistoryJob_(payload,bounds,accounts);
   assert.equal(ctx.mtsWorkHistoryApply_(blank(),a,ctx.mtsWorkHistoryNote_('','run'),meta,'run')[at('Категория')],category);
 }
});
test('completed job can be included by completion date even if its start precedes the reporting window',()=>{
 const a=ctx.mtsWorkHistoryJob_({id:11,fileSystem:{createAt:'2026-11-24T10:00:00+03:00'},convertedAt:'2026-11-25T01:00:00+03:00',state:'completed',recordFile:{id:22,eventSession:{id:33}}},{from:'2026-11-25',to:'2026-12-09'});
 assert.equal(a.day,'2026-11-24');
 assert.equal(a.state,'completed');
});
test('local history must match the displayed conversion ID before assigning account',()=>{
 const r=blank();r[at('Источник данных')]='МТС Записи';r[at('ID записи')]='22';r[at('ID сессии')]='33';r[at('ID конвертации')]='99';
 const j=job();j.accountId='30';j.accountLabel='external@example.org';j.accountScope='Вне списка МТС Аккаунты';
 const out=ctx.mtsWorkHistoryApply_(r,j,ctx.mtsWorkHistoryNote_('','run'),meta,'run');
 assert.equal(out[at('Аккаунт конвертации')],'');
 r[at('ID конвертации')]='11';
 const out2=ctx.mtsWorkHistoryApply_(r,j,ctx.mtsWorkHistoryNote_('','run'),{...meta,owner:'owner@example.org',ownerId:'10'},'run');
 assert.equal(out2[at('Аккаунт')],'owner@example.org');assert.equal(out2[at('Аккаунт конвертации')],'external@example.org');
});
test('mixed conversion accounts for the same recording are not classified as external',()=>{
 const n=ctx.mtsWorkHistoryNote_('','run');
 const a=job(11);a.accountId='30';a.accountScope='Вне списка МТС Аккаунты';
 const b=job(12);b.accountId='10';b.accountScope='В списке МТС Аккаунты';
 const first=ctx.mtsWorkHistoryApply_(blank(),a,n,meta,'run');
 const next=ctx.mtsWorkHistoryApply_(first,b,n,meta,'run');
 assert.equal(next[at('Категория')],'Вне реестров — аккаунт не подтверждён');
 assert.equal(Object.keys(n.jobs).length,2);
});
