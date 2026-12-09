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
test('window is the last 14 completed Moscow calendar days',()=>{
  const b=ctx.mtsWorkHistoryBounds_(Date.parse('2026-12-08T22:00:00Z'));
  assert.equal(b.from,'2026-11-25');assert.equal(b.to,'2026-12-08');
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
