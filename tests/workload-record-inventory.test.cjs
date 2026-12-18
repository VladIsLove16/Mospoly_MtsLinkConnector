'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict'),fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');
const ctx=vm.createContext({mtsRecDurationText_:s=>String(s)});
vm.runInContext(['RecordingTiming.js','WorkloadRegistry.js','WorkloadHistory.js','WorkloadRecordInventory.js','WorkloadMosRasp.js','WorkloadDashboard.js'].map(x=>fs.readFileSync(path.join(__dirname,'../src',x),'utf8')).join('\n'),ctx);
const h=Array.from(vm.runInContext('MTS_WORKLOAD.headers',ctx)),at=k=>h.indexOf(k),blank=()=>Array(h.length).fill('');
const accounts={valid:true,ids:new Map([['10','own@example.org']]),emails:new Map([['own@example.org','10']]),localIds:new Set(),localEmails:new Set()};
const r=()=>ctx.mtsWrRecord_({id:22,name:'Math',createAt:'2026-12-09 12:00:00',eventSession:{id:33,createUser:{id:20,email:'outside@example.org'}}},{from:'2026-11-25',to:'2026-12-09'});
const meta={owner:'',ownerId:'',seconds:3600,subject:'Math',errors:0};
test('record inventory has independent pagination and preserves no-job uncertainty',()=>{
 assert.match(ctx.mtsWrPagePath_('2026-11-25','2026-12-09',25),/offset=25&limit=500$/);
 const n=ctx.mtsWorkHistoryNote_('','g'),out=ctx.mtsWrApply_(blank(),r(),n,meta,accounts,'g');
 assert.equal(out[at('ID записи')],'22');assert.equal(out[at('Аккаунт')],'outside@example.org');
 assert.equal(out[at('Категория')],'Сторонние аккаунты');assert.equal(out[at('Статус конвертации')],'Не подтверждена историей');
 assert.equal(out[at('Требуется наша конвертация')],'Нет');assert.match(n.ownerRole,/Создатель сессии/);
});
test('original owner takes precedence over organizer; local operational status preserved',()=>{
 const old=blank();old[at('Источник данных')]='МТС Записи';old[at('Статус конвертации')]='completed';old[at('ID записи')]='22';
 const n=ctx.mtsWorkHistoryNote_('','g');
 const out=ctx.mtsWrApply_(old,r(),n,{...meta,owner:'own@example.org',ownerId:'10'},accounts,'g');
 assert.equal(out[at('Статус конвертации')],'completed');assert.equal(out[at('Аккаунт')],'own@example.org');
 assert.equal(n.ownerRole,'Владелец файла');assert.equal(n.ownerScope,'В списке МТС Аккаунты');
});
test('latency deduplicates jobs, excludes waiting and distinguishes elapsed from video hours',()=>{
 const row=blank();row[at('Длительность записи, с')]='3600';
 const note='MTS_HISTORY_V1:'+JSON.stringify({generation:'g',jobs:{a:{state:'completed',started:'2026-12-01T10:00:00Z',end:'2026-12-01T12:00:00Z'},b:{state:'waiting',started:'2026-12-01T10:00:00Z'}}});
 const x=ctx.mtsWdLatency_([row,row],[[note],[note]],'g');
 assert.equal(x.n,1);assert.equal(x.video,1);assert.equal(x.elapsed,2);assert.equal(x.median,2);
});

test('short page is not treated as exhausted; cursor advances by consumed records and resumes after upgrade',()=>{
 const state={generation:'g',history:{from:'2026-11-25',to:'2026-12-09'},recordScan:{offset:250,seen:250,valid:250,skipped:0,metadataErrors:0}};
 let calls=[],saved=[],notes=[];
 ctx.mtsRoomsApi_=(_method,path)=>{calls.push(path);return calls.length===1?[{id:22,name:'Math',createAt:'2026-12-09 12:00:00',eventSession:{id:33,createUser:{id:20,email:'outside@example.org'}}}]:[];};
 ctx.mtsRoomsItems_=x=>x;
 ctx.mtsWorkHistoryMeta_=()=>meta;
 ctx.SpreadsheetApp={flush:()=>{}};
 const sh={getLastRow:()=>9,getMaxRows:()=>1000,getRange:()=>({setNumberFormat:()=>{},setValues:x=>saved.push(x),setNotes:x=>notes.push(x)})};
 ctx.mtsWrPage_(sh,state,accounts);
 assert.equal(state.recordScan.offset,251);assert.equal(state.recordScan.done,false);
 assert.equal(saved[0][0][at('ID записи')],'22');assert.equal(notes.length,1);
 ctx.mtsWrPage_(sh,state,accounts);
 assert.equal(state.recordScan.done,true);assert.match(calls[0],/offset=250&limit=500$/);assert.match(calls[1],/offset=251&limit=500$/);
});


test('manual conversion yields inside a 500-record page, commits consumed rows and resumes from exact offset',()=>{
 const state={generation:'g',history:{from:'2026-11-25',to:'2026-12-09'}};
 const records=Array.from({length:500},(_,i)=>({id:22+i,name:'Math',createAt:'2026-12-09 12:00:00',eventSession:{id:33,createUser:{id:20,email:'outside@example.org'}}}));
 const saved=[],notes=[],calls=[];
 ctx.mtsRoomsApi_=(_method,path)=>{calls.push(path);return records.slice(Number(path.match(/offset=(\d+)/)[1]));};
 ctx.mtsRoomsItems_=x=>x;ctx.mtsWorkHistoryMeta_=()=>meta;ctx.SpreadsheetApp={flush:()=>{}};
 const sh={getLastRow:()=>9+saved.length,getMaxRows:()=>1000,
   getRange:()=>({setNumberFormat:()=>{},setValues:x=>saved.push(...x),setNotes:x=>notes.push(...x),
     getDisplayValues:()=>saved.slice(),getNotes:()=>notes.slice()})};
 let probes=0;
 ctx.mtsWrPage_(sh,state,accounts,Date.now()+60000,()=>++probes===2);
 assert.equal(state.recordScan.offset,2);assert.equal(state.recordScan.seen,2);
 assert.equal(state.recordScan.done,false);assert.equal(state.recordScan.previous,'');
 assert.deepEqual(saved.map(x=>x[at('ID записи')]),['22','23']);
 ctx.mtsWrPage_(sh,state,accounts,Date.now()+60000,()=>false);
 assert.equal(state.recordScan.offset,500);assert.equal(state.recordScan.done,false);
 assert.equal(saved.length,500);assert.equal(new Set(saved.map(x=>x[at('ID записи')])).size,500);
 assert.deepEqual(saved.map(x=>x[at('ID записи')]),records.map(x=>String(x.id)));
 assert.match(calls[1],/offset=2&limit=500$/);
 ctx.mtsWrPage_(sh,state,accounts);assert.equal(state.recordScan.done,true);
 assert.match(calls[2],/offset=500&limit=500$/);
});
