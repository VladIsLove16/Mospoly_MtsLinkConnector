'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict'),fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');
const ctx=vm.createContext({});
for(const file of ['WorkloadRegistry.js','WorkloadHistory.js','WorkloadMosRasp.js'])vm.runInContext(fs.readFileSync(path.join(__dirname,'../src',file),'utf8'),ctx);
const headers=Array.from(vm.runInContext('MTS_WORKLOAD.headers',ctx)),row=fields=>{const r=Array(headers.length).fill('');for(const [k,v] of Object.entries(fields))r[headers.indexOf(k)]=v;return r;};
const base={'Категория':'Сторонние аккаунты','Источник данных':'История конвертаций МТС','Отметка импорта':'g','Дата фактической записи':'2026-12-02 12:00:00','Дисциплина':'[Лекция] Математика','ID записи':'123'};
const bounds={from:'2026-11-25',to:'2026-12-09'};
const ev=(teacher)=>({sbj:'Математика',teacher,df:'2026-12-02',dt:'2026-12-02'});
const group=(teacher)=>({group:{dateFrom:'2026-09-01',dateTo:'2026-12-31'},grid:{'3':{'2':[ev(teacher)]}}});
const obs=ctx.mtsWfObservations_([row(base)],[['']],{generation:'g',history:bounds});
test('include actual online records without conversion jobs, normalize type prefix',()=>{
 assert.equal(obs.length,1);assert.equal(obs[0].subject,'математика');assert.equal(obs[0].teacher,'');
});
test('infer missing teacher only with unique historical match, do not treat inference as verified identity',()=>{
 const r=ctx.mtsWfResolveCandidates_(obs,{contents:{a:group('Иванов И. И.')}},bounds);
 assert.equal(r.candidates.size,1);assert.equal(r.diag.inferred,1);assert.equal([...r.candidates.values()][0].inferredOnly,true);
 const ambiguous=ctx.mtsWfResolveCandidates_(obs,{contents:{a:group('Иванов И. И.'),b:group('Петров П. П.')}},bounds);
 assert.equal(ambiguous.candidates.size,0);assert.equal(ambiguous.diag.ambiguous,1);
});
test('do not merge two teachers sharing initials',()=>{
 const input=['Иванов Иван Иванович','Иванов Илья Игоревич','Иванов И. И.'].map((teacher,i)=>({...obs[0],id:String(i),teacher}));
 const r=ctx.mtsWfResolveCandidates_(input,{contents:{}},bounds);
 assert.equal(r.candidates.size,2);assert.equal(r.diag.ambiguous,1);
});
test('recognize partner project activity recordings as partner workload observations',()=>{
 const r=ctx.mtsWfObservations_([row({...base,'Категория':'Проектная деятельность РТК ИТ','Источник данных':'МТС Записи','Преподаватель':'Иванов Иван Иванович'})],[['']],{generation:'g',history:bounds});
 assert.equal(r.length,1);assert.equal(r[0].own,true);
});
