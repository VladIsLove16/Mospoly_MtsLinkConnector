'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');
const source=name=>fs.readFileSync(path.join(__dirname,'../src/'+name),'utf8');
const ctx=vm.createContext({});
vm.runInContext(['RecordingTiming.js','WorkloadRegistry.js','WorkloadHistory.js','WorkloadMosRasp.js','WorkloadDashboard.js'].map(source).join('\n'),ctx);
const headers=Array.from(vm.runInContext('MTS_WORKLOAD.headers',ctx)),at=k=>headers.indexOf(k);
function row(o={}){
 const r=Array(headers.length).fill('');
 for(const [k,v] of Object.entries({'Ключ реестра':'record:1','Источник данных':'МТС Записи','Категория':'Партнёрские занятия','Требуется наша конвертация':'Да','Отметка импорта':'g','ID записи':'1','Дата фактической записи':'2026-12-01 10:00:00','Длительность записи, с':'3600','Статус конвертации':'completed',...o}))r[at(k)]=v;
 return r;
}
const collect=rows=>ctx.mtsWdCollect_(rows,rows.map(()=>['']),{generation:'g',history:{done:true}},'2026-12-09');
test('partner inflow includes both completed and incomplete recordings by actual date, not just jobs',()=>{
 const x=collect([row(),row({'Ключ реестра':'record:2','ID записи':'2','Статус конвертации':'waiting','Дата фактической записи':'2026-12-05 10:00:00','Длительность записи, с':'7200'}),row({'Ключ реестра':'record:3','ID записи':'3','Статус конвертации':'waiting','Дата фактической записи':'2026-12-05 10:00:00','Длительность записи, с':''})]);
 assert.equal(x.groups[0][1],1);assert.equal(x.groups[0][4],2);assert.equal(x.groups[0][8],1);
 assert.equal(x.history[0],1);assert.equal(x.history[1],2);
 assert.equal(x.partnerCounts[1].incomplete,2);assert.equal(x.partnerCounts[1].unknown,1);
});
test('future plans enter dated arrivals, not initial backlog; matched and stale forecasts excluded',()=>{
 const commission=row({'Ключ реестра':'link:future','Источник данных':'Комиссионные записи','Категория':'Комиссионные записи','ID записи':'','Длительность записи, с':'','Плановая дата занятия':'2026-12-10','Плановая длительность':'01:30:00','Статус конвертации':''});
 const mos=row({'Ключ реестра':'mos:future','Источник данных':'MosRasp','ID записи':'','Длительность записи, с':'','Плановая дата занятия':'2026-12-15','Плановая длительность':'01:30:00','Статус конвертации':'','Состояние записи':'Прогнозируется'});
 const stale=mos.slice();stale[at('Отметка импорта')]='old';
 const matched=mos.slice();matched[at('Состояние записи')]='Сопоставлена с фактической записью';
 const x=collect([commission,mos,stale,matched]);
 assert.equal(x.groups[3][4],0);assert.equal(x.groups[3][7],1.5);
 assert.equal(x.dated.length,2);assert.equal(x.dated[0][1],1.5);assert.equal(x.dated[1][2],1.5);
});
