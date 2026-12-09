'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict'),fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');
const c=vm.createContext({});
for(const p of ['WorkloadRegistry.js','WorkloadMosRasp.js'])vm.runInContext(fs.readFileSync(path.join(__dirname,'../src',p),'utf8'),c);
const bounds={from:'2026-12-10',to:'2027-01-31'};
const event=(sbj,teacher)=>({sbj,teacher,df:'2026-12-01',dt:'2026-12-21'});
const group=(events)=>({group:{dateFrom:'2026-12-01',dateTo:'2026-12-21'},grid:{'1':{'2':events}}});
test('PD roster checks future dated slots without requiring existing MTS recordings and deduplicates groups',()=>{
 const source={names:['Иванов Иван Иванович','Замена: Петров Пётр','Сидоров Сидор Сидорович'],plans:['16','24','0']};
 const p=event('Проектная деятельность','Иванов И. И.'),q=event('Проектная деятельность. Тестирование','Петров Петр Петрович');
 const r=c.mtsWfPdSchedule_({contents:{a:group([p]),b:group([p]),c:group([q]),d:group([event('Математика','Иванов И. И.'),event('Проектная деятельность','Сидоров Сидор Сидорович')])}},source,bounds);
 assert.equal(r.roster,2);assert.equal(r.matched,2);assert.equal(r.matchedHours,6);assert.equal(r.days.length,2);
 assert.equal(r.days[0][0],'2026-12-14');assert.equal(r.days[0][1],3);
});
test('two-word names with competing patronymics are not used to invent schedule',()=>{
 const r=c.mtsWfPdSchedule_({contents:{a:group([event('Проектная деятельность','Петров Петр Петрович'),event('Математика','Петров Петр Иванович')])}},{names:['Петров Пётр'],plans:['24']},bounds);
 assert.equal(r.matched,0);assert.equal(r.matchedHours,0);assert.equal(r.unmatchedPlanHours,18);
});
