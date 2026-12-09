'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict'),fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');
const ctx=vm.createContext({Utilities:{formatDate:d=>new Date(d.getTime()+10800000).toISOString().slice(0,10)}});
for(const p of ['RecordingTiming.js','WorkloadRegistry.js','WorkloadHistory.js','WorkloadMosRasp.js','WorkloadDashboard.js'])vm.runInContext(fs.readFileSync(path.join(__dirname,'../src',p),'utf8'),ctx);
test('daily history separates requests and completions, excludes today from averages and deduplicates jobs',()=>{
 const h=Array.from(vm.runInContext('MTS_WORKLOAD.headers',ctx)),row=Array(h.length).fill('');
 row[h.indexOf('Длительность записи, с')]='7200';
 const ext='Вне списка МТС Аккаунты';
 const jobs={a:{state:'completed',day:'2026-12-01',end:'2026-12-02T22:00:00Z',accountScope:ext},b:{state:'waiting',day:'2026-12-09',accountScope:ext},c:{state:'completed',day:'2026-12-08',end:'2026-12-09T08:00:00Z',accountScope:'В списке МТС Аккаунты'}};
 const note='MTS_HISTORY_V1:'+JSON.stringify({generation:'g',jobs});
 const r=ctx.mtsWdDailyConversion_([row,row],[[note],[note]],'g','2026-12-09');
 assert.equal(r.data.length,15);assert.equal(r.sum[0],1);assert.equal(r.sum[1],2);
 assert.equal(r.sum[2],1);assert.equal(r.sum[3],2);assert.equal(r.sum[4],2);assert.equal(r.sum[5],4);
 assert.equal(r.sum[6],1);assert.equal(r.sum[7],2);
 assert.equal(r.data[14][1][0],1);assert.equal(r.data[14][1][6],1);
 assert.equal(r.data.find(([day])=>day==='2026-12-03')[1][7],2);
});

test('direction totals exclude finite archive and commission jobs from recurring inputs',()=>{
 const h=Array.from(vm.runInContext('MTS_WORKLOAD.headers',ctx)),row=(category,partner,own)=>{const a=Array(h.length).fill('');
 for(const [k,v] of Object.entries({'Категория':category,'Партнёр / проект':partner,'Требуется наша конвертация':own,'Длительность записи, с':'3600'}))a[h.indexOf(k)]=v;return a;};
 const rows=[row('Партнёрские занятия','РТК ИТ','Да'),row('Проектная деятельность РТК ИТ','РТК ИТ','Да'),row('Архив ДПО 2025','','Да'),row('Комиссионные записи','','Да'),row('Сторонние аккаунты','','Нет')];
 const notes=rows.map((_,i)=>['MTS_HISTORY_V1:'+JSON.stringify({generation:'g',jobs:{[i]:{day:'2026-12-08',state:'completed',end:'2026-12-08T10:00:00Z',accountScope:i===4?'Вне списка МТС Аккаунты':'В списке МТС Аккаунты'}}})]);
 const r=ctx.mtsWdDirections_(rows,notes,'g','2026-12-09');
 assert.deepEqual(Array.from(r.hours),[1,1,0,1,1,1,0]);assert.equal(r.done,5);
});
