'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict'),fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');
const c=vm.createContext({mtsWorkloadNorm_:s=>String(s||'').toLowerCase().replace(/ё/g,'е').trim()});
for(const n of ['WorkloadMosRasp.js','RecordingReportDocx.js','RecordingReportMonth.js','RecordingReportSchedule.js'])vm.runInContext(fs.readFileSync(path.join(__dirname,'../src',n),'utf8'),c);
test('group IDs are exact, never guessed from abbreviated groups or time slots',()=>{
 assert.deepEqual(Array.from(c.mtsReportScheduleGroupIds_(['241-331,332, 241-339','9:00-10:30','251-3210\nпонедельник'])),['241-331','241-339','251-3210']);
});
test('historical group endpoint confirms exact teacher subject and dates',()=>{
 const pair={teacher:'Иванов Иван Иванович',subject:'Базы данных'},key=c.mtsReportPair_(pair);
 const payload={group:{title:'241-331',dateFrom:'2026-09-01',dateTo:'2026-12-31',evening:'0'},grid:{'4':{'1':[{sbj:'Базы данных',teacher:'Иванов И. И.',df:'2026-11-05',dt:'2026-11-05'}]}}};
 const response={getResponseCode:()=>200,getContentText:()=>JSON.stringify(payload)};
 const result=c.mtsReportScheduleFetch_('241-331',response,{from:'2026-11-01',to:'2026-11-30'},new Map([[key,pair]]));
 assert.equal(result.rows.length,1);assert.equal(result.rows[0].day,'2026-11-05');assert.equal(result.partial,false);
 assert.throws(()=>c.mtsReportScheduleFetch_('241-332',response,{from:'2026-11-01',to:'2026-11-30'},new Map([[key,pair]])),/не соответствует/);
});
test('schedule patch appends only verified dates, preserves all decision fields on existing rows',()=>{
 const pair={teacher:'Иванов Иван Иванович',subject:'Базы данных'},key=c.mtsReportPair_(pair),k=key+'\n2026-11-05';
 const old=['Иванов Иван Иванович','Базы данных','2026-11-05','Да','','','','','','','','Нет','Да','manual'];
 const p=c.mtsReportSchedulePatch_(new Map([[k,old]]),new Map([[key,pair]]),new Map([[k,new Set(['241-331'])],[key+'\n2026-11-12',new Set(['241-331'])]]));
 assert.equal(p.updates.length,1);assert.equal(p.additions[0].row[3],'Нет');assert.equal(p.additions[0].row[5],'Да');assert.equal(p.additions[0].row[11],'');assert.equal(old[13],'manual');
});
