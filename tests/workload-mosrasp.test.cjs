'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict'),fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');
const ctx=vm.createContext({mtsRecDurationText_:s=>String(s)});
for(const name of ['WorkloadRegistry.js','WorkloadMosRasp.js'])vm.runInContext(fs.readFileSync(path.join(__dirname,'../src/'+name),'utf8'),ctx);
const plain=x=>JSON.parse(JSON.stringify(x));
const bounds={from:'2026-12-09',to:'2027-01-31',today:'2026-12-09',weekEnd:'2026-12-15'};
const c={key:'математика\nиванов иван иванович',subject:'Математика',teacher:'Иванов Иван Иванович',category:'Партнёрские занятия',partner:'РТК ИТ',own:true};
const e={sbj:'Математика',teacher:'Иванов И. И.',df:'2026-12-09',dt:'2026-12-23',dts:'9 дек - 23 дек'};
const group=()=>({group:{dateFrom:'2026-09-01',dateTo:'2026-12-31',evening:'0'},grid:{3:{2:[e],3:[e],5:[e]}}});
test('deduplicate identical group slots and merge adjacent pairs, excluding breaks',()=>{
 const r=ctx.mtsWfExpand_({contents:{a:group(),b:group()}},new Map([[c.key,c]]),bounds);
 assert.equal(r.rows.length,6);assert.equal(r.diag.matched,9);
 assert.deepEqual(plain(r.rows.slice(0,2).map(x=>[x.day,x.start,x.seconds])),[['2026-12-09','10:40',10800],['2026-12-09','16:10',5400]]);
});
test('strict names, explicit dates, unknown recurrence and ambiguous initials',()=>{
 assert.equal(ctx.mtsWfSameName_('Иванов И. И.','Иванов Иван Иванович'),true);
 assert.equal(ctx.mtsWfSameName_('Иванов','Иванов Иван Иванович'),false);
 assert.equal(ctx.mtsWfDay_('09.12.2026 16:00:00'),'2026-12-09');
 assert.deepEqual(plain(ctx.mtsWfDates_({...e,dts:['2026-12-16']},'3',bounds.from,bounds.to)),['2026-12-16']);
 assert.throws(()=>ctx.mtsWfDates_({...e,week:'2'},'3',bounds.from,bounds.to),/чередования/);
 const other={...c,key:'other',teacher:'Иванов Илья Игоревич'};
 const r=ctx.mtsWfExpand_({contents:[group()]},new Map([[c.key,c],['other',other]]),bounds);
 assert.equal(r.rows.length,0);assert.equal(r.diag.ambiguous,3);
});
test('PD plan uses academic hours not available time slots and excludes total row',()=>{
 const r=ctx.mtsWfPdTotals_(['Учитель 1','Учитель 2',''],['40','0','40'],['10:40-12:10\n12:20-13:50','10:40-12:10',''],['14:30-16:00','',''],'плановое количество ак. часов');
 assert.equal(r.people,2);assert.equal(r.academic,40);assert.equal(r.videoHours,30);assert.equal(r.slotsPerWeek,6);assert.equal(r.unknown,0);
});
test('forecast row has no synthetic record ID and external scope is read-only',()=>{
 const row=ctx.mtsWfRow_(null,{c:{...c,own:false,category:'Сторонние преподаватели',partner:''},day:'2026-12-09',start:'10:40',seconds:5400},{generation:'g'},'mos:key');
 const headers=Array.from(vm.runInContext('MTS_WORKLOAD.headers',ctx)),get=k=>row[headers.indexOf(k)];
 assert.equal(get('Требуется наша конвертация'),'Нет');assert.equal(get('ID записи'),'');
 assert.equal(get('Инициатор поручения'),'');assert.equal(get('Состояние записи'),'Прогнозируется');
});

test('weekly PD scenario formulas respect locale and do not substitute missing inputs with zero',()=>{
 const a=ctx.mtsWfPdAverageFormulas_(';');
 assert.match(a[0],/ISNUMBER\(M1\);ISNUMBER\(P1\)/);
 assert.match(a[0],/M1\/P1;""/);
 assert.match(a[1],/ISNUMBER\(L8\);ISNUMBER\(R1\)/);
 assert.match(a[1],/L8\+R1;""/);
});
test('weekly PD summary preserves an edited plan horizon and leaves unknown plan blank',()=>{
 const data={1:['ПД: период плана, недель',5,'ПД: средние ч/нед',116.4],8:['','']};
 const sh={getRange:(r,c)=>({getValues:()=>[data[r].slice()],setValues:v=>{data[r]=v[0];},
  setNotes:()=>{},setWrap:()=>{},setBackground:()=>{},setNumberFormat:()=>{}})};
 const book={getSpreadsheetLocale:()=>'ru_RU'};
 ctx.mtsWfPdWeeklySummary_(book,sh,{unknown:0});
 assert.equal(data[1][1],5);
 assert.match(data[1][3],/M1\/P1/);
 ctx.mtsWfPdWeeklySummary_(book,sh,{unknown:1});
 assert.equal(data[1][3],'');
 data[1]=['Не трогать',7,'',''];
 assert.equal(ctx.mtsWfPdWeeklySummary_(book,sh,{unknown:0}).skipped,'Заняты ячейки O1:R1');
 assert.equal(data[1][0],'Не трогать');
});
