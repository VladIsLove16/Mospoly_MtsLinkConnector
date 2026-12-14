'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict'),fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');
const c=vm.createContext({});vm.runInContext(fs.readFileSync(path.join(__dirname,'../src/RecordingReportDocx.js'),'utf8'),c);
test('date-level highlight does not mark unhighlighted dates or highlighted breaks',()=>{
 const r=c.mtsReportMarkedDates_([{text:'03.11.2026',yellow:true},{text:'\n',yellow:true},{text:'06.11.2026\n10.11.',yellow:false},{text:'2026',yellow:true}]);
 assert.equal(JSON.stringify(r),JSON.stringify([{date:'2026-11-03',yellow:true},{date:'2026-11-06',yellow:false},{date:'2026-11-10',yellow:true}]));
});
test('report matching keeps all recordings per date and retains absent dates',()=>{
 const p={rows:[{n:1,teacher:'Иванов Иван Иванович',subject:'Базы данных',hours:4,note:'',dates:[{date:'2026-11-03',yellow:true},{date:'2026-11-06',yellow:false}]}]};
 const r=c.mtsReportMatch_(p,[{id:'1',day:'2026-11-03',teacher:p.rows[0].teacher,subject:p.rows[0].subject,link:'https://my.mts-link.ru/1'},{id:'2',day:'2026-11-03',teacher:p.rows[0].teacher,subject:p.rows[0].subject,link:'https://my.mts-link.ru/2'}],new Map());
 assert.equal(r.exact,1);assert.equal(r.ids,2);assert.equal(r.missing,1);assert.equal(r.yellow,1);assert.equal(r.out.length,3);
});
test('invalid date and mismatched totals rejected',()=>{
 assert.throws(()=>c.mtsReportDate_('31.11.2026'),/Некорректная/);
 const cell=text=>({text,runs:[{text,yellow:false}]});
 const t=[['№','Дисциплина','Даты проведения занятий','Кол-во ак. часов','ФИО'].map(cell),['1','Базы данных','03.11.2026','4','Иванов Иван Иванович'].map(cell)];
 assert.throws(()=>c.mtsReportParseRows_([t],'Отчетный период с 01.11.2026 по 30.11.2026 Итого: 6 академических часа'),/Итог/);
 const p=c.mtsReportParseRows_([t],'Отчетный период с 01.11.2026 по 30.11.2026 Итого: 4 академических часа');assert.equal(p.dateCount,1);
});
