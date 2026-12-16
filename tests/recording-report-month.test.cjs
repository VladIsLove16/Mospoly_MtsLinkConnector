'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict'),fs=require('node:fs'),vm=require('node:vm'),path=require('node:path');
const c=vm.createContext({});
for(const name of ['RecordingReportDocx.js','RecordingReportMonth.js'])vm.runInContext(fs.readFileSync(path.join(__dirname,'../src',name),'utf8'),c);
const teacher='Иванов Иван Иванович',subject='Базы данных',pair={teacher,subject};
const p={from:'2026-11-01',to:'2026-11-30',rows:[{...pair,dates:[{date:'2026-11-05',yellow:true}],note:'Замечание',hours:2}]};
const k=day=>c.mtsReportMonthKey_(pair,day),pk=c.mtsReportPair_(pair);
function fixture(){
 return {pairs:c.mtsReportMonthRoster_(p,[pair,{teacher:'Петров Пётр Петрович',subject:'Сети'}]),
  schedule:{dates:new Set([k('2026-11-06')])},
  records:new Map([[k('2026-11-06'),new Map([['10',{id:'10',link:'https://my.mts-link.ru/record'}]])]]),
  tr:{byKey:new Map([[k('2026-11-07'),[{status:'published'}]]]),complete:new Set(['5'])},
  b:{byPair:new Map([[pk,new Set(['5'])]]),links:new Map(),notes:new Map(),verified:true},
  remote:{days:new Set(['2026-11-05','2026-11-06','2026-11-07'])}};
}
test('union of report, timetable and transcript dates with separate initial decisions',()=>{
 const f=fixture(),rows=c.mtsReportMonthRows_(p,f.pairs,f.schedule,f.records,f.tr,f.b,f.remote,'2026-12-01');
 assert.equal(f.pairs.size,2);assert.equal(rows.length,3);
 assert.deepEqual(Array.from(rows,r=>[r[2],r[3],r[11],r[12]]),[['2026-11-05','Да','Да',''],['2026-11-06','Нет','','Да'],['2026-11-07','Нет','','']].map(x=>x));
 assert.match(rows[2][8],/Есть/);assert.equal(rows[0][4],'Да');assert.equal(rows[0][10],'Замечание');
});
test('re-import preserves manual decisions, comments and proof even when evidence changes',()=>{
 const f=fixture(),first=c.mtsReportMonthRows_(p,f.pairs,f.schedule,f.records,f.tr,f.b,f.remote,'2026-12-01');
 first[0][11]='Нет';first[0][12]='Нет';first[0][13]='Объяснение';first[0][14]='https://example.org/proof';
 f.records.set(k('2026-11-05'),new Map([['20',{id:'20',link:'https://my.mts-link.ru/record2'}]]));
 const next=c.mtsReportMonthRows_(p,f.pairs,f.schedule,f.records,f.tr,f.b,f.remote,'2026-12-01',new Map([[k('2026-11-05'),first[0]]]));
 assert.deepEqual(Array.from(next[0].slice(11,15)),['Нет','Нет','Объяснение','https://example.org/proof']);
 assert.equal(next[0][17],'20');
});
test('future and unchecked transcript dates are not negative evidence; stable month name',()=>{
 const f=fixture(),rows=c.mtsReportMonthRows_(p,f.pairs,f.schedule,new Map(),{byKey:new Map(),complete:new Set()},f.b,{days:new Set()},'2026-11-04');
 assert.match(rows[0][8],/рано/);assert.match(rows[0][16],/Предстоящее/);
 assert.equal(c.mtsReportMonthName_(p),'РТК ИТ — занятия 11.2026');
 assert.throws(()=>c.mtsReportMonthName_({...p,to:'2026-12-01'}),/месяц/);
});
test('transcript cursor exhausts pages and keeps creation-day basis without retrieving speech',()=>{
 c.mtsWorkHistoryLocalDay_=v=>String(v||'').slice(0,10);
 const calls=[];c.mtsRoomsApi_=(_method,q)=>{calls.push(q);return {data:q.includes('cursor=next')?{items:[{id:2,createdAt:'2026-11-07',status:'preparing'}]}:{items:[{id:1,createdAt:'2026-11-05',status:'published'}],nextPageCursor:'next'}};};
 const f=fixture(),b={...f.b,bySid:new Map([['5',new Set([pk])]])};
 const x=c.mtsReportMonthTranscripts_(p,b,'2026-12-01',Date.now()+10000);
 assert.equal(calls.length,2);assert.equal(x.complete.has('5'),true);assert.equal(x.byKey.get(k('2026-11-05'))[0].id,'1');
});

test('registered reporting periods contribute only active matching schedule dates, not decisions',()=>{
 c.mtsWorkHistoryLocalDay_=v=>String(v||'').slice(0,10);
 const reg=[['ID партнёра','Начало','Конец','ID листа преподавания'],['P001','2026-11-01','2026-11-30','10'],['P002','2026-11-01','2026-11-30','20'],['P001','2026-10-01','2026-10-31','30']];
 const v=[['ID партнёра','Дисциплина','Преподаватель','Дата по расписанию','Состояние расписания'],['P001',subject,teacher,'2026-11-06','В расписании'],['P001',subject,teacher,'2026-11-07','Изменено / исчезло'],['P002',subject,teacher,'2026-11-08','В расписании']];
 const x=c.mtsReportMonthPeriodSchedule_(reg,id=>{assert.equal(id,'10');return v;},p,'P001');
 assert.equal(x.periods,1);assert.equal(x.rows.length,1);assert.equal(x.rows[0].day,'2026-11-06');
});
test('existing rows keep positions across refresh so human input cells are not moved',()=>{
 const one=[teacher,subject,'2026-11-05'],two=[teacher,subject,'2026-11-06'],newer=[teacher,subject,'2026-11-01'];
 const prior=new Map([[k('2026-11-05'),one],[k('2026-11-06'),two]]);
 const x=c.mtsReportMonthStableRows_(prior,[newer,one,two]);
 assert.deepEqual(Array.from(x,r=>r[2]),['2026-11-05','2026-11-06','2026-11-01']);
 assert.throws(()=>c.mtsReportMonthStableRows_(prior,[newer,two]),/существующую дату/);
});

test('agreement formula is flat and uses only the locale delimiter',()=>{
 const ru=c.mtsReportMonthAgreementFormula_(6,'ru_RU'),en=c.mtsReportMonthAgreementFormula_(6,'en_US');
 assert.equal(ru,'=SWITCH(L6&"|"&M6;"Да|Да";"Согласовано: включить";"Нет|Нет";"Согласовано: не включать";"Да|Нет";"Разногласие";"Нет|Да";"Разногласие";"Ожидает решения")');
 assert.equal(en,ru.replace(/;/g,','));
});
test('transcript display distinguishes checked negative from unknown',()=>{
 assert.equal(c.mtsReportMonthTranscriptDisplay_('Есть (по дате создания)'),'Есть');
 assert.equal(c.mtsReportMonthTranscriptDisplay_('Не найдено (по дате создания)'),'Нет');
 for(const status of ['Не проверено','Готовится (по дате создания)','Ещё рано проверять'])assert.equal(c.mtsReportMonthTranscriptDisplay_(status),'');
});

test('monthly refresh preserves past positive schedule evidence but never invents negatives',()=>{
 const f=fixture(),old=c.mtsReportMonthRows_(p,f.pairs,f.schedule,f.records,f.tr,f.b,f.remote,'2026-12-01');
 const prior=new Map(old.map(r=>[k(r[2]),r]));
 const rows=c.mtsReportMonthRows_(p,f.pairs,{dates:new Set()},new Map(),{byKey:new Map(),complete:new Set()},f.b,{days:new Set()},'2026-12-01',prior);
 assert.equal(rows.find(r=>r[2]==='2026-11-06')[5],'Да');assert.equal(rows.find(r=>r[2]==='2026-11-05')[5],'');
});
