'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict'),fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');
const c=vm.createContext({});vm.runInContext(fs.readFileSync(path.join(__dirname,'../src/RecordingReportDocx.js'),'utf8'),c);
test('date-level highlight does not mark unhighlighted dates or highlighted breaks',()=>{
 const r=c.mtsReportMarkedDates_([{text:'03.11.2026',yellow:true},{text:'\n',yellow:true},{text:'06.11.2026\n10.11.',yellow:false},{text:'2026',yellow:true}]);
 assert.equal(JSON.stringify(r),JSON.stringify([{date:'2026-11-03',yellow:true},{date:'2026-11-06',yellow:false},{date:'2026-11-10',yellow:true}]));
});
test('report matching keeps all recordings per date and retains absent dates',()=>{
 const p={rows:[{n:1,teacher:'Иванов Иван Иванович',subject:'Базы данных',hours:4,note:'',dates:[{date:'2026-11-03',yellow:true},{date:'2026-11-06',yellow:false}]}]};
 const r=c.mtsReportMatch_(p,[{id:'1',day:'2026-11-03',teacher:p.rows[0].teacher,subject:p.rows[0].subject,link:'https://my.mts-link.ru/1'},{id:'2',day:'2026-11-03',teacher:p.rows[0].teacher,subject:p.rows[0].subject,link:'https://my.mts-link.ru/2'}],new Map(),new Set(['2026-11-06']));
 assert.equal(r.exact,1);assert.equal(r.ids,2);assert.equal(r.missing,1);assert.equal(r.yellow,1);assert.equal(r.out.length,3);
});
test('invalid date and mismatched totals rejected',()=>{
 assert.throws(()=>c.mtsReportDate_('31.11.2026'),/Некорректная/);
 const cell=text=>({text,runs:[{text,yellow:false}]});
 const t=[['№','Дисциплина','Даты проведения занятий','Кол-во ак. часов','ФИО'].map(cell),['1','Базы данных','03.11.2026','4','Иванов Иван Иванович'].map(cell)];
 assert.throws(()=>c.mtsReportParseRows_([t],'Отчетный период с 01.11.2026 по 30.11.2026 Итого: 6 академических часа'),/Итог/);
 const p=c.mtsReportParseRows_([t],'Отчетный период с 01.11.2026 по 30.11.2026 Итого: 4 академических часа');assert.equal(p.dateCount,1);
});

function reportFixture(){
 const teacher='Иванов Иван Иванович',subject='Базы данных',day='2026-11-03';
 const p={from:day,to:'2026-11-06',rows:[{n:1,teacher,subject,hours:4,note:'',dates:[{date:day,yellow:false},{date:'2026-11-06',yellow:true}]}]};
 const sessions=new Map([['10',[{teacher,subject}]]]),records=new Map(),calls=[];
 c.mtsRoomsItems_=v=>v;c.mtsWorkHistoryLocalDay_=v=>String(v||'').slice(0,10);
 c.mtsRecSpecificViewerUrl_=x=>x.link||'';c.mtsRecDurationText_=x=>String(x);
 return {p,teacher,subject,day,sessions,records,calls};
}
test('owner-independent missing-date lookup exhausts even short pages; known session verifies existence',()=>{
 const f=reportFixture();
 f.records.set('1',{id:'1',day:'2026-11-06',teacher:f.teacher,subject:f.subject,link:'https://my.mts-link.ru/local'});
 c.mtsRoomsApi_=(_method,q)=>{
   f.calls.push(q);assert.doesNotMatch(q,/userId=/);assert.match(q,/from=2026-11-03/);assert.match(q,/to=2026-11-03/);
   const off=Number(q.match(/offset=(\d+)/)[1]);
   if(off===0)return [{id:2,createAt:f.day,eventSession:{id:99,name:'Unrelated'}}];
   if(off===1)return [{id:3,createAt:f.day,eventSession:{id:10,createUser:{id:999}},link:'https://my.mts-link.ru/record'}];
   assert.equal(off,2);return [];
 };
 const a=c.mtsReportApi_(f.p,f.records,f.sessions);
 assert.equal(a.complete,true);assert.equal(a.checkedDays.size,1);assert.equal(f.calls.length,3);
 const m=c.mtsReportMatch_(f.p,[...f.records.values()],f.sessions,a.checkedDays);
 assert.equal(m.exact,2);assert.equal(m.remote,1);assert.equal(m.missing,0);assert.equal(m.unchecked,0);
 assert.match(m.out[0][4],/Найдена в МТС/);
});
test('other room or historical ID is candidate; API failure never becomes negative proof',()=>{
 const f=reportFixture();
 c.mtsRoomsApi_=(_method,q)=>{
   if(q.includes('from=2026-11-06'))throw Error('API 403');
   return q.endsWith('offset=0')?[{id:4,createAt:f.day,eventSession:{id:22,name:f.subject}}]:[];
 };
 const a=c.mtsReportApi_(f.p,f.records,f.sessions);
 assert.equal(a.complete,false);assert.equal(a.checkedDays.size,1);
 const m=c.mtsReportMatch_(f.p,[...f.records.values()],f.sessions,a.checkedDays);
 assert.equal(m.candidate,1);assert.equal(m.unchecked,1);assert.equal(m.missing,0);assert.equal(m.exact,0);
});
test('ambiguous session never confirms hours; historical mapping remains a candidate',()=>{
 const f=reportFixture();
 const history=new Map([['33',[{teacher:f.teacher,subject:f.subject}]]]);
 f.sessions.set('10',[{teacher:f.teacher,subject:f.subject},{teacher:'Другой',subject:f.subject}]);
 c.mtsRoomsApi_=(_method,q)=>q.endsWith('offset=0')&&q.includes('from=2026-11-03')?
 [{id:5,createAt:f.day,eventSession:{id:10}},{id:6,createAt:f.day,eventSession:{id:33}}]:[];
 const a=c.mtsReportApi_(f.p,f.records,f.sessions,history);
 const m=c.mtsReportMatch_(f.p,[...f.records.values()],f.sessions,a.checkedDays);
 assert.equal(m.exact,0);assert.equal(m.candidate,1);assert.equal(m.missing,1);assert.equal(m.out.length,3);
});
test('no API or expired budget never labels an unchecked date as missing',()=>{
 const f=reportFixture();c.mtsRoomsApi_=()=>{throw Error('must not call');};
 const a=c.mtsReportApi_(f.p,f.records,f.sessions,new Map(),Date.now()-1);
 const m=c.mtsReportMatch_(f.p,[],f.sessions,a.checkedDays);
 assert.equal(m.unchecked,2);assert.equal(m.missing,0);assert.equal(a.complete,false);
});
test('verified record ID proves existence even without a viewer URL',()=>{
 const f=reportFixture();
 c.mtsRoomsApi_=(_method,q)=>q.endsWith('offset=0')&&q.includes('from=2026-11-03')?[{id:8,createAt:f.day,eventSession:{id:10}}]:[];
 const a=c.mtsReportApi_(f.p,f.records,f.sessions);
 const m=c.mtsReportMatch_(f.p,[...f.records.values()],f.sessions,a.checkedDays);
 assert.equal(m.remote,1);assert.equal(m.exact,1);assert.equal(m.out[0][7],'');assert.match(m.out[0][14],/ссылка просмотра не получена/);
});

test('existing report recheck reads only missing and unchecked rows, including old report statuses',()=>{
 c.mtsWorkHistoryLocalDay_=v=>String(v||'').slice(0,10);
 const v=[['Сверка отчёта РТК ИТ'],[],[],[],['№','ФИО по справке','Дисциплина по справке','Дата занятия','Результат сверки'],
 ['1','Иванов','Базы данных','2026-11-03','Совпадение по реквизитам'],
 ['1','Иванов','Базы данных','2026-11-04','Не найдено в проверенных источниках'],
 ['1','Иванов','Базы данных','2026-11-05','Кандидат — проверить'],
 ['1','Иванов','Базы данных','2026-11-06','Поиск не завершён / не выполнен'],
 ['2','Петров','Математика','2026-11-07','Не найдено в реестре'],
 ['2','Петров','Математика','2026-11-08','Поиск МТС не завершён / не выполнен']];
 const p=c.mtsReportRecheckPlan_(v);
 assert.equal(JSON.stringify(p.rows.map(r=>r.n)),JSON.stringify([7,9,10,11]));
 assert.equal(p.from,'2026-11-04');assert.equal(p.to,'2026-11-08');
 assert.throws(()=>c.mtsReportRecheckPlan_([['МТС Записи']]),/Откройте/);
});
test('existing report results preserve row mapping and all matched record IDs',()=>{
 const f=reportFixture();f.p.rows[0].n=8;
 f.p.rows[0].dates=[{date:f.day,yellow:false}];
 const records=[{id:'12',day:f.day,teacher:f.teacher,subject:f.subject,remoteVerified:true,outsideRegistry:true,link:'https://my.mts-link.ru/12'},
 {id:'13',day:f.day,teacher:f.teacher,subject:f.subject,remoteVerified:true,outsideRegistry:true,link:'https://my.mts-link.ru/13'}];
 const days=new Set([f.day]),m=c.mtsReportMatch_(f.p,records,f.sessions,days);
 const r=c.mtsReportRecheckResults_(f.p,m,days,'14.12.2026 15:00:00');
 assert.equal(r.length,1);assert.equal(r[0].row,8);assert.equal(r[0].values[1],'12\n13');
 assert.match(r[0].values[0],/Найдена в МТС/);
});

test('legacy November report title, row eight, number heading and yellow column P',()=>{
 c.mtsWorkHistoryLocalDay_=v=>{const m=/^(\d\d)\.(\d\d)\.(\d{4})$/.exec(v);return m?m[3]+'-'+m[2]+'-'+m[1]:String(v||'').slice(0,10);};
 const v=[['Сверка отчёта РТК ИТ за ноябрь 2026 · реестры МТС'],['Источник: справка'],[],[],[],[],[],
 ['№ в справке','ФИО по справке','Дисциплина по справке','Дата занятия','Результат сверки','ID записи','Ссылка на запись МТС','ФИО в реестре','Дисциплина в реестре','Дата записи','Длительность видео','Статус MP4','Яндекс','Источник и строка','Примечание из справки','Жёлтым в DOCX'],
 ['8','Иванов','BackEnd-разработка','03.11.2026','Не найдено в реестрах','','','','','','','','','','Нет в расписании','Да'],
 ['8','Иванов','BackEnd-разработка','10.11.2026','Совпадение по реквизитам','123']];
 const p=c.mtsReportRecheckPlan_(v);
 assert.equal(p.headerRow,8);assert.equal(p.rows.length,1);assert.equal(p.rows[0].n,9);
 assert.equal(p.rows[0].dates[0].date,'2026-11-03');assert.equal(p.rows[0].dates[0].yellow,true);
});
test('recheck output uses free columns after legacy summary and reuses an existing exact block',()=>{
 const header=Array(35).fill('');header[34]='existing summary';
 assert.equal(c.mtsReportRecheckOutputCol_(header,35),36);
 assert.equal(c.mtsReportRecheckOutputCol_([],29),30);
 const names=['Повторная проверка МТС','ID найденных записей','Ссылки на записи МТС','Реквизиты найденных записей','Полнота проверки даты','Время проверки, МСК'];
 assert.equal(c.mtsReportRecheckOutputCol_([...header,...names],41),36);
});

test('link history ignores owner aliases, follows completed transfers and treats alternate links as candidates',()=>{
 const f=reportFixture();
 c.mtsBulkCanonicalLink_=s=>String(s||'').trim().replace(/^https:\/\//,'').toLowerCase().replace(/\/$/,'');
 const z={teacher:f.teacher,subject:f.subject,link:'https://my.mts-link.ru/j/100/777/session/88',alternates:['https://my.mts-link.ru/j/555/333']};
 const index=c.mtsReportIdentityIndex_([z],[
 {status:'Готово',oldLink:'https://my.mts-link.ru/j/200/999/session/22',newLink:z.link,eventId:'17',sessionId:'22'},
 {status:'Готово',oldLink:'https://my.mts-link.ru/j/300/111/session/11',newLink:'https://my.mts-link.ru/j/200/999/session/22'},
 {status:'Ошибка',oldLink:'https://my.mts-link.ru/j/400/444/session/44',newLink:z.link}
 ]);
 const pair=c.mtsReportPair_(z);
 assert.equal(index.byKey.get('session:11').has(pair),true);
 assert.equal(index.byKey.get('room:333').has(pair),true);
 assert.equal(index.byKey.has('session:44'),false);
 assert.equal(index.byKey.has('event:777'),false);
 c.mtsRoomsApi_=(_method,q)=>q.endsWith('offset=0')&&q.includes('from=2026-11-03')?[
 {id:1,createAt:f.day,eventSession:{id:11,name:'new name'},link:'https://my.mts-link.ru/800/111/record-new/11'},
 {id:2,createAt:f.day,eventSession:{id:909,name:'other name'},link:'https://my.mts-link.ru/777/333/record-new/909'},
 {id:3,createAt:f.day,eventSession:{id:44,name:'unrelated'}}
 ]:[];
 const a=c.mtsReportApi_(f.p,f.records,new Map(),new Map(),Date.now()+10000,index);
 assert.equal(a.scanned,3);assert.equal(a.complete,true);assert.equal(f.records.size,2);
 const m=c.mtsReportMatch_(f.p,[...f.records.values()],new Map(),a.checkedDays);
 assert.equal(m.exact,0);assert.equal(m.candidate,1);assert.equal(m.missing,1);
});
test('shared historical link is candidate and does not confirm one teacher automatically',()=>{
 const f=reportFixture(),link='https://my.mts-link.ru/j/100/999/session/10';
 c.mtsBulkCanonicalLink_=s=>String(s||'').replace(/^https:\/\//,'').toLowerCase();
 const index=c.mtsReportIdentityIndex_([{teacher:f.teacher,subject:f.subject,link},{teacher:'Другой',subject:f.subject,alternates:[link]}],[]);
 c.mtsRoomsApi_=(_method,q)=>q.endsWith('offset=0')&&q.includes('from=2026-11-03')?[{id:1,createAt:f.day,eventSession:{id:10},link:'https://my.mts-link.ru/100/999/record-new/10'}]:[];
 const a=c.mtsReportApi_(f.p,f.records,f.sessions,new Map(),Date.now()+10000,index);
 const m=c.mtsReportMatch_(f.p,[...f.records.values()],f.sessions,a.checkedDays);
 assert.equal(m.exact,0);assert.equal(m.candidate,1);
});
test('repeat check preserves already confirmed rows',()=>{
 c.mtsWorkHistoryLocalDay_=v=>String(v||'').slice(0,10);
 const v=[['Сверка отчёта РТК ИТ'],[],[],[],['№','ФИО по справке','Дисциплина по справке','Дата занятия','Результат сверки'],
 ['1','Иванов','Базы данных','2026-11-03','Не найдено в реестрах'],
 ['1','Иванов','Базы данных','2026-11-04','Не найдено в реестрах']];
 const p=c.mtsReportRecheckPlan_(v,new Map([[6,'Найдена в МТС']]));
 assert.equal(p.rows.length,1);assert.equal(p.rows[0].n,7);
});

test('strict link recheck excludes matching titles and names on unrelated rooms',()=>{
 const f=reportFixture();
 c.mtsBulkCanonicalLink_=s=>String(s||'').trim().replace(/^https:\/\//,'').toLowerCase();
 const index=c.mtsReportIdentityIndex_([{teacher:f.teacher,subject:f.subject,link:'https://my.mts-link.ru/j/100/777/session/10'}],[]);
 c.mtsRoomsApi_=(_method,q)=>q.endsWith('offset=0')&&q.includes('from=2026-11-03')?[
 {id:1,createAt:f.day,eventSession:{id:99,name:f.subject,description:f.teacher},link:'https://my.mts-link.ru/100/888/record-new/99'},
 {id:2,createAt:f.day,eventSession:{id:10,name:'renamed',description:'changed'},link:'https://my.mts-link.ru/900/777/record-new/10'}
 ]:[];
 const a=c.mtsReportApi_(f.p,f.records,f.sessions,new Map(),Date.now()+10000,index);
 assert.equal(a.scanned,2);assert.equal(f.records.has('1'),false);
 const m=c.mtsReportMatch_(f.p,[...f.records.values()],f.sessions,a.checkedDays,index);
 assert.equal(m.exact,1);assert.equal(m.missing,1);assert.equal(m.candidate,0);
});
test('strict matching cannot reuse a room record for another teacher by text; missing link is unchecked',()=>{
 const f=reportFixture(),other={n:2,teacher:f.teacher,subject:'Другой предмет',dates:[{date:f.day,yellow:false}]};
 f.p.rows.push(other);
 c.mtsBulkCanonicalLink_=s=>String(s||'').replace(/^https:\/\//,'').toLowerCase();
 const index=c.mtsReportIdentityIndex_([{teacher:f.teacher,subject:f.subject,link:'https://my.mts-link.ru/j/100/777/session/10'}],[]);
 c.mtsRoomsApi_=(_method,q)=>q.endsWith('offset=0')&&q.includes('from=2026-11-03')?[{id:2,createAt:f.day,eventSession:{id:10,name:other.subject,description:other.teacher}}]:[];
 const a=c.mtsReportApi_(f.p,f.records,f.sessions,new Map(),Date.now()+10000,index);
 const m=c.mtsReportMatch_(f.p,[...f.records.values()],f.sessions,a.checkedDays,index);
 assert.equal(m.exact,1);assert.equal(m.missing,1);assert.equal(m.unchecked,1);assert.equal(m.candidate,0);
});

test('optional green mark follows date characters, remains independent of yellow and occupies the last detail column',()=>{
 const dates=c.mtsReportMarkedDates_([{text:'03.12.2026',yellow:true},{text:'\n',green:true},{text:'06.12.2026\n10',green:false},{text:'.12.2026',green:true}]);
 assert.deepEqual(JSON.parse(JSON.stringify(dates)),[{date:'2026-12-03',yellow:true},{date:'2026-12-06',yellow:false},{date:'2026-12-10',yellow:false,green:true}]);
 const p={rows:[{n:1,teacher:'Иванов',subject:'Базы данных',hours:6,note:'',dates}]};
 const m=c.mtsReportMatch_(p,[],new Map());
 assert.deepEqual(Array.from(m.out,x=>x[16]),['','','Да']);
 assert.equal(m.yellow,1);
 assert.equal(m.out[2][5],'Нет');
 assert.equal(m.out[2].length,17);
});
