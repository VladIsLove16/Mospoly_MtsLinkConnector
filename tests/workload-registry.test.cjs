'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs'),vm=require('node:vm'),path=require('node:path');
const ctx=vm.createContext({});
vm.runInContext(fs.readFileSync(path.join(__dirname,'../src/WorkloadRegistry.js'),'utf8'),ctx);
const headers=Array.from(vm.runInContext('MTS_WORKLOAD.headers',ctx)),at=k=>headers.indexOf(k);
const sourceHeaders=['ID записи','ID сессии','Дисциплина','Преподаватель','Дата записи','МТС: исходная ссылка','МТС: просмотр записи','Длительность записи','Длительность записи, с','Статус конвертации','Яндекс: статус','Аккаунт','ID аккаунта','ID конвертации'];
function item(name='МТС Записи',options={}){
  const values={'ID записи':'123','ID сессии':'456','Дисциплина':'Тест','Преподаватель':'Иванов И. И.','Дата записи':'2026-12-01 12:00:00','Длительность записи':'01:30:00','Статус конвертации':'processing',...options};
  return ctx.mtsWorkloadSourceRow_(name,sourceHeaders,sourceHeaders.map(k=>values[k]||''),2,new Map([['тест\nиванов и. и.',{partner:'РТК ИТ',conflict:false}]]));
}
test('source category, partner and issuer; optional planning fields are blank and group is absent',()=>{
  const main=ctx.mtsWorkloadMerge_(null,item(),'run');
  assert.equal(main[at('Категория')],'Партнёрские занятия');
  assert.equal(main[at('Партнёр / проект')],'РТК ИТ');
  assert.equal(main[at('Инициатор поручения')],'Григорий Николаевич');
  assert.equal(main[at('Плановая дата занятия')],'');
  assert.equal(main[at('Плановое время начала')],'');
  assert.equal(main[at('Длительность записи, с')],5400);
  assert.equal(headers.includes('Учебная группа'),false);
  assert.equal(headers[38],'Инициатор поручения');
  assert.deepEqual(headers.slice(-5),['Аккаунт','ID аккаунта','Аккаунт конвертации','ID аккаунта конвертации','Принадлежность аккаунта конвертации']);
  const arc=ctx.mtsWorkloadMerge_(null,item('МТС Архив записей'),'run');
  assert.equal(arc[at('Категория')],'Архив ДПО 2025');
  assert.equal(arc[at('Партнёр / проект')],'');
  assert.equal(arc[at('Инициатор поручения')],'Екатерина Сергеевна');
  const commission=ctx.mtsWorkloadMerge_(null,item('Комиссионные записи'),'run');
  assert.equal(commission[at('Инициатор поручения')],'Дмитрий Григорьевич');
});
test('refresh preserves planning and manual priority/issuer while updating operational state',()=>{
  const old=ctx.mtsWorkloadMerge_(null,item(),'one');
  old[at('Плановая дата занятия')]='2026-12-01';
  old[at('Плановая длительность')]='01:30:00';
  old[at('Приоритет поручения')]='Высокий';
  old[at('Комментарий')]='ручная пометка';
  old[at('Инициатор поручения')]='Другой инициатор';
  const next=ctx.mtsWorkloadMerge_(old,item('МТС Записи',{'Статус конвертации':'completed','Яндекс: статус':'Загружено'}),'two');
  for(const name of ['Плановая дата занятия','Плановая длительность','Приоритет поручения','Комментарий','Инициатор поручения'])assert.equal(next[at(name)],old[at(name)]);
  assert.equal(next[at('Статус конвертации')],'completed');
  assert.equal(next[at('Яндекс: статус')],'Загружено');
  assert.equal(next[at('Ключ реестра')],'record:123');
});
test('unresolved commission link can acquire record ID without creating a second logical row',()=>{
  const link='https://my.mts-link.ru/j/100/200';
  const first=item('Комиссионные записи',{'ID записи':'','МТС: исходная ссылка':link});
  const old=ctx.mtsWorkloadMerge_(null,first,'one');
  const next=ctx.mtsWorkloadMerge_(old,item('Комиссионные записи',{'МТС: исходная ссылка':link}),'two');
  assert.equal(old[at('Ключ реестра')],'link:'+link);
  assert.equal(next[at('Ключ реестра')],'record:123');
  assert.equal(next[at('Состояние записи')],'Запись найдена');
});
test('duplicate sources and conflicting keys never overwrite the existing record',()=>{
  const old=ctx.mtsWorkloadMerge_(null,item(),'run');
  const next=ctx.mtsWorkloadMerge_(old,item('МТС Архив записей'),'run');
  assert.match(next[at('Сверка источника')],/^Конфликт/);
  assert.equal(next[at('Источник данных')],'МТС Записи');
  assert.throws(()=>ctx.mtsWorkloadMerge_(old,item('МТС Записи',{'ID записи':'999'}),'two'),/привязку/);
  const duplicate=item();duplicate.number=3;
  assert.match(ctx.mtsWorkloadMerge_(old,duplicate,'run')[at('Сверка источника')],/^Конфликт/);
});
test('seconds preserve long durations and missing data; dangerous formula text is not executed',()=>{
  assert.equal(ctx.mtsWorkloadSeconds_('','30:00:01'),108001);
  assert.equal(ctx.mtsWorkloadSeconds_('',''), '');
  assert.equal(ctx.mtsWorkloadSeconds_('5400','00:01:00'),5400);
  assert.equal(ctx.mtsWorkloadText_('=IMPORTXML("x")'),"'=IMPORTXML(\"x\")");
});

test('interrupted sheet creation is recoverable without deleting or replacing the tab',()=>{
  let width=26,last=0,data=[],writes=0,inserted=0;
  const sh={getMaxColumns:()=>width,getLastRow:()=>last,getLastColumn:()=>width,
    insertColumnsAfter:(w,n)=>{assert.equal(w,width);width+=n;inserted++;},
    getRange:(r,c,n,m)=>({setValues:v=>{data=v;last=v.length;writes++;},
      getDisplayValue:()=>data[r-1]?.[c-1]||'',
      getDisplayValues:()=>[data[r-1].slice(c-1,c-1+m)]})};
  ctx.SpreadsheetApp={flush:()=>{}};
  const book={getSheetByName:()=>sh,insertSheet:()=>{throw Error('must reuse existing tab');}};
  assert.equal(ctx.mtsWorkloadSheet_(book,true),sh);
  assert.equal(width,44);assert.equal(last,9);
  assert.equal(data[8][38],'Инициатор поручения');
  assert.equal(ctx.mtsWorkloadSheet_(book,true),sh);
  assert.equal(writes,1);assert.equal(inserted,1);
});
test('unrelated content is never overwritten by recovery',()=>{
  const sh={getMaxColumns:()=>26,getLastRow:()=>1,
    getRange:()=>({getValues:()=>[['ручные данные']],getFormulas:()=>[['']]})};
  assert.throws(()=>ctx.mtsWorkloadSheet_({getSheetByName:()=>sh},true),/другую структуру/);
});
test('spreadsheet timeout uses durable retry checkpoint before any spreadsheet access',()=>{
  const state={bookId:'book',sheetId:'',source:0,next:2,generation:'g',phase:'running',retries:0};
  let saved=JSON.stringify(state),scheduled=[],held=false;
  const c=vm.createContext({
    PropertiesService:{getScriptProperties:()=>({getProperty:()=>saved,setProperty:(_k,v)=>{saved=v;}})},
    LockService:{getScriptLock:()=>({tryLock:()=>{held=true;return true;},releaseLock:()=>{held=false;}})},
    mtsBulkAllCheckClearTrigger_:()=>{},mtsBulkAllCheckSchedule_:(_h,d)=>scheduled.push(d),
    SpreadsheetApp:{openById:()=>{assert.equal(scheduled[0],360000);throw Error('Сервис "Таблицы" слишком долго не может получить доступ к документу.');}}
  });
  vm.runInContext(fs.readFileSync(path.join(__dirname,'../src/WorkloadRegistry.js'),'utf8'),c);
  const result=c.mtsWorkloadContinue();
  assert.equal(result.phase,'running');assert.equal(result.retries,1);
  assert.equal(JSON.parse(saved).next,2);assert.equal(scheduled.at(-1),60000);assert.equal(held,false);
});
test('manual command registers the import before opening or creating any destination sheet',()=>{
  let saved,scheduled=false,held=false;
  const c=vm.createContext({
    PropertiesService:{getScriptProperties:()=>({getProperty:()=>saved,setProperty:(_k,v)=>{saved=v;}})},
    LockService:{getScriptLock:()=>({tryLock:()=>{held=true;return true;},releaseLock:()=>{held=false;}})},
    Utilities:{getUuid:()=>'g',formatDate:()=> '2026-12-16'},
    SpreadsheetApp:{getActiveSpreadsheet:()=>({getId:()=>'book'})},
    mtsBulkAllCheckSchedule_:()=>{assert.equal(JSON.parse(saved).phase,'running');scheduled=true;}
  });
  vm.runInContext(fs.readFileSync(path.join(__dirname,'../src/WorkloadRegistry.js'),'utf8'),c);
  c.mtsWorkloadContinue=()=>{assert.equal(scheduled,true);assert.equal(held,false);return JSON.parse(saved);};
  assert.equal(c.mtsWorkloadFromMenu().sheetId,'');
});

test('reordered headers follow physical columns and repair the displaced discipline heading only',()=>{
  const canonical=Array.from(vm.runInContext('MTS_WORKLOAD_CANONICAL',ctx)),actual=canonical.slice();
  const date=actual.splice(7,1)[0];actual.splice(2,0,date);actual[3]='';
  const sh={getMaxColumns:()=>44,getLastRow:()=>100,getRange:(r,c,n,m)=>({
    getDisplayValue:()=>r===1&&c===1?'МТС — единый реестр записей / v1':r===1&&c===4?'Дисциплина':'',
    getDisplayValues:()=>[actual.slice(c-1,c-1+m)],setValue:v=>{actual[c-1]=v;}
  })};
  assert.equal(ctx.mtsWorkloadSheet_({getSheetByName:()=>sh},true),sh);
  assert.equal(vm.runInContext("MTS_WORKLOAD.headers[2]",ctx),'Дата фактической записи');
  assert.equal(vm.runInContext("MTS_WORKLOAD.headers[3]",ctx),'Дисциплина');
  vm.runInContext('MTS_WORKLOAD.headers.splice(0,MTS_WORKLOAD_CANONICAL.length,...MTS_WORKLOAD_CANONICAL)',ctx);
});
test('planned duration is fallback, never added twice to actual duration',()=>{
  assert.equal(ctx.mtsWorkloadRemainingSeconds_('5400','02:00:00').seconds,5400);
  assert.equal(ctx.mtsWorkloadRemainingSeconds_('','02:00:00').seconds,7200);
  assert.equal(ctx.mtsWorkloadRemainingSeconds_('','02:00:00').estimated,true);
  assert.equal(ctx.mtsWorkloadRemainingSeconds_('','').seconds,0);
});
test('Russian locale formulas use semicolon separators',()=>{
  const rows=ctx.mtsWorkloadBootstrapValues_(';');
  assert.match(rows[5][2],/IF\(AND\(B3>0;D3>0/);
  assert.match(rows[5][2],/\/\$F\$3;""\)/);
  assert.equal(rows[2][1],3);
});

test('local source account is separate from conversion account and a changed job clears old attribution',()=>{
 const old=ctx.mtsWorkloadMerge_(null,item('МТС Записи',{'Аккаунт':'owner@example.org','ID аккаунта':'100','ID конвертации':'1234'}),'one');
 assert.equal(old[at('Аккаунт')],'owner@example.org');assert.equal(old[at('ID аккаунта')],'100');
 old[at('Аккаунт конвертации')]='previous@example.org';old[at('ID аккаунта конвертации')]='200';
 const next=ctx.mtsWorkloadMerge_(old,item('МТС Записи',{'Аккаунт':'owner@example.org','ID аккаунта':'100','ID конвертации':'5678'}),'two');
 assert.equal(next[at('Аккаунт конвертации')],'');assert.equal(next[at('ID аккаунта конвертации')],'');
 assert.equal(next[at('Аккаунт')],'owner@example.org');
 assert.equal(ctx.mtsWorkloadAccountIdFromLink_('https://my.mts-link.ru/100/200/record-new/456/record-file/123','123','456'),'100');
 assert.equal(ctx.mtsWorkloadAccountIdFromLink_('https://my.mts-link.ru/100/200/record-new/456/record-file/123','999','456'),'');
});
test('existing 39-column reordered registry migrates by appending only new account headers',()=>{
 const old=Array.from(vm.runInContext('MTS_WORKLOAD_LEGACY_HEADERS',ctx));
 const date=old.splice(7,1)[0];old.splice(2,0,date);
 const headersBefore=old.slice();let width=39,lastCol=39,writes=0;
 const sh={getMaxColumns:()=>width,getLastRow:()=>100,getLastColumn:()=>lastCol,
  insertColumnsAfter:(w,n)=>{assert.equal(w,39);assert.equal(n,5);width+=n;},
  getRange:(r,c,n,m)=>({getDisplayValue:()=>r===1&&c===1?'МТС — единый реестр записей / v1':'',
   getDisplayValues:()=>[old.slice(c-1,c-1+m)],
   setValues:v=>{assert.equal(r,9);assert.equal(c,40);old.push(...v[0]);lastCol=44;writes++;}})};
 ctx.SpreadsheetApp={flush:()=>{}};
 assert.equal(ctx.mtsWorkloadSheet_({getSheetByName:()=>sh},false),sh);
 assert.deepEqual(old.slice(0,39),headersBefore);
 assert.deepEqual(old.slice(39),headers.slice(-5));
 assert.equal(ctx.mtsWorkloadSheet_({getSheetByName:()=>sh},false),sh);
 assert.equal(writes,1);
 vm.runInContext('MTS_WORKLOAD.headers.splice(0,MTS_WORKLOAD_CANONICAL.length,...MTS_WORKLOAD_CANONICAL)',ctx);
});

test('manual forecast refresh starts a new generation for a failed or stale history window',()=>{
  const today='2026-12-16',prior={bookId:'book',sheetId:'old',phase:'running',generation:'old',requestedDay:'2026-12-09',history:{to:'2026-12-09'},source:3,forecast:{status:'old'},pdChecked:true};
  const fresh=ctx.mtsWorkloadRefreshState_(prior,'book',today,()=> 'new');
  assert.equal(fresh.generation,'new');assert.equal(fresh.requestedDay,today);
  assert.equal(fresh.source,0);assert.equal(fresh.next,2);assert.equal(fresh.history,undefined);assert.equal(fresh.forecast,undefined);assert.equal(fresh.pdChecked,undefined);
  assert.equal(prior.generation,'old');
  const current={...prior,requestedDay:today,history:{to:today}};
  assert.equal(ctx.mtsWorkloadRefreshState_(current,'book',today,()=>{throw Error('duplicate generation');}),current);
  for(const stale of [{...current,phase:'error'},{...current,phase:'done'},{...current,history:{to:'2026-12-15'}},{...current,requestedDay:undefined}]){
    assert.equal(ctx.mtsWorkloadRefreshState_(stale,'book',today,()=> 'new').generation,'new');
  }
});

test('planned commission row and exact history row coalesce without losing manual fields or counting two records',()=>{
 const link='https://my.mts-link.ru/j/100/200';
 const pending=ctx.mtsWorkloadMerge_(null,item('Комиссионные записи',{'ID записи':'','ID сессии':'','МТС: исходная ссылка':link}),'old');
 pending[at('Плановая дата занятия')]='2026-12-01';pending[at('Плановая длительность')]='01:30:00';
 pending[at('Инициатор поручения')]='Ручное значение';pending[at('Комментарий')]='Примечание';
 pending[at('Приоритет поручения')]='Высокий';pending[at('Источник прогноза')]='График комиссий';
 const history=ctx.mtsWorkloadMerge_(null,item(),'old');
 history[at('Источник данных')]='История конвертаций МТС';
 history[at('Источник прогноза')]='История МТС';history[at('Инициатор поручения')]='';
 const resolved=item('Комиссионные записи',{'МТС: исходная ссылка':link,'Статус конвертации':'completed'});
 const merged=ctx.mtsWorkloadCoalesce_(history,pending,resolved,'new');
 assert.equal(merged[at('Ключ реестра')],'record:123');assert.equal(merged[at('Источник данных')],'Комиссионные записи');
 assert.equal(merged[at('Статус конвертации')],'completed');
 for(const k of ['Плановая дата занятия','Плановая длительность','Инициатор поручения','Комментарий','Приоритет поручения','Источник прогноза'])
   assert.equal(merged[at(k)],pending[at(k)]);
 // Replaying after target write but before placeholder clear is safe.
 assert.deepEqual(ctx.mtsWorkloadCoalesce_(merged,pending,resolved,'new'),merged);
 const wrong=history.slice();wrong[at('ID сессии')]='999';
 assert.throws(()=>ctx.mtsWorkloadCoalesce_(wrong,pending,resolved,'new'),/не совпадают/);
 const wrongRow=pending.slice();wrongRow[at('Строка источника')]=3;
 assert.throws(()=>ctx.mtsWorkloadCoalesce_(history,wrongRow,resolved,'new'),/не совпадают/);
 const conflict=history.slice();conflict[at('Комментарий')]='Другая ручная пометка';
 assert.throws(()=>ctx.mtsWorkloadCoalesce_(conflict,pending,resolved,'new'),/разные значения/);
});

test('forecast progress is derived from existing checkpoints, with honest stage percentage and no page total invented',()=>{
 const now=Date.parse('2026-12-16T10:35:00Z');
 ctx.Utilities={formatDate:()=> '16.12.2026 13:30:00'};
 const state={phase:'running',source:3,history:{page:13,seen:316,done:false},updatedAt:'2026-12-16T10:30:00Z'};
 const before=JSON.stringify(state),p=ctx.mtsWorkloadProgress_(state,now);
 assert.equal(p.step,2);assert.equal(p.completed,1);assert.equal(p.percent,16);assert.equal(p.remaining,5);assert.equal(p.stale,false);
 assert.match(p.detail,/13.*316/);assert.equal(JSON.stringify(state),before);
 assert.equal(ctx.mtsWorkloadProgress_(state,now+20*60000).stale,true);
 const last={...state,phase:'done',history:{done:true},recordScan:{done:true},forecast:{},pdChecked:true,dashboard:{error:'ошибка'}};
 const end=ctx.mtsWorkloadProgress_(last,now);
 assert.equal(end.percent,100);assert.equal(end.partial,true);assert.equal(end.status,'Завершено с ограничениями');
});


function manualPriorityFixture(state){
  let saved=JSON.stringify(state),pending=true,held=false,opened=0,scheduled=[],messages=[];
  const sh={getSheetId:()=>1,getRange:()=>({setValue:v=>messages.push(v)})},book={};
  const c=vm.createContext({
    PropertiesService:{getScriptProperties:()=>({getProperty:()=>saved,setProperty:(_k,v)=>{saved=v;}})},
    LockService:{getScriptLock:()=>({tryLock:()=>{held=true;return true;},releaseLock:()=>{held=false;}})},
    mtsManualConversionPending_:()=>pending,
    mtsBulkAllCheckClearTrigger_:()=>{},mtsBulkAllCheckSchedule_:(_h,d)=>scheduled.push(d),
    Utilities:{formatDate:()=> '16.12.2026 13:30:00'},
    SpreadsheetApp:{openById:()=>{opened++;return book;}}
  });
  vm.runInContext(fs.readFileSync(path.join(__dirname,'../src/WorkloadRegistry.js'),'utf8'),c);
  c.mtsWorkloadSheet_=()=>sh;
  return {c,sh,book,messages,scheduled,setPending:v=>{pending=v;},
    state:()=>JSON.parse(saved),held:()=>held,opened:()=>opened};
}

test('pending confirmed manual request defers import without any spreadsheet access and resumes the same state',()=>{
  const f=manualPriorityFixture({bookId:'book',sheetId:'1',source:0,next:42,generation:'g',phase:'running',retries:0,summaryRepaired:true});
  const first=f.c.mtsWorkloadContinue();
  assert.equal(first.next,42);
  assert.equal(f.opened(),0);assert.equal(f.held(),false);assert.equal(f.scheduled.at(-1),60000);
  assert.equal(f.state().retries,0);assert.equal(f.state().waitingForManualConversion,true);
  assert.equal(f.c.mtsWorkloadProgress_(f.state()).status,'Ожидает ручной конвертации');
  f.setPending(false);
  f.c.mtsWorkloadChunk_=(_book,_sh,s)=>{
    assert.equal(s.next,42);assert.equal(s.generation,'g');assert.equal(s.waitingForManualConversion,undefined);
    s.next=82;f.setPending(true);
  };
  const again=f.c.mtsWorkloadContinue();
  assert.equal(again.next,82);assert.equal(f.state().next,82);
  assert.equal(f.opened(),1);assert.equal(f.held(),false);assert.equal(f.scheduled.at(-1),60000);
  assert.match(f.messages.at(-1),/Импорт ожидает ручную конвертацию/);
});

test('confirmed request during a history page yields only after persisting the new history cursor',()=>{
  const f=manualPriorityFixture({bookId:'book',sheetId:'1',source:3,next:2,generation:'g',phase:'running',retries:0,summaryRepaired:true,
    history:{version:1,from:'2026-12-01',to:'2026-12-16',page:12,seen:100,done:false}});
  f.setPending(false);f.c.MTS_WORK_HISTORY={version:1};
  f.c.mtsWorkHistoryInit_=s=>s.history;
  f.c.mtsWorkHistoryAccounts_=()=>({});
  f.c.mtsWorkHistoryPage_=(_sh,s)=>{s.history.page++;s.history.seen+=20;f.setPending(true);};
  f.c.mtsWrPage_=()=>{throw Error('must not begin online inventory');};
  const result=f.c.mtsWorkloadContinue();
  assert.equal(result.history.page,13);assert.equal(f.state().history.seen,120);
  assert.equal(f.state().waitingForManualConversion,true);
  assert.equal(f.state().retries,0);assert.equal(f.held(),false);assert.equal(f.scheduled.at(-1),60000);
});
