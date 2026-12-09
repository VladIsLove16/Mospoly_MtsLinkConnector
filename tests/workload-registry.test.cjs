'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs'),vm=require('node:vm'),path=require('node:path');
const ctx=vm.createContext({});
vm.runInContext(fs.readFileSync(path.join(__dirname,'../src/WorkloadRegistry.js'),'utf8'),ctx);
const headers=Array.from(vm.runInContext('MTS_WORKLOAD.headers',ctx)),at=k=>headers.indexOf(k);
const sourceHeaders=['ID записи','ID сессии','Дисциплина','Преподаватель','Дата записи','МТС: исходная ссылка','МТС: просмотр записи','Длительность записи','Длительность записи, с','Статус конвертации','Яндекс: статус'];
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
  assert.equal(headers.at(-1),'Инициатор поручения');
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
  assert.equal(width,39);assert.equal(last,9);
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
    Utilities:{getUuid:()=>'g'},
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
  const sh={getMaxColumns:()=>39,getLastRow:()=>100,getRange:(r,c,n,m)=>({
    getDisplayValue:()=>r===1&&c===1?'МТС — единый реестр записей / v1':r===1&&c===4?'Дисциплина':'',
    getDisplayValues:()=>[actual.slice(c-1,c-1+m)],setValue:v=>{actual[c-1]=v;}
  })};
  assert.equal(ctx.mtsWorkloadSheet_({getSheetByName:()=>sh},true),sh);
  assert.equal(vm.runInContext("MTS_WORKLOAD.headers[2]",ctx),'Дата фактической записи');
  assert.equal(vm.runInContext("MTS_WORKLOAD.headers[3]",ctx),'Дисциплина');
  vm.runInContext('MTS_WORKLOAD.headers.splice(0,39,...MTS_WORKLOAD_CANONICAL)',ctx);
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
