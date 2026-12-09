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
