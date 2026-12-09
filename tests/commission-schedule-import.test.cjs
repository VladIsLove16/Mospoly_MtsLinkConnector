'use strict';
const test=require('node:test'),assert=require('node:assert/strict'),fs=require('node:fs'),vm=require('node:vm');
const context=vm.createContext({console,Date,Map,Set,JSON,Number,Math,decodeURIComponent,
  mtsRoomsColLetter_:n=>String.fromCharCode(64+n),
  mtsCommissionTerminal_:s=>['completed','failed','error','canceled','cancelled'].includes(s),
  mtsRecRetryOptional_:(c,k)=>c.get(k)||''});
vm.runInContext(fs.readFileSync('src/CommissionScheduleImport.js','utf8'),context);
const plain=x=>JSON.parse(JSON.stringify(x));
test('commission schedule accepts only explicit spreadsheet and meeting links, including VK wrapper',()=>{
 const original='https://my.mts-link.ru/j/11207399/29239442929';
 const wrapper='https://vk.ru/away.php?to='+encodeURIComponent(original)+'&utf=1';
 assert.equal(context.mtsComScheduleMeeting_(context.mtsComScheduleUrl_(wrapper)),original);
 assert.equal(context.mtsComScheduleMeeting_(original+'/record-new/42'),'');
 assert.equal(context.mtsComScheduleMeeting_('https://example.com/j/11207399/42'),'');
 assert.equal(context.mtsComScheduleMeeting_(original+'?utm_source=x'),original);
});
test('extract separate blocks and retain only scheduled defense links',()=>{
 const a='https://my.mts-link.ru/j/11207399/101',b='https://my.mts-link.ru/j/11207399/102';
 const values=[['Ссылка на итоговую аттестацию с 12:20 до 13:50:','',a,'','','Ссылка на итоговую аттестацию с 9.00 до 10.30:','',b],['12:20','12:35',a]];
 const urls=values.map(r=>r.map(x=>context.mtsComScheduleCellUrls_(x,null,'')));
 const result=context.mtsComScheduleRows_(values,urls,['08.12.2026','','','','','08.12.2026'],3,'https://docs.google.com/spreadsheets/d/id/edit#gid=1');
 assert.equal(result.found.length,2);
 assert.deepEqual(plain(result.found.map(x=>[x.day,x.start,x.end,x.seconds,x.link])),[['2026-12-08','12:20','13:50',5400,a],['2026-12-08','09:00','10:30',5400,b]]);
 assert.equal(result.issues.length,0);
});
test('bad dates, invalid time and conflicting links are not eligible',()=>{
 assert.equal(context.mtsComScheduleDay_('31.02.2026'),'');
 assert.equal(context.mtsComScheduleSlot_('Ссылка на итоговую аттестацию с 19:20 до 9:00'),null);
 const row=['Ссылка на итоговую аттестацию с 10:00 до 11:30:','https://my.mts-link.ru/j/1/2','https://my.mts-link.ru/j/1/3'];
 const result=context.mtsComScheduleRows_([row],[row.map(x=>context.mtsComScheduleCellUrls_(x,null,''))],['10.12.2026'],3,'source');
 assert.equal(result.found.length,0);assert.equal(result.issues.length,1);
});
test('automatic search waits until 30 minutes after scheduled Moscow finish, rejects changed approvals and terminal state',()=>{
 const link='https://my.mts-link.ru/j/1/2';
 const v={'МТС: исходная ссылка':link,'Комиссия: запрос обработки':link,'Комиссия: плановая дата':'2026-12-10','Комиссия: окончание':'13:50'};
 const get=k=>v[k]||'';
 assert.equal(context.mtsComScheduleDue_(get,Date.parse('2026-12-10T11:19:00Z')),false);
 assert.equal(context.mtsComScheduleDue_(get,Date.parse('2026-12-10T11:20:00Z')),true);
 v['Статус конвертации']='completed';
 assert.equal(context.mtsComScheduleDue_(get,Date.parse('2026-12-11T00:00:00Z')),false);
 v['Статус конвертации']='';v['Комиссия: запрос обработки']='https://my.mts-link.ru/j/1/3';
 assert.equal(context.mtsComScheduleDue_(get,Date.parse('2026-12-11T00:00:00Z')),false);
});
test('planned date bounds constrain historical lookup to three days',()=>{
 assert.deepEqual(plain(context.mtsComSchedulePeriod_({get:k=>k==='Комиссия: плановая дата'?'2026-12-31':''})),{from:'2026-12-30',to:'2027-01-01'});
});
