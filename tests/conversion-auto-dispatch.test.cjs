'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict'),fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');
const src=name=>fs.readFileSync(path.join(__dirname,'../src',name),'utf8');
function fixture(){
 const calls=[],book={},c=vm.createContext({SpreadsheetApp:{getActiveSpreadsheet:()=>book},MTS_CONVERSION_GATE:{limit:10},MTS_COMMISSION:{pending:['','найдена, не конвертирована','ожидает лимита мтс']},mtsCommissionSource_:c=>{const link=c.get('МТС: исходная ссылка');if(!link)throw Error('link');return link;},mtsCommissionLinkKey_:v=>v,mtsComScheduleDue_:()=>false});
 vm.runInContext(src('ConversionAutoDispatch.js'),c);
 c.mtsDispatchRead_=()=>new Map([['РТК ИТ',1],['РТК ИТ ПД',1],['Другие текущие',2],['Комиссионные',2],['Архивные',3]]);
 c.mtsDispatchSecondarySettings_=()=>({commission:true,archive:true});
 c.mtsAutoDispatchCapacity_=()=>({count:7});
 c.mtsAutoConvert_=ctx=>{calls.push(['main',ctx.dispatchRank,ctx.dispatchLimit]);return {started:ctx.dispatchRank===1?1:0};};
 c.mtsAutoDispatchCommission_=(_b,n)=>{calls.push(['commission',n]);return {started:1};};
 c.mtsAutoDispatchArchive_=(_b,n)=>{calls.push(['archive',n]);return {started:1};};
 return {c,calls,book};
}
test('one existing poll fills free seats across all categories, in configured order, without manual queue state',()=>{
 const f=fixture(),result=f.c.mtsAutoDispatchRun_({deadline:Date.now()+120000});
 assert.equal(result.free,3);assert.equal(result.started,3);
 assert.deepEqual(f.calls,[['main',1,3],['main',2,2],['commission',2],['archive',1]]);
 assert.equal(result.bySource.archive,1);
});
test('full capacity does not submit; changed ranks and pause settings change the next dispatch',()=>{
 const f=fixture();f.c.mtsAutoDispatchCapacity_=()=>({count:10});
 assert.equal(f.c.mtsAutoDispatchRun_({deadline:Date.now()+120000}).started,0);
 assert.deepEqual(f.calls,[]);
 f.c.mtsAutoDispatchCapacity_=()=>({count:9});
 f.c.mtsDispatchRead_=()=>new Map([['РТК ИТ',4],['РТК ИТ ПД',4],['Другие текущие',4],['Комиссионные',2],['Архивные',1]]);
 f.c.mtsDispatchSecondarySettings_=()=>({commission:false,archive:true});
 assert.equal(f.c.mtsAutoDispatchRun_({deadline:Date.now()+120000}).started,1);
 assert.deepEqual(f.calls,[['archive',1]]);
});
test('commission candidates need neither manual selection nor existing record IDs; future, ambiguous and terminal records are not sent',()=>{
 const f=fixture();
 const row=(i,extra={})=>{const fields={'МТС: исходная ссылка':'link'+i,...extra};return {row:i,rid:fields.rid||'',sid:fields.sid||'',cv:fields.cv||'',state:fields.state||'',get:k=>fields[k]||''};};
 const rows=[row(2),row(3,{rid:'30',sid:'40',state:'найдена, не конвертирована'}),
   row(4,{'Комиссия: плановая дата':'2027-01-01'}),row(5,{state:'canceled',cv:'5'}),
   row(6,{'МТС: исходная ссылка':'dup'}),row(7,{'МТС: исходная ссылка':'dup'}),
   row(8,{state:'ошибка запуска — проверить вручную'}),row(9,{'MP4 ссылка':'yes'})];
 assert.deepEqual(Array.from(f.c.mtsAutoDispatchCommissionRows_(f.book,rows),r=>r.row),[2,3]);
});
test('secondary backlog alone wakes the existing scheduler',()=>{
 const f=fixture();f.c.mtsAutoDispatchCommissionReady_=()=>[{}];f.c.mtsAutoDispatchArchiveRows_=()=>[];
 assert.equal(f.c.mtsAutoDispatchPending_(f.book),true);
 f.c.mtsDispatchSecondarySettings_=()=>({commission:false,archive:true});
 assert.equal(f.c.mtsAutoDispatchPending_(f.book),false);
});

test('secondary trigger handoff is tied to global automation and each durable switch',()=>{
 const f=fixture();f.c.mtsRecordingScheduleEnabled_=()=>true;
 assert.equal(f.c.mtsAutoDispatchOwnsSecondary_(f.book,'archive'),true);
 f.c.mtsDispatchSecondarySettings_=()=>({commission:true,archive:false});
 assert.equal(f.c.mtsAutoDispatchOwnsSecondary_(f.book,'archive'),false);
 assert.equal(f.c.mtsAutoDispatchOwnsSecondary_(f.book,'commission'),true);
 f.c.mtsRecordingScheduleEnabled_=()=>false;
 assert.equal(f.c.mtsAutoDispatchOwnsSecondary_(f.book,'commission'),false);
});
