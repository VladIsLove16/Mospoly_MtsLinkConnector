'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict'),fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');
const source=fs.readFileSync(path.join(__dirname,'../src/SelfCheck.js'),'utf8');
function fixture(){const ctx=vm.createContext({mtsMonitorSafe_:x=>String(x)});vm.runInContext(source,ctx);return ctx;}
test('self-check records a thrown assertion as failure and missing data as distinct',()=>{
 const c=fixture();
 assert.equal(c.mtsSelfCheckCase_(()=>{throw Error('bad');}).status,'Не пройдено');
 assert.equal(c.mtsSelfCheckCase_(()=>c.mtsSelfCheckResult_('Нет данных','none')).status,'Нет данных');
 assert.equal(c.mtsSelfCheckCase_(()=>undefined).status,'Не пройдено');
});
test('archive acceptance checks actual cap and trigger, not a fictional POST',()=>{
 const c=fixture(),sh={getLastRow:()=>351},book={getSheetByName:()=>sh};
 c.mtsArchiveQueueRows_=()=>Array.from({length:350},()=>({}));
 c.mtsArchiveQueueSummary_=()=>({total:350,pending:340});
 c.mtsArchiveQueueCapacity_=()=>10;
 c.mtsArchiveQueueState_=()=>({status:'running',triggerUid:'x'});
 c.MTS_ARCHIVE_QUEUE={maxActive:10,handler:'tick'};
 c.ScriptApp={getProjectTriggers:()=>[{getHandlerFunction:()=> 'tick',getUniqueId:()=> 'x'}]};
 const r=c.mtsSelfCheckArchive_(book,[]);
 assert.equal(r.status,'Проверено');assert.match(r.detail,/10\/10/);assert.match(r.effect,/Не отправляли POST/);
 c.MTS_ARCHIVE_QUEUE.maxActive=25;
 assert.equal(c.mtsSelfCheckCase_(()=>c.mtsSelfCheckArchive_(book,[])).status,'Не пройдено');
});
test('self-check never directly calls mutating business workers',()=>{
 assert.doesNotMatch(source,/mtsRoomsApi_\(['"](?:post|put|delete|patch)|mtsRecoveryOne_\(|mtsPartnerFixExcelLink_\(|mtsArchiveQueueTick\(|mtsExceptionAppend_\(|mtsPartnerRun_\(/);
});
