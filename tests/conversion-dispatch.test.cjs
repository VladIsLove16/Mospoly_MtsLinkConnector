'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict'),fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');
const c=vm.createContext({});
for(const file of ['ConversionGate.js','ConversionDispatch.js','MtsApi.js'])vm.runInContext(fs.readFileSync(path.join(__dirname,'../src',file),'utf8'),c);
const ranks=c.mtsDispatchParse_([['РТК ИТ',1],['РТК ИТ ПД',1],['Комиссионные',2],['Архивные',3],['Другие текущие',2]]);
const row=(rid,rank,owner,main=true,eligible=true)=>({rid,sid:rid,rank,owner,category:main?'РТК ИТ':'Архивные',eligible,main});
const decide=(all,rid,count,active=[],reserved={},old=[])=>c.mtsDispatchDecision_({all,ranks,index:new Map()},rid,active,{count,reserved},{getProperty:k=>old.includes(k.split(':').at(-1))?'sent':null});
test('archive yields the last free slot to a ready main record; no artificial cap when none is ready',()=>{
 const rows=[row('1',1,'A'),row('2',3,'Z',false)];
 assert.equal(decide(rows,'2',9).defer,true);
 assert.equal(decide(rows,'2',8).defer,false);
 assert.equal(decide(rows,'2',9,[{rid:'7',ownerId:'A'}]).defer,false);
 assert.equal(decide(rows,'2',9,[],{},['1']).defer,false);
});
test('same owner cannot take a lower-ranked job even with other free slots; one reservation per main owner',()=>{
 const rows=[row('1',1,'A'),row('3',1,'A'),row('2',3,'A',false)];
 const d=decide(rows,'2',0);assert.equal(d.defer,true);assert.equal(d.higher,1);
});
test('changing the ranking reverses who receives the next slot; equal ranks do not reserve',()=>{
 assert.equal(decide([row('1',3,'A'),row('2',1,'Z',false)],'1',9).defer,true);
 assert.equal(decide([row('1',1,'A'),row('2',1,'Z',false)],'2',9).defer,false);
 assert.throws(()=>c.mtsDispatchParse_([['РТК ИТ',0]]),/приоритет/);
 assert.equal(c.mtsDispatchCategory_('  ртк ит пд '),'РТК ИТ ПД');
});
test('unresolved and unapproved records do not reserve, and priority deferral is not a POST error',()=>{
 assert.equal(decide([row('1',1,'A',true,false),row('2',3,'Z',false)],'2',9).defer,false);
 const e=Error('Ожидает приоритета');e.mtsGateKind='priority';
 const result=c.mtsRecPostRejection_(e,'2');assert.equal(result.kind,'organization');assert.equal(c.mtsRecRejectionNote_(result),e.message);
});
