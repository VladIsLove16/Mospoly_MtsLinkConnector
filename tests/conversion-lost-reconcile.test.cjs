'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict'),fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');
const c=vm.createContext({});
vm.runInContext(fs.readFileSync(path.join(__dirname,'../src/ConversionLostReconcile.js'),'utf8'),c);
test('lost conversion adoption requires one exact record and session, never guesses from no results',()=>{
 const row={rid:'10',sid:'20',cv:'30'},x={id:'31',state:'completed',recordFile:{id:'10',eventSession:{id:'20'}}};
 assert.equal(c.mtsConversionLostMatch_(row,[x]).id,'31');
 assert.equal(c.mtsConversionLostMatch_(row,[]),null);
 assert.equal(c.mtsConversionLostMatch_(row,[x,{...x,id:'32'}]),null);
 assert.equal(c.mtsConversionLostMatch_(row,[{...x,recordFile:{id:'10',eventSession:{id:'99'}}}]),null);
 assert.equal(c.mtsConversionLostMatch_(row,[x,{id:'30',state:'canceled',recordFile:{id:'11',eventSession:{id:'20'}}}]),null);
});
