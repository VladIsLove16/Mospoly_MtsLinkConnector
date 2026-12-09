'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict'),fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');
const ctx=vm.createContext({});
vm.runInContext(fs.readFileSync(path.join(__dirname,'../src/WorkloadRegistry.js'),'utf8'),ctx);
test('multiline meeting descriptions become single line without dropping words or formula escaping',()=>{
 assert.equal(ctx.mtsWorkloadText_('  Уважаемые студенты!\r\n\n  Встреча\tв 10:00. '),'Уважаемые студенты! Встреча в 10:00.');
 assert.equal(ctx.mtsWorkloadText_('=SUM(1,2)\nПримечание'),"'=SUM(1,2) Примечание");
 assert.equal(ctx.mtsWorkloadText_('Викторов\nИлья Андриянович'),'Викторов Илья Андриянович');
});
