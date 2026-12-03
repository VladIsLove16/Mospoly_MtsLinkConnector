'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');
const source=fs.readFileSync(path.join(__dirname,'../src/CommissionRecordings.js'),'utf8');
function fixture({sessions=[{id:20}],records=[{id:30,eventSession:{id:20},name:'Record',createAt:'2024-01-03'}]}={}){
 const calls=[];
 const ctx=vm.createContext({
  mtsBulkLinkIds_:()=>null,mtsBulkLegacyEventId_:()=> '10',
  mtsRoomsApi_:(method,p)=>{calls.push([method,p]);if(p==='organization/events/10')return {id:10,eventSessions:sessions,createUserId:5};if(p==='eventsessions/20')return {id:20,eventId:10,status:'STOP',createUserId:5,startsAt:'2024-01-03',endsAt:'2024-01-03',name:'Meeting',description:'Description',files:[{id:30,fileType:'record'}]};throw Error(p);},
  mtsArchiveExpOwner_:o=>String(o.createUserId),mtsArchiveOwner_:()=>({id:'5',email:'owner@example.test'}),
  mtsArchiveExpDay_:()=> '2024-01-03',mtsArchiveSearch_:()=>records,
  mtsRecSourceFields_:()=>({'Длительность записи, с':3600,'Размер исходной записи, байт':1000,'МТС: просмотр записи':'https://my.mts-link.ru/5/10/record-new/20/record-file/30'}),
  mtsArchiveText_:v=>String(v),mtsArchiveExpActive_:x=>['waiting','processing'].includes(x.state)
 });
 vm.runInContext(source,ctx);return {ctx,calls};
}
test('legacy meeting link resolves event, session, exact recording, owner and fields',()=>{
 const f=fixture(),p=f.ctx.mtsCommissionResolve_('https://my.mts-link.ru/j/5/10',[]);
 assert.equal(p.rid,'30');assert.equal(p.sid,'20');assert.equal(p.owner.email,'owner@example.test');
 assert.equal(p.session.description,'Description');
 assert.deepEqual(f.calls,[['get','organization/events/10'],['get','eventsessions/20']]);
 const cells={},c={get:k=>cells[k]||'',set:(k,v)=>{cells[k]=v;}};
 f.ctx.mtsCommissionFill_(c,p);assert.equal(cells['Дисциплина'],'Meeting');assert.equal(cells['Преподаватель'],'Description');
 assert.equal(cells['ID записи'],'30');assert.equal(cells['Статус поиска записи'],'Найдена');
});
test('ambiguous session or recording is not chosen automatically',()=>{
 assert.throws(()=>fixture({sessions:[{id:20},{id:21}]}).ctx.mtsCommissionResolve_('x',[]),/единственная сессия/);
 assert.throws(()=>fixture({records:[{id:30,eventSession:{id:20}},{id:31,eventSession:{id:20}}]}).ctx.mtsCommissionResolve_('x',[]),/несколько записей/);
});
test('ambiguous history is blocked, canceled and completed are terminal',()=>{
 const f=fixture();
 assert.throws(()=>f.ctx.mtsCommissionHistory_([{id:1,state:'waiting',recordFile:{id:30,eventSession:{id:99}}}],'30','20'),/неоднозначную/);
 assert.equal(f.ctx.mtsCommissionTerminal_('canceled'),true);
 assert.equal(f.ctx.mtsCommissionTerminal_('waiting'),false);
});
