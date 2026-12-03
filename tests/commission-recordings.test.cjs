'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');
const source=fs.readFileSync(path.join(__dirname,'../src/CommissionRecordings.js'),'utf8');
function fixture({sessions=[{id:20}],records=[{id:30,eventSession:{id:20},name:'Record',createAt:'2024-01-03'}]}={}){
 const calls=[];
 const ctx=vm.createContext({
  mtsBulkLinkIds_:()=>null,mtsBulkLegacyEventId_:()=> '10',
  mtsRoomsApi_:(method,p)=>{calls.push([method,p]);if(p==='organization/events/10')return {id:10,eventSessions:sessions,createUserId:5};if(p==='eventsessions/20')return {id:20,eventId:10,status:'STOP',createUserId:5,startsAt:'2024-01-03',endsAt:'2024-01-03',name:'Meeting',description:'Description',files:[{id:30,fileType:'record'}]};const e=Error(p);e.httpCode=404;throw e;},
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
 assert.deepEqual(f.calls,[['get','eventsessions/10'],['get','organization/events/10'],['get','eventsessions/20']]);
 const cells={},c={get:k=>cells[k]||'',set:(k,v)=>{cells[k]=v;}};
 f.ctx.mtsCommissionFill_(c,p);assert.equal(cells['Дисциплина'],'Meeting');assert.equal(cells['Преподаватель'],'Description');
 assert.equal(cells['ID записи'],'30');assert.equal(cells['Статус поиска записи'],'Найдена');
});
test('ambiguous session or recording is not chosen automatically',()=>{
 assert.throws(()=>fixture({sessions:[{id:20},{id:21}]}).ctx.mtsCommissionResolve_('x',[]),/eventsessions\/21/);
 assert.throws(()=>fixture({records:[{id:30,eventSession:{id:20}},{id:31,eventSession:{id:20}}]}).ctx.mtsCommissionResolve_('x',[]),/несколько записей/);
});
test('ambiguous history is blocked, canceled and completed are terminal',()=>{
 const f=fixture();
 assert.throws(()=>f.ctx.mtsCommissionHistory_([{id:1,state:'waiting',recordFile:{id:30,eventSession:{id:99}}}],'30','20'),/неоднозначную/);
 assert.equal(f.ctx.mtsCommissionTerminal_('canceled'),true);
 assert.equal(f.ctx.mtsCommissionTerminal_('waiting'),false);
});

test('submit uses exact recording ID, persists preflight marker and binding; explicit owner limit is deferred',()=>{
 const f=fixture(),calls=[],cells={'Статус конвертации':'Найдена, не конвертирована'},props=new Map();
 const c={get:k=>cells[k]||'',set:(k,v)=>{cells[k]=v;}};
 const book={getId:()=> 'book',getSheetByName:()=>null},p={rid:'30',sid:'20',eid:'10'};
 f.ctx.PropertiesService={getScriptProperties:()=>({getProperty:k=>props.get(k),setProperty:(k,v)=>props.set(k,v)})};
 f.ctx.mtsCommissionCheck_=()=>({kind:'missing',exact:{rows:[]}});
 f.ctx.mtsArchiveExpState_=()=>null;
 f.ctx.mtsRoomsItems_=v=>v;
 f.ctx.SpreadsheetApp={flush(){}};
 f.ctx.mtsRecTimingStart_=()=>{};
 f.ctx.mtsRoomsApi_=(method,path,payload,opts)=>{calls.push([method,path,opts?.retry429]);if(method==='get')return [];assert.equal(cells['Статус конвертации'],'Запрос отправлен — проверить');return {id:77};};
 assert.equal(f.ctx.mtsCommissionSubmit_(book,c,p,[]).kind,'started');
 assert.equal(cells['ID конвертации'],'77');assert.equal(cells['Статус конвертации'],'waiting');
 assert.equal(f.ctx.mtsCommissionBinding_(book,'30'),'20:77');
 assert.deepEqual(calls,[['get','eventsessions/20/converted-records',undefined],['post','records/30/conversions',false]]);
 assert.throws(()=>f.ctx.mtsCommissionSubmit_(book,c,p,[]),/предыдущая/);
 delete cells['ID конвертации'];cells['Статус конвертации']='Найдена, не конвертирована';props.clear();
 f.ctx.mtsRecPostRejection_=()=>({kind:'busy'});f.ctx.mtsRecRejectionNote_=()=> 'Owner limit';
 f.ctx.mtsRoomsApi_=(method)=>{if(method==='get')return [];throw Error('owner limit');};
 assert.equal(f.ctx.mtsCommissionSubmit_(book,c,p,[]).kind,'deferred');
 assert.equal(cells['Статус конвертации'],'Ожидает лимита МТС');
});

test('legacy URL can be confirmed as direct session without querying series',()=>{
 const f=fixture(),calls=[];
 f.ctx.mtsRoomsApi_=(method,path)=>{calls.push([method,path]);assert.equal(path,'eventsessions/10');
  return {id:10,eventId:90,link:'https://my.mts-link.ru/j/5/10',status:'STOP',createUserId:5,startsAt:'2024-01-03',files:[{id:30,fileType:'record'}]};};
 f.ctx.mtsArchiveSearch_=()=>[{id:30,eventSession:{id:10},createAt:'2024-01-03'}];
 const p=f.ctx.mtsCommissionResolve_('https://my.mts-link.ru/j/5/10',[]);
 assert.equal(p.rid,'30');assert.equal(p.sid,'10');assert.equal(p.eid,'90');
 assert.deepEqual(calls,[['get','eventsessions/10']]);
});
test('series with multiple sessions is resolved only when exactly one has a recording',()=>{
 const f=fixture(),calls=[];
 f.ctx.mtsRoomsApi_=(method,path)=>{calls.push(path);
  if(path==='eventsessions/10'){const e=Error('Not Acceptable');e.httpCode=406;throw e;}
  if(path==='organization/events/10')return {id:10,eventSessions:[20,21],createUserId:5};
  const id=Number(path.split('/').pop());return {id,eventId:10,status:'STOP',createUserId:5,startsAt:'2024-01-03',files:[]};
 };
 f.ctx.mtsArchiveSearch_=()=>[{id:30,eventSession:{id:20},createAt:'2024-01-03'}];
 assert.equal(f.ctx.mtsCommissionResolve_('https://my.mts-link.ru/j/5/10',[]).sid,'20');
 f.ctx.mtsArchiveSearch_=()=>[{id:30,eventSession:{id:20}},{id:31,eventSession:{id:21}}];
 assert.throws(()=>f.ctx.mtsCommissionResolve_('https://my.mts-link.ru/j/5/10',[]),/несколько сессий с записями/);
});
test('unconfirmed alias and HTTP 406 do not select a random session',()=>{
 const f=fixture();
 f.ctx.mtsRoomsApi_=(method,path)=>{
  if(path==='eventsessions/10')return {id:10,link:'https://my.mts-link.ru/j/other/10',status:'STOP'};
  const e=Error('Not Acceptable');e.httpCode=406;throw e;
 };
 assert.throws(()=>f.ctx.mtsCommissionResolve_('https://my.mts-link.ru/j/5/10',[]),/HTTP 406/);
});

test('empty archived series uses exact record URL, actual session ID and owner',()=>{
 const f=fixture(),calls=[];
 f.ctx.mtsRoomsItems_=v=>v;
 f.ctx.mtsRoomsApi_=(method,path)=>{
  calls.push(path);
  if(path==='eventsessions/10'){const e=Error('Not Acceptable');e.httpCode=406;throw e;}
  if(path==='organization/events/10')return {id:10,eventSessions:[],createUserId:5,startsAt:'2024-01-03'};
  if(path.startsWith('records?'))return [
    {id:31,link:'https://my.mts-link.ru/other/10/record-new/55',eventSession:{id:99},createAt:'2024-01-03'},
    {id:30,link:'https://my.mts-link.ru/5/10/record-new/999/record-file/30',eventSession:{id:20},createAt:'2024-01-03'}
  ];
  if(path==='eventsessions/20')return {id:20,eventId:10,status:'STOP',createUserId:5,files:[{id:30,fileType:'record'}]};
  throw Error(path);
 };
 const p=f.ctx.mtsCommissionResolve_('https://my.mts-link.ru/j/5/10',[]);
 assert.equal(p.sid,'20');assert.equal(p.rid,'30');assert.ok(calls.some(p=>p.includes('&userId=5')));
 assert.ok(!calls.includes('eventsessions/999'));
});
test('HTTP 406 can recover through complete bounded archive inventory without guessing owner',()=>{
 const f=fixture(),calls=[];
 f.ctx.mtsRoomsItems_=v=>v;
 f.ctx.mtsRoomsApi_=(method,path)=>{
  calls.push(path);
  if(path==='eventsessions/10'||path==='organization/events/10'){const e=Error('Not Acceptable');e.httpCode=406;throw e;}
  if(path.startsWith('records?'))return path.includes('2024-01-01')?
    [{id:30,link:'https://events.webinar.ru/5/10/record-new/999',eventSession:{id:20},createAt:'2024-01-03'}]:[];
  if(path==='eventsessions/20')return {id:20,status:'STOP',createUserId:5};
  throw Error(path);
 };
 const period=f.ctx.mtsCommissionPeriod_('https://cloud.mail.ru/public/example/2023-2024');
 assert.equal(f.ctx.mtsCommissionResolve_('https://my.mts-link.ru/j/5/10',[],{period}).rid,'30');
 assert.equal(calls.filter(p=>p.startsWith('records?')).length,2);
 assert.ok(calls.filter(p=>p.startsWith('records?')).every(p=>!p.includes('userId')));
});
test('archive matching requires both alias and whole event number, and consistent record-file ID',()=>{
 const f=fixture(),link='https://my.mts-link.ru/j/5/10';
 for(const url of ['https://my.mts-link.ru/55/10/record-new/20','https://my.mts-link.ru/5/100/record-new/20','https://my.mts-link.ru/5/10/record-new/20/record-file/31'])
   assert.equal(f.ctx.mtsCommissionRecordLinkMatch_(link,{id:30,link:url}),false);
 assert.equal(f.ctx.mtsCommissionRecordLinkMatch_(link,{id:30,link:'https://my.mts-link.ru/5/10/record-new/20/record-file/30'}),true);
});
