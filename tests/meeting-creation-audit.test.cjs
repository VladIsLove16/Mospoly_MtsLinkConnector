'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const vm=require('node:vm');
const fs=require('node:fs');
const path=require('node:path');

function load(files,globals){
 const context=vm.createContext({...globals});
 for(const name of files)vm.runInContext(fs.readFileSync(
   path.join(__dirname,'../src',name),'utf8'),context,{filename:name});
 return context;
}
function master(rows){
 const headings=['дисциплина','преподаватель','почта преподавателя',
 'почта менеджеров преподавателя','ссылка','аккаунт','партнер'];
 return {
  getName:()=> 'ППС и расписание',getSheetId:()=>7,getLastRow:()=>rows.length+1,getLastColumn:()=>7,
  getRange:(row,col,n=1,w=1)=>({
   getDisplayValue:()=>String((row===1?headings:rows[row-2])[col-1]||''),
   getDisplayValues:()=>Array.from({length:n},(_,i)=>(row+i===1?headings:rows[row+i-2]||[]).slice(col-1,col+w-1))
  })
 };
}
const data=(title,email,manager='manager@example.edu',partner='Кодерлайн')=>({
 title,description:'Иванов',teacherEmails:email?[email]:[],managerEmails:manager?[manager]:[],
 link:'',partner
});
const map={'ссылка':[5],'аккаунт':[6],'партнер':[7],'дата создания':[8]};
test('creation audit writes exact row, partner and reason only to shared journal',()=>{
 const calls=[],sh=master([['Физика','Иванов','','','','','Кодерлайн']]);
 const c=load(['MeetingCreateAudit.js'],{
   Logger:{log:()=>{}},
   mtsAuditWrite_:(...args)=>{calls.push(args);return true;}
 });
 c.mtsMeetingCreateAudit_(sh,2,'пропущено','нет почты преподавателя','Ручное создание','run-1');
 assert.equal(calls.length,1);
 assert.equal(calls[0][1],'run-1');
 assert.equal(calls[0][2],'создание встреч');
 assert.equal(calls[0][3],'пропущено');
 assert.match(calls[0][4],/Строка 2; партнёр Кодерлайн; дисциплина Физика; нет почты/);
 assert.equal(calls[0][5],'Ручное создание');
});
test('manual bulk create audits missing emails and successful row, without blocking batch',()=>{
 const ds=[data('Алгебра',null),data('Геометрия','teacher@example.edu')];
 const sh=master([
   ['Алгебра','Иванов','','manager@example.edu','','','Кодерлайн'],
   ['Геометрия','Иванов','teacher@example.edu','manager@example.edu','','','Кодерлайн']]);
 const log=[],created=[],reports=[],props=new Map(),triggers=[];
 const c=load(['MeetingCreateAudit.js','BulkOperations.js'],{
   Logger:{log:()=>{}},
   SpreadsheetApp:{getActiveSpreadsheet:()=>({getId:()=> 'book'})},
   PropertiesService:{getScriptProperties:()=>({getProperty:k=>props.get(k)||null,setProperty:(k,v)=>props.set(k,v),deleteProperty:k=>props.delete(k)})},
   ScriptApp:{getProjectTriggers:()=>triggers.slice(),deleteTrigger:t=>triggers.splice(triggers.indexOf(t),1),
     newTrigger:name=>({timeBased:()=>({after:()=>({create:()=>{const t={getHandlerFunction:()=>name};triggers.push(t);return t;}})})})},
   Utilities:{getUuid:()=> 'job',DigestAlgorithm:{SHA_256:'sha'},computeDigest:(_a,b)=>b,base64EncodeWebSafe:x=>x},
   mtsRoomsNormalize_:x=>String(x||'').toLowerCase().trim(),
   mtsRoomsHeaderMap_:()=>map,
   MTS_ROOMS:{outputColumns:['ссылка','дата создания','аккаунт']},
   mtsAuditWrite_:(...args)=>{log.push(args);return true;},
   mtsBulkSource_:()=>({sh,map,rows:[2,3]}),
   mtsBulkConfirm_:()=>true,mtsBulkLock_:fn=>fn(),
   mtsBulkReport_:(...args)=>reports.push(args),
   mtsBulkError_:e=>{throw e;},
   mtsRoomsRow_:(_sh,row)=>ds[row-2],
   mtsRoomsSnapshot_:()=>({counts:new Map()}),
   mtsRoomsReadState_:()=>null,
   mtsRoomsChooseOwner_:()=>({id:100}),
   mtsRoomsCreateRow_:(_sh,d)=>{created.push(d.title);return true;}
 });
 // BulkOperations declares UI helpers; install the isolated mocks after load.
 c.mtsBulkSource_=()=>({sh,map,rows:[2,3]});
 c.mtsBulkConfirm_=()=>true;
 c.mtsBulkLock_=fn=>fn();
 c.mtsBulkReport_=(...args)=>reports.push(args);
 c.mtsBulkError_=e=>{throw e;};
 c.mtsBulkCreate_('all');
 assert.deepEqual(created,['Геометрия']);
 assert.deepEqual(log.map(x=>x[3]),['пропущено','создано','завершено']);
 assert.match(log[0][4],/Строка 2.*почта преподавателя/);
 assert.match(log[1][4],/Строка 3.*постоянная ссылка/);
 assert.equal(reports[0][1]['Пропущено из-за неполных данных'],1);
});
test('automatic creation logs blocked row and API failure before stopping cycle',()=>{
 const ds=[data('Алгебра',null),data('Геометрия','teacher@example.edu')];
 const sh=master([
 ['Алгебра','Иванов','','manager@example.edu','','','Кодерлайн'],
 ['Геометрия','Иванов','teacher@example.edu','manager@example.edu','','','Кодерлайн']]);
 const logs=[],props=new Map();
 const c=load(['MeetingCreateAudit.js','MeetingAutomation.js'],{
  Logger:{log:()=>{}},mtsAuditWrite_:(...args)=>{logs.push(args);return true;},
  mtsAutoMaster_:()=>sh,mtsRoomsHeaderMap_:()=>({...map}),
  mtsRoomsRow_:(_sh,row)=>({...ds[row-2],row}),
  mtsRoomsNormalize_:x=>String(x||'').toLowerCase(),
  mtsRoomsSnapshot_:()=>({counts:new Map()}),
  mtsRoomsReadState_:()=>null,
  mtsRoomsChooseOwner_:()=>{throw Error('МТС API не вернул свободного владельца');},
  PropertiesService:{getScriptProperties:()=>({
   getProperty:k=>props.get(k)||'',setProperty:(k,v)=>props.set(k,v)
  })},LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock(){}})},
  MTS_ROOMS:{outputColumns:['ссылка','дата создания','аккаунт']}
 });
 // Required headers for the automation's preflight.
 const fullMap=Object.fromEntries(['дисциплина','преподаватель','почта преподавателя',
   'почта менеджеров преподавателя','ссылка','дата создания','аккаунт','партнер']
   .map((x,i)=>[x,[i+1]]));
 c.mtsRoomsHeaderMap_=()=>fullMap;
 const result=c.mtsAutoCreateMeetingsBatch_();
 assert.equal(result.created,0);
 assert.equal(result.warnings.length,1);
 assert.match(result.issues[0],/Строка 3.*свободного владельца/);
 assert.deepEqual(logs.map(x=>x[3]),['пропущено','ошибка']);
 assert.match(logs[1][4],/Строка 3/);
});

test('automatic duplicate detection reads partner heading outside MTS_ROOMS columns',()=>{
 const ds=[data('Физика','teacher@example.edu','manager@example.edu','Кодерлайн'),
   data('Физика','teacher@example.edu','manager@example.edu','Другой партнёр')];
 const sh=master([
 ['Физика','Иванов','teacher@example.edu','manager@example.edu','','','Кодерлайн'],
 ['Физика','Иванов','teacher@example.edu','manager@example.edu','','','Другой партнёр']
 ]);
 const withoutPartner=Object.fromEntries(['дисциплина','преподаватель',
   'почта преподавателя','почта менеджеров преподавателя','ссылка',
   'дата создания','аккаунт'].map((name,i)=>[name,[i+1]]));
 const logs=[],created=[],props=new Map();
 const c=load(['MeetingCreateAudit.js','MeetingAutomation.js'],{
  Logger:{log:()=>{}},mtsAuditWrite_:(...args)=>{logs.push(args);return true;},
  mtsAutoMaster_:()=>sh,mtsRoomsHeaderMap_:()=>withoutPartner,
  mtsRoomsRow_:(_sh,row)=>({...ds[row-2],row}),
  mtsRoomsNormalize_:x=>String(x||'').toLowerCase().trim(),
  mtsRoomsSnapshot_:()=>({counts:new Map()}),
  mtsRoomsReadState_:()=>null,
  mtsRoomsChooseOwner_:()=>({id:100}),
  mtsRoomsCreateRow_:(_sh,d)=>{created.push(d.row);return true;},
  PropertiesService:{getScriptProperties:()=>({
    getProperty:k=>props.get(k)||'',setProperty:(k,v)=>props.set(k,v)
  })},
  LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock(){}})}
 });
 const result=c.mtsAutoCreateMeetingsBatch_();
 assert.equal(result.created,2);
 assert.equal(result.warnings.length,0);
 assert.deepEqual(created,[2,3]);
 assert.deepEqual(logs.map(x=>x[3]),['создано','создано']);
});
