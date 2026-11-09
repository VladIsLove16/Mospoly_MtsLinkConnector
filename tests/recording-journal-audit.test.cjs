'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');
const source=name=>fs.readFileSync(path.join(__dirname,'../src',name),'utf8');

function fixture({oldFilter=true,appendFails=false}={}){
  let headings=['Время','ID запуска','Этап','Результат','Сообщение'];
  const logs=[],rows=[[new Date('2026-10-29T10:00:00Z'),'old','цикл','готово','Previous cycle']];
  const previousCriteria={hiddenValues:['hidden']};
  let basicFilter=oldFilter?makeFilter(5,new Map([[3,previousCriteria]])):null;
  let removed=0,created=0;
  function makeFilter(width,criteria){
    return {
      getRange:()=>({
        getRow:()=>1,getColumn:()=>1,
        getLastColumn:()=>width,getLastRow:()=>300
      }),
      getColumnFilterCriteria:col=>criteria.get(col)||null,
      setColumnFilterCriteria:(col,c)=>criteria.set(col,c),
      remove:()=>{removed++;basicFilter=null;}
    };
  }
  const journal={
    getLastColumn:()=>headings.length,getLastRow:()=>rows.length+1,
    getMaxRows:()=>300,
    getFilter:()=>basicFilter,
    getRange:(r,c,n=1,width=1)=>({
      getDisplayValues:()=>Array.from({length:n},(_,i)=>
        Array.from({length:width},(_,j)=>r+i===1?headings[c+j-1]||'':'')),
      setValue:v=>{assert.equal(r,1);headings[c-1]=v;},
      setValues:v=>{headings.splice(c-1,v[0].length,...v[0]);},
      createFilter:()=>{
        created++;
        basicFilter=makeFilter(width,new Map());
        return basicFilter;
      }
    }),
    setFrozenRows:()=>{},
    appendRow:row=>{
      if(appendFails)throw Error('journal temporarily unavailable');
      rows.push(row);
    }
  };
  const recordSheet={getLastRow:()=>2,getLastColumn:()=>1};
  const book={
    getSheetByName:name=>name==='МТС Журнал'?journal:name==='МТС Записи'?recordSheet:null,
    insertSheet:()=>{throw Error('Existing journal should be reused');}
  };
  const properties=new Map([
    ['MTS_AUTO_ENABLED','true'],['MTS_AUTO_RECORDINGS','true'],
    ['MTS_RECORD_SCHEDULE_ENABLED','true'],['MTS_RECORD_AUTO_UPLOAD','true'],
    // The fixture is checking an idle tick AFTER the morning discovery.
    ['MTS_RECORD_DISCOVERY_COMPLETED_SLOT','2026-10-30-morning']
  ]);
  const ctx=vm.createContext({
    Utilities:{formatDate:(date,zone,pattern)=>{
      assert.equal(zone,'Europe/Moscow');
      return pattern==='yyyy-MM-dd'?'2026-10-30':'10';
    }},
    PropertiesService:{getScriptProperties:()=>({
      getProperty:k=>properties.get(k)||'',setProperty:(k,v)=>properties.set(k,v),
      deleteProperty:k=>properties.delete(k)
    })},
    SpreadsheetApp:{getActiveSpreadsheet:()=>book,flush:()=>{}},
    LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock:()=>{}})},
    Logger:{log:x=>logs.push(x)},
    MTS_REC:{sheetName:'МТС Записи'},
    mtsAutoIndex_:()=>new Map(),
    mtsAutoDiscover_:()=>({added:0}),
    mtsAutoCheckConversions_:()=>({checked:2,done:1}),
    mtsAutoConvert_:()=>({started:1,existing:0}),
    mtsAutoUpload_:()=>({uploaded:1}),
    mtsAutoCheckUploads_:()=>({checked:1,done:1}),
    mtsRoomsApi_:(method,uri)=>{
      if(uri==='records/conversions/567')return {state:'completed',progress:100};
      if(uri==='fileSystem/file/567')return {downloadUrl:'https://example.org/temp.mp4',size:100};
      return {id:567};
    },
    mtsRecRequireHttps_:()=>{},
    mtsYdPrivateLink_:()=> 'private-link',
    mtsYdFolder_:()=> 'disk:/Private',
    mtsYdEnsureFolder_:()=>{},
    mtsYdGetResource_:()=> null,
    mtsYdSource_:()=> 'https://example.org/file.mp4',
    mtsYdRequest_:()=>({href:'https://cloud-api.yandex.net/v1/disk/operations/abc'})
  });
  vm.runInContext(source('CycleAutomation.js'),ctx);
  vm.runInContext(source('RecordingSchedule.js'),ctx);
  vm.runInContext(source('Recordings.js'),ctx);
  vm.runInContext(source('StorageYandex.js'),ctx);
  // Replace the real Yandex network and folder implementation after the VM
  // defines the production functions. This validates logging, not live OAuth.
  ctx.mtsYdFolder_=()=> 'disk:/Private';
  ctx.mtsYdEnsureFolder_=()=>{};
  ctx.mtsYdGetResource_=()=>null;
  ctx.mtsYdSource_=()=> 'https://example.org/file.mp4';
  ctx.mtsYdRequest_=()=>({
    href:'https://cloud-api.yandex.net/v1/disk/operations/abc'
  });
  ctx.mtsRecordingSchedulePending_=()=>true;
  return {ctx,headings:()=>headings,rows,logs,created:()=>created,
    removed:()=>removed,filter:()=>basicFilter,previousCriteria};
}
function cell(f,row,field){
  const i=f.headings().indexOf(field);assert.ok(i>=0,field);
  return row[i];
}
test('existing МТС Журнал keeps five legacy columns, adds typed filter columns and preserves filter criteria',()=>{
  const f=fixture();
  const ok=f.ctx.mtsAuditWrite_(new Date('2026-10-30T10:00:00Z'),
    'poll-test','автопроверка','выполнено','2 ready','Проверка 10 мин','471','room@example.org','расписание');
  assert.equal(ok,true);
  assert.deepEqual(f.headings().slice(0,5),
    ['Время','ID запуска','Этап','Результат','Сообщение']);
  assert.deepEqual(f.headings().slice(5),
    ['Дата','Тип операции','ID записи','Аккаунт','Источник']);
  assert.equal(f.rows.length,2);
  assert.equal(cell(f,f.rows[1],'Дата').toISOString().slice(0,10),'2026-10-30');
  assert.equal(cell(f,f.rows[1],'Тип операции'),'Проверка 10 мин');
  assert.equal(cell(f,f.rows[1],'ID записи'),'471');
  assert.equal(cell(f,f.rows[1],'Аккаунт'),'room@example.org');
  assert.equal(f.removed(),1);
  assert.equal(f.created(),1);
  assert.equal(f.filter().getColumnFilterCriteria(3),f.previousCriteria);
  f.ctx.mtsAuditWrite_(new Date(),'another','цикл','готово','','Полный цикл','','','автоматизация');
  assert.equal(f.created(),1,'do not reset an existing filter on every log entry');
});
test('ten-minute poll writes one report with check, conversion and Yandex counts',()=>{
  const f=fixture({oldFilter:false});
  const result=f.ctx.mtsRecordingSchedulePoll();
  assert.equal(result.mode,'poll');
  assert.equal(f.created(),1);
  const row=f.rows.at(-1);
  assert.equal(cell(f,row,'Тип операции'),'Проверка 10 мин');
  assert.equal(cell(f,row,'Результат'),'выполнено');
  assert.match(cell(f,row,'Сообщение'),/MP4 проверено: 2/);
  assert.match(cell(f,row,'Сообщение'),/подтверждено загрузок: 1/);
  assert.match(cell(f,row,'ID запуска'),/^poll-/);
});
test('idle in-hours poll never logs a no-task event; outside-hours is also quiet',()=>{
  const f=fixture();
  f.ctx.mtsRecordingSchedulePending_=()=>false;
  const before=f.rows.length;
  assert.equal(f.ctx.mtsRecordingSchedulePoll().skipped,true);
  assert.equal(f.rows.length,before,'no journal noise for idle 10-minute trigger');
  f.ctx.mtsRecordingScheduleWindow_=()=>false;
  assert.equal(f.ctx.mtsRecordingSchedulePoll().skipped,true);
  assert.equal(f.rows.length,before);
});
test('transition from waiting to MP4 completed logged once with no temporary download URL',()=>{
  const f=fixture();
  const fields={'ID записи':'101','Аккаунт':'room@example.org',
    'ID конвертации':'567','Статус конвертации':'waiting'};
  const c={get:name=>String(fields[name]??''),set:(name,val)=>{fields[name]=String(val);}};
  assert.equal(f.ctx.mtsRecRefresh_(c),'completed');
  assert.equal(f.ctx.mtsRecRefresh_(c),'completed');
  const hits=f.rows.filter(row=>cell(f,row,'Тип операции')==='Конвертация MP4');
  assert.equal(hits.length,1);
  assert.equal(cell(f,hits[0],'Результат'),'готово');
  assert.equal(cell(f,hits[0],'ID записи'),'101');
  assert.doesNotMatch(JSON.stringify(hits),/temp\.mp4/);
});
test('Yandex verified upload logged once, and sent upload receives a separate event',()=>{
  const f=fixture();
  const fields={'ID записи':'222','Аккаунт':'room@example.org',
    'Размер MP4, байт':'100','Яндекс: путь':'disk:/Private/222.mp4',
    'Яндекс: статус':'В процессе'};
  const c={get:name=>String(fields[name]??''),set:(name,val)=>{fields[name]=String(val);}};
  f.ctx.mtsYdConfirmFile_(c,{type:'file',size:100});
  f.ctx.mtsYdConfirmFile_(c,{type:'file',size:100});
  const hits=f.rows.filter(row=>cell(f,row,'Тип операции')==='Загрузка Яндекс');
  assert.equal(hits.length,1);
  assert.equal(cell(f,hits[0],'Результат'),'подтверждено');
  const fresh={'ID записи':'223','Аккаунт':'second@example.org','Статус конвертации':'completed',
    'Яндекс: путь':'disk:/Private/223.mp4'};
  const c2={get:name=>String(fresh[name]??''),set:(name,val)=>{fresh[name]=String(val);}};
  f.ctx.mtsYdSubmit_(c2,true);
  assert.equal(cell(f,f.rows.at(-1),'Результат'),'отправлено');
  assert.equal(cell(f,f.rows.at(-1),'ID записи'),'223');
});
test('failure writing audit never causes API operation to retry or fail',()=>{
  const f=fixture({appendFails:true});
  const fields={'ID записи':'101','Аккаунт':'room@example.org',
    'ID конвертации':'567','Статус конвертации':'waiting'};
  const c={get:name=>String(fields[name]??''),set:(name,val)=>{fields[name]=String(val);}};
  assert.equal(f.ctx.mtsRecRefresh_(c),'completed');
  assert.equal(fields['Статус конвертации'],'completed');
  assert.ok(f.logs.some(x=>String(x).includes('Ошибка записи централизованного журнала')));
});
