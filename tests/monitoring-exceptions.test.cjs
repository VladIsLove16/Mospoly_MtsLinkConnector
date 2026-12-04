'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict');
const fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');
const moduleSource=name=>fs.readFileSync(path.join(__dirname,'../src/'+name),'utf8');
function fixture(){
  const sheets=new Map(),props=new Map(),alerts=[],audits=[],prompts=[];
  let active=null,selectedRow=5,day='2026-11-23',locks=0,partnerError=false;
  const snapshot={at:new Date().toISOString(),checkedAt:'23.11.2026 15:00:00',
    status:'checked',checked:8,total:8,conflictCount:2,warningCount:1,
    conflicts:[
      'Партнёр «РТК ИТ», строка 13: преподаватель не согласовал встречу, нет ссылки',
      'Партнёр «Каталог»: одна ссылка в строках 6 и 7'
    ],warnings:['РТК ИТ, строка 2: email преподавателя не найден']};
  props.set('MTS_MONITOR_PARTNER_V1',JSON.stringify(snapshot));
  props.set('MTS_AUTO_ENABLED','true');
  const cellSheet=name=>{
    const cells=new Map(),sheet={
      getName:()=>name,getMaxRows:()=>250,getMaxColumns:()=>30,
      getLastRow:()=>Math.max(0,...[...cells.keys()].filter(k=>
        cells.get(k)!==''&&cells.get(k)!=null).map(k=>Number(k.split(':')[0]))),
      getLastColumn:()=>Math.max(0,...[...cells.keys()].filter(k=>
        cells.get(k)!==''&&cells.get(k)!=null).map(k=>Number(k.split(':')[1]))),
      setFrozenRows:()=>{},insertRowsAfter:()=>{},
      insertColumnsAfter:()=>{},
      getRange:(r,c=1,n=1,w=1)=>{
        const range={
          getRow:()=>r,getNumRows:()=>n,
          getDisplayValues:()=>Array.from({length:n},(_,i)=>
            Array.from({length:w},(_,j)=>String(cells.get((r+i)+':'+(c+j))??''))),
          setValues:values=>{
            assert.equal(values.length,n);
            for(let i=0;i<n;i++)for(let j=0;j<w;j++)
              cells.set((r+i)+':'+(c+j),values[i][j]);
            return range;
          },
          setValue:value=>{cells.set(r+':'+c,value);return range;},
          setFontWeight:()=>range,setFontSize:()=>range
        };
        return range;
      },
      appendRow:row=>{
        const next=sheet.getLastRow()+1;
        sheet.getRange(next,1,1,row.length).setValues([row]);
      }
    };
    sheets.set(name,sheet);return sheet;
  };
  const recordings=cellSheet('МТС Записи');
  const recHeaders=['ID записи','Дисциплина','Преподаватель','Аккаунт',
    'Статус конвертации','Яндекс: статус','Яндекс: ошибка',
    'МТС: диагностика','МТС: действие','MP4 ссылка','Яндекс: ссылка'];
  recordings.getRange(1,1,1,recHeaders.length).setValues([recHeaders]);
  recordings.getRange(2,1,1,recHeaders.length).setValues([[
    '2177570993','Программирование','Иванов','owner@example.edu',
    'Ошибка запуска — проверить вручную','','',
    'API HTTP 403: Record File is not ready yet','Проверить запуск в МТС','',''
  ]]);
  const book={getSheetByName:name=>sheets.get(name)||null,
    insertSheet:name=>cellSheet(name)};
  const answers=[],userUi={
    ButtonSet:{OK_CANCEL:'OK_CANCEL',YES_NO:'YES_NO'},
    Button:{OK:'OK',YES:'YES'},
    alert:(...args)=>{alerts.push(args);return 'YES';},
    prompt:(...args)=>{
      prompts.push(args);
      return {getSelectedButton:()=>answers.length?'OK':'CANCEL',
        getResponseText:()=>answers.shift()||''};
    }
  };
  const ctx=vm.createContext({
    MTS_REC:{sheetName:'МТС Записи'},
    PropertiesService:{getScriptProperties:()=>({
      getProperty:k=>props.get(k)||'',setProperty:(k,v)=>props.set(k,String(v)),
      deleteProperty:k=>props.delete(k)
    })},
    LockService:{getScriptLock:()=>({
      tryLock:()=>{assert.equal(locks,0,'nested lock');locks++;return true;},
      releaseLock:()=>{assert.equal(locks,1);locks--;}
    })},
    ScriptApp:{getProjectTriggers:()=>[{getHandlerFunction:()=> 'mtsMonitorDaily'}]},
    Utilities:{formatDate:(_d,_zone,format)=>{
      assert.equal(_zone,'Europe/Moscow');
      return format==='yyyy-MM-dd'?day:'23.11.2026 15:00:00';
    }},
    SpreadsheetApp:{
      getActiveSpreadsheet:()=>book,
      getActiveSheet:()=>active,
      setActiveSheet:sheet=>{active=sheet;},
      getActiveRange:()=>({
        getRow:()=>selectedRow,getNumRows:()=>1
      }),
      getUi:()=>userUi
    },
    Session:{getEffectiveUser:()=>({getEmail:()=> 'admin@example.edu'}),
      getActiveUser:()=>({getEmail:()=>''})},
    Logger:{log:()=>{}},
    mtsRoomsNormalize_:v=>String(v).trim().toLowerCase(),
    mtsRecColumns_:()=>Object.fromEntries(recHeaders.map((h,i)=>[h.toLowerCase(),i+1])),
    mtsAuditWrite_:(...args)=>{audits.push(args);return true;},
    mtsRoomsError_:e=>{throw e;}
  });
  vm.runInContext(moduleSource('OperationsMonitor.js'),ctx);
  vm.runInContext(moduleSource('MonitoringExceptions.js'),ctx);
  const monitor=()=>book.getSheetByName('МТС Контроль'),
    ledger=()=>book.getSheetByName('МТС Исключения'),
    visible=()=>ctx.mtsMonitorCollect_(book).rows;
  function findControl(phrase){
    const sh=monitor(),n=sh.getLastRow();
    for(let row=5;row<=n;row++){
      const r=sh.getRange(row,1,1,10).getDisplayValues()[0];
      if(r[0]==='Проблема'&&r.join(' ').includes(phrase))return row;
    }
    return 0;
  }
  return {ctx,props,book,snapshot,alerts,prompts,answers,audits,recordings,
    monitor,ledger,findControl,refresh:()=>ctx.mtsMonitorRefresh_(),
    setDay:value=>{day=value;},setSelection:row=>{selectedRow=row;},
    activate:sh=>{active=sh;},
    get lockHeld(){return locks;}
  };
}

test('confirmed acceptable partner issue is hidden, retained in append-only history',()=>{
 const f=fixture();f.refresh();
 const before=f.findControl('строка 13');
 assert.ok(before>4);
 const recordStatus=f.recordings.getRange(2,5).getDisplayValues()[0][0];
 f.activate(f.monitor());f.setSelection(before);
 f.answers.push('Преподаватель ещё не подтвердил встречу');
 const action=f.ctx.mtsExceptionAllowSelectedFromMenu();
 assert.equal(action.status,'Допустимо');
 assert.equal(action.until,'2026-12-23');
 assert.equal(f.ledger().getLastRow(),2);
 const saved=f.ledger().getRange(2,1,1,10).getDisplayValues()[0];
 assert.equal(saved[2],'Допустимо');
 assert.equal(saved[3],'Преподаватель ещё не подтвердил встречу');
 assert.equal(saved[5],'admin@example.edu');
 assert.equal(f.findControl('строка 13'),0);
 assert.ok(f.findControl('строках 6 и 7')>4,
   'another partner problem is never suppressed by a different approval');
 assert.equal(f.recordings.getRange(2,5).getDisplayValues()[0][0],recordStatus);
 f.refresh();
 assert.equal(f.ledger().getLastRow(),2,'periodic refresh cannot duplicate decision event');
 assert.equal(f.lockHeld,0);
});

test('waiting partner issue returns for review after its chosen deadline',()=>{
 const f=fixture();f.refresh();
 f.activate(f.monitor());f.setSelection(f.findControl('строка 13'));
 f.answers.push('Ожидаем ответа от партнёра','2026-11-24');
 const action=f.ctx.mtsExceptionWaitSelectedFromMenu();
 assert.equal(action.status,'Ожидает');
 assert.equal(f.findControl('строка 13'),0);
 f.setDay('2026-11-24');
 f.refresh();
 assert.ok(f.findControl('строка 13')>4);
 const events=f.ledger().getRange(2,3,2,1).getDisplayValues()
   .map(r=>r[0]);
 assert.deepEqual(events,['Ожидает','Пересмотреть']);
 assert.equal(f.lockHeld,0);
});

test('changing problem details invalidates an old approval; old issue closes when scan is complete',()=>{
 const f=fixture();f.refresh();
 f.activate(f.monitor());f.setSelection(f.findControl('строка 13'));
 f.answers.push('Отсутствие ссылки согласовано с партнёром');
 f.ctx.mtsExceptionAllowSelectedFromMenu();
 f.snapshot.conflicts[0]='Партнёр «РТК ИТ», строка 13: добавлена неверная ссылка';
 f.props.set('MTS_MONITOR_PARTNER_V1',JSON.stringify(f.snapshot));
 f.refresh();
 assert.ok(f.findControl('неверная ссылка')>4,
   'new source discrepancy must not reuse old approval');
 assert.equal(f.ledger().getLastRow(),3);
 assert.equal(f.ledger().getRange(3,3).getDisplayValues()[0][0],'Решено');
});

test('truncated source snapshot cannot automatically mark a missing issue resolved',()=>{
 const f=fixture();f.refresh();
 f.activate(f.monitor());f.setSelection(f.findControl('строка 13'));
 f.answers.push('Согласовано временное отсутствие ссылки');
 f.ctx.mtsExceptionAllowSelectedFromMenu();
 f.snapshot.conflicts.shift();
 // A real snapshot with more unresolved conflicts than shown is incomplete.
 f.snapshot.conflictCount=8;
 f.props.set('MTS_MONITOR_PARTNER_V1',JSON.stringify(f.snapshot));
 f.refresh();
 assert.equal(f.ledger().getLastRow(),2,'incomplete scan cannot prove resolution');
 f.snapshot.conflictCount=1;
 f.props.set('MTS_MONITOR_PARTNER_V1',JSON.stringify(f.snapshot));
 f.refresh();
 assert.equal(f.ledger().getLastRow(),3);
 assert.equal(f.ledger().getRange(3,3).getDisplayValues()[0][0],'Решено');
});

test('partial paginated partner scan cannot close previously accepted issues',()=>{
 const f=fixture();f.refresh();
 f.activate(f.monitor());f.setSelection(f.findControl('строка 13'));
 f.answers.push('Согласовали исключение до уточнения');
 f.ctx.mtsExceptionAllowSelectedFromMenu();
 f.snapshot.conflicts.shift();
 f.snapshot.conflictCount=1;
 f.snapshot.checked=3;
 f.snapshot.total=8;
 f.props.set('MTS_MONITOR_PARTNER_V1',JSON.stringify(f.snapshot));
 f.refresh();
 assert.equal(f.ledger().getLastRow(),2,'only three of eight partner rows checked');
 f.snapshot.checked=8;
 f.props.set('MTS_MONITOR_PARTNER_V1',JSON.stringify(f.snapshot));
 f.refresh();
 assert.equal(f.ledger().getLastRow(),3);
 assert.equal(f.ledger().getRange(3,3).getDisplayValues()[0][0],'Решено');
});

test('reopen an approved issue from latest registry row without deleting history',()=>{
 const f=fixture();f.refresh();
 f.activate(f.monitor());f.setSelection(f.findControl('строка 13'));
 f.answers.push('Не требуется в текущем семестре');
 f.ctx.mtsExceptionAllowSelectedFromMenu();
 f.activate(f.ledger());f.setSelection(2);
 f.ctx.mtsExceptionReopenSelectedFromMenu();
 assert.equal(f.ledger().getLastRow(),3);
 assert.equal(f.ledger().getRange(3,3).getDisplayValues()[0][0],'Открыто');
 assert.ok(f.findControl('строка 13')>4);
 f.setSelection(2);
 assert.throws(()=>f.ctx.mtsExceptionReopenSelectedFromMenu(),
   /Выберите последнюю действующую запись исключения/);
});

test('technical MTS API 403 errors cannot be acknowledged as partner exceptions',()=>{
 const f=fixture();f.refresh();
 f.activate(f.monitor());f.setSelection(f.findControl('Record File is not ready yet'));
 assert.ok(f.findControl('Record File is not ready yet')>4);
 f.answers.push('Временная ошибка');
 assert.throws(()=>f.ctx.mtsExceptionAllowSelectedFromMenu(),
   /Действие доступно только для замечаний партнёров/);
 assert.equal(f.ledger(),null);
 assert.ok(f.findControl('Record File is not ready yet')>4);
});

test('invalid dates and canceled dialogs cannot create approvals',()=>{
 const f=fixture();f.refresh();
 f.activate(f.monitor());f.setSelection(f.findControl('строка 13'));
 for(const date of ['2026-02-30','2026-11-20','2028-01-01']){
   f.answers.push('Ожидаем нового согласования',date);
   assert.throws(()=>f.ctx.mtsExceptionWaitSelectedFromMenu(),/дата|Дата|Срок пересмотра/);
 }
 assert.equal(f.ledger(),null);
 const canceled=f.ctx.mtsExceptionAllowSelectedFromMenu();
 assert.equal(canceled.canceled,true);
 assert.equal(f.ledger(),null);
});

test('same-day review date and formula-like reasons are not saved',()=>{
 const f=fixture();f.refresh();
 f.activate(f.monitor());f.setSelection(f.findControl('строка 13'));
 f.answers.push('Ожидаем согласования','2026-11-23');
 assert.throws(()=>f.ctx.mtsExceptionWaitSelectedFromMenu(),/позже сегодняшней/);
 f.answers.push('=IMPORTXML("https://untrusted.example","//a")');
 assert.throws(()=>f.ctx.mtsExceptionAllowSelectedFromMenu(),
   /Причина не должна начинаться/);
 assert.equal(f.ledger(),null);
});

test('stale selected control row is rejected and never approved',()=>{
 const f=fixture();f.refresh();
 f.activate(f.monitor());f.setSelection(f.findControl('строка 13'));
 f.snapshot.conflicts[0]='Партнёр «РТК ИТ», строка 13: конфликт другого типа';
 f.props.set('MTS_MONITOR_PARTNER_V1',JSON.stringify(f.snapshot));
 f.answers.push('Было предварительное согласование');
 assert.throws(()=>f.ctx.mtsExceptionAllowSelectedFromMenu(),/Проблема изменилась после обновления/);
 assert.equal(f.ledger(),null);
});

test('existing exception sheet with custom headers is not overwritten',()=>{
 const f=fixture();const sh=f.book.insertSheet('МТС Исключения');
 sh.getRange(1,1).setValue('Пользовательский лист');
 assert.throws(()=>f.ctx.mtsExceptionOpenFromMenu(),/изменены заголовки/);
 assert.equal(sh.getRange(1,1).getDisplayValues()[0][0],'Пользовательский лист');
});

test('same ID prefixes and different partner duplicates remain distinct issues',()=>{
 const f=fixture();f.refresh();
 const keys=f.ctx.mtsMonitorCollect_(f.book).rows
   .filter(r=>r[1]==='Сверка партнёров')
   .map(f.ctx.mtsExceptionKey_);
 assert.equal(new Set(keys).size,keys.length,'all partner findings have distinct fingerprints');
 assert.notEqual(f.ctx.mtsExceptionKey_(['Проблема','Сверка партнёров',
   'Таблицы партнёров','—','Сопоставление','Конфликт сопоставления',
   'строка 6','', '', '']),
 f.ctx.mtsExceptionKey_(['Проблема','Сверка партнёров',
   'Таблицы партнёров','—','Сопоставление','Конфликт сопоставления',
   'строка 60','', '', '']));
});

test('permanent exception is restricted to identified incomplete partner data and stays hidden until changed',()=>{
 const f=fixture();
 f.snapshot.warnings=['РТК ИТ, строка 2: email преподавателя не найден; преподаватель указан. [код строки: 0123456789abcdef0123456789abcdef]'];
 f.props.set('MTS_MONITOR_PARTNER_V1',JSON.stringify(f.snapshot));f.refresh();
 f.activate(f.monitor());f.setSelection(f.findControl('email преподавателя не найден'));
 f.answers.push('Для данной строки почта не предусмотрена');
 const r=f.ctx.mtsExceptionPermanentSelectedFromMenu();
 assert.equal(r.status,'Допустимо постоянно');assert.equal(r.until,'');
 assert.equal(f.findControl('email преподавателя не найден'),0);
 f.setDay('2027-05-01');f.refresh();
 assert.equal(f.findControl('email преподавателя не найден'),0);
 f.snapshot.warnings[0]=f.snapshot.warnings[0].replace('0123456789abcdef0123456789abcdef','11111111111111111111111111111111');
 f.props.set('MTS_MONITOR_PARTNER_V1',JSON.stringify(f.snapshot));f.refresh();
 assert.ok(f.findControl('email преподавателя не найден')>4);
});
