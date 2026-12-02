'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs'),vm=require('node:vm'),path=require('node:path');
const source=fs.readFileSync(path.join(__dirname,'../src/OperationsMonitor.js'),'utf8');

function fixture({enabled=true,day='2026-11-16',scanFail=false}={}){
  const props=new Map();
  if(enabled){
    props.set('MTS_AUTO_ENABLED','true');
    props.set('MTS_RECORD_SCHEDULE_ENABLED','true');
  }
  const header=['ID записи','Дисциплина','Преподаватель','Статус конвертации',
    'Яндекс: статус','Яндекс: ошибка','МТС: диагностика','МТС: действие',
    'MP4 ссылка','Яндекс: ссылка','Аккаунт'];
  const data=[
    ['101','Математика','Иванов','waiting','','','','','','','room270@example.edu'],
    ['102','Физика','Петров','canceled','','','Подтверждена отмена','Проверить вручную','','','room271@example.edu'],
    ['103','История','Сидоров','completed','Загружено','','','','','https://disk.yandex.ru/x','room272@example.edu'],
    ['104','Информатика','Иванов','completed','Ошибка загрузки','HTTP 502','','','mp4','','room273@example.edu'],
    ['105','Биология','Петров','completed','','','','','mp4','','room274@example.edu'],
    ['106','Химия','Петров','Запрос отправлен — проверить','','','','','','','room275@example.edu']
  ];
  let active=0,scans=0,refreshes=0;
  const outputs=[];
  const recording={
    getLastRow:()=>data.length+1,getLastColumn:()=>header.length,
    getRange:(r,c,h,w)=>({
      getDisplayValues:()=>{
        assert.equal(r,2);assert.equal(c,1);
        assert.equal(h,data.length);assert.equal(w,header.length);
        return data.map(row=>row.slice());
      }
    })
  };
  const sheetByName=new Map([['МТС Записи',recording]]);
  const book={
    getSheetByName:name=>sheetByName.get(name)||null,
    insertSheet:name=>{
      const cells=new Map(),set=(row,col,text)=>cells.set(row+':'+col,String(text));
      const sheet={
        getMaxRows:()=>200,insertRowsAfter:()=>{},
        getLastRow:()=>Math.max(0,...[...cells.keys()].map(k=>Number(k.split(':')[0]))),
        setFrozenRows:()=>{},
        getRange:(row,col,rows=1,cols=1)=>({
          setValues(values){
            assert.equal(values.length,rows);
            for(let i=0;i<rows;i++)for(let j=0;j<cols;j++)set(row+i,col+j,values[i][j]);
            return this;
          },
          setValue(value){set(row,col,value);return this;},
          setFontWeight(){return this;},setFontSize(){return this;},
          getDisplayValues:()=>Array.from({length:rows},(_,i)=>
            Array.from({length:cols},(_,j)=>cells.get((row+i)+':'+(col+j))||''))
        })
      };
      sheetByName.set(name,sheet);outputs.push({sheet,cells});return sheet;
    }
  };
  let selected=null;
  const ctx=vm.createContext({
    MTS_REC:{sheetName:'МТС Записи'},
    mtsRoomsNormalize_:s=>String(s).trim().toLowerCase(),
    mtsRecColumns_:()=>Object.fromEntries(header.map((h,i)=>[h.toLowerCase(),i+1])),
    PropertiesService:{getScriptProperties:()=>({
      getProperty:k=>props.get(k)||'',setProperty:(k,v)=>props.set(k,String(v)),
      deleteProperty:k=>props.delete(k)
    })},
    LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock(){}})},
    ScriptApp:{getProjectTriggers:()=>[{getHandlerFunction:()=> 'mtsMonitorDaily'}]},
    Utilities:{formatDate:(_date,_zone,format)=>{
      assert.equal(_zone,'Europe/Moscow');
      return format==='yyyy-MM-dd'?day:'16.11.2026 13:00:00';
    }},
    SpreadsheetApp:{getActiveSpreadsheet:()=>book,
      setActiveSheet:sh=>{selected=sh;},
      getUi:()=>({alert:()=>{}})},
    Logger:{log:()=>{}},
    mtsRoomsError_:e=>{throw e;},
    mtsPartnerRun_:args=>{
      scans++;assert.equal(args.dryRun,true);assert.equal(args.scope,'all');
      if(scanFail)throw Error('Ошибка чтения Excel');
      return {scanned:12,total:12,conflicts:[
        'Партнёр РТК ИТ, строка 16: невозможно однозначно сопоставить со строкой 64'
      ],warnings:['Партнёр WB, строка 2: у партнёра нет ссылки']};
    }
  });
  vm.runInContext(source,ctx);
  const refreshOriginal=ctx.mtsMonitorRefresh_;
  return {ctx,props,data,book,header,outputs,
    get scans(){return scans;},
    get selected(){return selected;},
    changeDay:value=>{day=value;},
    refreshOriginal
  };
}

test('only live processing and unresolved errors appear; completed archive is invisible',()=>{
 const f=fixture({enabled:true});
 const view=f.ctx.mtsMonitorCollect_(f.book);
 assert.equal(view.active,2,'waiting conversion and ready-to-upload MP4');
 assert.equal(view.problems,4,'canceled, Yandex failure, unknown POST, missing first partner check');
 assert.ok(view.rows.some(r=>r[0]==='Проблема'&&r[5]==='canceled'));
 assert.ok(view.rows.some(r=>r[1]==='Архивирование'&&r[5]==='Ошибка загрузки'));
 assert.ok(!view.rows.some(r=>r[3].includes('ID 103')),'fully archived record must disappear');
 assert.ok(view.rows.every(r=>r[0]==='Проблема'||r[0]==='В работе'));
});
test('once an error is corrected in the source, it disappears without deleting source rows',()=>{
 const f=fixture();
 f.ctx.mtsMonitorPartnerSnapshot_({scanned:4,total:4,conflicts:[],warnings:[]});
 let v=f.ctx.mtsMonitorCollect_(f.book);
 assert.ok(v.rows.some(r=>r[5]==='canceled'));
 const initial=f.data.length;
 f.data[1][3]='completed';f.data[1][4]='Загружено';f.data[1][9]='https://yandex.example/102';
 v=f.ctx.mtsMonitorCollect_(f.book);
 assert.ok(!v.rows.some(r=>r[3].includes('ID 102')));
 assert.equal(f.data.length,initial,'source register rows must never move');
});
test('once per Moscow calendar day, scheduled audit checks partners even on weekends',()=>{
 const f=fixture({day:'2026-11-14'});
 const result=f.ctx.mtsMonitorScheduled_();
 assert.equal(f.scans,1);
 assert.equal(result.partnerChecked,'16.11.2026 13:00:00');
 assert.ok(result.rows.some(x=>x[6].includes('строка 16')));
 f.ctx.mtsMonitorScheduled_();
 assert.equal(f.scans,1,'ten-minute polls cannot hammer partner APIs');
 f.changeDay('2026-11-15');f.ctx.mtsMonitorScheduled_();
 assert.equal(f.scans,2,'Sunday is a separate day and is still checked');
 assert.equal(f.outputs.length,1,'monitor view is recreated, not a new sheet per check');
 assert.equal(f.outputs[0].cells.get('2:1').startsWith('Ошибок:'),true);
});
test('disabled automation cannot silently scan external partner sheets',()=>{
 const f=fixture({enabled:false});
 assert.equal(f.ctx.mtsMonitorScheduled_().skipped,true);
 assert.equal(f.scans,0);
 const view=f.ctx.mtsMonitorCollect_(f.book);
 assert.ok(view.rows.some(x=>x[5]==='Ежедневная сверка не включена'));
});
test('read-only partner scan failure is recorded once and visible as a problem',()=>{
 const f=fixture({scanFail:true});
 f.ctx.mtsMonitorScheduled_();
 assert.equal(f.scans,1);
 const r=f.ctx.mtsMonitorCollect_(f.book);
 assert.ok(r.rows.some(x=>x[5]==='Проверка не завершилась'));
 f.ctx.mtsMonitorScheduled_();
 assert.equal(f.scans,1,'failed source cannot be hammered every 10 minutes');
});
test('manual forced scan refreshes partner diagnostics independently of the daily marker',()=>{
 const f=fixture();
 f.ctx.mtsMonitorScheduled_();
 assert.equal(f.scans,1);
 f.ctx.mtsMonitorCheckNowFromMenu();
 assert.equal(f.scans,2);
 assert.ok(f.selected,'manual action opens the monitoring tab');
});
test('existing custom sheet with a different row-4 header is never overwritten',()=>{
 const f=fixture();
 const sh=f.book.insertSheet('МТС Контроль');
 sh.getRange(4,1).setValue('Пользовательские данные');
 assert.throws(()=>f.ctx.mtsMonitorRefresh_(),/другими заголовками/);
});
test('monitor does not retry canceled conversions or run recording, Yandex, meeting actions',()=>{
 const f=fixture();
 const view=f.ctx.mtsMonitorScheduled_();
 assert.equal(f.scans,1);
 assert.ok(view.rows.some(r=>r[5]==='canceled'));
 assert.equal(f.data[1][3],'canceled');
});

test('monitor reports missing daily trigger even if auto-enabled flag is true',()=>{
 const f=fixture({enabled:true});
 f.ctx.ScriptApp.getProjectTriggers=()=>[];
 const view=f.ctx.mtsMonitorCollect_(f.book);
 assert.ok(view.rows.some(x=>x[5]==='Ежедневная сверка не включена'));
});

test('dedicated daily trigger runs the partner scan without any recording poll',()=>{
 const f=fixture({day:'2026-11-17'});
 const result=f.ctx.mtsMonitorDaily();
 assert.equal(f.scans,1);
 assert.ok(result.rows.some(r=>r[1]==='Сверка партнёров'));
 assert.equal(f.props.get('MTS_MONITOR_PARTNER_DAY_V1'),'2026-11-17');
});
test('monitor sheet clears resolved problems on the next refresh',()=>{
 const f=fixture();
 f.ctx.mtsMonitorPartnerSnapshot_({scanned:1,total:1,conflicts:[],warnings:[]});
 f.ctx.mtsMonitorRefresh_();
 const before=[...f.outputs[0].cells.values()];
 assert.ok(before.some(v=>v.includes('ID 102')));
 f.data[1][3]='completed';
 f.data[1][4]='Загружено';
 f.data[1][9]='https://disk.example/102';
 f.ctx.mtsMonitorRefresh_();
 const after=[...f.outputs[0].cells.values()];
 assert.ok(!after.some(v=>v.includes('ID 102')),
   'resolved canceled must disappear from current-only monitoring sheet');
});


test('monitor includes source MTS account on conversion and Yandex rows, not on partner diagnostics',()=>{
 const f=fixture();
 const r=f.ctx.mtsMonitorCollect_(f.book);
 const waiting=r.rows.find(x=>x[3].includes('ID 101'));
 assert.equal(waiting.length,10);
 assert.equal(waiting[9],'room270@example.edu');
 const archive=r.rows.find(x=>x[1]==='Архивирование'&&x[3].includes('ID 104'));
 assert.equal(archive[9],'room273@example.edu');
 const partner=r.rows.find(x=>x[1]==='Сверка партнёров');
 assert.equal(partner[9],'');
 assert.ok(r.rows.every(x=>x.length===10));
 f.ctx.mtsMonitorRefresh_();
 const cells=f.outputs[0].cells;
 assert.equal(cells.get('4:10'),'Аккаунт');
 assert.ok([...cells.entries()].some(([key,value])=>
   key.endsWith(':10')&&value==='room270@example.edu'));
});

test('legacy nine-column monitor is upgraded without losing existing headings or filters',()=>{
 const f=fixture();
 const old=f.book.insertSheet('МТС Контроль');
 const names=['Тип','Этап','Источник','Строка / ID','Объект',
   'Состояние','Подробности','Что делать','Проверено (МСК)'];
 old.getRange(4,1,1,9).setValues([names]);
 old.getRange(5,1,1,9).setValues([[
   'В работе','Конвертация','МТС Записи','строка 1 / ID 101',
   'Математика','waiting','','','15.11.2026'
 ]]);
 f.ctx.mtsMonitorRefresh_();
 assert.deepEqual(old.getRange(4,1,1,9).getDisplayValues()[0],names);
 assert.equal(old.getRange(4,10).getDisplayValues()[0][0],'Аккаунт');
 const rendered=[...f.outputs[0].cells.entries()];
 const match=rendered.find(([key,value])=>
   /^\d+:4$/.test(key)&&String(value).includes('ID 101'));
 assert.ok(match,'waiting ID 101 remains in the view after sorting');
 const renderedRow=Number(match[0].split(':')[0]);
 assert.equal(old.getRange(renderedRow,10).getDisplayValues()[0][0],
   'room270@example.edu');
 assert.equal(f.outputs.length,1,'no extra monitor tab is created');
});

test('monitor refuses to overwrite custom contents in unlabeled account column',()=>{
 const f=fixture();
 const old=f.book.insertSheet('МТС Контроль');
 old.getRange(4,1,1,9).setValues([[
   'Тип','Этап','Источник','Строка / ID','Объект',
   'Состояние','Подробности','Что делать','Проверено (МСК)'
 ]]);
 old.getRange(5,10).setValue('Моя формула');
 assert.throws(()=>f.ctx.mtsMonitorRefresh_(),/содержит данные без заголовка/);
 assert.equal(old.getRange(5,10).getDisplayValues()[0][0],'Моя формула');
});

test('monitor rejects an existing different J-column header instead of overwriting it',()=>{
 const f=fixture();
 const old=f.book.insertSheet('МТС Контроль');
 old.getRange(4,1,1,9).setValues([[
   'Тип','Этап','Источник','Строка / ID','Объект',
   'Состояние','Подробности','Что делать','Проверено (МСК)'
 ]]);
 old.getRange(4,10).setValue('Мой столбец');
 assert.throws(()=>f.ctx.mtsMonitorRefresh_(),/занят другими данными/);
 assert.equal(old.getRange(4,10).getDisplayValues()[0][0],'Мой столбец');
});

test('access problems appear in the existing monitor and disappear when the source plan no longer reports them',()=>{
 const f=fixture();let issues=[{ref:'ID сессии 7001',title:'Программирование',
   status:'Пропущено — проверить данные',detail:'Владелец не совпадает: сохранённый ID 101, фактический ID 102; преподаватель в таблице: Иванов',
   action:'Сверить встречу',account:'room@example.edu',at:'15.11.2026 10:00:00'}];
 f.ctx.mtsRecAccessMonitorRows_=book=>{assert.equal(book,f.book);return issues;};
 let rows=f.ctx.mtsMonitorCollect_(f.book).rows.filter(r=>r[1]==='Права записей');
 assert.equal(rows.length,1);assert.equal(rows[0][0],'Проблема');
 assert.equal(rows[0][2],'МТС Доступ к записям');
 assert.equal(rows[0][3],'ID сессии 7001');
 assert.match(rows[0][6],/фактический ID 102/);
 assert.equal(rows[0][8],'15.11.2026 10:00:00');
 assert.equal(rows[0][9],'room@example.edu');
 issues=[];rows=f.ctx.mtsMonitorCollect_(f.book).rows.filter(r=>r[1]==='Права записей');
 assert.equal(rows.length,0);
});
test('a damaged access plan is reported without hiding other monitoring problems',()=>{
 const f=fixture();
 f.ctx.mtsRecAccessMonitorRows_=()=>{throw Error('Повреждён план');};
 const view=f.ctx.mtsMonitorCollect_(f.book);
 assert.ok(view.rows.some(r=>r[1]==='Права записей'&&r[5]==='Не удалось прочитать план'));
 assert.ok(view.rows.some(r=>r[5]==='canceled'));
});
