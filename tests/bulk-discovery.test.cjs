'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const vm=require('node:vm');
const path=require('node:path');
const crypto=require('node:crypto');

const source=fs.readFileSync(path.resolve(__dirname,'../src/BulkOperations.js'),'utf8');

function fixture({count=80,owners=4,apiTime=0,noSelection=false,selectionEnd=count+1,activeTab='Дисциплины'}={}) {
  const notes=new Map(), records=[], reports=[], apiCalls=[], properties=new Map();
  let tick=0;
  for(let row=2;row<count+2;row++) {
    const owner=100+Math.floor((row-2)/(count/owners));
    const session=1000+row;
    const link='https://my.mts-link.ru/j/room/'+(5000+row)+'/session/'+session;
    notes.set(row,{ownerId:String(owner),sessionId:String(session),link,ownerEmail:'room@example.org'});
  }
  const sh={
    getName:()=> 'Дисциплины',getSheetId:()=>7,getLastRow:()=>count+1,
    getRange:(row,col)=>({row,col,getDisplayValue:()=>notes.get(row)?.link||''})
  };
  const ui={
    ButtonSet:{YES_NO:'YES_NO',OK:'OK'},Button:{YES:'YES'},
    alert:(title,message,kind)=>{
      reports.push({title,message});
      return kind==='YES_NO'?'YES':null;
    }
  };
  const props={
    getProperty:key=>properties.get(key)||null,
    setProperty:(key,value)=>properties.set(key,value),
    deleteProperty:key=>properties.delete(key)
  };
  properties.set('MTS_MASTER_SHEET','Дисциплины');
  const active=activeTab==='Дисциплины'?sh:{getName:()=>activeTab};
  const ctx=vm.createContext({
    Date:{now:()=>tick},
    SpreadsheetApp:{
      getActiveSheet:()=>active,
      getActiveSpreadsheet:()=>({getId:()=> 'spreadsheet-1',getSheetByName:n=>n==='Дисциплины'?sh:null}),
      getActiveRangeList:()=>{
        if(noSelection)throw Error('No selection allowed in all mode');
        return {getRanges:()=>[{getRow:()=>2,getLastRow:()=>selectionEnd}]};
      },
      getUi:()=>ui
    },
    MTS_REC:{sheetName:'МТС Записи'},
    mtsRoomsHeaderMap_:()=>({'дисциплина':[1],'ссылка':[2]}),
    mtsRoomsRow_:(_sh,row)=>({
      row,title:'Дисциплина '+row,link:notes.get(row).link,account:'room@example.org'
    }),
    mtsRoomsReadState_:cell=>notes.get(cell.row),
    mtsRoomsSaveState_:(cell,state)=>notes.set(cell.row,state),
    mtsRoomsListAll_:route=>{
      if(route==='organization/members')return Array.from({length:owners},(_,i)=>({
        id:100+i,email:'room@example.org'
      }));
      if(route==='eventsessions/endless')return [...notes.values()].map((x,i)=>({
        id:Number(x.sessionId),eventId:5000+i,link:x.link,
        createdByUser:{id:Number(x.ownerId),email:'room@example.org'}
      }));
      throw Error('Unexpected API: '+route);
    },
    mtsAutoMaster_:()=>{
      const name=props.getProperty('MTS_MASTER_SHEET');
      if(!name)throw Error('MTS_MASTER_SHEET не настроен.');
      return name==='Дисциплины'?sh:null;
    },
    mtsRecFromDate_:()=> '2026-01-01 00:00:00',
    mtsRecSheet_:()=>({name:'МТС Записи'}),
    mtsRecExistingIds_:()=>new Set(records.map(r=>r['ID записи'])),
    mtsRecSourceFields_:()=>({'Размер исходной записи, байт':'','Длительность записи, с':''}),
    mtsRecAppend_:(_sh,record)=>records.push(record),
    mtsRecAllRecords_:(_from,owner)=>{
      apiCalls.push(owner);tick+=apiTime;
      return [...notes.values()].filter(x=>x.ownerId===owner).map(x=>({
        id:Number(x.sessionId)+10000,eventSession:{id:Number(x.sessionId)},name:'Запись'
      }));
    },
    mtsRoomsError_:e=>{throw e;},
    LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock:()=>{}})},
    PropertiesService:{getScriptProperties:()=>props},
    Utilities:{
      DigestAlgorithm:{SHA_256:'SHA_256'},
      computeDigest:(_alg,s)=>[...crypto.createHash('sha256').update(s).digest()],
      base64EncodeWebSafe:bytes=>Buffer.from(bytes).toString('base64url')
    }
  });
  vm.runInContext(source,ctx,{filename:'src/BulkOperations.js'});
  return {ctx,records,reports,apiCalls,properties,notes};
}

test('80 selected rows are all processed, not silently truncated at 50',()=>{
  const f=fixture({count:80,owners:4});
  f.ctx.mtsBulkDiscoverSelected();
  assert.equal(f.records.length,80);
  assert.equal(f.apiCalls.length,4);
  assert.match(f.reports.at(-1).message,/Обработано встреч всего: 80 из 80/);
  assert.equal([...f.properties.keys()].filter(k=>k!=='MTS_MASTER_SHEET').length,0);
});
test('time limit stores progress and the next invocation resumes with remaining owners',()=>{
  const f=fixture({count:80,owners:4,apiTime:100000});
  f.ctx.mtsBulkDiscoverSelected();
  assert.equal(f.records.length,40);
  assert.equal(f.apiCalls.length,2);
  assert.match(f.reports.at(-1).message,/40 из 80/);
  assert.equal([...f.properties.keys()].filter(k=>k!=='MTS_MASTER_SHEET').length,1);
  f.ctx.mtsBulkDiscoverSelected();
  assert.equal(f.records.length,80);
  assert.equal(f.apiCalls.length,4);
  assert.match(f.reports.at(-1).message,/80 из 80/);
  assert.equal([...f.properties.keys()].filter(k=>k!=='MTS_MASTER_SHEET').length,0);
  // New full pass must be idempotent: records are not appended twice.
  f.ctx.mtsBulkDiscoverSelected();
  assert.equal(f.records.length,80);
});
test('all mode scans configured master, not active tab or selection',()=>{
  const f=fixture({count:80,owners:4,noSelection:true,activeTab:'МТС Записи'});
  f.ctx.mtsBulkDiscoverAll();
  assert.equal(f.records.length,80);
  assert.equal(f.apiCalls.length,4);
  assert.match(f.reports.at(-1).message,/Всего строк в листе: 80/);
});
test('selected mode does not process unselected rows',()=>{
  const f=fixture({count:80,owners:4,selectionEnd:11});
  f.ctx.mtsBulkDiscoverSelected();
  assert.equal(f.records.length,10);
  assert.equal(f.apiCalls.length,1);
});
test('binding more than 150 rows resumes rather than perpetually revisiting the first 150',()=>{
  const f=fixture({count:160,owners:4,noSelection:true});
  f.ctx.mtsBulkBindAll();
  assert.equal([...f.notes.values()].filter(x=>x.eventId).length,150);
  assert.equal([...f.properties.keys()].filter(k=>k!=='MTS_MASTER_SHEET').length,1);
  assert.match(f.reports.at(-1).message,/150 из 160/);
  f.ctx.mtsBulkBindAll();
  assert.equal([...f.notes.values()].filter(x=>x.eventId).length,160);
  assert.equal([...f.properties.keys()].filter(k=>k!=='MTS_MASTER_SHEET').length,0);
});
test('menu groups operations in eight task sections and pairs selected/all inside task submenus',()=>{
  const menuSource=fs.readFileSync(path.resolve(__dirname,'../src/Menu.js'),'utf8');
  const menus=new Map();
  const createMenu=name=>{
    const menu={name,items:[],subMenus:[],
      addItem(title,callback){this.items.push({title,callback});return this;},
      addSeparator(){return this;},
      addSubMenu(next){this.subMenus.push(next);return this;},
      addToUi(){return this;}
    };
    menus.set(name,menu);
    return menu;
  };
  const context=vm.createContext({SpreadsheetApp:{getUi:()=>({createMenu})}});
  vm.runInContext(menuSource,context);
  context.onOpen();
  assert.equal(menus.get('МТС Линк').subMenus.map(x=>x.name).join(','),
    'Записи,Встречи,Партнёры и аккаунты,Отчёты и нагрузка,Контроль и задачи,Исправление и восстановление,Настройки,Диагностика и сервис');
  const targets={
    Bind:'Создание и привязка',Create:'Создание и привязка',
    Discover:'Поиск и импорт записей',Convert:'Конвертация',
    Check:'Конвертация',Upload:'Загрузка на Яндекс Диск',
    CheckYandex:'Загрузка на Яндекс Диск'
  };
  for(const [name,subName] of Object.entries(targets)){
    const menu=menus.get(subName);
    assert.ok(menu,'missing submenu '+subName);
    const entries=menu.items.map(x=>x.callback);
    const selected=entries.indexOf('mtsLogged_mtsBulk'+name+'Selected');
    assert.notEqual(selected,-1,name);
    assert.equal(entries[selected+1],'mtsLogged_mtsBulk'+name+'All',name);
  }
  assert.equal(menus.get('Встречи').items.some(x=>x.callback==='mtsRoomsCreateTen'),false);
  assert.equal(menus.get('Записи').items.some(x=>x.callback==='mtsRecStartConversion'),false);
  assert.equal(menus.get('Аккаунты и комнаты').items
    .some(x=>x.callback==='mtsLogged_mtsAccountsRefreshFromMenu'),true);
  assert.equal(menus.get('Настройки').items.some(x=>
    x.callback==='mtsLogged_mtsUnifiedSetupFromMenu'),true);
});

test('selected discovery still requires a meeting source with selected rows',()=>{
  const f=fixture({activeTab:'МТС Записи'});
  assert.throws(()=>f.ctx.mtsBulkDiscoverSelected(),/строк|дисциплин|ссылка/i);
});
test('menu keeps record data repair separate from searching',()=>{
  const menuSource=fs.readFileSync(path.resolve(__dirname,'../src/Menu.js'),'utf8');
  const menus=new Map(),createMenu=name=>{
    const menu={name,items:[],subMenus:[],
      addItem(title,callback){this.items.push({title,callback});return this;},
      addSeparator(){return this;},addSubMenu(v){this.subMenus.push(v);return this;},
      addToUi(){return this;}};
    menus.set(name,menu);return menu;
  };
  const ctx=vm.createContext({SpreadsheetApp:{getUi:()=>({createMenu})}});
  vm.runInContext(menuSource,ctx);ctx.onOpen();
  const search=menus.get('Поиск и импорт записей').items.map(x=>x.callback);
  assert.equal(search.length,6);
  assert.ok(menus.get('Исторические записи и метаданные архива').items.some(x=>x.callback==='mtsLogged_mtsRecHistoricalFromMenu'));
  assert.ok(search.includes('mtsLogged_mtsCommissionScheduleFromMenu'));
  assert.ok(search.includes('mtsLogged_mtsCommissionFindSelected'));
  assert.ok(search.includes('mtsLogged_mtsCommissionFindAll'));
  assert.ok(search.includes('mtsLogged_mtsArchiveDiscoverFromMenu'));
  assert.ok(search.includes('mtsLogged_mtsBulkDiscoverAll'));
  assert.ok(!search.includes('mtsLogged_mtsRecTeacherBackfillFromMenu'));
  const data=[...menus.get('Дозаполнение данных записей').items,...menus.get('Ссылки на записи').items].map(x=>x.callback);
  for(const action of ['mtsLogged_mtsRecTeacherBackfillFromMenu',
    'mtsLogged_mtsRecViewerAuditFromMenu','mtsLogged_mtsRecViewerApplyFromMenu',
    'mtsLogged_mtsRecRefreshViewerLinksSelected'])assert.ok(data.includes(action));
  assert.ok(menus.get('Скачивание и экспорт'));
  assert.ok(menus.get('Листы и отображение').items
    .some(x=>x.callback==='mtsLogged_mtsRecLayoutSetupFromMenu'));
});
