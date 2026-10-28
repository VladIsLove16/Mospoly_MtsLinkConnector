'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const path=require('node:path');
const vm=require('node:vm');

const editorSource=fs.readFileSync(path.resolve(__dirname,'../src/MeetingEditorLinks.js'),'utf8');
const sheetsSource=fs.readFileSync(path.resolve(__dirname,'../src/Sheets.js'),'utf8');
const invitation='https://my.mts-link.ru/j/185585765/26909087817';
const target='https://my.mts-link.ru/chats/meetings/meetings/meeting/26909087817/26458903115/edit';
const state={title:'Математика',ownerId:'270',eventId:'26909087817',sessionId:'26458903115',link:invitation};

function fixture({headers=['Дисциплина','ссылка','Дата создания'],notes=[state,null,null]}={}) {
  const notices=[];
  const data=[headers.map(value=>({value})), ...notes.map((note,i)=>[
    {value:'Предмет '+i},
    {value:invitation,note:note?'MTS_ROOMS_STATE_V1\n'+JSON.stringify(note):''},
    {value:'2026-10-27'}
  ])];
  const cell=(row,column)=>{
    const item=data[row-1][column-1];
    if(!item)throw Error('Нет ячейки '+row+':'+column);
    return {
      getSheet:()=>sh,getColumn:()=>column,getRow:()=>row,
      getDisplayValue:()=>String(item.value||''),getNote:()=>item.note||'',
      setNote:value=>{item.note=value;},setValue:value=>{item.value=value;},
      setRichTextValue:rich=>{item.rich=rich;item.value=rich.text;},
      clearContent:()=>{item.value='';item.rich=null;}
    };
  };
  const sh={
    getName:()=> 'ППС и расписание',getLastColumn:()=>data[0].length,
    getLastRow:()=>data.length,
    getRange:(row,col,rowCount,colCount)=>{
      if(row===1&&col===1&&rowCount===1)return {
        getDisplayValues:()=>[data[0].map(x=>String(x.value||''))]
      };
      return cell(row,col);
    },
    insertColumnAfter:col=>data.forEach(row=>row.splice(col,0,{value:''}))
  };
  const ui={
    ButtonSet:{YES_NO:'YES_NO'},Button:{YES:'YES'},
    alert:(...args)=>{notices.push(args);return 'YES';}
  };
  const ctx=vm.createContext({
    MTS_ROOMS:{statePrefix:'MTS_ROOMS_STATE_V1\n',columns:['дисциплина','ссылка','дата создания','аккаунт']},
    SpreadsheetApp:{getUi:()=>ui,flush:()=>{}},
    LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock:()=>{}})},
    mtsMeetingMaster_:()=>sh,console:{warn:s=>notices.push(s)}
  });
  // Realistic rich text builder with chaining and a link URL.
  ctx.SpreadsheetApp.newRichTextValue=()=>{
    const rich={};
    const builder={setText:text=>{rich.text=text;return builder;},
      setLinkUrl:url=>{rich.url=url;return builder;},build:()=>rich};
    return builder;
  };
  vm.runInContext(sheetsSource,ctx,{filename:'src/Sheets.js'});
  vm.runInContext(editorSource,ctx,{filename:'src/MeetingEditorLinks.js'});
  return {ctx,sh,data,notices,cell};
}

test('builds the editor URL from both authoritative IDs, not public link alone',()=>{
  const {ctx}=fixture();
  assert.equal(ctx.mtsEditorUrl_(state),target);
  assert.equal(ctx.mtsEditorUrl_({eventId:'26909087817'}),'');
  assert.equal(ctx.mtsEditorUrl_({eventId:'26909087817/evil',sessionId:'26458903115'}),'');
  assert.equal(ctx.mtsEditorVerifiedUrl_(state,invitation+'?ref=sheet'),target);
  assert.equal(ctx.mtsEditorVerifiedUrl_(state,'https://example.org/j/185585765/26909087817'),'');
  assert.equal(ctx.mtsEditorVerifiedUrl_(state,'https://my.mts-link.ru/j/another/26909087817'),'');
});

test('inserts one column directly after link and preserves the following columns',()=>{
  const f=fixture();
  f.ctx.mtsEditorSetupFromMenu();
  assert.deepEqual(f.data[0].map(x=>x.value),
    ['Дисциплина','ссылка','Редактировать','Дата создания']);
  assert.equal(f.data[1][2].rich.url,target);
  assert.equal(f.data[1][2].value,'Открыть редактор');
  assert.equal(f.data[1][3].value,'2026-10-27');
  assert.equal(f.data[2][2].value,'');
  assert.match(f.notices.at(-1)[0],/Заполнено: 1/);
  f.ctx.mtsEditorSetupFromMenu();
  assert.equal(f.data[0].length,4,'second setup must not insert a duplicate column');
});

test('stale link cannot create an editor shortcut even with numeric IDs',()=>{
  const wrong={...state,link:'https://my.mts-link.ru/j/185585765/other-event'};
  const f=fixture({notes:[wrong]});
  f.ctx.mtsEditorSetupFromMenu();
  assert.equal(f.data[1][2].value,'');
});

test('saved states refresh editor links after creation/binding; deletion clears them',()=>{
  const f=fixture();
  f.ctx.mtsEditorSetupFromMenu();
  const another={...state,eventId:'123456789',sessionId:'987654321'};
  f.ctx.mtsRoomsSaveState_(f.cell(2,2),another);
  assert.equal(f.data[1][2].rich.url,
    'https://my.mts-link.ru/chats/meetings/meetings/meeting/123456789/987654321/edit');
  f.ctx.mtsEditorClearForRow_(f.sh,2);
  assert.equal(f.data[1][2].value,'');
});

test('refuses to overwrite a pre-existing editor column in a different position',()=>{
  const f=fixture({headers:['Дисциплина','Редактировать','ссылка']});
  assert.throws(()=>f.ctx.mtsEditorSetupFromMenu(),/Переместите его вручную/);
  assert.equal(f.data[0].length,3);
});
