'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const vm=require('node:vm');
const path=require('node:path');

class Sheet {
  constructor(name,rows){this.name=name;this.rows=rows.map(r=>r.slice());}
  getName(){return this.name;}
  getLastRow(){return this.rows.length;}
  getLastColumn(){return Math.max(1,...this.rows.map(r=>r.length));}
  getRange(row,col,count=1,width=1){
    return {
      getDisplayValues:()=>Array.from({length:count},(_,i)=>
        Array.from({length:width},(_,j)=>String((this.rows[row+i-1]||[])[col+j-1]||''))),
      getDisplayValue:()=>String((this.rows[row-1]||[])[col-1]||''),
      setValue:v=>{this.rows[row-1][col-1]=v;},
      setValues:values=>{values.forEach((r,i)=>{this.rows[row+i-1]=r.slice();});}
    };
  }
  appendRow(v){this.rows.push(v.slice());}
}

function fixture({flag='true',partnerLink='https://meet.example/42',
  masterPartner='Партнёр А',duplicatePartner=false}={}){
  const registry=new Sheet('МТС Партнёры',[
    ['таблица','лист','активен','ID партнёра','Партнёр'],
    ['partner-workbook','Расписание','да','p-a','Партнёр А']]);
  if(duplicatePartner)registry.rows.push(
    ['other-workbook','Расписание Б','да','p-b','Партнёр Б']);
  const partner=new Sheet('Расписание',[
    ['дисциплина','преподаватель','ссылка'],
    ['Математика','Иванов',partnerLink]]);
  let journal=null;
  const partnerBook={
    getSheetByName:n=>n==='Расписание'?partner:n==='МТС Записи'?journal:null,
    insertSheet:n=>{journal=new Sheet(n,[]);return journal;}
  };
  const other=new Sheet('Расписание Б',[
    ['дисциплина','преподаватель','ссылка'],
    ['Физика','Петров',partnerLink]]);
  const otherBook={getSheetByName:n=>n==='Расписание Б'?other:null,
    insertSheet:()=>{throw Error('Must not create journal after duplicate link');}};
  const fields={'Яндекс: статус':'Загружено','Яндекс: ссылка':'https://yd.example/video',
    'ID сессии':'100','ID записи':'r1','Дата записи':'2026-10-27'};
  const record={get:k=>fields[k]||''};
  const ctx=vm.createContext({
    SpreadsheetApp:{getActiveSpreadsheet:()=>({getSheetByName:n=>n==='МТС Партнёры'?registry:null}),
      openById:id=>id==='partner-workbook'?partnerBook:id==='other-workbook'?otherBook:
        (()=>{throw Error('Unexpected workbook '+id);})()},
    PropertiesService:{getScriptProperties:()=>({getProperty:k=>
      k==='MTS_AUTO_PARTNER_LINKS'?flag:''})},
    mtsRecSheet_:()=>({}),mtsYdEnsureColumns_:()=>{}
  });
  for(const name of ['PartnerSync.js','RecordingAutomation.js'])
    vm.runInContext(fs.readFileSync(path.join(__dirname,'../src',name),'utf8'),ctx);
  ctx.mtsAutoRecordRows_=(_sh,predicate)=>predicate(record)?[record]:[];
  const index=new Map([['100',{sessionId:'100',title:'Математика',
    partnerName:masterPartner,link:'https://meet.example/42'}]]);
  return {ctx,partner,partnerBook,index,getJournal:()=>journal};
}

test('optional recording export uses partner and permanent link, not foreign IDs',()=>{
  const f=fixture();
  const result=f.ctx.mtsAutoPartnerLinks_({index:f.index,deadline:Date.now()+60000});
  assert.equal(result.copied,1);
  const journal=f.getJournal();
  assert.ok(journal.rows[0].includes('Ссылка на встречу'));
  assert.equal(journal.rows[0].includes('ID связи'),false);
  assert.equal(journal.rows[1][0],'https://meet.example/42');
  assert.equal(journal.rows[1][3],'r1');
});

test('recording is not exported to a different partner or missing link',()=>{
  for(const options of [{masterPartner:'Другой партнёр'},
    {partnerLink:''}]){
    const f=fixture(options);
    const result=f.ctx.mtsAutoPartnerLinks_({index:f.index,deadline:Date.now()+60000});
    assert.equal(result.copied,0);
    assert.equal(f.getJournal().rows.length,1);
  }
});

test('recording export remains disabled without separate opt-in',()=>{
  const f=fixture({flag:''});
  const result=f.ctx.mtsAutoPartnerLinks_({index:f.index,deadline:Date.now()+60000});
  assert.equal(result.disabled,true);
  assert.equal(f.getJournal(),null);
});

test('duplicate permanent link across partners blocks publication before journal creation',()=>{
  const f=fixture({duplicatePartner:true});
  assert.throws(()=>f.ctx.mtsAutoPartnerLinks_({index:f.index,deadline:Date.now()+60000}),
    /нескольких партнёров/);
  assert.equal(f.getJournal(),null);
});
