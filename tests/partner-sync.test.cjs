'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const vm=require('node:vm');
const fs=require('node:fs');
const path=require('node:path');

class Sheet {
  constructor(name,values) {this.name=name;this.rows=values.map(v=>v.slice());}
  getName(){return this.name;}
  getSheetId(){return this.name;}
  getLastRow(){return this.rows.length;}
  getLastColumn(){return Math.max(1,...this.rows.map(v=>v.length));}
  getMaxColumns(){return 100;}
  insertColumnAfter(){}
  appendRow(values){this.rows.push(values.slice());}
  getRange(row,col,n=1,width=1) {
    const sheet=this;
    return {
      getDisplayValues:()=>Array.from({length:n},(_,i)=>
        Array.from({length:width},(_,j)=>String((sheet.rows[row+i-1]||[])[col+j-1]??''))),
      getDisplayValue:()=>String((sheet.rows[row-1]||[])[col-1]??''),
      setValue:value=>{while(sheet.rows.length<row)sheet.rows.push([]);
        sheet.rows[row-1][col-1]=value;},
      setValues:arr=>{arr.forEach((v,i)=>v.forEach((x,j)=>{
        while(sheet.rows.length<row+i)sheet.rows.push([]);
        sheet.rows[row+i-1][col+j-1]=x;
      }));}
    };
  }
}
function fixture() {
  const header=['дисциплина','преподаватель','почта преподавателя',
    'почта менеджеров преподавателя','ссылка'];
  const main=new Sheet('Основная',[header,
    ['Математика','Иванов','teacher@example.edu','manager@example.edu','https://meet.example/42']]);
  const partner=new Sheet('Партнёр',[header,
    ['Математика','Иванов','teacher@example.edu','manager@example.edu','']]);
  const registry=new Sheet('МТС Партнёры',[['таблица','лист','активен'],['partner-test','Партнёр','да']]);
  const ownBook={getSheetByName:n=>n==='Основная'?main:n==='МТС Партнёры'?registry:null};
  const properties=new Map([['MTS_MASTER_SHEET','Основная']]);
  const sandbox={
    SpreadsheetApp:{
      getActiveSpreadsheet:()=>ownBook,
      openById:id=>{assert.equal(id,'partner-test');return {getSheetByName:n=>n==='Партнёр'?partner:null};},
      getActiveSheet:()=>main
    },
    PropertiesService:{getScriptProperties:()=>({
      getProperty:k=>properties.get(k)||'',setProperty:(k,v)=>properties.set(k,v),
      deleteProperty:k=>properties.delete(k)
    })},
    LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock(){}})},
    Utilities:{getUuid:()=>'stable-link-id-1'}
  };
  const c=vm.createContext(sandbox);
  vm.runInContext(fs.readFileSync(path.join(__dirname,'../src/PartnerSync.js'),'utf8'),c);
  return {c,main,partner,registry};
}
test('preview does not modify partner or master sheets',()=>{
  const f=fixture(),before=JSON.stringify([f.main.rows,f.partner.rows]);
  const result=f.c.mtsPartnerRun_({dryRun:true,scope:'all'});
  assert.equal(result.planned,1);
  assert.equal(result.conflicts.length,0);
  assert.equal(JSON.stringify([f.main.rows,f.partner.rows]),before);
});
test('link sync assigns stable ID and survives changing teacher and subject',()=>{
  const f=fixture();
  const first=f.c.mtsPartnerRun_({dryRun:false,scope:'all'});
  assert.equal(first.conflicts.length,0);
  assert.equal(f.partner.rows[1][4],'https://meet.example/42');
  assert.equal(f.main.rows[1][5],'stable-link-id-1');
  assert.equal(f.partner.rows[1][5],'stable-link-id-1');
  f.partner.rows[1][0]='Высшая математика';
  f.partner.rows[1][1]='Петров';
  const second=f.c.mtsPartnerRun_({dryRun:false,scope:'all'});
  assert.equal(second.conflicts.length,0);
  assert.equal(f.main.rows.length,2);
  assert.equal(f.main.rows[1][0],'Высшая математика');
  assert.equal(f.main.rows[1][1],'Петров');
});
test('partner row without matching teacher and subject is imported, not dropped',()=>{
  const f=fixture();
  f.partner.rows.push(['Физика','Сидоров','other@example.edu','manager@example.edu','']);
  const result=f.c.mtsPartnerRun_({dryRun:false,scope:'all'});
  assert.equal(result.conflicts.length,0);
  assert.equal(result.created,1);
  assert.equal(f.main.rows.length,3);
  assert.equal(f.main.rows[2][0],'Физика');
});
test('conflicting meeting links are never overwritten',()=>{
  const f=fixture();
  f.partner.rows[1][4]='https://other.example/meeting';
  const before=JSON.stringify([f.main.rows,f.partner.rows]);
  const result=f.c.mtsPartnerRun_({dryRun:false,scope:'all'});
  assert.ok(result.conflicts.length>0);
  assert.equal(JSON.stringify([f.main.rows,f.partner.rows]),before);
});

test('duplicate composite key stops write operations',()=>{
  const f=fixture();
  f.partner.rows.push(['Математика','Иванов','teacher@example.edu','manager@example.edu','']);
  const snapshot=JSON.stringify([f.main.rows,f.partner.rows]);
  const r=f.c.mtsPartnerRun_({dryRun:false,scope:'all'});
  assert.ok(r.conflicts.length>0);
  assert.equal(JSON.stringify([f.main.rows,f.partner.rows]),snapshot);
});
