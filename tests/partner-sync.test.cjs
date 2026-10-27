'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const vm=require('node:vm');
const fs=require('node:fs');
const path=require('node:path');

class Sheet {
  constructor(name,values) {this.name=name;this.rows=values.map(v=>v.slice());this.validation=null;}
  getName(){return this.name;}
  getSheetId(){return this.name;}
  getLastRow(){return this.rows.length;}
  getLastColumn(){return Math.max(1,...this.rows.map(v=>v.length));}
  getMaxRows(){return 100;}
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
      }));},
      setNumberFormat:()=>{},setDataValidation:rule=>{sheet.validation=rule;}
    };
  }
}
function fixture() {
  const header=['дисциплина','преподаватель','почта преподавателя',
    'почта менеджеров преподавателя','ссылка'];
  const main=new Sheet('Основная',[[...header,'Партнёр'],
    ['Математика','Иванов','teacher@example.edu','manager@example.edu',
      'https://meet.example/42','Партнёр А']]);
  const partner=new Sheet('Партнёр',[header,
    ['Математика','Иванов','teacher@example.edu','manager@example.edu','']]);
  const registry=new Sheet('МТС Партнёры',[
    ['таблица','лист','активен','ID партнёра','Партнёр'],
    ['partner-test','Партнёр','да','partner-id-1','Партнёр А']]);
  const ownBook={getSheetByName:n=>n==='Основная'?main:n==='МТС Партнёры'?registry:null};
  const properties=new Map([['MTS_MASTER_SHEET','Основная']]);
  const sandbox={
    SpreadsheetApp:{
      getActiveSpreadsheet:()=>ownBook,
      openById:id=>{assert.equal(id,'partner-test');return {getSheetByName:n=>n==='Партнёр'?partner:null};},
      getActiveSheet:()=>main,
      newDataValidation:()=>({requireValueInRange(){return this;},
        setAllowInvalid(){return this;},build:()=>({valid:true})})
    },
    PropertiesService:{getScriptProperties:()=>({
      getProperty:k=>properties.get(k)||'',setProperty:(k,v)=>properties.set(k,v),
      deleteProperty:k=>properties.delete(k)
    })},
    LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock(){}})},
    Utilities:{getUuid:()=>'internal-partner-uuid-1'}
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
test('link sync does not create foreign IDs and survives changing teacher and subject',()=>{
  const f=fixture();
  const first=f.c.mtsPartnerRun_({dryRun:false,scope:'all'});
  assert.equal(first.conflicts.length,0);
  assert.equal(f.partner.rows[1][4],'https://meet.example/42');
  assert.equal(f.main.rows[1][5],'Партнёр А');
  assert.equal(f.partner.rows[1].length,5);
  f.partner.rows[1][0]='Высшая математика';
  f.partner.rows[1][1]='Петров';
  const second=f.c.mtsPartnerRun_({dryRun:false,scope:'all'});
  assert.equal(second.conflicts.length,0);
  assert.equal(f.main.rows.length,2);
  assert.equal(f.main.rows[1][0],'Высшая математика');
  assert.equal(f.main.rows[1][1],'Петров');
});
test('partner row without link is reported separately, never imported by sync',()=>{
  const f=fixture();
  f.partner.rows.push(['Физика','Сидоров','other@example.edu','manager@example.edu','']);
  const preview=f.c.mtsPartnerCheckUnlinked_();
  assert.equal(preview.ready.length,1);
  assert.equal(preview.missing.length,1);
  const result=f.c.mtsPartnerRun_({dryRun:false,scope:'all'});
  assert.equal(result.conflicts.length,0);
  assert.equal(result.created,0);
  assert.equal(f.main.rows.length,2);
  assert.equal(f.partner.rows[2][4],'');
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

test('direct link delivery after creation uses unique teacher and subject',()=>{
  const f=fixture();
  assert.equal(f.c.mtsPartnerPushLinkForRow_(f.main,2),true);
  assert.equal(f.partner.rows[1][4],'https://meet.example/42');
});

test('setup adds internal ID and text dropdown without altering partner workbook',()=>{
  const f=fixture(),before=JSON.stringify(f.partner.rows);
  f.main.rows[0].pop();f.main.rows[1].pop();
  f.registry.rows[0].splice(3);f.registry.rows[1].splice(3);
  const result=f.c.mtsPartnerSetup_();
  assert.equal(result.assigned,1);
  assert.equal(result.missingNames,1);
  assert.equal(f.registry.rows[1][3],'internal-partner-uuid-1');
  assert.ok(f.registry.rows[0].includes('Партнёр'));
  assert.ok(f.main.rows[0].includes('Партнёр'));
  assert.deepEqual(f.main.validation,{valid:true});
  assert.equal(JSON.stringify(f.partner.rows),before);
});

test('existing link identifies the row even with different teacher and subject',()=>{
  const f=fixture();
  f.partner.rows[1]=['Физика','Петров','new@example.edu','manager@example.edu',
    'https://meet.example/42?tracking=1'];
  const result=f.c.mtsPartnerRun_({dryRun:false,scope:'all'});
  assert.equal(result.conflicts.length,0);
  assert.equal(f.main.rows[1][0],'Физика');
  assert.equal(f.main.rows[1][1],'Петров');
  assert.equal(f.main.rows[1][2],'new@example.edu');
});

test('a partner link unknown in master is a conflict, never auto-imported',()=>{
  const f=fixture();
  f.partner.rows[1][4]='https://meet.example/unknown';
  const snapshot=JSON.stringify([f.main.rows,f.partner.rows]);
  const result=f.c.mtsPartnerRun_({dryRun:false,scope:'all'});
  assert.ok(result.conflicts.length>0);
  assert.equal(JSON.stringify([f.main.rows,f.partner.rows]),snapshot);
});

test('no link on either side means detection only, no sync and no meeting creation',()=>{
  const f=fixture();
  f.main.rows[1][4]='';
  const before=JSON.stringify([f.main.rows,f.partner.rows]);
  const check=f.c.mtsPartnerCheckUnlinked_();
  assert.equal(check.present.length,1);
  const result=f.c.mtsPartnerRun_({dryRun:false,scope:'all'});
  assert.equal(result.planned,0);
  assert.equal(result.applied,0);
  assert.equal(JSON.stringify([f.main.rows,f.partner.rows]),before);
});

test('legacy foreign ID связь is never overwritten or used for matching',()=>{
  const f=fixture();
  f.partner.rows[0].push('ID связи');
  f.partner.rows[1].push('legacy-id-not-ours');
  const result=f.c.mtsPartnerRun_({dryRun:false,scope:'all'});
  assert.equal(result.conflicts.length,0);
  assert.equal(f.partner.rows[1][5],'legacy-id-not-ours');
  assert.equal(f.partner.rows[1][4],'https://meet.example/42');
});

test('link delivery refuses ambiguous initial teacher+subject matches',()=>{
  const f=fixture();
  f.partner.rows.push(['Математика','Иванов','other@example.edu','manager@example.edu','']);
  assert.throws(()=>f.c.mtsPartnerPushLinkForRow_(f.main,2),/однозначно/);
  assert.equal(f.partner.rows[1][4],'');
  assert.equal(f.partner.rows[2][4],'');
});

test('two different partner rows with one link are a blocking conflict',()=>{
  const f=fixture();
  f.partner.rows[1][4]='https://meet.example/42';
  f.partner.rows.push(['Физика','Петров','new@example.edu','manager@example.edu',
    'https://meet.example/42#fragment']);
  const before=JSON.stringify([f.main.rows,f.partner.rows]);
  const result=f.c.mtsPartnerRun_({dryRun:false,scope:'all'});
  assert.ok(result.conflicts.some(x=>/Одна ссылка/.test(x)));
  assert.equal(JSON.stringify([f.main.rows,f.partner.rows]),before);
});
