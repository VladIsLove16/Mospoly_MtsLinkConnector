'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const vm=require('node:vm');
const fs=require('node:fs');
const path=require('node:path');

class Sheet {
  constructor(name,values) {this.name=name;this.rows=values.map(v=>v.slice());this.validation=null;this.notes=new Map();this.hyperlinks=new Map();this.merges=[];}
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
      getMergedRanges:()=>sheet.merges.filter(m=>m.row<=row+n-1&&m.lastRow>=row&&m.col<=col+width-1&&m.lastCol>=col).map(m=>({getRow:()=>m.row,getLastRow:()=>m.lastRow,getColumn:()=>m.col,getLastColumn:()=>m.lastCol})),
      getDisplayValues:()=>Array.from({length:n},(_,i)=>
        Array.from({length:width},(_,j)=>String((sheet.rows[row+i-1]||[])[col+j-1]??''))),
      getDisplayValue:()=>String((sheet.rows[row-1]||[])[col-1]??''),
      getRichTextValue:()=>({getLinkUrl:()=>sheet.hyperlinks.get(row+':'+col)||null}),
      getRichTextValues:()=>Array.from({length:n},(_,i)=>Array.from({length:width},(_,j)=>
        ({getLinkUrl:()=>sheet.hyperlinks.get((row+i)+':'+(col+j))||null}))),
      getNote:()=>sheet.notes.get(row+':'+col)||'',
      setNote:value=>sheet.notes.set(row+':'+col,value),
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
function fixture({selectedRows=null}={}) {
  const header=['дисциплина','преподаватель','почта преподавателя',
    'почта менеджеров преподавателя','ссылка'];
  const main=new Sheet('Основная',[[...header,'Партнёр'],
    ['Математика','Иванов','teacher@example.edu','manager@example.edu',
      'https://meet.example/42','Партнёр А']]);
  const partner=new Sheet('Партнёр',[header,
    ['Математика','Иванов','teacher@example.edu','manager@example.edu','']]);
  const partnerSecond=new Sheet('Другой лист',[header,
    ['Физика','Петров','other@example.edu','manager@example.edu','https://meet.example/42']]);
  const registry=new Sheet('МТС Партнёры',[
    ['таблица','лист','активен','ID партнёра','Партнёр'],
    ['partner-test','Партнёр','да','partner-id-1','Партнёр А']]);
  const ownBook={getSheetByName:n=>n==='Основная'?main:n==='МТС Партнёры'?registry:null};
  const properties=new Map([['MTS_MASTER_SHEET','Основная']]);
  const prompts=[],audit=[];
  const ui={ButtonSet:{YES_NO:'YES_NO'},Button:{YES:'YES'},
    alert:(...args)=>{prompts.push(args);return 'YES';}};
  const sandbox={
    SpreadsheetApp:{
      getActiveSpreadsheet:()=>ownBook,
      openById:id=>{assert.equal(id,'partner-test');return {getSheetByName:n=>n==='Партнёр'?partner:n==='Другой лист'?partnerSecond:null};},
      getActiveSheet:()=>main,
      getUi:()=>ui,
      newDataValidation:()=>({requireValueInRange(){return this;},
        setAllowInvalid(){return this;},build:()=>({valid:true})})
    },
    PropertiesService:{getScriptProperties:()=>({
      getProperty:k=>properties.get(k)||'',setProperty:(k,v)=>properties.set(k,v),
      deleteProperty:k=>properties.delete(k)
    })},
    LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock(){}}),getDocumentLock:()=>({tryLock:()=>true,releaseLock(){}})},
    Utilities:{getUuid:()=>'internal-partner-uuid-1'},
    Logger:{log:()=>{}},
    mtsMeetingMaster_:()=>main,
    mtsAuditWrite_:(...args)=>{audit.push(args);return true;},
    mtsRoomsReadState_:cell=>{
      const note=cell.getNote();
      return note.startsWith('MTS_ROOMS_STATE_V1\n')?
        JSON.parse(note.slice('MTS_ROOMS_STATE_V1\n'.length)):null;
    },
    mtsBulkRows_:(sh,scope)=>scope==='selected'&&selectedRows?
      selectedRows.slice():Array.from({length:Math.max(0,sh.getLastRow()-1)},(_,i)=>i+2)
  };
  const c=vm.createContext(sandbox);
  vm.runInContext(fs.readFileSync(path.join(__dirname,'../src/PartnerSync.js'),'utf8'),c);
  vm.runInContext(fs.readFileSync(path.join(__dirname,'../src/PartnerImport.js'),'utf8'),c);
  return {c,main,partner,partnerSecond,registry,prompts,audit};
}
test('unlinked partner row is a warning, not an implicit match or a write',()=>{
  const f=fixture(),before=JSON.stringify([f.main.rows,f.partner.rows]);
  const result=f.c.mtsPartnerRun_({dryRun:true,scope:'all'});
  assert.equal(result.planned,0);
  assert.equal(result.conflicts.length,0);
  assert.ok(result.warnings.some(x=>x.includes('у партнёра нет ссылки')));
  assert.equal(JSON.stringify([f.main.rows,f.partner.rows]),before);
});
test('explicit delivery writes link, then sync survives changing teacher and subject',()=>{
  const f=fixture();
  f.main.getRange(2,5).setNote('MTS_ROOMS_STATE_V1\n{"eventId":"42","sessionId":"99"}');
  assert.equal(f.c.mtsPartnerPushLinkForRow_(f.main,2),true);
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
test('owner transfer updates the exact partner URL even if only query differs',()=>{
  const f=fixture();
  const oldUrl='https://meet.example/42?owner=old';
  const newUrl='https://meet.example/42?owner=new';
  f.partner.rows[1][4]=oldUrl;
  f.main.rows[1][4]=newUrl;
  const result=f.c.mtsPartnerReplaceLinkForRow_(f.main,2,oldUrl,newUrl);
  assert.equal(result.updated,true);
  assert.equal(f.partner.rows[1][4],newUrl);
  const retry=f.c.mtsPartnerReplaceLinkForRow_(f.main,2,oldUrl,newUrl);
  assert.equal(retry.updated,false,'already replaced is idempotent');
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

test('duplicate no-link composite key produces warnings, not a global sync stop',()=>{
  const f=fixture();
  f.partner.rows.push(['Математика','Иванов','teacher@example.edu','manager@example.edu','']);
  const snapshot=JSON.stringify([f.main.rows,f.partner.rows]);
  const r=f.c.mtsPartnerRun_({dryRun:false,scope:'all'});
  assert.equal(r.conflicts.length,0);
  assert.ok(r.warnings.length>0);
  assert.ok(f.c.mtsPartnerCheckUnlinked_().issues.some(x=>x.includes('Повтор без ссылки')));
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

test('sync writes only the first email from a Google partner contact cell',()=>{
  const f=fixture();
  f.partner.rows[1][2]='teacher-second@example.edu; Teacher.First@example.edu\nТел.: +7 999 123 45 67';
  f.partner.rows[1][4]='https://meet.example/42';
  const result=f.c.mtsPartnerRun_({dryRun:false,scope:'all'});
  assert.equal(result.conflicts.length,0);
  assert.equal(f.main.rows[1][2],'teacher-second@example.edu');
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
  f.c.mtsPartnerPushLinkForRow_(f.main,2);
  const result=f.c.mtsPartnerRun_({dryRun:false,scope:'all'});
  assert.equal(result.conflicts.length,0);
  assert.equal(f.partner.rows[1][5],'legacy-id-not-ours');
  assert.equal(f.partner.rows[1][4],'https://meet.example/42');
});

test('link delivery uses first free matching row when duplicate records are interchangeable',()=>{
  const f=fixture();
  f.partner.rows.push(['Математика','Иванов','teacher@example.edu','manager@example.edu','']);
  f.main.rows.push(['Математика','Иванов','teacher@example.edu','manager@example.edu',
    'https://meet.example/43','Партнёр А']);
  f.main.getRange(2,5).setNote('MTS_ROOMS_STATE_V1\n{"eventId":"42"}');
  f.main.getRange(3,5).setNote('MTS_ROOMS_STATE_V1\n{"eventId":"43"}');
  assert.equal(f.c.mtsPartnerPushLinkForRow_(f.main,2),true);
  assert.equal(f.c.mtsPartnerPushLinkForRow_(f.main,3),true);
  assert.equal(f.partner.rows[1][4],'https://meet.example/42');
  assert.equal(f.partner.rows[2][4],'https://meet.example/43');
  assert.match(f.partner.getRange(2,5).getNote(),/eventId":"42/);
  assert.match(f.partner.getRange(3,5).getNote(),/eventId":"43/);
  assert.equal(f.c.mtsPartnerPushLinkForRow_(f.main,2),true,'retry is idempotent');
  f.main.rows.push(['Математика','Иванов','teacher@example.edu','manager@example.edu',
    'https://meet.example/44','Партнёр А']);
  assert.throws(()=>f.c.mtsPartnerPushLinkForRow_(f.main,4),/нет свободной строки/);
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

test('imports missing partner rows with and without links, then is idempotent',()=>{
  const f=fixture();
  f.partner.rows.push(['Физика','Петрова','new@example.edu','', '']);
  f.partner.rows.push(['История','Сидоров','history@example.edu','',
    'https://meet.example/901']);
  const preview=f.c.mtsPartnerImportPlan_();
  assert.equal(preview.candidates.length,2);
  assert.equal(f.main.rows.length,2,'preview never writes');
  const r=f.c.mtsPartnerImportApply_(preview);
  assert.equal(r.imported,2);
  assert.equal(f.main.rows.length,4);
  assert.deepEqual(f.main.rows.slice(2).map(r=>r[0]).sort(),['История','Физика']);
  assert.equal(f.main.rows[2][5],'Партнёр А');
  assert.ok(f.main.rows.slice(2).some(r=>r[4]==='https://meet.example/901'));
  assert.equal(f.c.mtsPartnerImportPlan_().candidates.length,0);
});

test('import takes only first email and does not re-import multiple-email contacts',()=>{
  const f=fixture();
  f.partner.rows.push(['Биология','Петрова','first@partner.edu, second@partner.edu', '', '']);
  const preview=f.c.mtsPartnerImportPlan_();
  assert.equal(preview.candidates.length,1);
  assert.equal(preview.candidates[0].fields['почта преподавателя'],'first@partner.edu');
  assert.equal(f.c.mtsPartnerImportApply_(preview).imported,1);
  assert.equal(f.main.rows[2][2],'first@partner.edu');
  assert.equal(f.c.mtsPartnerImportPlan_().candidates.length,0);
});

test('link delivery matches the first email when partner has additional emails',()=>{
  const f=fixture();
  f.partner.rows[1][2]='teacher@example.edu; another@example.edu';
  assert.equal(f.c.mtsPartnerPushLinkForRow_(f.main,2),true);
  assert.equal(f.partner.rows[1][4],'https://meet.example/42');
});

test('imports only missing multiplicity of identical unlinked partner rows',()=>{
  const f=fixture();
  f.partner.rows.push(['Математика','Иванов','teacher@example.edu',
    'manager@example.edu','']);
  const preview=f.c.mtsPartnerImportPlan_();
  assert.equal(preview.candidates.length,1,'one matching master row already exists');
  assert.equal(f.c.mtsPartnerImportApply_(preview).imported,1);
  assert.equal(f.c.mtsPartnerImportPlan_().candidates.length,0);
});

test('registry field mappings resolve foreign headers and report missing optional fields',()=>{
  const f=fixture();
  f.partner.rows[0]=['Название предмета','Педагог','Почта','Менеджеры','Линк'];
  f.registry.rows[0].push('дисциплина','преподаватель','почта преподавателя',
    'ссылка','почта менеджеров преподавателя');
  f.registry.rows[1].push('Название предмета','Педагог','Почта',
    'Линк','Столбца нет');
  const source=f.c.mtsPartnerSource_(f.c.mtsPartnerEntries_({getSheetByName:()=>f.registry})[0]);
  assert.equal(source.h['дисциплина'],1);
  assert.equal(source.columnMap['ссылка'],5);
  assert.equal(source.rows[0].values[0],'Математика');
  assert.ok(source.warnings.some(x=>x.includes('Столбца нет')));
  assert.equal(f.c.mtsPartnerRun_({dryRun:true,scope:'all'}).conflicts.length,0);
  assert.equal(f.c.mtsPartnerImportPlan_().candidates.length,0);
});

test('note delivery preserves partner notes and updates our own marked block',()=>{
  const f=fixture(),cell=f.partner.getRange(2,5),from=f.main.getRange(2,5);
  cell.setNote('Заметка партнёра');
  from.setNote('MTS_ROOMS_STATE_V1\n{"ownerId":"1"}');
  f.c.mtsPartnerPushLinkForRow_(f.main,2);
  assert.match(cell.getNote(),/Заметка партнёра/);
  assert.match(cell.getNote(),/ownerId":"1/);
  from.setNote('MTS_ROOMS_STATE_V1\n{"ownerId":"270"}');
  f.c.mtsPartnerPushLinkForRow_(f.main,2);
  assert.match(cell.getNote(),/ownerId":"270/);
  assert.ok(!cell.getNote().includes('ownerId":"1'));
  assert.equal((cell.getNote().match(/\[MTS LINK SYNC NOTE\]/g)||[]).length,1);
});

test('retry command sends existing meeting link with note without creating a meeting',()=>{
  const f=fixture(),from=f.main.getRange(2,5);
  from.setNote('MTS_ROOMS_STATE_V1\n'+JSON.stringify({title:'Математика',ownerId:'1',
    eventId:'42',sessionId:'99',link:'https://meet.example/42'}));
  f.c.mtsPartnerDeliverSelected();
  assert.equal(f.partner.rows[1][4],'https://meet.example/42');
  assert.match(f.partner.getRange(2,5).getNote(),/sessionId":"99/);
  assert.ok(f.prompts.some(x=>String(x[0]).includes('Передано/подтверждено')));
});

test('same teacher and subject with different emails are reported but not interchanged',()=>{
  const f=fixture();
  f.partner.rows.push(['Математика','Иванов','different@example.edu',
    'manager@example.edu','']);
  const check=f.c.mtsPartnerCheckUnlinked_();
  assert.ok(check.issues.some(x=>/почты различаются/.test(x)));
  f.c.mtsPartnerPushLinkForRow_(f.main,2);
  assert.equal(f.partner.rows[1][4],'https://meet.example/42');
  assert.equal(f.partner.rows[2][4],'');
});

test('import plan is invalidated when partner source changes before applying',()=>{
  const f=fixture();
  f.partner.rows.push(['Физика','Петрова','new@example.edu','', '']);
  const plan=f.c.mtsPartnerImportPlan_();
  f.partner.rows[2][0]='Биология';
  assert.throws(()=>f.c.mtsPartnerImportApply_(plan),/изменились/);
  assert.equal(f.main.rows.length,2);
});

test('unrelated text in partner URL column does not block delivery to a free row',()=>{
  const f=fixture();
  f.partner.rows.push(['Физика','Петрова','other@example.edu','',
    'Преподаватель не согласован']);
  assert.equal(f.c.mtsPartnerPushLinkForRow_(f.main,2),true);
  assert.equal(f.partner.rows[1][4],'https://meet.example/42');
  assert.equal(f.partner.rows[2][4],'Преподаватель не согласован');
});

test('two partner registry rows may refer to the same spreadsheet URL but different sheets',()=>{
  const f=fixture();
  f.registry.rows.push(['partner-test','Другой лист','да','partner-id-2','Партнёр Б']);
  f.partner.rows[1][4]='https://meet.example/42';
  f.main.rows.push(['Физика','Петров','other@example.edu','manager@example.edu',
    'https://meet.example/42','Партнёр Б']);
  const entries=f.c.mtsPartnerEntries_({getSheetByName:n=>n==='МТС Партнёры'?f.registry:null});
  assert.equal(entries.length,2);
  assert.equal(entries[0].tableId,entries[1].tableId,'shared source document is allowed');
  assert.notEqual(entries[0].sheetName,entries[1].sheetName);
  const synced=f.c.mtsPartnerRun_({dryRun:false,scope:'all'});
  assert.equal(synced.conflicts.length,0,'same meeting URL across partner sheets is allowed');
  assert.equal(f.c.mtsPartnerImportPlan_().candidates.length,0);
});

test('import does not merge identical meeting URLs from different partner sheets',()=>{
  const f=fixture();
  f.registry.rows.push(['partner-test','Другой лист','да','partner-id-2','Партнёр Б']);
  f.partner.rows[1][4]='https://meet.example/42';
  const plan=f.c.mtsPartnerImportPlan_();
  assert.equal(plan.conflicts.length,0);
  assert.equal(plan.candidates.length,1,'second partner has its own master row');
  assert.equal(plan.candidates[0].fields['партнер'],'Партнёр Б');
  assert.equal(f.c.mtsPartnerImportApply_(plan).imported,1);
  assert.equal(f.main.rows[2][4],'https://meet.example/42');
  assert.equal(f.main.rows[2][5],'Партнёр Б');
  assert.equal(f.c.mtsPartnerImportPlan_().candidates.length,0,'repeat is idempotent');
  assert.equal(f.c.mtsPartnerRun_({dryRun:true,scope:'all'}).conflicts.length,0);
});

test('import preview exposes unreadable sheet diagnostics rather than a silent zero',()=>{
  const f=fixture();
  f.registry.rows[1][1]='Несуществующий лист';
  const plan=f.c.mtsPartnerImportPlan_({partnerId:'partner-id-1'});
  assert.equal(plan.candidates.length,0);
  assert.equal(plan.diagnostics.sourcesRead,0);
  assert.equal(plan.diagnostics.sourceFailures,1);
  assert.match(plan.warnings.join(' '),/не удалось прочитать источник/);
});

test('import preview reports readable source and master partner-row counts',()=>{
  const f=fixture();
  const plan=f.c.mtsPartnerImportPlan_({partnerId:'partner-id-1'});
  assert.equal(plan.diagnostics.sourcesRead,1);
  assert.equal(plan.diagnostics.sourceFailures,0);
  assert.equal(plan.diagnostics.sourceRows,1);
  assert.equal(plan.diagnostics.rowsWithData,1);
  assert.equal(plan.diagnostics.existingMasterRows,1);
  assert.equal(plan.candidates.length,0);
});

test('vertically merged teacher and teacher email are inherited by subject rows',()=>{
  const f=fixture();
  f.partner.rows.push(['Физика','Сидоров','science@example.edu','manager@example.edu','']);
  f.partner.rows.push(['Химия','','','','']);
  f.partner.merges=[
    {row:3,lastRow:4,col:2,lastCol:2},
    {row:3,lastRow:4,col:3,lastCol:3},
    {row:3,lastRow:4,col:4,lastCol:4}
  ];
  const source=f.c.mtsPartnerSource_(f.c.mtsPartnerEntries_({getSheetByName:()=>f.registry})[0]);
  assert.equal(source.mergedValuesExpanded,3);
  assert.equal(source.rows[2].values[1],'Сидоров');
  assert.equal(source.rows[2].values[2],'science@example.edu');
  const plan=f.c.mtsPartnerImportPlan_();
  assert.equal(plan.candidates.length,2);
  const added=f.c.mtsPartnerImportApply_(plan);
  assert.equal(added.imported,2);
  assert.equal(f.main.rows[3][0],'Химия');
  assert.equal(f.main.rows[3][1],'Сидоров');
  assert.equal(f.main.rows[3][2],'science@example.edu');
  assert.equal(f.partner.rows[3][1],'','source unchanged');
  assert.equal(f.c.mtsPartnerImportPlan_().candidates.length,0);
});

test('ordinary blanks are never guessed from preceding partner row',()=>{
  const f=fixture();
  f.partner.rows.push(['Физика','Сидоров','science@example.edu','','']);
  f.partner.rows.push(['Химия','','','','']);
  const source=f.c.mtsPartnerSource_(f.c.mtsPartnerEntries_({getSheetByName:()=>f.registry})[0]);
  assert.equal(source.mergedValuesExpanded,0);
  assert.equal(source.rows[2].values[1],'');
  assert.equal(f.c.mtsPartnerImportPlan_().candidates.length,1);
});

test('mapped Google Sheets columns inherit vertically merged source teacher only',()=>{
  const f=fixture();
  f.partner.rows[0]=['Предмет','ППС','Контакт','Менеджер','Постоянная ссылка'];
  f.partner.rows.push(['Физика','Сидоров','science@example.edu','','']);
  f.partner.rows.push(['Химия','','','','']);
  f.partner.merges=[{row:3,lastRow:4,col:2,lastCol:2}];
  f.registry.rows[0].push('дисциплина','преподаватель','почта преподавателя','ссылка');
  f.registry.rows[1].push('Предмет','ППС','Контакт','Постоянная ссылка');
  const source=f.c.mtsPartnerSource_(f.c.mtsPartnerEntries_({getSheetByName:()=>f.registry})[0]);
  assert.equal(source.mergedValuesExpanded,1);
  assert.equal(source.rows[2].values[1],'Сидоров');
  const plan=f.c.mtsPartnerImportPlan_();
  assert.equal(plan.candidates.length,2);
  assert.equal(plan.candidates[1].fields['преподаватель'],'Сидоров');
});

test('partner without spreadsheet URL is valid master-only and imports no foreign rows',()=>{
  const f=fixture();
  f.registry.rows[1][0]='';
  f.registry.rows[1][1]='';
  const entries=f.c.mtsPartnerEntries_(f.c.SpreadsheetApp.getActiveSpreadsheet());
  assert.equal(entries.length,1);
  assert.equal(entries[0].partnerName,'Партнёр А');
  assert.equal(entries[0].sourceType,'none');
  assert.equal(entries[0].tableId,'');
  const plan=f.c.mtsPartnerImportPlan_({partnerId:'partner-id-1'});
  assert.equal(plan.diagnostics.sourcesRead,0);
  assert.equal(plan.diagnostics.sourcesSkipped,1);
  assert.equal(plan.diagnostics.sourceFailures,0);
  assert.equal(plan.diagnostics.existingMasterRows,1);
  assert.equal(plan.candidates.length,0);
  const preview=f.c.mtsPartnerRun_({dryRun:true,scope:'all'});
  assert.equal(preview.conflicts.length,0);
  assert.equal(f.c.mtsPartnerPushLinkForRow_(f.main,2),false);
});

test('URL without sheet name leaves external operations unconfigured without blocking partner',()=>{
  const f=fixture();
  f.registry.rows[1][1]='';
  const ref=f.c.mtsPartnerEntries_(f.c.SpreadsheetApp.getActiveSpreadsheet())[0];
  assert.equal(ref.tableId,'');
  assert.match(ref.sourceNote,/без названия листа/);
  const plan=f.c.mtsPartnerImportPlan_({partnerId:ref.partnerId});
  assert.equal(plan.diagnostics.sourcesSkipped,1);
  assert.equal(plan.conflicts.length,0);
});

test('partner link delivery is mirrored to MTS journal with filterable operation',()=>{
  const f=fixture();
  f.main.getRange(2,5).setNote('MTS_ROOMS_STATE_V1\n'+JSON.stringify({
    eventId:'42',sessionId:'99'
  }));
  assert.equal(f.c.mtsPartnerPushLinkForRow_(f.main,2),true);
  assert.equal(f.partner.rows[1][4],'https://meet.example/42');
  assert.equal(f.audit.length,1);
  assert.equal(f.audit[0][5],'Передача ссылки');
  assert.equal(f.audit[0][3],'готово');
  assert.match(f.audit[0][4],/Строка 2; партнёр Партнёр А/);
});

test('automatic partner sync writes a summary to shared journal, not only console',()=>{
  const f=fixture();
  const result=f.c.mtsPartnerRun_({dryRun:false,scope:'all'});
  assert.equal(result.conflicts.length,0);
  assert.ok(f.audit.some(entry=>entry[5]==='Синхронизация партнёров'));
  assert.ok(f.audit.some(entry=>entry[3]==='готово'));
});

test('partner sync preview does not masquerade as completed write',()=>{
  const f=fixture();
  const result=f.c.mtsPartnerRun_({dryRun:true,scope:'all'});
  assert.equal(result.dryRun,true);
  assert.equal(f.audit.length,0);
});


test('sync fills a blank partner link from one verified master row without switching sheets',()=>{
  const f=fixture();
  f.main.getRange(2,5).setNote('MTS_ROOMS_STATE_V1\n'+JSON.stringify({
    eventId:'42',sessionId:'99',link:'https://meet.example/42',ownerId:'1'
  }));
  const preview=f.c.mtsPartnerPlan_({dryRun:true,scope:'all',deliverMissingLinks:true});
  assert.equal(preview.conflicts.length,0);
  assert.equal(preview.plan.length,1);
  assert.equal(preview.plan[0].ops.filter(x=>x.side==='partner').length,1);
  assert.equal(f.partner.rows[1][4],'','preview never writes to partner');
  const result=f.c.mtsPartnerRun_({dryRun:false,scope:'all',deliverMissingLinks:true});
  assert.equal(result.conflicts.length,0);
  assert.equal(result.applied,1);
  assert.equal(f.partner.rows[1][4],'https://meet.example/42');
  assert.match(f.partner.getRange(2,5).getNote(),/sessionId":"99/);
  assert.equal(f.c.mtsPartnerRun_({dryRun:false,scope:'all'}).applied,0,
    'second sync does not resend already delivered URL');
});
test('partner links match verified MTS session despite different host and organiser alias',()=>{
  const f=fixture();
  const mainUrl='https://my.mts-link.ru/j/creator/501/session/902';
  const partnerUrl='https://events.webinar.ru/other/501/session/902';
  f.main.rows[1][4]=mainUrl;
  f.partner.rows[1]=['История','Новый преподаватель','new@example.edu',
    'manager@example.edu',partnerUrl];
  f.main.getRange(2,5).setNote('MTS_ROOMS_STATE_V1\n'+JSON.stringify({
    eventId:'501',sessionId:'902',link:mainUrl,ownerId:'1'
  }));
  const result=f.c.mtsPartnerRun_({dryRun:false,scope:'all'});
  assert.equal(result.conflicts.length,0,result.conflicts.join('; '));
  assert.equal(f.main.rows[1][0],'История');
  assert.equal(f.main.rows[1][4],mainUrl,'do not replace verified master URL');
  assert.equal(f.partner.rows[1][4],partnerUrl,'do not rewrite partner alias');
});
test('a matching URL assigned to a different partner reports exact master row and owner',()=>{
  const f=fixture();
  f.main.rows[1][5]='Другой партнёр';
  f.partner.rows[1][4]='https://meet.example/42';
  const plan=f.c.mtsPartnerRun_({dryRun:true,scope:'all'});
  assert.equal(plan.conflicts.length,1);
  assert.match(plan.conflicts[0],/основная строка 2/);
  assert.match(plan.conflicts[0],/Другой партнёр/);
  assert.doesNotMatch(plan.conflicts[0],/не найдена в основной таблице/);
});
test('approval-note placeholders and empty teaching rows do not create false URL errors',()=>{
  const f=fixture();
  f.partner.rows[1][4]='https://meet.example/42';
  f.main.rows.push(['','', '', '', 'преподаватель не прошел согласование у РТК ИТ','Партнёр А']);
  f.partner.rows.push(['','','','','']);
  const plan=f.c.mtsPartnerRun_({dryRun:true,scope:'all'});
  assert.equal(plan.conflicts.length,0,plan.conflicts.join('; '));
  assert.equal(plan.warnings.filter(x=>x.includes('Некорректная HTTPS')).length,0);
  assert.equal(plan.warnings.filter(x=>x.includes('строка 3')).length,0);
});
test('a partner row with only verified meeting link updates no fields to empty',()=>{
  const f=fixture();
  f.partner.rows[1]=['','','','','https://meet.example/42'];
  const before=f.main.rows[1].slice();
  const result=f.c.mtsPartnerRun_({dryRun:false,scope:'all'});
  assert.equal(result.conflicts.length,0);
  assert.equal(result.applied,0);
  assert.deepEqual(f.main.rows[1],before);
});
test('two source rows with the same URL identify their exact row numbers',()=>{
  const f=fixture();
  f.partner.rows[1][4]='https://meet.example/42';
  f.partner.rows.push(['','','','','https://meet.example/42?different=1']);
  const result=f.c.mtsPartnerRun_({dryRun:true,scope:'all'});
  assert.ok(result.conflicts.some(x=>/строках 2 и 3/.test(x)),
    'conflict should point to both partner rows, not a mysterious master number');
});
test('duplicate blank partner signatures cannot both claim one verified master meeting',()=>{
  const f=fixture();
  f.main.getRange(2,5).setNote('MTS_ROOMS_STATE_V1\n'+JSON.stringify({
    eventId:'42',sessionId:'99',link:'https://meet.example/42'
  }));
  f.partner.rows.push(['Математика','Иванов','teacher@example.edu','manager@example.edu','']);
  const result=f.c.mtsPartnerRun_({dryRun:false,scope:'all'});
  assert.equal(result.conflicts.length,0);
  assert.ok(result.warnings.some(x=>x.includes('несколько строк без ссылки')));
  assert.equal(f.partner.rows[1][4],'');
  assert.equal(f.partner.rows[2][4],'');
});

test('a labeled rich-text hyperlink is matched by its URL, not its displayed label',()=>{
  const f=fixture();
  f.main.rows[1][4]='Открыть встречу';
  f.partner.rows[1]=['Новая дисциплина','Иванов','teacher@example.edu',
    'manager@example.edu','Перейти'];
  f.main.hyperlinks.set('2:5','https://meet.example/42');
  f.partner.hyperlinks.set('2:5','https://meet.example/42?utm=partner');
  const plan=f.c.mtsPartnerRun_({dryRun:true,scope:'all'});
  assert.equal(plan.conflicts.length,0,plan.conflicts.join('; '));
  const result=f.c.mtsPartnerRun_({dryRun:false,scope:'all'});
  assert.equal(result.conflicts.length,0);
  assert.equal(f.main.rows[1][0],'Новая дисциплина');
  assert.equal(f.main.rows[1][4],'Открыть встречу',
    'do not replace the existing hyperlink label');
});

test('unattended sync never writes previously missing partner meeting URLs',()=>{
  const f=fixture();
  f.main.getRange(2,5).setNote('MTS_ROOMS_STATE_V1\n'+JSON.stringify({
    eventId:'42',sessionId:'99',link:'https://meet.example/42'
  }));
  const report=f.c.mtsPartnerRun_({dryRun:false,scope:'all'});
  assert.equal(report.conflicts.length,0);
  assert.equal(f.partner.rows[1][4],'',
    'unattended daily partner sync cannot silently send missing links');
  const manual=f.c.mtsPartnerRun_({
    dryRun:false,scope:'all',deliverMissingLinks:true
  });
  assert.equal(manual.applied,1);
  assert.equal(f.partner.rows[1][4],'https://meet.example/42');
});

test('approval notes are not reported as ready links in unlinked check or import',()=>{
  const f=fixture();
  f.main.rows[1][4]='преподаватель не прошел согласование у РТК ИТ';
  const check=f.c.mtsPartnerCheckUnlinked_();
  assert.equal(check.ready.length,0,'placeholder is not a ready meeting');
  assert.equal(check.present.length,1);
  const plan=f.c.mtsPartnerImportPlan_();
  assert.ok(!plan.warnings.some(x=>x.includes('Некорректная HTTPS-ссылка')));
});

test('the same exact meeting link matches across unrelated partner/master row numbers',()=>{
  const f=fixture();
  f.main.rows.splice(1,0,['','','','','','']); // meeting moves to master row 3
  f.partner.rows.splice(1,0,['','','','','']);
  f.partner.rows.splice(2,0,['','','','','']); // partner meeting moves to row 4
  f.partner.rows[3][4]='https://meet.example/42';
  f.partner.rows[3][0]='Обновлённая дисциплина';
  const preview=f.c.mtsPartnerRun_({dryRun:true,scope:'all'});
  assert.equal(preview.conflicts.length,0,preview.conflicts.join('; '));
  const result=f.c.mtsPartnerRun_({dryRun:false,scope:'all'});
  assert.equal(result.conflicts.length,0);
  assert.equal(f.main.rows[2][0],'Обновлённая дисциплина');
  assert.equal(f.main.rows[1][0],'','the preceding blank main row stays blank');
});


test('selected preview reads only chosen meeting and exposes teacher FIO old/new values',()=>{
 const f=fixture({selectedRows:[2]});
 f.partner.rows[1]=['Математика','Петров Пётр Сергеевич',
   'teacher@example.edu','manager@example.edu','https://meet.example/42'];
 f.main.rows.push(['Физика','Сидоров Сергей','s@example.edu',
   'manager@example.edu','https://meet.example/43','Партнёр А']);
 f.partner.rows.push(['Физика','Сидоров Иван','s@example.edu',
   'manager@example.edu','https://meet.example/43']);
 const before=JSON.stringify([f.main.rows,f.partner.rows]);
 const report=f.c.mtsPartnersPreviewSelected();
 assert.equal(report.scope,'selected');
 assert.equal(report.selectedCount,1);
 assert.equal(report.scanned,1);
 assert.equal(report.total,1);
 assert.equal(report.differences.length,1);
 assert.equal(report.differences[0].field,'ФИО преподавателя');
 assert.equal(report.differences[0].masterRow,2);
 assert.equal(report.differences[0].partnerRow,2);
 assert.equal(report.differences[0].inMaster,'Иванов');
 assert.equal(report.differences[0].atPartner,'Петров Пётр Сергеевич');
 const shown=f.prompts.at(-1)[0];
 assert.match(shown,/Область: только выделенные строки основного листа \(1\)/);
 assert.match(shown,/ФИО преподавателя/);
 assert.match(shown,/у нас «Иванов»/);
 assert.match(shown,/у партнёра «Петров Пётр Сергеевич»/);
 assert.doesNotMatch(shown,/Сидоров Иван/);
 assert.equal(JSON.stringify([f.main.rows,f.partner.rows]),before,'dry-run must not write');
});

test('unselected foreign duplicate and unselected master conflicts do not pollute selected preview',()=>{
 const f=fixture({selectedRows:[2]});
 f.partner.rows[1][4]='https://meet.example/42';
 f.main.rows.push(['Физика','Петров','p@example.edu','manager@example.edu',
   'https://meet.example/43','Партнёр А']);
 f.main.rows.push(['Физика','Петров','p@example.edu','manager@example.edu',
   'https://meet.example/43','Партнёр А']);
 f.partner.rows.push(['Физика','Петров','p@example.edu',
   'manager@example.edu','https://meet.example/43']);
 f.partner.rows.push(['Физика','Петров','p@example.edu',
   'manager@example.edu','https://meet.example/43']);
 const preview=f.c.mtsPartnerRun_({dryRun:true,scope:'selected'});
 assert.equal(preview.selectedCount,1);
 assert.equal(preview.total,1);
 assert.deepEqual(Array.from(preview.conflicts),[],
   'unselected duplicates must not appear as selected-only conflicts');
 const all=f.c.mtsPartnerRun_({dryRun:true,scope:'all'});
 assert.ok(all.conflicts.length>=2,'full scan still reports unrelated duplicates');
});

test('selected source duplicate still blocks applying selected master row',()=>{
 const f=fixture({selectedRows:[2]});
 f.partner.rows[1][4]='https://meet.example/42';
 f.partner.rows.push(['Математика','Подмена','teacher@example.edu',
   'manager@example.edu','https://meet.example/42']);
 const before=JSON.stringify(f.main.rows);
 const preview=f.c.mtsPartnerRun_({dryRun:true,scope:'selected'});
 assert.ok(preview.conflicts.some(x=>/Одна ссылка/.test(x)));
 const apply=f.c.mtsPartnerRun_({dryRun:false,scope:'selected'});
 assert.ok(apply.conflicts.length);
 assert.equal(apply.applied,0);
 assert.equal(JSON.stringify(f.main.rows),before);
});

test('selected preview cannot be run from another active sheet',()=>{
 const f=fixture({selectedRows:[2]});
 f.c.SpreadsheetApp.getActiveSheet=()=>f.partner;
 assert.throws(()=>f.c.mtsPartnerRun_({dryRun:true,scope:'selected'}),
   /основной лист/);
});


test('selected preview reports mapped ППС full-name mismatch without changing source',()=>{
 const f=fixture({selectedRows:[2]});
 f.partner.rows[0]=['Предмет','ППС','Контакт','Менеджер','Постоянная ссылка'];
 f.partner.rows[1]=['Математика','Петров Пётр Сергеевич',
   'teacher@example.edu','manager@example.edu','https://meet.example/42'];
 f.registry.rows[0].push('дисциплина','преподаватель',
   'почта преподавателя','ссылка','почта менеджеров преподавателя');
 f.registry.rows[1].push('Предмет','ППС','Контакт','Постоянная ссылка','Менеджер');
 const snapshot=JSON.stringify([f.main.rows,f.partner.rows]);
 const r=f.c.mtsPartnerRun_({scope:'selected',dryRun:true});
 assert.equal(r.conflicts.length,0);
 const fio=r.differences.find(x=>x.field==='ФИО преподавателя');
 assert.ok(fio,'foreign ППС field must map to teacher FIO');
 assert.equal(fio.masterRow,2);
 assert.equal(fio.partnerRow,2);
 assert.equal(fio.inMaster,'Иванов');
 assert.equal(fio.atPartner,'Петров Пётр Сергеевич');
 assert.match(f.c.mtsPartnerShow_(r),/ФИО преподавателя/);
 assert.equal(JSON.stringify([f.main.rows,f.partner.rows]),snapshot);
});

test('selected preview ignores an unrelated partner table with a broken meeting link',()=>{
 const f=fixture({selectedRows:[2]});
 f.partner.rows[1][4]='https://meet.example/42';
 f.main.rows.push(['Физика','Петров','other@example.edu','manager@example.edu',
   'https://meet.example/43','Партнёр Б']);
 f.registry.rows.push(['partner-test','Другой лист','да','partner-id-2','Партнёр Б']);
 f.partnerSecond.rows[1][4]='https://meet.example/not-in-main';
 const selected=f.c.mtsPartnerRun_({scope:'selected',dryRun:true});
 assert.equal(selected.scope,'selected');
 assert.equal(selected.total,1);
 assert.equal(selected.conflicts.length,0);
 const all=f.c.mtsPartnerRun_({scope:'all',dryRun:true});
 assert.ok(all.conflicts.some(x=>x.includes('Партнёр Б')));
});


test('selected apply uses same scope: never overwrites teacher of unselected meeting',()=>{
 const f=fixture({selectedRows:[2]});
 f.partner.rows[1]=['Математика','Петров Пётр Сергеевич',
   'teacher@example.edu','manager@example.edu','https://meet.example/42'];
 f.main.rows.push(['Физика','Сидоров Сергей','s@example.edu',
   'manager@example.edu','https://meet.example/43','Партнёр А']);
 f.partner.rows.push(['Физика','Сидоров Иван','s@example.edu',
   'manager@example.edu','https://meet.example/43']);
 const result=f.c.mtsPartnerRun_({dryRun:false,scope:'selected'});
 assert.equal(result.conflicts.length,0);
 assert.equal(result.scanned,1);
 assert.equal(result.applied,1);
 assert.equal(f.main.rows[1][1],'Петров Пётр Сергеевич');
 assert.equal(f.main.rows[2][1],'Сидоров Сергей',
   'unselected teacher must not be overwritten by the partner');
});

test('valid new partner automatically receives persistent ID on first registry read',()=>{
  const f=fixture(),book=f.c.SpreadsheetApp.getActiveSpreadsheet();
  f.registry.rows.push(['partner-test','Другой лист','да','','Партнёр Б']);
  const before=JSON.stringify([f.main.rows,f.partner.rows,f.partnerSecond.rows]);
  const entries=f.c.mtsPartnerEntries_(book);
  assert.equal(entries[1].partnerId,'internal-partner-uuid-1');
  assert.equal(entries[1].registryRow,3);
  assert.equal(f.registry.rows[2][3],'internal-partner-uuid-1');
  assert.equal(f.registry.rows[1][3],'partner-id-1');
  f.c.Utilities.getUuid=()=>{throw Error('must not regenerate ID');};
  assert.equal(f.c.mtsPartnerEntries_(book)[1].partnerId,'internal-partner-uuid-1');
  assert.equal(JSON.stringify([f.main.rows,f.partner.rows,f.partnerSecond.rows]),before);
});
test('master-only new partner receives internal ID without a source spreadsheet',()=>{
  const f=fixture();
  f.registry.rows.push(['','','да','','Партнёр Б']);
  const entries=f.c.mtsPartnerEntries_(f.c.SpreadsheetApp.getActiveSpreadsheet());
  assert.equal(entries[1].sourceType,'none');
  assert.equal(entries[1].partnerId,'internal-partner-uuid-1');
});
test('blank and disabled registry rows do not receive IDs during automatic initialization',()=>{
  const f=fixture();
  f.registry.rows.push(['','','','',''],['partner-test','Другой лист','нет','','Партнёр Б']);
  assert.equal(f.c.mtsPartnerEntries_(f.c.SpreadsheetApp.getActiveSpreadsheet()).length,1);
  assert.equal(f.registry.rows[2][3],'');
  assert.equal(f.registry.rows[3][3],'');
});
test('duplicate partner names are rejected before generating an ID',()=>{
  const f=fixture();
  f.registry.rows.push(['partner-test','Другой лист','да','','Партнёр А']);
  assert.throws(()=>f.c.mtsPartnerEntries_(f.c.SpreadsheetApp.getActiveSpreadsheet()),/Повтор названия/);
  assert.equal(f.registry.rows[2][3],'');
});

test('unfilled optional mapping and absent link column permit import without writing external data',()=>{
  const f=fixture();
  f.partner.rows[0]=['Предмет','Педагог','Почта'];
  f.partner.rows[1]=['Новая дисциплина','Петров','petrov@example.edu'];
  f.registry.rows[0].push('дисциплина','преподаватель','почта преподавателя','ссылка','почта менеджеров преподавателя');
  f.registry.rows[1].push('Предмет','Педагог','Почта','','');
  const before=JSON.stringify(f.partner.rows);
  const plan=f.c.mtsPartnerImportPlan_();
  assert.equal(plan.conflicts.length,0);
  assert.equal(plan.diagnostics.missingColumns,0);
  assert.equal(plan.diagnostics.deliverySources,0);
  assert.equal(plan.candidates.length,1);
  assert.equal(f.c.mtsPartnerImportApply_(plan).imported,1);
  assert.equal(JSON.stringify(f.partner.rows),before);
  assert.equal(f.c.mtsPartnerPushLinkForRow_(f.main,2),false);
});
test('draft registry row without name does not block valid partners',()=>{
  const f=fixture();
  f.registry.rows.push(['partner-test','','да','','']);
  const refs=f.c.mtsPartnerEntries_(f.c.SpreadsheetApp.getActiveSpreadsheet());
  assert.equal(refs.length,1);
  assert.equal(f.registry.rows[2][3],'');
});
test('exact URL matching still synchronizes populated fields when teacher column is missing',()=>{
  const f=fixture();
  f.partner.rows[0]=['дисциплина','ссылка'];
  f.partner.rows[1]=['Новое название','https://meet.example/42'];
  const r=f.c.mtsPartnerRun_({dryRun:false,scope:'all'});
  assert.equal(r.conflicts.length,0);
  assert.equal(f.main.rows[1][0],'Новое название');
  assert.equal(f.main.rows[1][1],'Иванов');
});
test('blank optional source values do not erase existing main values',()=>{
  const f=fixture();
  f.partner.rows[1][4]='https://meet.example/42';
  f.partner.rows[1][3]='';
  f.registry.rows[0].push('почта менеджеров преподавателя');
  f.registry.rows[1].push('почта менеджеров преподавателя');
  const r=f.c.mtsPartnerRun_({dryRun:false,scope:'all'});
  assert.equal(r.conflicts.length,0);
  assert.equal(f.main.rows[1][3],'manager@example.edu');
  assert.equal(r.warnings.some(x=>x.includes('поле «почта менеджеров преподавателя» пусто')),false);
});

test('partner-scoped synchronization ignores duplicate links in another partner and preserves global cursor',()=>{
 const f=fixture();
 f.main.rows.push(['Other','A','a@example.edu','','https://meet.example/other','Other']);
 f.main.rows.push(['Other','B','b@example.edu','','https://meet.example/other','Other']);
 f.c.PropertiesService.getScriptProperties().setProperty('MTS_SYNC_APPLY_CURSOR','999');
 const r=f.c.mtsPartnerRun_({scope:'all',partnerId:'partner-id-1',dryRun:false,from:0});
 assert.equal(r.conflicts.length,0);
 assert.equal(f.c.PropertiesService.getScriptProperties().getProperty('MTS_SYNC_APPLY_CURSOR'),'999');
});
