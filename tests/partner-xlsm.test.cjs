'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const vm=require('node:vm');
const fs=require('node:fs');
const path=require('node:path');

function el(name,attributes={},children=[],value=''){
  return {
    getName:()=>name,getText:()=>value,getNamespace:()=>({uri:'test'}),
    getAttribute:key=>Object.hasOwn(attributes,key)?{getValue:()=>attributes[key]}:null,
    getChildren:(child)=>child?children.filter(c=>c.getName()===child):children,
    getChild:(child)=>children.find(c=>c.getName()===child)||null
  };
}
function valueCell(ref,index){return el('c',{r:ref,t:'s'},[el('v',{},[],String(index))]);}
function xmlFixture({duplicate=false,noLink=false,merged=false}={}){
  const strs=['Наименование дисциплины/практики, etc','ППС','Контакт',
    'Постоянная ссылка для проведения занятий в МТС-Линк',
    'Обновлённая физика','Петрова Анна','(999) 111-22-33 first@partner.edu; second@partner.edu',
    'Встреча','Математика','Иванов Иван','contact@partner.edu'];
  const cell=(ref,string)=>valueCell(ref,strs.indexOf(string));
  const header=el('row',{r:'1'},[
    cell('A1',strs[0]),cell('B1',strs[1]),cell('C1',strs[2]),cell('D1',strs[3])]);
  const row2=el('row',{r:'2'},[
    cell('A2',strs[4]),cell('B2',strs[5]),cell('C2',strs[6]),cell('D2',strs[7])]);
  const rows=[header,row2];
  if(merged)rows.push(el('row',{r:'3'},[cell('A3',strs[8])]));
  if(duplicate)rows.push(el('row',{r:'3'},[
    cell('A3',strs[8]),cell('B3',strs[9]),cell('C3',strs[10]),cell('D3',strs[7])]));
  if(noLink)rows.push(el('row',{r:'4'},[
    cell('A4',strs[8]),cell('B4',strs[9]),cell('C4',strs[10])]));
  const sourceLink='https://my.mts-link.ru/j/185585765/26909087817';
  const workbook=el('workbook',{},[
    el('sheets',{},[el('sheet',{name:'Лист1',id:'rId1'})])]);
  const wbRels=el('Relationships',{},[
    el('Relationship',{Id:'rId1',Target:'worksheets/sheet1.xml'})]);
  const shared=el('sst',{},strs.map(s=>el('si',{},[el('r',{},[el('t',{},[],s)])])));
  const hyperlinkRefs=duplicate?['D2','D3']:['D2'];
  const sheet=el('worksheet',{},[
    el('sheetData',{},rows),
    ...(merged?[el('mergeCells',{},[
      el('mergeCell',{ref:'B2:B3'}),el('mergeCell',{ref:'C2:C3'})])]:[]),
    el('hyperlinks',{},hyperlinkRefs.map((ref)=>
      el('hyperlink',{ref,id:'rId2'})))
  ]);
  const sheetRels=el('Relationships',{},[
    el('Relationship',{Id:'rId2',Target:sourceLink,TargetMode:'External'})]);
  const docs={workbook,wbRels,shared,sheet,sheetRels};
  const names={workbook:'xl/workbook.xml',wbRels:'xl/_rels/workbook.xml.rels',
    shared:'xl/sharedStrings.xml',sheet:'xl/worksheets/sheet1.xml',
    sheetRels:'xl/worksheets/_rels/sheet1.xml.rels'};
  const archive=Object.keys(names).map(id=>({
    getName:()=>names[id],getDataAsString:()=>id,getBytes:()=>[1,2,3]
  }));
  return {docs,archive,sourceLink};
}
class Sheet{
  constructor(name,rows){this.name=name;this.rows=rows.map(r=>r.slice());}
  getName(){return this.name;}
  getLastRow(){return this.rows.length;}
  getLastColumn(){return this.rows[0].length;}
  getRange(row,col,n=1,width=1){const sh=this;return {
    getDisplayValues:()=>Array.from({length:n},(_,i)=>
      Array.from({length:width},(_,j)=>String(sh.rows[row+i-1]?.[col+j-1]||''))),
    getDisplayValue:()=>String(sh.rows[row-1]?.[col-1]||''),
    setValue:v=>{sh.rows[row-1][col-1]=v;}
  };}
}
function fixture(options={}){
  const parsed=xmlFixture(options),{sourceLink}=parsed;
  const h=['дисциплина','преподаватель','почта преподавателя',
    'почта менеджеров преподавателя','ссылка','Партнёр'];
  const originalEmail=options.email||'old@example.edu';
  const main=new Sheet('ППС и расписание',[h,
    ['Старая дисциплина','Старый преподаватель',originalEmail,'manager@polytech.edu',sourceLink,'Каталог']]);
  const registry=new Sheet('МТС Партнёры',[
    ['таблица','лист','ID партнёра','Партнёр'],
    ['https://drive.google.com/file/d/1_FGxWJ206k45PwEWJjV-mR322Xog8qKL/view?usp=sharing',
      'Лист1','partner-1','Каталог']]);
  const book={getSheetByName:n=>n==='ППС и расписание'?main:n==='МТС Партнёры'?registry:null};
  const props=new Map([['MTS_MASTER_SHEET','ППС и расписание']]);
  let opened=0,read=0;
  let excelWrite=0;
  const context=vm.createContext({
    DriveApp:{getFileById:id=>{opened++;assert.equal(id,'1_FGxWJ206k45PwEWJjV-mR322Xog8qKL');
      return {getName:()=> 'Таблица партнёра.xlsm',getSize:()=>5000,
        getBlob:()=>({getContentType:()=> 'application/vnd.ms-excel.sheet.macroEnabled.12',
          setContentType:type=>({getContentType:()=>type})})};}},
    Utilities:{unzip:blob=>{assert.equal(blob.getContentType(),'application/zip');
      read++;return parsed.archive;}},
    XmlService:{parse:id=>({getRootElement:()=>parsed.docs[id]}),getNamespace:()=>({uri:'rel'})},
    SpreadsheetApp:{getActiveSpreadsheet:()=>book,
      openById:()=>{throw Error('Excel must not be opened as Google Sheets');}},
    PropertiesService:{getScriptProperties:()=>({getProperty:key=>props.get(key)||'',
      setProperty:(key,value)=>props.set(key,value),deleteProperty:key=>props.delete(key)})},
    LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock(){}})}
  });
  for(const file of ['PartnerXlsm.js','PartnerSync.js'])
    vm.runInContext(fs.readFileSync(path.join(__dirname,'../src',file),'utf8'),context);
  context.mtsPartnerXlsmUpdateLink_=(fileId,sheetName,row,col,oldLink,newLink)=>{
    assert.equal(fileId,'1_FGxWJ206k45PwEWJjV-mR322Xog8qKL');
    assert.equal(sheetName,'Лист1');
    assert.equal(col,4);
    assert.equal(newLink,sourceLink);
    assert.equal(row,2);
    assert.equal(oldLink,sourceLink);
    excelWrite++;
    return {updated:false};
  };
  return {context,main,registry,sourceLink,reads:()=>read,opens:()=>opened,
    writes:()=>excelWrite};
}

test('xlsm reader resolves shared rich strings and external meeting hyperlink',()=>{
  const f=fixture();const rows=f.context.mtsPartnerXlsmRows_(
    '1_FGxWJ206k45PwEWJjV-mR322Xog8qKL','Лист1');
  assert.equal(rows.length,1);
  assert.equal(rows[0].title,'Обновлённая физика');
  assert.equal(rows[0].teacher,'Петрова Анна');
  assert.equal(rows[0].link,f.sourceLink);
  assert.equal(JSON.stringify(rows[0].emails),JSON.stringify(['first@partner.edu','second@partner.edu']));
});
test('Excel MIME is set to application/zip before Utilities.unzip',()=>{
  const f=fixture();
  const rows=f.context.mtsPartnerXlsmMatrixRows_(
    '1_FGxWJ206k45PwEWJjV-mR322Xog8qKL','Лист1');
  assert.equal(rows.length,2);
  assert.equal(f.reads(),1);
});
test('preview shows changes but never writes to Excel or main sheet',()=>{
  const f=fixture(),before=JSON.stringify(f.main.rows);
  const r=f.context.mtsPartnerRun_({dryRun:true,scope:'all'});
  assert.equal(r.conflicts.length,0);
  assert.equal(r.planned,1);
  assert.equal(JSON.stringify(f.main.rows),before);
  assert.ok(f.reads()>0);
});
test('apply corrects teacher, subject, chooses first email, retains other columns',()=>{
  const f=fixture();const r=f.context.mtsPartnerRun_({dryRun:false,scope:'all'});
  assert.equal(r.conflicts.length,0);
  assert.equal(f.main.rows[1][0],'Обновлённая физика');
  assert.equal(f.main.rows[1][1],'Петрова Анна');
  assert.equal(f.main.rows[1][2],'first@partner.edu');
  assert.equal(f.main.rows[1][3],'manager@polytech.edu');
  assert.equal(f.main.rows[1][4],f.sourceLink);
  assert.equal(f.opens()>0,true);
  const again=f.context.mtsPartnerRun_({dryRun:true,scope:'all'});
  assert.equal(again.planned,0);
});
test('existing second email in Contact is replaced by the first email',()=>{
  const f=fixture({email:'SECOND@partner.edu'});
  f.context.mtsPartnerRun_({dryRun:false,scope:'all'});
  assert.equal(f.main.rows[1][2],'first@partner.edu');
});
test('duplicate meeting links in .xlsm block all writes',()=>{
  const f=fixture({duplicate:true}),before=JSON.stringify(f.main.rows);
  const r=f.context.mtsPartnerRun_({dryRun:false,scope:'all'});
  assert.ok(r.conflicts.some(s=>s.includes('Одна ссылка')));
  assert.equal(JSON.stringify(f.main.rows),before);
});
test('no-link rows are checked separately; existing Excel link delivery is idempotent',()=>{
  const f=fixture({noLink:true});
  const check=f.context.mtsPartnerCheckUnlinked_();
  assert.equal(check.missing.length,1);
  const sync=f.context.mtsPartnerRun_({dryRun:false,scope:'all'});
  assert.equal(sync.conflicts.length,0);
  assert.equal(f.context.mtsPartnerPushLinkForRow_(f.main,2),true);
  assert.equal(f.writes(),1);
});

test('Excel column names can be configured in partner registry without custom parser',()=>{
  const f=fixture();
  f.registry.rows[0].push('дисциплина','преподаватель','почта преподавателя',
    'ссылка','почта менеджеров преподавателя');
  f.registry.rows[1].push('Наименование дисциплины/практики, etc','ППС','Контакт',
    'Постоянная ссылка для проведения занятий в МТС-Линк','Несуществующее поле');
  const ref=f.context.mtsPartnerEntries_({getSheetByName:()=>f.registry})[0];
  const src=f.context.mtsPartnerSource_(ref);
  assert.equal(src.rows[0].values[0],'Обновлённая физика');
  assert.equal(src.rows[0].values[1],'Петрова Анна');
  assert.equal(src.rows[0].values[2],'first@partner.edu');
  assert.equal(src.rows[0].contactEmails.length,2);
  assert.ok(src.warnings.some(x=>x.includes('Несуществующее поле')));
  const report=f.context.mtsPartnerRun_({dryRun:false,scope:'all'});
  assert.equal(report.conflicts.length,0);
  assert.ok(report.warnings.length>0);
  assert.equal(f.main.rows[1][0],'Обновлённая физика');
});

test('Excel xlsm merged teacher and contact are resolved into lower subject row',()=>{
  const f=fixture({merged:true});
  const rows=f.context.mtsPartnerXlsmRows_('1_FGxWJ206k45PwEWJjV-mR322Xog8qKL','Лист1');
  assert.equal(rows.length,2);
  assert.equal(rows[1].title,'Математика');
  assert.equal(rows[1].teacher,'Петрова Анна');
  assert.equal(rows[1].emails[0],'first@partner.edu');
  assert.equal(rows[1].link,'','meeting links must never be filled from merges');
  assert.equal(rows.mergedValuesExpanded,2);
});

test('Excel mapped source reads vertically merged teacher without editing original bytes',()=>{
  const f=fixture({merged:true});
  f.registry.rows[0].push('дисциплина','преподаватель','почта преподавателя','ссылка');
  f.registry.rows[1].push('Наименование дисциплины/практики, etc','ППС',
    'Контакт','Постоянная ссылка для проведения занятий в МТС-Линк');
  const ref=f.context.mtsPartnerEntries_({getSheetByName:()=>f.registry})[0];
  const source=f.context.mtsPartnerSource_(ref);
  assert.equal(source.rows[1].values[1],'Петрова Анна');
  assert.equal(source.rows[1].values[2],'first@partner.edu');
  assert.equal(source.mergedValuesExpanded,2);
  assert.equal(f.writes(),0);
});


test('Google Apps Script XmlService unprefixed attributes never receive an empty namespace',()=>{
  const f=fixture();
  const element={
    getAttribute(...args){
      if(args.length!==1)throw Error('Аргумент не может быть пустым: namespace');
      return args[0]==='Id'?{getValue:()=> 'rId1'}:null;
    }
  };
  assert.equal(f.context.mtsXlsmAttr_(element,'Id'),'rId1');
  const ns={uri:'http://schemas.openxmlformats.org/officeDocument/2006/relationships'};
  const qualified={
    getAttribute(...args){
      assert.equal(args.length,2,'qualified r:id requires namespace');
      assert.equal(args[1],ns);
      return {getValue:()=> 'rId2'};
    }
  };
  assert.equal(f.context.mtsXlsmAttr_(qualified,'id',ns),'rId2');
});

test('verified, uniquely matched empty XLSM link uses the backed-up Excel writer',()=>{
  const f=fixture({noLink:true});
  const url='https://my.mts-link.ru/j/catalog/888/session/999';
  f.main.rows.push(['Математика','Иванов Иван','contact@partner.edu',
    '',url,'Каталог']);
  f.context.mtsRoomsReadState_=()=>({
    eventId:'888',sessionId:'999',link:url
  });
  const writes=[];
  f.context.mtsPartnerXlsmUpdateLink_=(id,sheet,row,col,oldLink,newLink)=>{
    writes.push({id,sheet,row,col,oldLink,newLink});
    return {updated:true,backup:'https://drive.google.com/test-backup'};
  };
  const preview=f.context.mtsPartnerRun_({dryRun:true,scope:'all',deliverMissingLinks:true});
  assert.equal(preview.conflicts.length,0);
  assert.equal(writes.length,0,'preview must not write XLSM bytes');
  const result=f.context.mtsPartnerRun_({dryRun:false,scope:'all',deliverMissingLinks:true});
  assert.equal(result.conflicts.length,0,result.conflicts.join('; '));
  assert.equal(writes.length,1);
  assert.deepEqual(writes[0],{
    id:'1_FGxWJ206k45PwEWJjV-mR322Xog8qKL',
    sheet:'Лист1',row:4,col:4,oldLink:'',newLink:url
  });
});
