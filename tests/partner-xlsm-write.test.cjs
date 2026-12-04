'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const vm=require('node:vm');
const fs=require('node:fs');
const path=require('node:path');

class El{
  constructor(name,attrs={},kids=[],value=''){
    this.name=name;this.attrs={...attrs};this.kids=kids;this.value=value;
  }
  getName(){return this.name;}
  getText(){return this.value;}
  setText(s){this.value=s;this.kids=[];return this;}
  getNamespace(){return 'ns';}
  getAttribute(k){return Object.hasOwn(this.attrs,k)?{getValue:()=>this.attrs[k]}:null;}
  setAttribute(k,v){this.attrs[k]=v;return this;}
  getChildren(name){return name?this.kids.filter(x=>x.name===name):this.kids;}
  getChild(name){return this.kids.find(x=>x.name===name)||null;}
  getContent(){return this.kids;}
  removeContent(){this.kids=[];return this;}
  addContent(a,b){if(b===undefined)this.kids.push(a);else this.kids.splice(a,0,b);return this;}
  toJSON(){return {name:this.name,attrs:this.attrs,kids:this.kids,value:this.value};}
}
function fromJson(o){return new El(o.name,o.attrs,o.kids.map(fromJson),o.value);}
const E=(name,attrs={},kids=[],value='')=>new El(name,attrs,kids,value);
const oldUrl='https://my.mts-link.ru/j/111/222';
const newUrl='https://my.mts-link.ru/j/333/444';
const hyperType='http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink';
const vCell=(ref,n)=>E('c',{r:ref,t:'s'},[E('v',{},[],String(n))]);
const blob=(name,data)=>({getName:()=>name,getBytes:()=>Array.from(Buffer.from(data)),
  getDataAsString:()=>data});

function fixture(options={}){
  const strings=['Дисциплина','ППС','Контакт','Ссылка','Физика','Иванов',
    'name@partner.ru','Старая ссылка'];
  const docs={
    'xl/workbook.xml':E('workbook',{},[E('sheets',{},[E('sheet',{name:'Лист1',id:'rId1'})])]),
    'xl/_rels/workbook.xml.rels':E('Relationships',{},[
      E('Relationship',{Id:'rId1',Target:'worksheets/sheet1.xml'})]),
    'xl/sharedStrings.xml':E('sst',{},strings.map(x=>E('si',{},[E('t',{},[],x)]))),
    'xl/worksheets/sheet1.xml':E('worksheet',{},[
      E('sheetData',{},[
        E('row',{r:'1'},[vCell('A1',0),vCell('B1',1),vCell('C1',2),vCell('D1',3)]),
        E('row',{r:'2'},[vCell('A2',4),vCell('B2',5),vCell('C2',6),vCell('D2',7)]),
        E('row',{r:'3'},[vCell('A3',4),vCell('B3',5),vCell('C3',6),...(options.sharedRelation?[vCell('D3',7)]:[])])
      ]),
      E('hyperlinks',{},[
        E('hyperlink',{ref:'D2',id:'rId2'}),
        ...(options.sharedRelation?[E('hyperlink',{ref:'D3',id:'rId2'})]:[])
      ])
    ]),
    'xl/worksheets/_rels/sheet1.xml.rels':E('Relationships',{},[
      E('Relationship',{Id:'rId2',Target:oldUrl,TargetMode:'External',Type:hyperType})])
  };
  const original=Object.entries(docs).map(([name,data])=>blob(name,JSON.stringify(data)));
  original.push(blob('xl/vbaProject.bin','macro-is-untouched'));
  if(options.signed)original.push(blob('_xmlsignatures/sig1.xml','signature'));
  const state={files:original,uploaded:0,backups:[],lastUpdated:111};
  const localZipItems=new Map();let serial=0;
  const bytesToString=bytes=>Buffer.from(bytes).toString('utf8');
  const makeZip=items=>({items,getBytes:()=>{
      const id='zipped-'+(++serial);localZipItems.set(id,items);return Array.from(Buffer.from(id));
    },setContentType(){return this;}});
  const file=()=>({
    getName:()=> 'partner.xlsm',getMimeType:()=> 'application/vnd.ms-excel.sheet.macroEnabled.12',
    getSize:()=>512,getLastUpdated:()=>new Date(state.lastUpdated),
    getBlob:()=>makeZip(state.files),
    makeCopy:name=>{state.backups.push({name,files:state.files});return {getUrl:()=> 'https://backup.example/1'};}
  });
  const context=vm.createContext({
    DriveApp:{getFileById:()=>file()},
    Utilities:{
      unzip:zip=>zip.items,
      zip:items=>makeZip(items),
      newBlob:(value,_type,name)=>blob(name,value),
      formatDate:()=> '20261028-180000'
    },
    XmlService:{parse:s=>{const root=fromJson(JSON.parse(s));return {getRootElement:()=>root};},
      getNamespace:()=> 'ns',createElement:name=>E(name),
      createDocument:root=>({getRootElement:()=>root}),
      getRawFormat:()=>({format:doc=>JSON.stringify(doc.getRootElement())})
    },
    Session:{getScriptTimeZone:()=> 'Europe/Moscow'},
    ScriptApp:{getOAuthToken:()=> 'fake-token'},
    UrlFetchApp:{fetch:(url,options)=>{
      assert.match(url,/\/upload\/drive\/v3\/files\//);
      assert.equal(options.method,'patch');
      assert.equal(options.contentType,'application/vnd.ms-excel.sheet.macroEnabled.12');
      const id=bytesToString(options.payload);
      assert.ok(localZipItems.has(id));
      state.files=localZipItems.get(id);state.uploaded++;state.lastUpdated++;
      return {getResponseCode:()=>200};
    }}
  });
  for(const name of ['PartnerXlsm.js','PartnerXlsmWrite.js'])
    vm.runInContext(fs.readFileSync(path.join(__dirname,'../src',name),'utf8'),context);
  // PartnerSync isn't needed for the parser, but the writer validates URLs.
  context.mtsPartnerLink_=x=>x?new URL(x).hostname+new URL(x).pathname:'';
  return {context,state};
}

test('Excel link update preserves VBA and makes a restorable copy',()=>{
  const f=fixture();
  const done=f.context.mtsPartnerXlsmUpdateLink_('excel-id','Лист1',2,4,oldUrl,newUrl);
  assert.equal(done.updated,true);
  assert.equal(done.backup,'https://backup.example/1');
  assert.equal(f.state.uploaded,1);
  assert.equal(f.state.backups.length,1);
  assert.equal(f.state.files.find(x=>x.getName()==='xl/vbaProject.bin').getDataAsString(),
    'macro-is-untouched');
  assert.equal(f.context.mtsPartnerXlsmMatrixRows_('excel-id','Лист1')[1].values[3],newUrl);
  assert.equal(f.state.backups[0].files.find(x=>x.getName()==='xl/vbaProject.bin')
    .getDataAsString(),'macro-is-untouched');
});

test('link can be written to an empty Excel cell without affecting other rows',()=>{
  const f=fixture();
  const done=f.context.mtsPartnerXlsmUpdateLink_('excel-id','Лист1',3,4,'',newUrl);
  assert.equal(done.updated,true);
  const rows=f.context.mtsPartnerXlsmMatrixRows_('excel-id','Лист1');
  assert.equal(rows[1].values[3],oldUrl);
  assert.equal(rows[2].values[3],newUrl);
});

test('a shared hyperlink relationship is rejected before overwriting Drive',()=>{
  const f=fixture({sharedRelation:true});
  assert.throws(()=>f.context.mtsPartnerXlsmUpdateLink_('excel-id','Лист1',2,4,oldUrl,newUrl),
    /несколькими ячейками/);
  assert.equal(f.state.uploaded,0);
  assert.equal(f.state.backups.length,0);
});

test('signed Excel is never repacked or written',()=>{
  const f=fixture({signed:true});
  assert.throws(()=>f.context.mtsPartnerXlsmUpdateLink_('excel-id','Лист1',2,4,oldUrl,newUrl),
    /подписан электронной подписью/);
  assert.equal(f.state.uploaded,0);
});

test('relationship-only repair preserves visible text and every other ZIP part',()=>{
 const f=fixture(),ctx=f.context||f.ctx;
 const original=f.state.files;
 const part=original.find(x=>x.getName()==='xl/sharedStrings.xml');
 const strings=JSON.parse(part.getDataAsString());
 strings.kids[7].kids[0].value='https://my.mts-link.ru/j/333/444/session/555 очно, аудитория';
 const old='https://my.mts-link.ru/j/111/222/session/111',next='https://my.mts-link.ru/j/333/444/session/555';
 const rel=original.find(x=>x.getName()==='xl/worksheets/_rels/sheet1.xml.rels');
 const rels=JSON.parse(rel.getDataAsString());rels.kids[0].attrs.Target=old;
 f.state.files=original.map(x=>x===part?blob(x.getName(),JSON.stringify(strings)):x===rel?blob(x.getName(),JSON.stringify(rels)):x);
 const before=f.state.files;
 const result=ctx.mtsXlsmRewriteLink_(before,'Лист1',2,4,old,next,true);
 assert.ok(result);
 const after=result.items;
 for(const x of before)if(x.getName()!=='xl/worksheets/_rels/sheet1.xml.rels')
   assert.equal(after.find(y=>y.getName()===x.getName()).getDataAsString(),x.getDataAsString());
 const row=ctx.mtsXlsmMatrix_(after,'Лист1').find(x=>x.row===2);
 assert.equal(row.linkMeta[3].target,next);
 assert.match(row.linkMeta[3].text,/очно/);
 assert.equal(ctx.mtsXlsmMismatch_(row.linkMeta[3]),null);
});

test('shared hyperlink repair splits only selected relationship without changing other target',()=>{
 const f=fixture({sharedRelation:true}),ctx=f.context;
 const part=f.state.files.find(x=>x.getName()==='xl/sharedStrings.xml');
 const strings=JSON.parse(part.getDataAsString());
 const next='https://my.mts-link.ru/j/333/444/session/555',old='https://my.mts-link.ru/j/111/222/session/111';
 strings.kids[7].kids[0].value=next+' очно';
 const rel=f.state.files.find(x=>x.getName()==='xl/worksheets/_rels/sheet1.xml.rels');
 const rels=JSON.parse(rel.getDataAsString());rels.kids[0].attrs.Target=old;
 f.state.files=f.state.files.map(x=>x===part?blob(x.getName(),JSON.stringify(strings)):x===rel?blob(x.getName(),JSON.stringify(rels)):x);
 const result=ctx.mtsXlsmRewriteLink_(f.state.files,'Лист1',2,4,old,next,true);
 const rows=ctx.mtsXlsmMatrix_(result.items,'Лист1');
 assert.equal(rows.find(x=>x.row===2).linkMeta[3].target,next);
 assert.equal(rows.find(x=>x.row===3).values[3],old);
});
