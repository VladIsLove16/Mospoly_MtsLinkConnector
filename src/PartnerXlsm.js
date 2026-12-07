/**
 * PartnerXlsm.js — read partner .xlsm/.xlsx directly from Google Drive.
 * Link-cell writes, when explicitly requested, live in PartnerXlsmWrite.js.
 * OOXML is a ZIP of XML files; VBA content is never executed.
 */
const MTS_XLSM=Object.freeze({maxBytes:8*1024*1024,maxUnpacked:32*1024*1024,maxRows:10000});

function mtsXlsmText_(element){
  if(!element)return '';
  let result=element.getName()==='t'?element.getText():'';
  for(const child of element.getChildren())result+=mtsXlsmText_(child);
  return result;
}
function mtsXlsmAttr_(element,name,ns){
  if(!element)return '';
  // GAS XmlService.getAttribute(name, namespace) rejects undefined/empty
  // namespace. Unprefixed OOXML attributes use the ONE-argument overload.
  const a=ns?element.getAttribute(name,ns):element.getAttribute(name);
  return a?a.getValue():'';
}
function mtsXlsmXml_(files,name){
  const blob=files.get(name);
  if(!blob)throw Error('В Excel не найден служебный XML: '+name);
  return XmlService.parse(blob.getDataAsString('UTF-8')).getRootElement();
}
function mtsXlsmRels_(files,name){
  if(!files.has(name))return new Map();
  const root=mtsXlsmXml_(files,name),ns=root.getNamespace(),result=new Map();
  for(const r of root.getChildren('Relationship',ns)){
    const id=mtsXlsmAttr_(r,'Id'),target=mtsXlsmAttr_(r,'Target');
    if(id&&target)result.set(id,{target,external:mtsXlsmAttr_(r,'TargetMode')==='External'});
  }
  return result;
}
function mtsXlsmSheetPath_(files,sheetName){
  const root=mtsXlsmXml_(files,'xl/workbook.xml'),ns=root.getNamespace();
  const sheets=root.getChild('sheets',ns);
  const item=sheets&&sheets.getChildren('sheet',ns).find(s=>
    mtsXlsmAttr_(s,'name')===sheetName);
  if(!item)throw Error('В Excel не найден лист «'+sheetName+'».');
  const relNs=XmlService.getNamespace('r','http://schemas.openxmlformats.org/officeDocument/2006/relationships');
  const id=mtsXlsmAttr_(item,'id',relNs);
  const rel=mtsXlsmRels_(files,'xl/_rels/workbook.xml.rels').get(id);
  if(!rel||rel.external)throw Error('Не найдена внутренняя ссылка на лист Excel «'+sheetName+'».');
  const target=rel.target.replace(/\\/g,'/');
  if(target.includes('..')||/^[a-z]+:/i.test(target))throw Error('Недопустимый путь листа Excel.');
  const path=target.startsWith('/')?target.slice(1):'xl/'+target.replace(/^\.\//,'');
  if(!/^xl\/worksheets\/[^/]+\.xml$/.test(path))throw Error('Некорректный путь листа Excel.');
  return path;
}
function mtsXlsmColumn_(ref){
  const chars=/^[A-Z]+/i.exec(ref||'');
  if(!chars)return -1;
  let n=0;
  for(const c of chars[0].toUpperCase())n=n*26+c.charCodeAt(0)-64;
  return n-1;
}
function mtsXlsmEmails_(value){
  const found=String(value||'').match(/[a-z0-9._%+-]+@[a-z0-9.-]+\.[a-z]{2,}/gi)||[];
  return [...new Set(found.map(e=>e.toLowerCase()))];
}
/** Fill only cells inside declared Excel vertical merge regions and only
 * for caller-approved source columns (NEVER the meeting URL column).
 * This changes the parsed in-memory matrix, never the Excel workbook.
 */
function mtsXlsmExpandMergedColumns_(rows,allowed){
  if(!rows||!rows.mergedRanges||!rows.mergedRanges.length)return 0;
  const byRow=new Map(rows.map(r=>[r.row,r]));
  let expanded=0;
  for(const m of rows.mergedRanges){
    if(m.firstRow<2||m.lastRow<=m.firstRow||!allowed.has(m.firstCol))continue;
    const anchor=byRow.get(m.firstRow);
    const value=anchor&&String(anchor.values[m.firstCol]||'').trim();
    if(!value)continue;
    for(let n=m.firstRow+1;n<=m.lastRow;n++){
      const target=byRow.get(n);
      if(target&&!String(target.values[m.firstCol]||'').trim()){
        target.values[m.firstCol]=value;expanded++;
      }
    }
  }
  return expanded;
}
/** Parse only the named worksheet, shared strings and hyperlinks, not macros. */
function mtsXlsmMatrix_(blobs,sheetName){
  const files=new Map(),size={unpacked:0};
  for(const blob of blobs){
    const name=blob.getName().replace(/\\/g,'/').replace(/^\//,'');
    if(files.has(name))throw Error('Повтор служебного файла внутри Excel: '+name);
    size.unpacked+=blob.getBytes().length;
    if(size.unpacked>MTS_XLSM.maxUnpacked)throw Error('Excel слишком большой после распаковки.');
    files.set(name,blob);
  }
  const shared=[];
  if(files.has('xl/sharedStrings.xml')){
    const strings=mtsXlsmXml_(files,'xl/sharedStrings.xml'),ns=strings.getNamespace();
    for(const si of strings.getChildren('si',ns))shared.push(mtsXlsmText_(si));
  }
  const path=mtsXlsmSheetPath_(files,sheetName);
  const root=mtsXlsmXml_(files,path),ns=root.getNamespace();
  const relationNs=XmlService.getNamespace('r','http://schemas.openxmlformats.org/officeDocument/2006/relationships');
  const relPath=path.replace(/^(.*\/)([^/]+)$/, '$1_rels/$2.rels');
  const rels=mtsXlsmRels_(files,relPath),hyperlinks=new Map();
  const container=root.getChild('hyperlinks',ns);
  if(container)for(const item of container.getChildren('hyperlink',ns)){
    const rel=rels.get(mtsXlsmAttr_(item,'id',relationNs));
    if(rel&&rel.external&&/^https:\/\//i.test(rel.target))
      hyperlinks.set(mtsXlsmAttr_(item,'ref'),rel.target);
  }
  const data=root.getChild('sheetData',ns);
  if(!data)throw Error('В листе Excel отсутствуют данные.');
  const rows=[];
  for(const item of data.getChildren('row',ns)){
    const number=Number(mtsXlsmAttr_(item,'r'));
    if(!Number.isInteger(number)||number<1||number>MTS_XLSM.maxRows)
      throw Error('Некорректный/слишком большой номер строки в Excel.');
    const values=[],linkMeta={};
    for(const cell of item.getChildren('c',ns)){
      const ref=mtsXlsmAttr_(cell,'r'),col=mtsXlsmColumn_(ref);
      if(col<0||col>250)continue;
      const kind=mtsXlsmAttr_(cell,'t');
      const raw=cell.getChild('v',ns),inline=cell.getChild('is',ns);
      const text=kind==='s'?(shared[Number(raw&&raw.getText())]||''):
        inline?mtsXlsmText_(inline):raw?raw.getText():'';
      const target=hyperlinks.get(ref);
      if(target)linkMeta[col]={text,target,formula:!!cell.getChild('f',ns)};
      values[col]=target||text;
    }
    rows.push({row:number,values,linkMeta});
  }
  const merged=root.getChild('mergeCells',ns);
  const ranges=merged?merged.getChildren('mergeCell',ns):[];
  if(ranges.length>5000)throw Error('Слишком много объединённых диапазонов Excel.');
  rows.mergedRanges=ranges.map(item=>{
    const ref=mtsXlsmAttr_(item,'ref');
    const m=/^([A-Z]+)([0-9]+):([A-Z]+)([0-9]+)$/i.exec(ref);
    if(!m)throw Error('Некорректный объединённый диапазон Excel: '+ref);
    const firstCol=mtsXlsmColumn_(m[1]),lastCol=mtsXlsmColumn_(m[3]);
    const firstRow=Number(m[2]),lastRow=Number(m[4]);
    if(firstCol<0||lastCol<firstCol||firstRow<1||lastRow<firstRow||
      lastRow>MTS_XLSM.maxRows)throw Error('Недопустимый объединённый диапазон Excel: '+ref);
    return {firstCol,lastCol,firstRow,lastRow};
  });
  return rows;
}
function mtsXlsmField_(header,pattern,name,optional=false){
  const found=[];
  header.forEach((x,i)=>{if(pattern.test(mtsPartnerNorm_(x)))found.push(i);});
  if(optional&&!found.length)return -1;
  if(found.length!==1)throw Error('В Excel нужен один столбец «'+name+'»: найдено '+found.length+'.');
  return found[0];
}
/** Return canonical partner records for the existing synchronization planner. */
function mtsPartnerXlsmMatrixRows_(fileId,sheetName){
  const file=DriveApp.getFileById(fileId);
  if(!/\.xls(?:m|x)$/i.test(file.getName()))throw Error('Файл партнёра должен быть .xlsm или .xlsx.');
  if(file.getSize()>MTS_XLSM.maxBytes)throw Error('Файл партнёра больше 8 МБ.');
  // XLSX/XLSM bytes are ZIP archives, but Drive preserves their Excel MIME type.
  // Utilities.unzip expects application/zip; changing this Blob does not edit the file.
  return mtsXlsmMatrix_(Utilities.unzip(file.getBlob().setContentType('application/zip')),sheetName);
}
function mtsPartnerXlsmRows_(fileId,sheetName){
  const rows=mtsPartnerXlsmMatrixRows_(fileId,sheetName);
  const first=rows.find(r=>r.row===1);
  if(!first)throw Error('В Excel нет строки 1 с заголовками.');
  const h=first.values;
  const subject=mtsXlsmField_(h,/^наименование дисциплины\/практики/,'Наименование дисциплины/практики',true);
  const teacher=mtsXlsmField_(h,/^ппс$/,'ППС',true);
  const contact=mtsXlsmField_(h,/^контакт$/,'Контакт',true);
  const link=mtsXlsmField_(h,/^постоянная ссылка.*мтс.?линк$/,'Постоянная ссылка ... МТС-Линк',true);
  const expanded=mtsXlsmExpandMergedColumns_(rows,new Set([subject,teacher,contact].filter(i=>i>=0)));
  const result=rows.filter(r=>r.row>1).map(r=>({row:r.row,
    title:String(r.values[subject]||'').trim(),
    teacher:String(r.values[teacher]||'').trim(),
    emails:mtsXlsmEmails_(r.values[contact]),
    link:String(r.values[link]||'').trim(),
    linkMismatch:mtsXlsmMismatch_(r.linkMeta?.[link])
  })).filter(r=>r.title||r.teacher||r.link);
  result.mergedValuesExpanded=expanded;
  result.columnMap={};
  for(const [key,i] of Object.entries({'дисциплина':subject,'преподаватель':teacher,'почта преподавателя':contact,'ссылка':link}))
    if(i>=0)result.columnMap[key]=i+1;
  return result;
}

/** A human-readable label is allowed, but a visible complete MTS session
 * URL must agree with the actual hyperlink. Ignore prose following URL. */
function mtsXlsmVisibleMeeting_(text){
  const m=/^\s*(https:\/\/(?:my\.mts-link\.ru|events\.webinar\.ru)\/(?:j\/)?[^/\s?#]+\/\d+\/session\/\d+)(?=[/?#\s]|$)/i.exec(String(text||''));
  return m?m[1]:'';
}
function mtsXlsmMismatch_(meta){
  if(!meta)return null;
  const visible=mtsXlsmVisibleMeeting_(meta.text);
  if(!visible)return null;
  const target=mtsXlsmVisibleMeeting_(meta.target);
  return !target||visible.toLowerCase()!==target.toLowerCase()?{visible,target:meta.target,formula:meta.formula}:null;
}
