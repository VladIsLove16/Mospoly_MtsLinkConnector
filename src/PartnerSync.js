/**
 * PartnerSync.js — partner data -> master, meeting links -> partner (Sheets/Excel).
 *
 * Master sheet: Script Property MTS_MASTER_SHEET.
 * Registry "МТС Партнёры": partner ID and name live ONLY in our workbook.
 * Stable matching: verified permanent meeting link; before a link exists,
 * unique (partner, teacher, subject) is a provisional match.
 * Safe by default: preview, protected link conflicts, idempotent batch cursor.
 * No meeting creation, foreign technical IDs, or removal of partner content.
 */
const MTS_PARTNERS=Object.freeze({
  registry:'МТС Партнёры',partnerId:'ID партнёра',partnerName:'Партнёр',
  fields:['дисциплина','преподаватель','почта преподавателя','почта менеджеров преподавателя'],
  optional:['менеджеры','менеджер'],
  batch:120,maxMs:210000
});
function mtsPartnerNorm_(v){return String(v==null?'':v).replace(/\u00a0/g,' ').replace(/ё/gi,'е').replace(/\s+/g,' ').trim().toLowerCase();}
/** Meeting URLs are unique within a partner sheet, not globally across partners. */
function mtsPartnerScopedLink_(partnerName,link){return mtsPartnerNorm_(partnerName)+'|'+link;}
/** Compare the whole HTTPS meeting link without optional query/fragment/trailing slash. */
function mtsPartnerLink_(value){
  const raw=String(value||'').trim();
  if(!raw)return '';
  const m=/^https:\/\/([^\/?#]+)(\/[^?#]*)?(?:[?#].*)?$/i.exec(raw);
  if(!m)throw Error('Некорректная HTTPS-ссылка на постоянную встречу: '+raw);
  return m[1].toLowerCase()+(m[2]||'/').replace(/\/+$/,'').toLowerCase();
}
/** Identifier is optional: only official MTS hosts and complete session URLs qualify.
 * Never infer a meeting from teacher, subject or a bare event ID.
 */
function mtsPartnerMtsSession_(value){
  let canonical='';
  try{canonical=mtsPartnerLink_(value);}catch(_){return '';}
  const host=canonical.split('/')[0];
  if(!/(?:^|\.)(?:mts-link\.ru|webinar\.ru)$/.test(host))return '';
  const match=/\/(?:j\/)?[^/]+\/\d+\/session\/(\d+)$/.exec(canonical);
  return match?match[1]:'';
}
/** Provisional no-link delivery is allowed only for a verified master meeting.
 * A plain HTTPS string is not sufficient proof that the URL is ours to send.
 */
function mtsPartnerVerifiedMasterLink_(m,sh,h){
  const col=h['ссылка'];if(!m||!col||!m.link)return false;
  if(typeof mtsRoomsReadState_!=='function')return false;
  let state;
  try{state=mtsRoomsReadState_(sh.getRange(m.row,col));}
  catch(_){return false;}
  if(!state||!state.eventId||!state.sessionId||!state.link)return false;
  const record=mtsPartnerGet_(m,h,'ссылка');
  const first=mtsPartnerMtsSession_(record),second=mtsPartnerMtsSession_(state.link);
  if(first&&String(state.sessionId)!==first)return false;
  if(second&&String(state.sessionId)!==second)return false;
  try{
    if(mtsPartnerLink_(record)===mtsPartnerLink_(state.link))return true;
  }catch(_){return false;}
  return !!first&&first===second;
}
function mtsPartnerHeader_(sh){
  const h={};
  sh.getRange(1,1,1,Math.max(sh.getLastColumn(),1)).getDisplayValues()[0].forEach((v,i)=>{
    const k=mtsPartnerNorm_(v);
    if(k){if(h[k])throw Error('Повтор заголовка '+v+' в '+sh.getName());h[k]=i+1;}
  });return h;
}
function mtsPartnerGet_(r,h,k){const c=h[mtsPartnerNorm_(k)];return c?String(r.values[c-1]||'').trim():'';}
/** Shared journal mirror. Never put foreign backup content or access tokens here. */
function mtsPartnerJournal_(operation,status,partner,row,detail){
  if(typeof mtsAuditWrite_!=='function')return false;
  try{
    return mtsAuditWrite_(new Date(),'','партнёры',status,
      (row>=2?'Строка '+row+'; ':'')+
      (partner?'партнёр '+partner+'; ':'')+String(detail||'').slice(0,360),
      operation,'','',partner||'партнёры');
  }catch(e){
    Logger.log('Не удалось записать событие партнёра в общий журнал: '+String(e.message||e));
    return false;
  }
}
function mtsPartnerKey_(r,h){
  const name=mtsPartnerNorm_(mtsPartnerGet_(r,h,'преподаватель'));
  const subject=mtsPartnerNorm_(mtsPartnerGet_(r,h,'дисциплина'));
  return name&&subject?name+'|'+subject:'';
}
function mtsPartnerEmails_(value){
  return [...new Set((String(value||'').match(/[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}/gi)||[])
    .map(x=>x.toLowerCase()))];
}
/** Before a link exists only the partner, teacher, subject and FIRST teacher
 * email identify an interchangeable group. Do not use master row positions.
 */
/** Short stable fingerprint for an expected-data exception. A changed
 * teacher, subject, email or meeting invalidates a prior permanent decision. */
function mtsPartnerIssueIdentity_(r,h){
  const data=JSON.stringify(['преподаватель','дисциплина','почта преподавателя','ссылка'].map(k=>mtsPartnerNorm_(mtsPartnerGet_(r,h,k))));
  if(typeof Utilities==='undefined'||typeof Utilities.computeDigest!=='function')return '';
  const digest=Utilities.computeDigest(Utilities.DigestAlgorithm.MD5,data,Utilities.Charset.UTF_8);
  return ' [код строки: '+digest.map(b=>((b+256)%256).toString(16).padStart(2,'0')).join('')+']';
}
function mtsPartnerSignature_(r,h){
  const key=mtsPartnerKey_(r,h);
  if(!key)return '';
  const emails=r.contactEmails||mtsPartnerEmails_(mtsPartnerGet_(r,h,'почта преподавателя'));
  return key+'|'+(emails[0]||'');
}
/** Resolve values inherited ONLY from an actual vertically merged range.
 * Never guess values for ordinary blank cells, never propagate a meeting link.
 * Operates on an in-memory copy: partner spreadsheets are not modified.
 */
function mtsPartnerExpandMergedValues_(sh,rows,h){
  if(!rows.length)return 0;
  const columns=new Set(['дисциплина','преподаватель','почта преподавателя',
    'почта менеджеров преподавателя','менеджер','менеджеры']
    .map(k=>h[mtsPartnerNorm_(k)]).filter(Boolean));
  if(!columns.size)return 0;
  const range=sh.getRange(2,1,rows.length,sh.getLastColumn());
  if(typeof range.getMergedRanges!=='function')return 0;
  let filled=0;
  for(const merged of range.getMergedRanges()){
    const first=merged.getRow(),last=merged.getLastRow(),column=merged.getColumn();
    if(first<2||last<=first||!columns.has(column))continue;
    const anchor=rows[first-2];
    const value=anchor&&String(anchor.values[column-1]||'').trim();
    if(!value)continue;
    for(let row=first+1;row<=last&&row<rows.length+2;row++){
      const target=rows[row-2];
      if(target&&!String(target.values[column-1]||'').trim()){
        target.values[column-1]=value;filled++;
      }
    }
  }
  return filled;
}
/** Read the real URL of a Google Sheets hyperlink with a text label.
 * Never rewrite the source value or silently prefer a rich-text target over
 * an already explicit HTTPS cell value.
 */
function mtsPartnerCellUrl_(cell){
  const visible=String(cell.getDisplayValue()||'').trim();
  if(/^https?:\/\//i.test(visible))return visible;
  if(typeof cell.getRichTextValue==='function'){
    const rich=cell.getRichTextValue();
    const target=rich&&typeof rich.getLinkUrl==='function'?rich.getLinkUrl():'';
    if(target&&/^https:\/\//i.test(target))return target;
  }
  return visible;
}
function mtsPartnerRows_(sh,h,opts){
  if(sh.getLastRow()<2)return [];
  const rows=sh.getRange(2,1,sh.getLastRow()-1,sh.getLastColumn()).getDisplayValues()
    .map((values,i)=>({sh,row:i+2,values,key:'',link:''}));
  // A partner may show a human-readable label instead of the real meeting
  // hyperlink. Use the rich-text target when the visible text is not a URL.
  const urlCol=h['ссылка'];
  if(urlCol){
    const col=sh.getRange(2,urlCol,rows.length,1);
    if(typeof col.getRichTextValues==='function'){
      const links=col.getRichTextValues();
      for(let i=0;i<rows.length;i++){
        const visible=String(rows[i].values[urlCol-1]||'').trim();
        if(/^https?:\/\//i.test(visible))continue;
        const rich=links[i]&&links[i][0],target=rich&&
          typeof rich.getLinkUrl==='function'?rich.getLinkUrl():'';
        if(target&&/^https:\/\//i.test(target))rows[i].values[urlCol-1]=target;
      }
    }
  }
  if(opts&&opts.expandMerged){
    const filled=mtsPartnerExpandMergedValues_(sh,rows,h);
    // Do not use this only as a warning: it is a useful import diagnostic.
    rows.mergedValuesExpanded=filled;
  }
  for(const r of rows)r.key=mtsPartnerKey_(r,h);
  return rows;
}
function mtsPartnerAddColumn_(sh,h,name){
  const key=mtsPartnerNorm_(name);
  if(h[key])return h[key];
  const col=sh.getLastColumn()+1;
  if(col>sh.getMaxColumns())sh.insertColumnAfter(sh.getMaxColumns());
  sh.getRange(1,col).setValue(name);h[key]=col;return col;
}
/** Assign missing internal IDs, never replace an existing identity. The
 * document lock is independent of the operation's script lock, so a sync
 * that already holds the script lock may safely initialize registry metadata.
 * Only our registry is written; external and master data remain untouched. */
function mtsPartnerEnsureIds_(sh,options){
  options=options||{};
  const lock=LockService.getDocumentLock();
  if(!lock||!lock.tryLock(10000))throw Error('Реестр партнёров занят; повторите операцию.');
  try{
    const h=mtsPartnerHeader_(sh),idCol=h[mtsPartnerNorm_(MTS_PARTNERS.partnerId)];
    if(!idCol||!h[mtsPartnerNorm_(MTS_PARTNERS.partnerName)])return {assigned:0,missingNames:0};
    const rows=mtsPartnerRows_(sh,h),ids=new Set(),names=new Set();
    for(const r of rows){
      const id=mtsPartnerGet_(r,h,MTS_PARTNERS.partnerId),name=mtsPartnerNorm_(mtsPartnerGet_(r,h,MTS_PARTNERS.partnerName));
      if(id&&ids.has(id))throw Error('Повтор ID партнёра: '+id);
      if(name&&names.has(name))throw Error('Повтор названия партнёра: '+name);
      if(id)ids.add(id);if(name)names.add(name);
    }
    let assigned=0,missingNames=0;
    for(const r of rows){
      const url=mtsPartnerGet_(r,h,'таблица'),sheet=mtsPartnerGet_(r,h,'лист');
      const name=mtsPartnerGet_(r,h,MTS_PARTNERS.partnerName);
      if(!url&&!sheet&&!name)continue;
      if(!name)missingNames++;
      if(mtsPartnerGet_(r,h,MTS_PARTNERS.partnerId))continue;
      if(!options.allowIncomplete&&!name)continue;
      if(!options.allowIncomplete&&['нет','false','0','отключен'].includes(mtsPartnerNorm_(mtsPartnerGet_(r,h,'активен')||'да')))continue;
      let id='';
      for(let i=0;i<5;i++){id=Utilities.getUuid();if(id&&!ids.has(id))break;}
      if(!id||ids.has(id))throw Error('Не удалось получить уникальный ID партнёра.');
      const cell=sh.getRange(r.row,idCol);
      if(cell.getDisplayValue().trim())continue;
      cell.setNumberFormat('@');cell.setValue(id);ids.add(id);assigned++;
    }
    if(assigned&&typeof SpreadsheetApp.flush==='function')SpreadsheetApp.flush();
    return {assigned,missingNames};
  }finally{lock.releaseLock();}
}

function mtsPartnerEntries_(book) {
  const sh=book.getSheetByName(MTS_PARTNERS.registry);
  if(!sh)throw Error('Нет листа «МТС Партнёры»: нужны таблица, лист, активен.');
  const h=mtsPartnerHeader_(sh);
  if(!h['таблица']||!h['лист']||!h[mtsPartnerNorm_(MTS_PARTNERS.partnerId)]||
     !h[mtsPartnerNorm_(MTS_PARTNERS.partnerName)])
    throw Error('На листе «МТС Партнёры» нужны «таблица», «лист», «ID партнёра», «Партнёр». '+
      'Сначала выполните «Настроить список партнёров».');
  const idKey=mtsPartnerNorm_(MTS_PARTNERS.partnerId);
  // Lazy repair also covers pasted/imported rows that did not emit onEdit.
  if(mtsPartnerRows_(sh,h).some(r=>!mtsPartnerGet_(r,h,idKey)&&
    mtsPartnerGet_(r,h,MTS_PARTNERS.partnerName)&&
    !['нет','false','0','отключен'].includes(mtsPartnerNorm_(mtsPartnerGet_(r,h,'активен')||'да'))))
    mtsPartnerEnsureIds_(sh);
  const entries=[],usedIds=new Set(),usedNames=new Set();
  const reserved=new Set(['таблица','лист','активен',
    mtsPartnerNorm_(MTS_PARTNERS.partnerId),mtsPartnerNorm_(MTS_PARTNERS.partnerName)]);
  for(const r of mtsPartnerRows_(sh,h)){
    const url=mtsPartnerGet_(r,h,'таблица');
    const sheetName=mtsPartnerGet_(r,h,'лист');
    const partnerName=mtsPartnerGet_(r,h,MTS_PARTNERS.partnerName);
    const partnerId=mtsPartnerGet_(r,h,MTS_PARTNERS.partnerId);
    const active=mtsPartnerNorm_(mtsPartnerGet_(r,h,'активен')||'да');
    if(!url&&!sheetName&&!partnerName&&!partnerId)continue;
    if(['нет','false','0','отключен'].includes(active))continue;
    if(!partnerName)continue; // Draft row: no partner identity, no operation.
    if(!partnerId)throw Error('Строка '+r.row+' «МТС Партнёры»: автоматическая выдача ID не завершена. Повторите операцию; вручную ID не вводите.');
    const normalized=mtsPartnerNorm_(partnerName);
    if(usedIds.has(partnerId)||usedNames.has(normalized))
      throw Error('Повтор ID или названия партнёра в «МТС Партнёры»: '+partnerName);
    usedIds.add(partnerId);usedNames.add(normalized);
    const idMatch=/\/(?:spreadsheets|file)\/d\/([a-zA-Z0-9_-]+)/.exec(url);
    const sourceType=/\/file\/d\//.test(url)?'xlsm':'sheet';
    const mapping={};
    for(const key of Object.keys(h)){
      if(reserved.has(key))continue;
      const sourceColumn=mtsPartnerGet_(r,h,key);
      if(sourceColumn)mapping[key]=sourceColumn;
    }
    const sourceReady=!!(url&&sheetName);
    entries.push({tableId:sourceReady?(idMatch?idMatch[1]:url):'',sheetName,partnerId,partnerName,registryRow:r.row,
      sourceType:sourceReady?sourceType:'none',mapping,
      ...(url&&!sheetName?{sourceNote:'Внешняя таблица указана без названия листа; внешние операции пропущены.'}:{})});
  }
  return entries;
}
/** Partner registry maps *our* field names to foreign header names. Missing
 * configured columns are warnings, never fatal; unmapped columns are ignored.
 */
function mtsPartnerMappedSource_(ref,headers,records,sh,readOnly){
  const sourceH={},warnings=[];
  headers.forEach((value,i)=>{
    const key=mtsPartnerNorm_(value);
    if(!key)return;
    if(sourceH[key])warnings.push('Повтор заголовка «'+value+'» у '+ref.partnerName);
    else sourceH[key]=i+1;
  });
  const keys=[...new Set([...MTS_PARTNERS.fields,'ссылка',
    ...Object.keys(ref.mapping||{})])];
  const resolved=[];
  for(const key of keys){
    const label=(ref.mapping&&ref.mapping[key])||key;
    const col=sourceH[mtsPartnerNorm_(label)]||0;
    if(!col&&ref.mapping&&ref.mapping[key])warnings.push(ref.partnerName+
      ': столбец «'+label+'» для «'+key+'» не найден — поле пропущено.');
    resolved.push(col);
  }
  const h={},columnMap={};keys.forEach((key,i)=>{
    if(resolved[i]){
      h[mtsPartnerNorm_(key)]=i+1;
      columnMap[mtsPartnerNorm_(key)]=resolved[i];
    }
  });
  const mergeFields=new Set(['дисциплина','преподаватель','почта преподавателя',
    'почта менеджеров преподавателя','менеджер','менеджеры']);
  const mergeCols=new Set(keys.map((key,i)=>
    mergeFields.has(mtsPartnerNorm_(key))?resolved[i]-1:-1).filter(c=>c>=0));
  const expanded=readOnly&&typeof mtsXlsmExpandMergedColumns_==='function'
    ?mtsXlsmExpandMergedColumns_(records,mergeCols):0;
  const rows=records.map(source=>{
    const values=resolved.map(col=>col?String(source.values[col-1]||'').trim():'');
    const item={sh,row:source.row,values,key:'',link:'',
      linkMismatch:readOnly&&columnMap['ссылка']&&typeof mtsXlsmMismatch_==='function'?
        mtsXlsmMismatch_(source.linkMeta?.[columnMap['ссылка']-1]):null};
    if(readOnly){
      const col=h['почта преподавателя'];
      item.contactEmails=mtsXlsmEmails_(col?values[col-1]:'');
      if(col)item.values[col-1]=item.contactEmails[0]||'';
    }
    item.key=mtsPartnerKey_(item,h);
    return item;
  });
  return {sh,h,rows,readOnly,warnings,columnMap,
    mergedValuesExpanded:expanded};
}
/** Common read adapter: Excel matrix is read-only; link writes use a separate writer. */
function mtsPartnerSource_(ref){
  if(!ref.tableId)throw Error('У партнёра «'+ref.partnerName+'» не указана внешняя таблица.');
  if(ref.sourceType==='xlsm'){
    if(Object.keys(ref.mapping||{}).length){
      const grid=mtsPartnerXlsmMatrixRows_(ref.tableId,ref.sheetName);
      const head=grid.find(r=>r.row===1);
      if(!head)throw Error('Нет строки заголовков Excel у '+ref.partnerName);
      const data=grid.filter(r=>r.row>1);
      data.mergedRanges=grid.mergedRanges||[];
      return mtsPartnerMappedSource_(ref,head.values,data,null,true);
    }
    const records=mtsPartnerXlsmRows_(ref.tableId,ref.sheetName);
    const h={'дисциплина':1,'преподаватель':2,'почта преподавателя':3,'ссылка':4};
    const columnMap=records.columnMap||{...h};
    for(const key of Object.keys(h))if(!columnMap[key])delete h[key];
    const rows=records.map(x=>{
      const values=[x.title,x.teacher,x.emails[0]||'',x.link];
      const r={sh:null,row:x.row,values,key:'',link:'',contactEmails:x.emails,linkMismatch:x.linkMismatch};
      r.key=mtsPartnerKey_(r,h);return r;
    });
    return {sh:null,h,rows,readOnly:true,warnings:[],columnMap,
      mergedValuesExpanded:records.mergedValuesExpanded||0};
  }
  const sh=SpreadsheetApp.openById(ref.tableId).getSheetByName(ref.sheetName);
  if(!sh)throw Error('Нет листа '+ref.sheetName);
  if(Object.keys(ref.mapping||{}).length){
    const headers=sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0];
    const originalHeader=mtsPartnerHeader_(sh);
    // Merge expansion must occur on source columns BEFORE the mapping projection.
    const sourceH={...originalHeader};
    for(const [key,label] of Object.entries(ref.mapping||{})){
      const col=originalHeader[mtsPartnerNorm_(label)];
      if(col)sourceH[mtsPartnerNorm_(key)]=col;
    }
    const records=mtsPartnerRows_(sh,sourceH,{expandMerged:true});
    const mapped=mtsPartnerMappedSource_(ref,headers,records,sh,false);
    mapped.mergedValuesExpanded=records.mergedValuesExpanded||0;
    return mapped;
  }
  const h=mtsPartnerHeader_(sh);
  const rows=mtsPartnerRows_(sh,h,{expandMerged:true});
  return {sh,h,rows,readOnly:false,warnings:[],columnMap:h,
    mergedValuesExpanded:rows.mergedValuesExpanded||0};
}
/** Optional, explicit setup: no partner workbooks are modified. */
function mtsPartnerSetup_(){
  const book=SpreadsheetApp.getActiveSpreadsheet();
  const registry=book.getSheetByName(MTS_PARTNERS.registry);
  if(!registry)throw Error('Нет листа «МТС Партнёры».');
  const rh=mtsPartnerHeader_(registry);
  if(!rh['таблица']||!rh['лист'])throw Error('В реестре нужны столбцы «таблица» и «лист».');
  const mainName=PropertiesService.getScriptProperties().getProperty('MTS_MASTER_SHEET');
  const main=book.getSheetByName(mainName);
  if(!main)throw Error('Не найден основной лист: '+mainName);
  const mh=mtsPartnerHeader_(main);
  const idCol=mtsPartnerAddColumn_(registry,rh,MTS_PARTNERS.partnerId);
  const nameCol=mtsPartnerAddColumn_(registry,rh,MTS_PARTNERS.partnerName);
  registry.getRange(2,idCol,Math.max(1,registry.getMaxRows()-1),1).setNumberFormat('@');
  const {assigned,missingNames}=mtsPartnerEnsureIds_(registry,{allowIncomplete:true});
  const mainCol=mtsPartnerAddColumn_(main,mh,MTS_PARTNERS.partnerName);
  const choices=registry.getRange(2,nameCol,Math.max(1,registry.getMaxRows()-1),1);
  const rule=SpreadsheetApp.newDataValidation().requireValueInRange(choices,true)
    .setAllowInvalid(false).build();
  main.getRange(2,mainCol,Math.max(1,main.getMaxRows()-1),1).setDataValidation(rule);
  return {assigned,missingNames};
}
function mtsPartnerSetupFromMenu(){
  const ui=SpreadsheetApp.getUi();
  if(ui.alert('Настроить список партнёров',
    'Добавить недостающие столбцы и ID в НАШ реестр, а в основной лист — '+
    'столбец «Партнёр» с выпадающим списком? Чужие таблицы не изменяются.',
    ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
  const r=mtsPartnerSetup_();
  ui.alert('Выдано новых ID: '+r.assigned+'. Партнёров без названия: '+r.missingNames+
    '. Впишите названия в «МТС Партнёры» и проверьте список в основном листе.');
}
/** Read-only inventory. Unlinked partner rows are NOT synchronized or used to create meetings. */
function mtsPartnerCheckUnlinked_(){
  const book=SpreadsheetApp.getActiveSpreadsheet();
  const mainName=PropertiesService.getScriptProperties().getProperty('MTS_MASTER_SHEET');
  const main=book.getSheetByName(mainName);
  if(!main)throw Error('Не найден основной лист: '+mainName);
  const mh=mtsPartnerHeader_(main);
  if(!mh[mtsPartnerNorm_(MTS_PARTNERS.partnerName)])
    throw Error('Сначала выполните «Настроить список партнёров».');
  const master=mtsPartnerRows_(main,mh),missing=[],present=[],ready=[],issues=[];
  for(const ref of mtsPartnerEntries_(book)){
    if(!ref.tableId)continue; // No foreign workbook to inspect.
    try{
      const source=mtsPartnerSource_(ref),h=source.h;
      issues.push(...source.warnings);
      if(!h['ссылка']||!h['преподаватель']||!h['дисциплина'])continue; // Not enough columns for this specific check.
      const occurrences=new Map();
      for(const p of source.rows){
        if(!p.key||mtsPartnerGet_(p,h,'ссылка'))continue;
        const signature=mtsPartnerSignature_(p,h);
        const previous=occurrences.get(p.key);
        if(previous)issues.push('Повтор без ссылки: '+ref.partnerName+
          ', строки '+previous.row+' и '+p.row+
          ', преподаватель + дисциплина совпадают'+
          (previous.signature===signature?' (почты тоже совпадают).':
            ', но почты различаются — строки не взаимозаменяемы.'));
        else occurrences.set(p.key,{row:p.row,signature});
        const matches=master.filter(m=>mtsPartnerSignature_(m,mh)===signature&&
          (!mtsPartnerGet_(m,mh,MTS_PARTNERS.partnerName)||
           mtsPartnerNorm_(mtsPartnerGet_(m,mh,MTS_PARTNERS.partnerName))===
             mtsPartnerNorm_(ref.partnerName)));
        const label=ref.partnerName+', строка '+p.row+': '+p.key;
        if(matches.length>1)issues.push('Неоднозначно: '+label);
        else if(!matches.length)missing.push(label);
        else{
          const masterLink=mtsPartnerGet_(matches[0],mh,'ссылка');
          let valid=false;
          try{valid=!!mtsPartnerLink_(masterLink);}catch(_){}
          if(valid)ready.push(label);
          else present.push(label); // An approval note is not a meeting.
        }
      }
    }catch(e){issues.push(ref.partnerName+': '+String(e.message||e));}
  }
  return {missing,present,ready,issues};
}
function mtsPartnerCheckUnlinkedFromMenu(){
  const r=mtsPartnerCheckUnlinked_();
  const lines=[
    'Нет записи в основном листе: '+r.missing.length,
    'Есть запись без встречи: '+r.present.length,
    'Встреча создана, ссылка партнёру не передана: '+r.ready.length,
    'Проблемы: '+r.issues.length,
    '', 'Отсутствуют у нас:',...r.missing.slice(0,15),
    '', 'Нужно передать ссылку:',...r.ready.slice(0,15),
    '', 'Проблемы:',...r.issues.slice(0,10)
  ];
  Logger.log(JSON.stringify(r));
  SpreadsheetApp.getUi().alert(lines.join('\n').slice(0,12000));
  return r;
}
/** Best-effort, precise link delivery just after a meeting is created. */
function mtsPartnerCopyNote_(from,to){
  const note=from.getNote();
  if(!note)return;
  const begin='[MTS LINK SYNC NOTE]';
  const end='[/MTS LINK SYNC NOTE]';
  const current=to.getNote()||'';
  const start=current.indexOf(begin),finish=start<0?-1:current.indexOf(end,start+begin.length);
  if(start>=0&&finish<0)throw Error('В примечании партнёра повреждён блок МТС Линк.');
  const block=begin+'\n'+note+'\n'+end;
  const next=start<0?(current?current+'\n\n':'')+block:
    current.slice(0,start)+block+current.slice(finish+end.length);
  if(next!==current){
    to.setNote(next);
    if(to.getNote()!==next)throw Error('Не подтверждено сохранение примечания у партнёра.');
  }
}
function mtsPartnerPushLinkForRow_(sh,row){
  const book=SpreadsheetApp.getActiveSpreadsheet();
  const masterName=PropertiesService.getScriptProperties().getProperty('MTS_MASTER_SHEET');
  if(sh.getName()!==masterName)return false;
  const h=mtsPartnerHeader_(sh);
  if(!h[mtsPartnerNorm_(MTS_PARTNERS.partnerName)])return false;
  const main=mtsPartnerRows_(sh,h).find(r=>r.row===row);
  if(!main||!main.key)return false;
  const name=mtsPartnerGet_(main,h,MTS_PARTNERS.partnerName);
  const link=mtsPartnerGet_(main,h,'ссылка');
  if(!name||!link)return false;
  const canonical=mtsPartnerLink_(link);
  const ref=mtsPartnerEntries_(book).find(r=>
    mtsPartnerNorm_(r.partnerName)===mtsPartnerNorm_(name));
  if(!ref)throw Error('Партнёр '+name+' не найден или отключён в реестре.');
  if(!ref.tableId)return false; // Meeting link remains in our master workbook.
  const partner=mtsPartnerSource_(ref),ph=partner.h;
  if(!ph['ссылка']||!partner.columnMap['ссылка'])return false; // No delivery target; keep master link.
  if(partner.rows.some(p=>p.linkMismatch))throw Error('У партнёра есть рассогласованные гиперссылки Excel. Сначала исправьте их через «МТС Контроль».');
  const matches=partner.rows.filter(p=>{
    const value=mtsPartnerGet_(p,ph,'ссылка');
    if(!value)return false;
    try{return mtsPartnerLink_(value)===canonical;}
    catch(e){console.warn(ref.partnerName+', строка '+p.row+': '+String(e.message||e));return false;}
  });
  if(matches.length>1)throw Error('Одна ссылка уже встречается у партнёра несколько раз.');
  const wanted=mtsPartnerSignature_(main,h);
  const candidates=partner.rows.filter(p=>
    !mtsPartnerGet_(p,ph,'ссылка')&&mtsPartnerSignature_(p,ph)===wanted);
  const p=matches[0]||candidates[0];
  if(p&&mtsPartnerSignature_(p,ph)!==wanted)throw Error('Ссылка соответствует другому преподавателю или дисциплине. Передача запрещена.');
  if(!p)throw Error('У '+name+' нет свободной строки с совпадающими '+
    'преподавателем, дисциплиной и почтами. Ссылка не передана.');
  const cell=partner.readOnly?null:partner.sh.getRange(p.row,partner.columnMap['ссылка']);
  const old=cell?cell.getDisplayValue().trim():mtsPartnerGet_(p,ph,'ссылка');
  if(old&&mtsPartnerLink_(old)!==canonical)
    throw Error('Ячейка партнёра уже содержит другую ссылку.');
  if(mtsPartnerLink_(sh.getRange(row,h['ссылка']).getDisplayValue())!==canonical)
    throw Error('Ссылка в основной таблице изменилась перед передачей партнёру.');
  if(partner.readOnly){
    mtsPartnerXlsmUpdateLink_(ref.tableId,ref.sheetName,p.row,
      partner.columnMap['ссылка'],old,link);
    mtsPartnerJournal_('Передача ссылки','готово',name,row,
      'Ссылка передана партнёру в Excel, строка '+p.row);
    return true;
  }
  if(!old)cell.setValue(link);
  if(mtsPartnerLink_(cell.getDisplayValue())!==canonical)
    throw Error('Не удалось подтвердить ссылку в таблице партнёра.');
  mtsPartnerCopyNote_(sh.getRange(row,h['ссылка']),cell);
  mtsPartnerJournal_('Передача ссылки','готово',name,row,
    'Ссылка и примечание подтверждены в таблице партнёра, строка '+p.row);
  return true;
}
/** Replace a partner link after MTS confirms the SAME session's URL changed.
 * Always match by the old exact URL, never by teacher/subject or row order.
 */
function mtsPartnerReplaceLinkForRow_(sh,row,oldLink,newLink){
  const oldRaw=String(oldLink||'').trim(),newRaw=String(newLink||'').trim();
  if(oldRaw===newRaw)return {updated:false};
  const book=SpreadsheetApp.getActiveSpreadsheet(),h=mtsPartnerHeader_(sh);
  const name=mtsPartnerGet_({values:sh.getRange(row,1,1,sh.getLastColumn())
    .getDisplayValues()[0]},h,MTS_PARTNERS.partnerName);
  if(!name)throw Error('Не указан партнёр для обновления ссылки в строке '+row);
  const ref=mtsPartnerEntries_(book).find(x=>
    mtsPartnerNorm_(x.partnerName)===mtsPartnerNorm_(name));
  if(!ref)throw Error('Партнёр «'+name+'» отсутствует в реестре или отключён.');
  if(!ref.tableId)return {updated:false,reason:'внешняя таблица не указана'};
  const source=mtsPartnerSource_(ref),ph=source.h;
  if(!ph['ссылка']||!source.columnMap['ссылка'])return {updated:false,reason:'столбец ссылки не настроен'};
  const oldKey=mtsPartnerLink_(oldLink),newKey=mtsPartnerLink_(newLink);
  // When just the query, fragment, trailing slash or letter case changes,
  // canonical meeting keys are equal. In that case match the exact old URL.
  const sameKey=oldKey===newKey;
  const oldMatches=[],newMatches=[];
  if(source.rows.some(p=>p.linkMismatch))throw Error('Сначала исправьте рассогласованные гиперссылки Excel через «МТС Контроль».');
  for(const p of source.rows){
    const value=mtsPartnerGet_(p,ph,'ссылка').trim();
    if(!value)continue;
    let key='';try{key=mtsPartnerLink_(value);}catch(e){continue;}
    if(sameKey?value===oldRaw:key===oldKey)oldMatches.push(p);
    if(sameKey?value===newRaw:key===newKey)newMatches.push(p);
  }
  if(oldMatches.length>1||newMatches.length>1||(oldMatches.length&&newMatches.length))
    throw Error('Неоднозначная старая или новая ссылка в таблице партнёра «'+name+'».');
  if(!oldMatches.length){
    if(newMatches.length===1)return {updated:false};
    throw Error('Прежняя ссылка не найдена у партнёра «'+name+'».');
  }
  const p=oldMatches[0];
  if(source.readOnly){
    const done=mtsPartnerXlsmUpdateLink_(ref.tableId,ref.sheetName,p.row,
      source.columnMap['ссылка'],mtsPartnerGet_(p,ph,'ссылка'),newLink);
    if(done.updated)mtsPartnerJournal_('Изменение ссылки','готово',name,row,
      'Ссылка обновлена в Excel, строка '+p.row);
    return {updated:done.updated,backup:done.backup};
  }
  const cell=source.sh.getRange(p.row,source.columnMap['ссылка']);
  if(sameKey?cell.getDisplayValue().trim()!==oldRaw:
     mtsPartnerLink_(cell.getDisplayValue())!==oldKey)
    throw Error('Ссылка у партнёра изменилась во время обновления.');
  cell.setValue(newRaw);
  if(cell.getDisplayValue().trim()!==newRaw)
    throw Error('Не удалось подтвердить новую ссылку партнёра.');
  mtsPartnerCopyNote_(sh.getRange(row,h['ссылка']),cell);
  mtsPartnerJournal_('Изменение ссылки','готово',name,row,
    'Новая ссылка подтверждена у партнёра, строка '+p.row);
  return {updated:true};
}
/** Retry link and note delivery without creating or changing MTS meetings. */
function mtsPartnerDeliver_(scope){
  if(scope!=='selected'&&scope!=='all')throw Error('Неизвестная область передачи ссылок.');
  const sh=mtsMeetingMaster_(),h=mtsPartnerHeader_(sh);
  if(!h['ссылка']||!h[mtsPartnerNorm_(MTS_PARTNERS.partnerName)])
    throw Error('Нужны столбцы «ссылка» и «Партнёр».');
  if(scope==='selected'&&SpreadsheetApp.getActiveSheet().getSheetId()!==sh.getSheetId())
    throw Error('Выделите строки основного листа.');
  const rows=scope==='all'?Array.from({length:Math.max(0,sh.getLastRow()-1)},(_,i)=>i+2)
    :mtsBulkRows_(sh,'selected');
  const props=PropertiesService.getScriptProperties();
  const cursorKey='MTS_PARTNER_DELIVER_ROW_'+sh.getSheetId();
  const start=scope==='all'?Math.max(2,Number(props.getProperty(cursorKey)||2)):2;
  const candidates=rows.filter(row=>row>=start).filter(row=>{
    const link=mtsPartnerGet_({values:sh.getRange(row,1,1,sh.getLastColumn())
      .getDisplayValues()[0]},h,'ссылка');
    return !!link;
  });
  const ui=SpreadsheetApp.getUi();
  if(!candidates.length){
    if(scope==='all')props.deleteProperty(cursorKey);
    ui.alert('Не найдено строк со ссылками.');return;
  }
  if(ui.alert('Передача ссылок партнёрам',
    'Проверить до 20 строк и записать ссылки с примечаниями в таблицы партнёров? '+
    'Существующие другие ссылки не перезаписываются. Встречи НЕ создаются.',
    ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(30000))throw Error('Другая операция работает с партнёрами.');
  let sent=0,skipped=0,errors=[];
  const batch=candidates.slice(0,20);
  try{
    const refs=mtsPartnerEntries_(SpreadsheetApp.getActiveSpreadsheet());
    for(const row of batch){
      try{
        const partnerName=sh.getRange(row,h[mtsPartnerNorm_(MTS_PARTNERS.partnerName)])
          .getDisplayValue().trim();
        const ref=refs.find(x=>mtsPartnerNorm_(x.partnerName)===mtsPartnerNorm_(partnerName));
        if(ref&&!ref.tableId){skipped++;continue;} // No delivery target by design.
        const cell=sh.getRange(row,h['ссылка']);
        const state=mtsRoomsReadState_(cell);
        if(!state||!state.eventId||!state.sessionId||
           mtsPartnerLink_(state.link)!==mtsPartnerLink_(cell.getDisplayValue())){
          errors.push('Строка '+row+': сначала привяжите встречу к проверенным ID.');continue;
        }
        if(mtsPartnerPushLinkForRow_(sh,row))sent++;
        else{skipped++;} // No configured destination or insufficient local metadata.
      }catch(e){errors.push('Строка '+row+': '+String(e.message||e));}
    }
    if(scope==='all'){
      if(candidates.length>batch.length)props.setProperty(cursorKey,String(batch[batch.length-1]+1));
      else props.deleteProperty(cursorKey);
    }
  }finally{lock.releaseLock();}
  mtsPartnerJournal_('Передача ссылок',errors.length?'предупреждение':'готово','',0,
    'Передано '+sent+'; пропущено '+skipped+'; ошибок '+errors.length+
    (errors.length?'; '+errors.slice(0,3).join('; '):''));
  ui.alert('Передано/подтверждено ссылок: '+sent+'\nПропущено: '+skipped+
    '\nПредупреждений: '+errors.length+'\n'+errors.slice(0,12).join('\n')+
    (candidates.length>20?'\nОстались строки: повторите команду для продолжения.':''));
}
function mtsPartnerDeliverSelected(){return mtsPartnerDeliver_('selected');}
function mtsPartnerDeliverAll(){return mtsPartnerDeliver_('all');}
function mtsPartnerPlan_(opts){
  opts=opts||{};
  const dryRun=opts.dryRun!==false;
  const scope=opts.scope||'all';
  if(!['selected','all'].includes(scope))throw Error('Неизвестная область сверки партнёров.');
  const all=scope==='all';
  const book=SpreadsheetApp.getActiveSpreadsheet();
  const mainName=PropertiesService.getScriptProperties().getProperty('MTS_MASTER_SHEET');
  if(!mainName)throw Error('Настройте свойство MTS_MASTER_SHEET: имя основного листа.');
  const main=book.getSheetByName(mainName);
  if(!main)throw Error('Не найден основной лист: '+mainName);
  const mh=mtsPartnerHeader_(main);
  for(const field of ['дисциплина','преподаватель','почта преподавателя',
    'ссылка',MTS_PARTNERS.partnerName])
    if(!mh[mtsPartnerNorm_(field)])throw Error('Отсутствует основной столбец '+field+
      '. При необходимости выполните «Настроить список партнёров».');
  // Resolve the selected master rows BEFORE reading foreign sheets and
  // collecting diagnostics. The old implementation filtered only the final
  // action list, but still reported unrelated conflicts from the whole sheet.
  const selected=new Set();
  if(!all){
    const active=SpreadsheetApp.getActiveSheet();
    if(!active||active.getSheetId()!==main.getSheetId())
      throw Error('Для сверки выделенных строк откройте основной лист дисциплин.');
    for(const row of mtsBulkRows_(main,'selected')){
      if(Number.isInteger(row)&&row>=2&&row<=main.getLastRow())selected.add(row);
    }
    if(!selected.size)throw Error('Выделите хотя бы одну строку данных основного листа.');
  }
  const refs=mtsPartnerEntries_(book).filter(ref=>!opts.partnerId||ref.partnerId===opts.partnerId);
  if(opts.partnerId&&!refs.length)throw Error('Партнёр не найден или отключён в реестре.');
  const scopeNames=new Set(refs.map(ref=>mtsPartnerNorm_(ref.partnerName)));
  const inPartnerScope=m=>!opts.partnerId||scopeNames.has(mtsPartnerNorm_(mtsPartnerGet_(m,mh,MTS_PARTNERS.partnerName)));
  const masters=mtsPartnerRows_(main,mh),byLink=new Map(),
    bySession=new Map(),bySignature=new Map(),
    allByLink=new Map(),allBySession=new Map(),
    unassignedLinks=new Set(),conflicts=[],warnings=[];
  const selectedPartners=new Set();
  if(!all)for(const m of masters){
    if(selected.has(m.row)){
      const owner=mtsPartnerNorm_(mtsPartnerGet_(m,mh,MTS_PARTNERS.partnerName));
      if(owner)selectedPartners.add(owner);
    }
  }
  const remember=(map,key,item)=>{
    if(!map.has(key))map.set(key,[]);
    map.get(key).push(item);
  };
  for(const m of masters){
    const raw=mtsPartnerGet_(m,mh,'ссылка');
    // Many master rows are intentionally pending teacher/discipline approval:
    // their "ссылка" cells contain notes, not an attempted meeting URL.
    if(!raw||!/^https?:\/\//i.test(raw))continue;
    try{m.link=mtsPartnerLink_(raw);}
    catch(e){
      if(inPartnerScope(m)&&(all||selected.has(m.row)))
        warnings.push('Основная строка '+m.row+': '+String(e.message||e));
      continue;
    }
    if(!m.link)continue;
    const owner=mtsPartnerGet_(m,mh,MTS_PARTNERS.partnerName);
    remember(allByLink,m.link,m);
    const session=mtsPartnerMtsSession_(raw);
    if(session)remember(allBySession,session,m);
    if(!owner){unassignedLinks.add(m.link);continue;}
    const scopeKey=mtsPartnerScopedLink_(owner,m.link);
    if(byLink.has(scopeKey)){
      if(inPartnerScope(m)&&(all||selected.has(m.row)||selected.has(byLink.get(scopeKey).row)))
        conflicts.push('Повтор ссылки у партнёра «'+owner+
          '» в основном листе: строки '+byLink.get(scopeKey).row+' и '+m.row+'.');
    }else byLink.set(scopeKey,m);
    if(session&&mtsPartnerVerifiedMasterLink_(m,main,mh)){
      const key=mtsPartnerNorm_(owner)+'|'+session;
      if(bySession.has(key)){
        if(inPartnerScope(m)&&(all||selected.has(m.row)||selected.has(bySession.get(key).row)))
          conflicts.push('Один проверенный ID сессии у партнёра «'+
            owner+'» соответствует двум основным строкам: '+
            bySession.get(key).row+' и '+m.row+'.');
      }else bySession.set(key,m);
    }
    const signature=mtsPartnerSignature_(m,mh);
    if(signature)remember(bySignature,mtsPartnerNorm_(owner)+'|'+signature,m);
  }
  const items=[],partnerLinks=new Map(),claimed=new Map();
  for(const ref of refs){
    if(!ref.tableId)continue; // Master-only partner, no sync target.
    // Only read a partner table if the selection contains its master rows.
    if(!all&&!selectedPartners.has(mtsPartnerNorm_(ref.partnerName)))continue;
    let sh,h,rows,readOnly,columnMap;
    try {
      const source=mtsPartnerSource_(ref);
      ({sh,h,rows,readOnly,columnMap}=source);
      warnings.push(...source.warnings);
      // Existing URL is sufficient for a scoped exact match. Without URL,
      // require the existing teacher/subject signature and never guess.
    }catch(e){conflicts.push('Партнёр '+ref.partnerName+': '+String(e.message||e));continue;}
    const unlinkedCounts=new Map();
    for(const r of rows){
      const raw=mtsPartnerGet_(r,h,'ссылка');
      if(raw||!r.key)continue;
      const sig=mtsPartnerSignature_(r,h);
      if(sig)unlinkedCounts.set(sig,(unlinkedCounts.get(sig)||0)+1);
    }
    // Explicit links take precedence over any provisional, no-link match.
    // This also avoids assigning a master row to a blank duplicate first.
    const ordered=rows.filter(r=>!!mtsPartnerGet_(r,h,'ссылка'))
      .concat(rows.filter(r=>!mtsPartnerGet_(r,h,'ссылка')));
    for(const r of ordered){
      const raw=mtsPartnerGet_(r,h,'ссылка');
      let link='',m=null;
      const unique=ref.partnerId+'|'+r.row;
      if(r.linkMismatch){
        if(all||masters.some(x=>selected.has(x.row)&&mtsPartnerSignature_(x,mh)===mtsPartnerSignature_(r,h)))
          conflicts.push('Партнёр «'+ref.partnerName+'», строка '+r.row+': текст ссылки Excel не совпадает с фактическим переходом. Исправить — выделенные проблемы.');
        continue;
      }
      if(!raw){
        if(!r.key){
          if(all&&mtsPartnerGet_(r,h,'дисциплина')&&!mtsPartnerGet_(r,h,'преподаватель'))
            warnings.push('Партнёр «'+ref.partnerName+'», строка '+r.row+': преподаватель не указан.'+mtsPartnerIssueIdentity_(r,h));
          continue;
        }
        const signature=mtsPartnerSignature_(r,h);
        const candidates=bySignature.get(
          mtsPartnerNorm_(ref.partnerName)+'|'+signature)||[];
        if(!all&&!candidates.some(candidate=>selected.has(candidate.row)))
          continue;
        const count=unlinkedCounts.get(signature)||0;
        if(count>1){
          warnings.push('Партнёр «'+ref.partnerName+'», строка '+r.row+
            ': несколько строк без ссылки имеют одинаковые преподавателя/дисциплину; '+
            'ссылка автоматически не назначается.');
          continue;
        }
        if(candidates.length===1&&
           mtsPartnerVerifiedMasterLink_(candidates[0],main,mh)){
          m=candidates[0];
        }else{
          warnings.push('Партнёр «'+ref.partnerName+'», строка '+r.row+
            ': у партнёра нет ссылки;'+mtsPartnerIssueIdentity_(r,h)+' '+
            (candidates.length>1?'найдено несколько основных строк с такими данными.':
             candidates.length===1?'основная строка '+candidates[0].row+
               ' не имеет проверенной привязки к встрече.':
               'совпадающая основная встреча не найдена по преподавателю, '+
               'дисциплине и email.')+
            ' Существующие ссылки не изменены.');
          continue;
        }
      }else{
        if(!/^https?:\/\//i.test(raw)){
          // Commentary in the link column is not a meeting URL.
          // An unapproved meeting must not block unrelated partner rows.
          continue;
        }
        try{link=mtsPartnerLink_(raw);}
        catch(e){warnings.push('Партнёр '+ref.partnerName+', строка '+r.row+
          ': '+String(e.message||e));continue;}
        const scopeKey=mtsPartnerScopedLink_(ref.partnerName,link);
        const sid=mtsPartnerMtsSession_(raw);
        const matches=allByLink.get(link)||
          (sid?allBySession.get(sid):null)||[];
        m=byLink.get(scopeKey)||null;
        if(!m&&sid)m=bySession.get(mtsPartnerNorm_(ref.partnerName)+'|'+sid)||null;
        // Inspect a foreign row only if it resolves (or conflicts) with a
        // selected master row. Unrelated partner rows are not diagnostics for
        // a selected-only preview, even when they contain invalid links.
        if(!all&&!((m&&selected.has(m.row))||
          matches.some(candidate=>selected.has(candidate.row))))continue;
        if(partnerLinks.has(scopeKey)){
          const prev=partnerLinks.get(scopeKey);
          conflicts.push('Партнёр «'+ref.partnerName+'»: Одна ссылка указана '+
            'в строках '+prev.row+' и '+r.row+'. Проверьте обе строки.');
          continue;
        }
        partnerLinks.set(scopeKey,{row:r.row});
        if(!m){
          if(matches.length){
            const matchesText=matches.map(other=>
              'основная строка '+other.row+', партнёр «'+
              (mtsPartnerGet_(other,mh,MTS_PARTNERS.partnerName)||'не указан')+'»')
              .join('; ');
            conflicts.push('Партнёр «'+ref.partnerName+'», строка '+r.row+
              ': встреча найдена, но не привязана к этому партнёру ('+
              matchesText+'). Проверьте столбец «Партнёр» в основном листе.');
          }else{
            conflicts.push('Партнёр «'+ref.partnerName+'», строка '+r.row+
              ': ссылка не сопоставлена с основным листом по URL или '+
              'проверенному ID сессии (номера строк совпадать не должны).');
          }
          continue;
        }
        if(!m.link){
          warnings.push('Партнёр «'+ref.partnerName+'», строка '+r.row+
            ': основная строка '+m.row+' не имеет готовой ссылки.');
          continue;
        }
      }
      const owner=mtsPartnerNorm_(mtsPartnerGet_(m,mh,MTS_PARTNERS.partnerName));
      if(owner!==mtsPartnerNorm_(ref.partnerName)){
        conflicts.push('Основная строка '+m.row+' относится к партнёру «'+
          (owner||'не указан')+'», а строка '+r.row+
          ' — к «'+ref.partnerName+'».');continue;
      }
      if(!all&&!selected.has(m.row))continue;
      if(claimed.has(m.row)){
        const previous=claimed.get(m.row);
        if(link){
          conflicts.push('Основная строка '+m.row+
            ': на неё претендуют «'+previous.partnerName+'» (строка '+
            previous.row+') и «'+ref.partnerName+'» (строка '+r.row+
            '). Проверьте ссылки в ОБЕИХ партнёрских строках.');
        }else{
          warnings.push('Партнёр «'+ref.partnerName+'», строка '+r.row+
            ': основная строка '+m.row+' уже сопоставлена с '+
            'партнёрской строкой '+previous.row+'; пустая ссылка не передана.');
        }
        continue;
      }
      claimed.set(m.row,{partnerName:ref.partnerName,row:r.row});
      items.push({p:r,ph:h,m,ref,source:unique,link,readOnly,columnMap});
    }
  }
  const prop=PropertiesService.getScriptProperties();
  const cursorKey=dryRun?'MTS_SYNC_PREVIEW_CURSOR':'MTS_SYNC_APPLY_CURSOR';
  const from=all?Math.max(0,Number(opts.partnerId?(opts.from||0):(prop.getProperty(cursorKey)||0))):0;
  const window=items.slice(from,from+MTS_PARTNERS.batch);
  const plan=[],assignedMaster=new Set();
  for(const item of window){
    const {p,ph,m,ref,link}=item;
    if(m){
      if(assignedMaster.has(m.row)){conflicts.push('Несколько партнёров претендуют на основную строку '+m.row);continue;}
      assignedMaster.add(m.row);
    }
    const ops=[];
    if(m){
      if(!mtsPartnerGet_(m,mh,MTS_PARTNERS.partnerName))
        ops.push({side:'master',field:MTS_PARTNERS.partnerName,value:ref.partnerName});
      const syncFields=[...new Set([...MTS_PARTNERS.fields,...MTS_PARTNERS.optional,
        ...Object.keys(ref.mapping||{})])].filter(field=>
        !['ссылка','аккаунт','дата создания',mtsPartnerNorm_(MTS_PARTNERS.partnerName)].includes(field));
      for(const field of syncFields){
        if(!ph[mtsPartnerNorm_(field)])continue;
        if(!mh[mtsPartnerNorm_(field)]&&!MTS_PARTNERS.optional.includes(field)){
          warnings.push('У нас нет необязательного столбца «'+field+'» для партнёра '+ref.partnerName);
          continue;
        }
        const source=mtsPartnerGet_(p,ph,field);
        const dest=mtsPartnerGet_(m,mh,field);
        if(field==='почта преподавателя'){
          const email=(p.contactEmails&&p.contactEmails[0])||mtsPartnerEmails_(source)[0]||'';
          if(email&&email!==dest)ops.push({side:'master',field,value:email});
          else if(!email&&ref.mapping&&ref.mapping[field])
            warnings.push(ref.partnerName+', строка '+p.row+
              (mtsPartnerGet_(p,ph,'преподаватель')?
                ': email преподавателя не найден; преподаватель указан.':
                ': преподаватель не указан; email отсутствует.')+
              mtsPartnerIssueIdentity_(p,ph)+' Сохранено старое значение.');
          continue;
        }
        // Empty partner values cannot erase master data.
        if(source&&source!==dest)ops.push({side:'master',field,value:source});
        // Blank optional values are normal and do not erase or flag master fields.
      }
      const masterLink=mtsPartnerGet_(m,mh,'ссылка');
      if(masterLink&&!link&&ph['ссылка']&&item.columnMap['ссылка']&&opts.deliverMissingLinks===true&&
         mtsPartnerVerifiedMasterLink_(m,main,mh)){
        ops.push({side:'partner',field:'ссылка',value:masterLink});
      }else if(masterLink&&link&&mtsPartnerLink_(masterLink)!==link){
        // MTS Link URLs may change host/organiser alias after ownership
        // transfer while the verified session ID remains the same.
        const masterId=mtsPartnerMtsSession_(masterLink);
        const partnerId=mtsPartnerMtsSession_(mtsPartnerGet_(p,ph,'ссылка'));
        if(!masterId||masterId!==partnerId||
           !mtsPartnerVerifiedMasterLink_(m,main,mh))
          conflicts.push('Разные ссылки: основная строка '+m.row+
            ' и «'+ref.partnerName+'», строка '+p.row+'.');
      }
    }
    if(ops.length)plan.push({item,ops});
  }
  return {dryRun,scope,main,mh,items,from,
    selectedCount:all?null:selected.size,
    next:all&&from+window.length<items.length?from+window.length:null,
    scanned:window.length,allCount:items.length,plan,conflicts,warnings,cursorKey};
}
function mtsPartnerRun_(opts){
  opts=opts||{};
  const dryRun=opts.dryRun!==false;
  const lock=dryRun?null:LockService.getScriptLock();
  if(lock&&!lock.tryLock(opts.partnerId?1000:30000))throw Error('Другая синхронизация выполняется.');
  try{
    const plan=mtsPartnerPlan_(opts);
    const differences=plan.plan.flatMap(({item,ops})=>ops.map(op=>{
      const {m,p,ref,ph}=item;
      const field=op.field==='преподаватель'?'ФИО преподавателя':
        op.field==='ссылка'?'Ссылка на встречу':op.field;
      return {
        masterRow:m.row,partnerRow:p.row,partner:ref.partnerName,field,
        inMaster:mtsPartnerGet_(m,plan.mh,op.field),
        atPartner:mtsPartnerGet_(p,ph,op.field),
        proposed:op.value,target:op.side==='partner'?'partner':'master'
      };
    }));
    const report={dryRun,scope:plan.scope,selectedCount:plan.selectedCount,
      scanned:plan.scanned,total:plan.allCount,planned:plan.plan.length,
      differences,applied:0,created:0,conflicts:plan.conflicts,warnings:plan.warnings,next:plan.next};
    // A conflict may prevent writes, but the read-only findings must remain
    // visible on the derived monitoring sheet after a scheduled or manual scan.
    if(plan.scope==='all'&&!opts.partnerId&&typeof mtsMonitorPartnerSnapshot_==='function'){
      try{mtsMonitorPartnerSnapshot_(report);}
      catch(e){Logger.log('Мониторинг: не удалось сохранить результат сверки.');}
    }
    // Any ambiguity stops this entire batch BEFORE changing spreadsheets.
    if(report.conflicts.length||dryRun)return report;
    const {main,mh}=plan;
    for(const e of plan.plan)for(const field of MTS_PARTNERS.optional){
      if(e.item.ph[mtsPartnerNorm_(field)]&&mtsPartnerGet_(e.item.p,e.item.ph,field))
        mtsPartnerAddColumn_(main,mh,field);
    }
    for(const entry of plan.plan){
      const {p,ph,m}=entry.item;
      for(const op of entry.ops.filter(o=>o.side==='master')){
        const cell=main.getRange(m.row,mh[mtsPartnerNorm_(op.field)]);
        // Refuse to write if data changed after preview, rather than silently overwriting.
        if(String(cell.getDisplayValue()||'').trim()!==mtsPartnerGet_(m,mh,op.field))
          throw Error('Данные изменились в основной таблице, строка '+m.row+'. Повторите синхронизацию.');
        cell.setValue(op.value);report.applied++;
      }
      for(const op of entry.ops.filter(o=>o.side==='partner')){
        const column=entry.item.columnMap[mtsPartnerNorm_(op.field)];
        if(op.field!=='ссылка'||!column)
          throw Error('Неизвестное поле для передачи партнёру.');
        const mainCell=main.getRange(m.row,mh['ссылка']);
        if(mtsPartnerCellUrl_(mainCell)!==op.value||
           !mtsPartnerVerifiedMasterLink_(m,main,mh))
          throw Error('Ссылка или подтверждённые ID основной встречи изменились: строка '+
            m.row+'. Повторите проверку.');
        if(entry.item.readOnly){
          const result=mtsPartnerXlsmUpdateLink_(entry.item.ref.tableId,
            entry.item.ref.sheetName,p.row,column,'',op.value);
          if(result.updated)report.applied++;
        }else{
          const cell=p.sh.getRange(p.row,column);
          if(String(cell.getDisplayValue()||'').trim())
            throw Error('Ссылка у партнёра изменилась в строке '+p.row);
          cell.setValue(op.value);
          if(mtsPartnerLink_(cell.getDisplayValue())!==mtsPartnerLink_(op.value))
            throw Error('Переданная ссылка не подтверждена у партнёра: строка '+p.row);
          mtsPartnerCopyNote_(mainCell,cell);
          report.applied++;
        }
      }
    }
    if(plan.scope==='all'&&!opts.partnerId){
      const p=PropertiesService.getScriptProperties();
      if(plan.next!=null)p.setProperty(plan.cursorKey,String(plan.next));
      else p.deleteProperty(plan.cursorKey);
    }
    mtsPartnerJournal_('Синхронизация партнёров','готово','',0,
      'Проверено '+report.scanned+'; синхронизировано ячеек '+report.applied+
      '; конфликтов '+report.conflicts.length+'; предупреждений '+report.warnings.length);
    return report;
  }finally{if(lock)lock.releaseLock();}
}
function mtsPartnerShow_(r){
  const quoted=value=>'«'+(String(value||'').trim()||'(пусто)')+'»';
  const differences=(r.differences||[]).slice(0,12).map(d=>
    'Основная строка '+d.masterRow+' ↔ «'+d.partner+'», строка '+
    d.partnerRow+': '+d.field+' — у нас '+quoted(d.inMaster)+
    ', у партнёра '+quoted(d.atPartner)+
    (d.target==='partner'?' → передать партнёру':' → обновить у нас'));
  const result=[
    'Режим: '+(r.dryRun?'СВЕРКА — без изменений':'синхронизация'),
    'Область: '+(r.scope==='selected'?
      'только выделенные строки основного листа ('+r.selectedCount+')':
      'весь основной лист'),
    'Сопоставлено встреч: '+r.scanned+' из '+r.total,
    'Планируемых обновлений: '+r.planned,
    'Изменено ячеек/строк: '+r.applied,'Новых строк: '+r.created,
    'Конфликтов: '+r.conflicts.length,
    'Предупреждений: '+(r.warnings||[]).length,
    r.next==null?'Конец диапазона':'Продолжение с позиции '+r.next,
    differences.length?'Обнаруженные расхождения:\n'+differences.join('\n'):
      'Расхождений по сопоставленным строкам не найдено.',
    (r.differences||[]).length>differences.length?
      'Остальные '+(r.differences.length-differences.length)+
      ' отличий перечислены в журнале выполнения Apps Script.':'',
    r.conflicts.slice(0,8).join('\n'),
    (r.warnings||[]).slice(0,8).join('\n')
  ].filter(Boolean).join('\n');
  return result.length>10000?result.slice(0,9900)+'\n(Отчёт сокращён.)':result;
}
function mtsPartnersPreviewAll(){
  const r=mtsPartnerRun_({dryRun:true,scope:'all',deliverMissingLinks:true});
  Logger.log(JSON.stringify(r));SpreadsheetApp.getUi().alert(mtsPartnerShow_(r));return r;
}
function mtsPartnersPreviewSelected(){
  const r=mtsPartnerRun_({dryRun:true,scope:'selected',deliverMissingLinks:true});
  Logger.log(JSON.stringify(r));SpreadsheetApp.getUi().alert(mtsPartnerShow_(r));return r;
}
function mtsPartnersApplyAll(){
  const ui=SpreadsheetApp.getUi(),pre=mtsPartnerRun_({dryRun:true,scope:'all',deliverMissingLinks:true});
  if(pre.conflicts.length){ui.alert(mtsPartnerShow_(pre));return;}
  if(ui.alert('Синхронизация','Применить изменения порции? '+pre.planned+' объектов.',ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
  const result=mtsPartnerRun_({dryRun:false,scope:'all',deliverMissingLinks:true});
  Logger.log(JSON.stringify(result));ui.alert(mtsPartnerShow_(result));
}

/** Repair only a relationship whose displayed URL is independently bound
 * to exactly one master row with the same partner, teacher, subject AND email.
 * Never create a room or change the visible Excel cell text. */
function mtsPartnerFixExcelLinkPlan_(book,partnerName,row){
  const refs=mtsPartnerEntries_(book).filter(r=>mtsPartnerNorm_(r.partnerName)===mtsPartnerNorm_(partnerName));
  if(refs.length!==1||refs[0].sourceType!=='xlsm')throw Error('Не подтверждён Excel-файл партнёра.');
  const ref=refs[0],source=mtsPartnerSource_(ref),ph=source.h;
  const p=source.rows.find(r=>r.row===row),diff=p?.linkMismatch;
  if(!diff)return null;
  if(diff.formula)throw Error('Ссылка Excel находится в формуле.');
  const signature=mtsPartnerSignature_(p,ph);
  if(!signature||!(p.contactEmails||mtsPartnerEmails_(mtsPartnerGet_(p,ph,'почта преподавателя'))).length)
    throw Error('Нет подтверждённых данных преподавателя.');
  const main=book.getSheetByName(PropertiesService.getScriptProperties().getProperty('MTS_MASTER_SHEET'));
  const mh=mtsPartnerHeader_(main),all=mtsPartnerRows_(main,mh);
  const same=all.filter(m=>mtsPartnerNorm_(mtsPartnerGet_(m,mh,MTS_PARTNERS.partnerName))===mtsPartnerNorm_(partnerName)&&
    mtsPartnerSignature_(m,mh)===signature);
  if(same.length!==1)throw Error('Не найдена единственная основная строка по преподавателю, дисциплине и email.');
  const master=same[0],url=mtsPartnerGet_(master,mh,'ссылка');
  master.link=mtsPartnerLink_(url);
  const sid=mtsPartnerMtsSession_(url);
  if(!sid||url!==diff.visible||!mtsPartnerVerifiedMasterLink_(master,main,mh)||
    all.filter(x=>mtsPartnerMtsSession_(mtsPartnerGet_(x,mh,'ссылка'))===sid).length!==1)
    throw Error('Видимый URL Excel не подтверждён уникальной основной встречей.');
  if(source.rows.some(x=>x.row!==row&&
    (mtsPartnerMtsSession_(mtsPartnerGet_(x,ph,'ссылка'))===sid||mtsPartnerMtsSession_(x.linkMismatch?.visible)===sid)))
    throw Error('Исправленная ссылка уже указана в другой строке партнёра.');
  return {fileId:ref.tableId,sheetName:ref.sheetName,row,col:source.columnMap['ссылка'],oldLink:diff.target,newLink:url};
}
function mtsPartnerFixExcelLink_(book,partnerName,row){
  const plan=mtsPartnerFixExcelLinkPlan_(book,partnerName,row);
  if(!plan)return {updated:false};
  const result=mtsPartnerXlsmUpdateLink_(plan.fileId,plan.sheetName,plan.row,plan.col,plan.oldLink,plan.newLink,true);
  if(result.updated)mtsPartnerJournal_('Исправление гиперссылки','готово',partnerName,row,
    'Внутренний адрес Excel исправлен; видимый текст сохранён; резервная копия создана.');
  return result;
}
