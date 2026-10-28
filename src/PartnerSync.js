/**
 * PartnerSync.js — partner data -> master, meeting links -> partner.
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
/** Compare the whole HTTPS meeting link without optional query/fragment/trailing slash. */
function mtsPartnerLink_(value){
  const raw=String(value||'').trim();
  if(!raw)return '';
  const m=/^https:\/\/([^\/?#]+)(\/[^?#]*)?(?:[?#].*)?$/i.exec(raw);
  if(!m)throw Error('Некорректная HTTPS-ссылка на постоянную встречу: '+raw);
  return m[1].toLowerCase()+(m[2]||'/').replace(/\/+$/,'').toLowerCase();
}
function mtsPartnerHeader_(sh){
  const h={};
  sh.getRange(1,1,1,Math.max(sh.getLastColumn(),1)).getDisplayValues()[0].forEach((v,i)=>{
    const k=mtsPartnerNorm_(v);
    if(k){if(h[k])throw Error('Повтор заголовка '+v+' в '+sh.getName());h[k]=i+1;}
  });return h;
}
function mtsPartnerGet_(r,h,k){const c=h[mtsPartnerNorm_(k)];return c?String(r.values[c-1]||'').trim():'';}
function mtsPartnerKey_(r,h){
  const name=mtsPartnerNorm_(mtsPartnerGet_(r,h,'преподаватель'));
  const subject=mtsPartnerNorm_(mtsPartnerGet_(r,h,'дисциплина'));
  return name&&subject?name+'|'+subject:'';
}
function mtsPartnerRows_(sh,h){
  if(sh.getLastRow()<2)return [];
  return sh.getRange(2,1,sh.getLastRow()-1,sh.getLastColumn()).getDisplayValues()
    .map((values,i)=>({sh,row:i+2,values,key:'',link:''})).map(r=>{
      r.key=mtsPartnerKey_(r,h);return r;
    });
}
function mtsPartnerAddColumn_(sh,h,name){
  const key=mtsPartnerNorm_(name);
  if(h[key])return h[key];
  const col=sh.getLastColumn()+1;
  if(col>sh.getMaxColumns())sh.insertColumnAfter(sh.getMaxColumns());
  sh.getRange(1,col).setValue(name);h[key]=col;return col;
}
function mtsPartnerEntries_(book) {
  const sh=book.getSheetByName(MTS_PARTNERS.registry);
  if(!sh)throw Error('Нет листа «МТС Партнёры»: нужны таблица, лист, активен.');
  const h=mtsPartnerHeader_(sh);
  if(!h['таблица']||!h['лист']||!h[mtsPartnerNorm_(MTS_PARTNERS.partnerId)]||
     !h[mtsPartnerNorm_(MTS_PARTNERS.partnerName)])
    throw Error('На листе «МТС Партнёры» нужны «таблица», «лист», «ID партнёра», «Партнёр». '+
      'Сначала выполните «Настроить список партнёров».');
  const entries=[],usedIds=new Set(),usedNames=new Set();
  for(const r of mtsPartnerRows_(sh,h)){
    const url=mtsPartnerGet_(r,h,'таблица');
    const sheetName=mtsPartnerGet_(r,h,'лист');
    const partnerName=mtsPartnerGet_(r,h,MTS_PARTNERS.partnerName);
    const partnerId=mtsPartnerGet_(r,h,MTS_PARTNERS.partnerId);
    const active=mtsPartnerNorm_(mtsPartnerGet_(r,h,'активен')||'да');
    if(!url&&!sheetName&&!partnerName&&!partnerId)continue;
    if(['нет','false','0','отключен'].includes(active))continue;
    if(!url||!sheetName||!partnerId||!partnerName)
      throw Error('Строка '+r.row+' «МТС Партнёры»: нужны ссылка на таблицу, лист, ID и имя партнёра.');
    const normalized=mtsPartnerNorm_(partnerName);
    if(usedIds.has(partnerId)||usedNames.has(normalized))
      throw Error('Повтор ID или названия партнёра в «МТС Партнёры»: '+partnerName);
    usedIds.add(partnerId);usedNames.add(normalized);
    const idMatch=/\/(?:spreadsheets|file)\/d\/([a-zA-Z0-9_-]+)/.exec(url);
    const sourceType=/\/file\/d\//.test(url)?'xlsm':'sheet';
    entries.push({tableId:idMatch?idMatch[1]:url,sheetName,partnerId,partnerName,sourceType});
  }
  return entries;
}
/** Common read adapter: Google Sheets may be updated; Excel files are read-only. */
function mtsPartnerSource_(ref){
  if(ref.sourceType==='xlsm'){
    const h={'дисциплина':1,'преподаватель':2,'почта преподавателя':3,'ссылка':4};
    const rows=mtsPartnerXlsmRows_(ref.tableId,ref.sheetName).map(x=>{
      const values=[x.title,x.teacher,x.emails[0]||'',x.link];
      const r={sh:null,row:x.row,values,key:'',link:'',contactEmails:x.emails};
      r.key=mtsPartnerKey_(r,h);return r;
    });
    return {sh:null,h,rows,readOnly:true};
  }
  const sh=SpreadsheetApp.openById(ref.tableId).getSheetByName(ref.sheetName);
  if(!sh)throw Error('Нет листа '+ref.sheetName);
  const h=mtsPartnerHeader_(sh);
  return {sh,h,rows:mtsPartnerRows_(sh,h),readOnly:false};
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
  const ids=new Set(),names=new Set();
  for(const r of mtsPartnerRows_(registry,rh)){
    const id=mtsPartnerGet_(r,rh,MTS_PARTNERS.partnerId);
    const name=mtsPartnerNorm_(mtsPartnerGet_(r,rh,MTS_PARTNERS.partnerName));
    if(id&&ids.has(id))throw Error('Повтор ID партнёра: '+id);
    if(name&&names.has(name))throw Error('Повтор названия партнёра: '+name);
    if(id)ids.add(id);if(name)names.add(name);
  }
  const idCol=mtsPartnerAddColumn_(registry,rh,MTS_PARTNERS.partnerId);
  const nameCol=mtsPartnerAddColumn_(registry,rh,MTS_PARTNERS.partnerName);
  registry.getRange(2,idCol,Math.max(1,registry.getMaxRows()-1),1).setNumberFormat('@');
  let assigned=0,missingNames=0;
  for(const r of mtsPartnerRows_(registry,rh)){
    if(!mtsPartnerGet_(r,rh,'таблица')&&!mtsPartnerGet_(r,rh,'лист'))continue;
    if(!mtsPartnerGet_(r,rh,MTS_PARTNERS.partnerId)){
      let id='';
      for(let i=0;i<3;i++){
        id=Utilities.getUuid();
        if(!ids.has(id))break;
      }
      if(ids.has(id))throw Error('Не удалось получить уникальный ID партнёра.');
      registry.getRange(r.row,idCol).setValue(id);ids.add(id);assigned++;
    }
    if(!mtsPartnerGet_(r,rh,MTS_PARTNERS.partnerName))missingNames++;
  }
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
    try{
      const source=mtsPartnerSource_(ref),h=source.h;
      if(!h['ссылка']||!h['преподаватель']||!h['дисциплина'])
        throw Error('Нужны «ссылка», «преподаватель», «дисциплина».');
      for(const p of source.rows){
        if(!p.key||mtsPartnerGet_(p,h,'ссылка'))continue;
        const matches=master.filter(m=>m.key===p.key&&
          (!mtsPartnerGet_(m,mh,MTS_PARTNERS.partnerName)||
           mtsPartnerNorm_(mtsPartnerGet_(m,mh,MTS_PARTNERS.partnerName))===
             mtsPartnerNorm_(ref.partnerName)));
        const label=ref.partnerName+', строка '+p.row+': '+p.key;
        if(matches.length>1)issues.push('Неоднозначно: '+label);
        else if(!matches.length)missing.push(label);
        else if(mtsPartnerGet_(matches[0],mh,'ссылка'))ready.push(label);
        else present.push(label);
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
  if(ref.sourceType==='xlsm')return false; // Cannot write into a partner-owned Excel file.
  const partner=SpreadsheetApp.openById(ref.tableId).getSheetByName(ref.sheetName);
  if(!partner)throw Error('Не найден лист партнёра '+ref.sheetName);
  const ph=mtsPartnerHeader_(partner);
  if(!ph['ссылка'])throw Error('У партнёра нет столбца «ссылка».');
  const candidates=mtsPartnerRows_(partner,ph).filter(p=>p.key===main.key);
  if(candidates.length!==1)
    throw Error('Нельзя однозначно сопоставить преподавателя и дисциплину у '+name+
      ': найдено '+candidates.length+' строк.');
  const p=candidates[0],cell=partner.getRange(p.row,ph['ссылка']);
  const old=cell.getDisplayValue().trim();
  if(old){
    if(mtsPartnerLink_(old)!==canonical)throw Error('У партнёра другая ссылка на встречу.');
    return true;
  }
  if(mtsPartnerLink_(sh.getRange(row,h['ссылка']).getDisplayValue())!==canonical)
    throw Error('Ссылка в основной таблице изменилась перед передачей партнёру.');
  cell.setValue(link);
  return true;
}
function mtsPartnerPlan_(opts){
  opts=opts||{};
  const dryRun=opts.dryRun!==false;
  const all=opts.scope!=='selected';
  const book=SpreadsheetApp.getActiveSpreadsheet();
  const mainName=PropertiesService.getScriptProperties().getProperty('MTS_MASTER_SHEET');
  if(!mainName)throw Error('Настройте свойство MTS_MASTER_SHEET: имя основного листа.');
  const main=book.getSheetByName(mainName);
  if(!main)throw Error('Не найден основной лист: '+mainName);
  const mh=mtsPartnerHeader_(main);
  for(const field of [...MTS_PARTNERS.fields,'ссылка',MTS_PARTNERS.partnerName])
    if(!mh[mtsPartnerNorm_(field)])throw Error('Отсутствует основной столбец '+field+
      '. При необходимости выполните «Настроить список партнёров».');
  const masters=mtsPartnerRows_(main,mh),byKey=new Map(),byLink=new Map(),conflicts=[];
  for(const m of masters){
    if(m.key){
      if(!byKey.has(m.key))byKey.set(m.key,[]);
      byKey.get(m.key).push(m);
    }
    try{m.link=mtsPartnerLink_(mtsPartnerGet_(m,mh,'ссылка'));}
    catch(e){conflicts.push('Основная строка '+m.row+': '+String(e.message||e));continue;}
    if(m.link){
      if(byLink.has(m.link))conflicts.push('Одинаковая ссылка в основном листе: '+m.link);
      else byLink.set(m.link,m);
    }
  }
  const selected=new Set();
  if(!all){
    if(SpreadsheetApp.getActiveSheet().getSheetId()!==main.getSheetId())throw Error('Выделите строки основного листа.');
    const ranges=SpreadsheetApp.getActiveRangeList()?.getRanges()||[SpreadsheetApp.getActiveRange()];
    ranges.forEach(r=>{for(let i=Math.max(2,r.getRow());i<=r.getLastRow();i++)selected.add(i);});
  }
  const items=[],partnerKeys=new Map(),partnerLinks=new Map(),claimed=new Map();
  for(const ref of mtsPartnerEntries_(book)){
    let sh,h,rows,readOnly;
    try {
      const source=mtsPartnerSource_(ref);
      ({sh,h,rows,readOnly}=source);
      for(const field of [...MTS_PARTNERS.fields.slice(0,2),'ссылка'])
        if(!h[mtsPartnerNorm_(field)])throw Error('Нет столбца '+field);
    }catch(e){conflicts.push('Партнёр '+ref.partnerName+': '+String(e.message||e));continue;}
    for(const r of rows){
      let link;
      try{link=mtsPartnerLink_(mtsPartnerGet_(r,h,'ссылка'));}
      catch(e){conflicts.push('Партнёр '+ref.partnerName+', строка '+r.row+': '+String(e.message||e));continue;}
      // Excel is read-only; meeting-less rows belong to the separate inventory check.
      if(readOnly&&!link)continue;
      if(!r.key&&!link)continue;
      const unique=ref.partnerId+'|'+r.row;
      // Composite fields are only a provisional identity while the link is absent.
      if(!link&&r.key){
        const key=ref.partnerId+'|'+r.key;
        if(partnerKeys.has(key))conflicts.push('Повтор пары преподаватель + дисциплина у партнёра '+ref.partnerName+': '+r.key);
        else partnerKeys.set(key,unique);
      }
      if(link){
        if(partnerLinks.has(link))conflicts.push('Одна ссылка в нескольких партнёрских строках: '+link);
        else partnerLinks.set(link,unique);
      }
      let m=link?byLink.get(link)||null:null;
      if(link&&!m){
        conflicts.push('Партнёр '+ref.partnerName+', строка '+r.row+
          ': ссылка не найдена в основной таблице — проверьте привязку вручную.');
        continue;
      }
      if(!link&&r.key){
        const candidates=(byKey.get(r.key)||[]).filter(candidate=>{
          const name=mtsPartnerNorm_(mtsPartnerGet_(candidate,mh,MTS_PARTNERS.partnerName));
          return !name||name===mtsPartnerNorm_(ref.partnerName);
        });
        if(candidates.length>1){
          conflicts.push('Неоднозначное первичное сопоставление у '+ref.partnerName+
            ': '+r.key+'. Нужна ссылка на встречу.');continue;
        }
        m=candidates[0]||null;
      }
      if(m){
        const existing=mtsPartnerNorm_(mtsPartnerGet_(m,mh,MTS_PARTNERS.partnerName));
        if(existing&&existing!==mtsPartnerNorm_(ref.partnerName)){
          conflicts.push('Ссылка или строка '+m.row+' привязана к другому партнёру.');continue;
        }
        if(claimed.has(m.row)){
          conflicts.push('Несколько партнёрских строк претендуют на основную строку '+m.row);continue;
        }
        claimed.set(m.row,unique);
      }
      // Ordinary synchronization only processes already-created meetings.
      // Missing links and absent teacher+subject pairs have a separate check.
      if(!m||!m.link)continue;
      if(!all&&!selected.has(m.row))continue;
      items.push({p:r,ph:h,m,ref,source:unique,link,readOnly});
    }
  }
  const prop=PropertiesService.getScriptProperties();
  const cursorKey=dryRun?'MTS_SYNC_PREVIEW_CURSOR':'MTS_SYNC_APPLY_CURSOR';
  const from=all?Math.max(0,Number(prop.getProperty(cursorKey)||0)):0;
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
      for(const field of MTS_PARTNERS.fields.concat(MTS_PARTNERS.optional)){
        if(!ph[mtsPartnerNorm_(field)])continue;
        const source=mtsPartnerGet_(p,ph,field);
        const dest=mtsPartnerGet_(m,mh,field);
        if(field==='почта преподавателя'&&p.contactEmails){
          if(p.contactEmails.length&&
             !mtsXlsmEmails_(dest).some(email=>p.contactEmails.includes(email)))
            ops.push({side:'master',field,value:p.contactEmails[0]});
          continue;
        }
        // Empty partner values cannot erase master data.
        if(source&&source!==dest)ops.push({side:'master',field,value:source});
      }
      const masterLink=mtsPartnerGet_(m,mh,'ссылка');
      if(masterLink&&!link&&!item.readOnly)ops.push({side:'partner',field:'ссылка',value:masterLink});
      else if(masterLink&&link&&mtsPartnerLink_(masterLink)!==link)
        conflicts.push('Разные ссылки на встречу: '+p.key);
    }
    if(ops.length)plan.push({item,ops});
  }
  return {dryRun,scope:all?'all':'selected',main,mh,items,from,next:all&&from+window.length<items.length?from+window.length:null,
    scanned:window.length,allCount:items.length,plan,conflicts,cursorKey};
}
function mtsPartnerRun_(opts){
  opts=opts||{};
  const dryRun=opts.dryRun!==false;
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(30000))throw Error('Другая синхронизация выполняется.');
  try{
    const plan=mtsPartnerPlan_(opts);
    const report={dryRun,scope:plan.scope,scanned:plan.scanned,total:plan.allCount,planned:plan.plan.length,
      applied:0,created:0,conflicts:plan.conflicts,next:plan.next};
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
        const cell=p.sh.getRange(p.row,ph[mtsPartnerNorm_(op.field)]);
        if(String(cell.getDisplayValue()||'').trim())throw Error('Ссылка у партнёра изменилась в строке '+p.row);
        cell.setValue(op.value);report.applied++;
      }
    }
    if(plan.scope==='all'){
      const p=PropertiesService.getScriptProperties();
      if(plan.next!=null)p.setProperty(plan.cursorKey,String(plan.next));
      else p.deleteProperty(plan.cursorKey);
    }
    return report;
  }finally{lock.releaseLock();}
}
function mtsPartnerShow_(r){return [
  'Проверено: '+r.scanned+' из '+r.total,'Планируемых действий: '+r.planned,
  'Изменено ячеек/строк: '+r.applied,'Новых строк: '+r.created,
  'Конфликтов: '+r.conflicts.length,r.next==null?'Конец диапазона':'Продолжение с позиции '+r.next,
  r.conflicts.slice(0,12).join('\n')
].filter(Boolean).join('\n');}
function mtsPartnersPreviewAll(){const r=mtsPartnerRun_({dryRun:true,scope:'all'});Logger.log(JSON.stringify(r));SpreadsheetApp.getUi().alert(mtsPartnerShow_(r));}
function mtsPartnersPreviewSelected(){const r=mtsPartnerRun_({dryRun:true,scope:'selected'});Logger.log(JSON.stringify(r));SpreadsheetApp.getUi().alert(mtsPartnerShow_(r));}
function mtsPartnersApplyAll(){
  const ui=SpreadsheetApp.getUi(),pre=mtsPartnerRun_({dryRun:true,scope:'all'});
  if(pre.conflicts.length){ui.alert(mtsPartnerShow_(pre));return;}
  if(ui.alert('Синхронизация','Применить изменения порции? '+pre.planned+' объектов.',ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
  const result=mtsPartnerRun_({dryRun:false,scope:'all'});
  Logger.log(JSON.stringify(result));ui.alert(mtsPartnerShow_(result));
}
