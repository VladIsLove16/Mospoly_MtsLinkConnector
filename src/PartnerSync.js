/**
 * PartnerSync.js — partner data -> master, meeting links -> partner.
 *
 * Master sheet: Script Property MTS_MASTER_SHEET.
 * Registry "МТС Партнёры": таблица | лист | активен (optional).
 * Stable matching: "ID связи" first, then unique (teacher, subject).
 * Safe by default: preview, protected link conflicts, idempotent batch cursor.
 * No destructive edits and no removal of a partner's content.
 */
const MTS_PARTNERS=Object.freeze({
  registry:'МТС Партнёры',id:'ID связи',
  fields:['дисциплина','преподаватель','почта преподавателя','почта менеджеров преподавателя'],
  optional:['менеджеры','менеджер'],
  batch:120,maxMs:210000
});
function mtsPartnerNorm_(v){return String(v==null?'':v).replace(/\u00a0/g,' ').replace(/ё/gi,'е').replace(/\s+/g,' ').trim().toLowerCase();}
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
    .map((values,i)=>({sh,row:i+2,values,key:'',id:''})).map(r=>{
      r.key=mtsPartnerKey_(r,h);r.id=mtsPartnerGet_(r,h,MTS_PARTNERS.id);return r;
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
  if(!h['таблица']||!h['лист'])throw Error('В реестре нужны заголовки «таблица» и «лист».');
  const entries=[];
  for(const r of mtsPartnerRows_(sh,h)){
    const url=mtsPartnerGet_(r,h,'таблица');
    const name=mtsPartnerGet_(r,h,'лист');
    const active=mtsPartnerNorm_(mtsPartnerGet_(r,h,'активен')||'да');
    if(!url||!name||['нет','false','0','отключен'].includes(active))continue;
    const idMatch=/\/spreadsheets\/d\/([a-zA-Z0-9_-]+)/.exec(url);
    entries.push({id:idMatch?idMatch[1]:url,name});
  }
  return entries;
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
  for(const field of [...MTS_PARTNERS.fields,'ссылка'])
    if(!mh[mtsPartnerNorm_(field)])throw Error('Отсутствует основной столбец '+field);
  const masters=mtsPartnerRows_(main,mh),byKey=new Map(),byId=new Map(),conflicts=[];
  for(const m of masters){
    if(!m.key)continue;
    if(byKey.has(m.key))conflicts.push('Дубли ключа в основном листе: '+m.key);
    else byKey.set(m.key,m);
    if(m.id){if(byId.has(m.id))conflicts.push('Дубли ID связи в основном листе: '+m.id);else byId.set(m.id,m);}
  }
  const selected=new Set();
  if(!all){
    if(SpreadsheetApp.getActiveSheet().getSheetId()!==main.getSheetId())throw Error('Выделите строки основного листа.');
    const ranges=SpreadsheetApp.getActiveRangeList()?.getRanges()||[SpreadsheetApp.getActiveRange()];
    ranges.forEach(r=>{for(let i=Math.max(2,r.getRow());i<=r.getLastRow();i++)selected.add(i);});
  }
  const items=[],partnerKeys=new Map(),partnerIds=new Map();
  for(const ref of mtsPartnerEntries_(book)){
    let sh,h,rows;
    try {
      sh=SpreadsheetApp.openById(ref.id).getSheetByName(ref.name);
      if(!sh)throw Error('Нет листа '+ref.name);
      h=mtsPartnerHeader_(sh);
      for(const field of [...MTS_PARTNERS.fields.slice(0,2),'ссылка'])
        if(!h[mtsPartnerNorm_(field)])throw Error('Нет столбца '+field);
      rows=mtsPartnerRows_(sh,h);
    }catch(e){conflicts.push('Партнёр '+ref.name+': '+String(e.message||e));continue;}
    for(const r of rows){
      if(!r.key)continue;
      const unique=ref.id+'|'+ref.name+'|'+r.row;
      if(partnerKeys.has(r.key))conflicts.push('Одинаковый ключ в нескольких строках партнёров: '+r.key+' ('+partnerKeys.get(r.key)+' / '+unique+')');
      else partnerKeys.set(r.key,unique);
      if(r.id){if(partnerIds.has(r.id))conflicts.push('Повтор ID связи у партнёров: '+r.id);else partnerIds.set(r.id,unique);}
      const m=r.id?byId.get(r.id)||byKey.get(r.key):byKey.get(r.key);
      if(r.id&&!m){conflicts.push('Потеряна основная строка для ID связи '+r.id+' — не создавать дубликат.');continue;}
      if(m&&r.id&&m.id&&r.id!==m.id)conflicts.push('Несовпадение ID связи: '+r.key);
      if(m&&m.id&&byId.has(m.id)&&byId.get(m.id)!==m)conflicts.push('Неоднозначный ID: '+r.key);
      if(!all&&(!m||!selected.has(m.row)))continue;
      items.push({p:r,ph:h,m,source:unique});
    }
  }
  const prop=PropertiesService.getScriptProperties();
  const cursorKey=dryRun?'MTS_SYNC_PREVIEW_CURSOR':'MTS_SYNC_APPLY_CURSOR';
  const from=all?Math.max(0,Number(prop.getProperty(cursorKey)||0)):0;
  const window=items.slice(from,from+MTS_PARTNERS.batch);
  const plan=[],assignedMaster=new Set();
  for(const item of window){
    const {p,ph,m}=item;
    if(m){
      if(assignedMaster.has(m.row)){conflicts.push('Несколько партнёров претендуют на основную строку '+m.row);continue;}
      assignedMaster.add(m.row);
    }
    const ops=[];
    if(m){
      for(const field of MTS_PARTNERS.fields.concat(MTS_PARTNERS.optional)){
        if(!ph[mtsPartnerNorm_(field)])continue;
        const source=mtsPartnerGet_(p,ph,field);
        const dest=mtsPartnerGet_(m,mh,field);
        // Empty partner values cannot erase master data.
        if(source&&source!==dest)ops.push({side:'master',field,value:source});
      }
      const link=mtsPartnerGet_(m,mh,'ссылка');
      const partnerLink=mtsPartnerGet_(p,ph,'ссылка');
      if(link&&!partnerLink)ops.push({side:'partner',field:'ссылка',value:link});
      else if(link&&partnerLink&&link!==partnerLink)conflicts.push('Разные ссылки на встречу: '+p.key);
      else if(!link&&partnerLink)conflicts.push('Ссылка только у партнёра: '+p.key+' — сначала привяжите её вручную.');
      if(p.id&&m.id&&p.id!==m.id)conflicts.push('Конфликт технических ID: '+p.key);
      if(!p.id||!m.id)ops.push({side:'ids',value:p.id||m.id||''});
    }else{
      // Missing match means a new master row, not a silent edit of another meeting.
      ops.push({side:'append'});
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
    const mainId=mtsPartnerAddColumn_(main,mh,MTS_PARTNERS.id);
    for(const e of plan.plan)for(const field of MTS_PARTNERS.optional){
      if(e.item.ph[mtsPartnerNorm_(field)]&&mtsPartnerGet_(e.item.p,e.item.ph,field))
        mtsPartnerAddColumn_(main,mh,field);
    }
    for(const entry of plan.plan){
      const {p,ph,m}=entry.item,partnerId=mtsPartnerAddColumn_(p.sh,ph,MTS_PARTNERS.id);
      const id=p.id||(m&&m.id)||Utilities.getUuid();
      if(!m){
        const values=new Array(main.getLastColumn()).fill('');
        for(const field of MTS_PARTNERS.fields.concat(MTS_PARTNERS.optional)){
          const col=mh[mtsPartnerNorm_(field)];
          if(col)values[col-1]=mtsPartnerGet_(p,ph,field);
        }
        values[mainId-1]=id;
        main.appendRow(values);report.created++;report.applied++;
      }else{
        for(const op of entry.ops.filter(o=>o.side==='master')){
          const cell=main.getRange(m.row,mh[mtsPartnerNorm_(op.field)]);
          // Refuse to write if data changed after preview, rather than silently overwriting.
          if(String(cell.getDisplayValue()||'').trim()!==mtsPartnerGet_(m,mh,op.field))
            throw Error('Данные изменились в основной таблице, строка '+m.row+'. Повторите синхронизацию.');
          cell.setValue(op.value);report.applied++;
        }
        if(!m.id){main.getRange(m.row,mainId).setValue(id);report.applied++;}
      }
      if(!p.id){p.sh.getRange(p.row,partnerId).setValue(id);report.applied++;}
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
