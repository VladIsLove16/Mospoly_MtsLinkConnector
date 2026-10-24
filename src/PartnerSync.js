/**
 * PartnerSync.js — безопасная синхронизация партнёрских Google Таблиц.
 * Таблица "МТС Партнёры": столбцы "таблица" (ID/URL), "лист" (имя), "активен" (да/нет).
 * Script Property MTS_MASTER_SHEET: название листа основной таблицы.
 * Данные преподавателя/дисциплины/почт: партнёр -> основная таблица.
 * Ссылка: основная таблица -> партнёр. Ни при каких обстоятельствах не стирает заполненные конфликты.
 * Важно: ключ ФИО+дисциплина неустойчив при изменении этих полей.
 * Для неизменных связей после первой синхронизации используйте "ID связи" в обеих таблицах.
 */
const MTS_PARTNERS = Object.freeze({
  registry:'МТС Партнёры',
  id:'ID связи',
  fields:['дисциплина','преподаватель','почта преподавателя',
          'почта менеджеров преподавателя','ссылка'],
  maxRowsPerRun:250,
  maxRunMs:210000
});
function mtsPartnerNorm_(s) {return String(s == null?'':s).replace(/\u00a0/g,' ').replace(/ё/gi,'е').replace(/\s+/g,' ').trim().toLowerCase();}
function mtsPartnerHead_(sh) {
  const a=sh.getRange(1,1,1,Math.max(1,sh.getLastColumn())).getDisplayValues()[0];
  const out={};a.forEach((x,i)=>{const k=mtsPartnerNorm_(x);if(k){if(out[k])throw Error('Дублирован заголовок '+x+' в '+sh.getName());out[k]=i+1;}});return out;
}
function mtsPartnerCol_(sh,head,key,create) {
  const k=mtsPartnerNorm_(key);
  if(head[k])return head[k];
  if(!create)return 0;
  const next=sh.getLastColumn()+1;
  if(next>sh.getMaxColumns())sh.insertColumnAfter(sh.getMaxColumns());
  sh.getRange(1,next).setValue(key);head[k]=next;return next;
}
function mtsPartnerKey_(row,h) {
  const get=k=>mtsPartnerNorm_(row[(h[mtsPartnerNorm_(k)]||0)-1]||'');
  return get('преподаватель')+'|'+get('дисциплина');
}
function mtsPartnerData_(sh,h) {
  if(sh.getLastRow()<2)return [];
  return sh.getRange(2,1,sh.getLastRow()-1,sh.getLastColumn()).getDisplayValues().map((v,i)=>({row:i+2,v,key:mtsPartnerKey_(v,h),id:String(v[(h[mtsPartnerNorm_(MTS_PARTNERS.id)]||0)-1]||'').trim()}));
}
function mtsPartnerRegistry_() {
  const book=SpreadsheetApp.getActiveSpreadsheet();
  const sh=book.getSheetByName(MTS_PARTNERS.registry);
  if(!sh)throw Error('Создайте лист «МТС Партнёры»: таблица | лист | активен.');
  const h=mtsPartnerHead_(sh);
  if(!h['таблица']||!h['лист'])throw Error('Нужны столбцы «таблица» и «лист» на листе «МТС Партнёры».');
  return mtsPartnerData_(sh,h).filter(r=>{
    const active=h['активен']?mtsPartnerNorm_(r.v[h['активен']-1]):'да';
    return !['нет','false','0','отключен'].includes(active)&&r.v[h['таблица']-1];
  }).map(r=>({url:r.v[h['таблица']-1],name:r.v[h['лист']-1]}));
}
function mtsPartnerSourceId_(v) {
  const s=String(v||'').trim();
  const m=/\/spreadsheets\/d\/([a-zA-Z0-9_-]+)/.exec(s);
  return m?m[1]:s;
}
function mtsPartnerRun_(options) {
  options=options||{};
  const dryRun=options.dryRun!==false;
  const scope=options.scope||'all';
  const book=SpreadsheetApp.getActiveSpreadsheet();
  const mainName=PropertiesService.getScriptProperties().getProperty('MTS_MASTER_SHEET');
  if(!mainName)throw Error('Укажи MTS_MASTER_SHEET в свойствах скрипта (основной лист).');
  const main=book.getSheetByName(mainName);
  if(!main)throw Error('Не найден основной лист '+mainName);
  if(main.getName()===MTS_PARTNERS.registry||main.getName()===MTS_REC.sheetName)throw Error('Выбран служебный лист.');
  const mh=mtsPartnerHead_(main);
  for(const f of MTS_PARTNERS.fields.slice(0,4))if(!mh[mtsPartnerNorm_(f)])throw Error('Нет столбца «'+f+'» в основном листе.');
  if(!mh['ссылка'])throw Error('Нет столбца «ссылка» в основном листе.');
  const report={dryRun,compared:0,planned:0,applied:0,conflicts:[],errors:[],unmatched:[],processedPartners:0};
  let mainRows=mtsPartnerData_(main,mh);
  const started=Date.now();
  const selected=scope==='selected'?new Set((SpreadsheetApp.getActiveRangeList()?.getRanges()||[]).flatMap(r=>Array.from({length:r.getNumRows()},(_,i)=>r.getRow()+i))):null;
  const seenMain=new Set();
  // Block accidental duplicates before any mutations.
  const idxKey=new Map(),idxId=new Map();
  for(const r of mainRows) {
    if(!r.key||r.key==='|')continue;
    if(idxKey.has(r.key)){report.conflicts.push('Дубли ключа в основной таблице: строки '+idxKey.get(r.key).row+' и '+r.row);seenMain.add(r.key);}
    else idxKey.set(r.key,r);
    if(r.id){if(idxId.has(r.id))report.conflicts.push('Дубли ID связи в основном листе: '+r.id);else idxId.set(r.id,r);}
  }
  const changes=[];
  for(const reg of mtsPartnerRegistry_()) {
    if(Date.now()-started>MTS_PARTNERS.maxRunMs||report.compared>=MTS_PARTNERS.maxRowsPerRun)break;
    try {
      const pbook=SpreadsheetApp.openById(mtsPartnerSourceId_(reg.url));
      const sh=pbook.getSheetByName(String(reg.name).trim());
      if(!sh)throw Error('Не найден лист '+reg.name);
      const ph=mtsPartnerHead_(sh);
      if(!ph['дисциплина']||!ph['преподаватель']||!ph['ссылка'])throw Error('Нет базовых столбцов на листе '+reg.name);
      const partnerRows=mtsPartnerData_(sh,ph);
      const partnerKeys=new Set();
      for(const p of partnerRows) {
        if(report.compared>=MTS_PARTNERS.maxRowsPerRun||Date.now()-started>MTS_PARTNERS.maxRunMs)break;
        if(!p.key||p.key==='|')continue;
        if(partnerKeys.has(p.key)){report.conflicts.push('Повтор ключа в '+reg.name+': '+p.key);continue;}
        partnerKeys.add(p.key);
        let target=(p.id&&idxId.get(p.id))||idxKey.get(p.key);
        if(!target){report.unmatched.push(reg.name+' строка '+p.row+': '+p.key);continue;}
        if(seenMain.has(target.key)){report.conflicts.push('Неоднозначная строка '+p.key);continue;}
        if(selected&&!selected.has(target.row))continue;
        if(p.id&&target.id&&p.id!==target.id){report.conflicts.push('Несовпадение ID связи: '+p.key);continue;}
        report.compared++;
        // Nonblank differing source values are flagged; never silently overwrite.
        for(const f of MTS_PARTNERS.fields.slice(0,4)) {
          const colP=ph[mtsPartnerNorm_(f)],colM=mh[mtsPartnerNorm_(f)];
          if(!colP||!colM)continue;
          const pv=String(p.v[colP-1]||'').trim(),mv=String(target.v[colM-1]||'').trim();
          if(pv&&mv&&mtsPartnerNorm_(pv)!==mtsPartnerNorm_(mv))report.conflicts.push(f+' '+p.key+': партнёр="'+pv+'", основная="'+mv+'"');
          else if(pv&&!mv)changes.push({sh:main,row:target.row,col:colM,value:pv,what:f});
        }
        const pLink=String(p.v[ph['ссылка']-1]||'').trim(),mLink=String(target.v[mh['ссылка']-1]||'').trim();
        if(mLink&&!pLink)changes.push({sh,row:p.row,col:ph['ссылка'],value:mLink,what:'ссылка'});
        else if(mLink&&pLink&&mLink!==pLink)report.conflicts.push('Разные ссылки для '+p.key);
        else if(!mLink&&pLink)report.conflicts.push('У партнёра ссылка есть, у нас нет: '+p.key);
      }
      report.processedPartners++;
    } catch(e) {report.errors.push(reg.name+': '+String(e.message||e));}
  }
  // Allow independent safe fills; never execute if duplicates in the master key index.
  report.planned=changes.length;
  if(!dryRun){
    const lock=LockService.getScriptLock();if(!lock.tryLock(30000))throw Error('Занята синхронизация');
    try {
      for(const c of changes){
        const cell=c.sh.getRange(c.row,c.col);
        if(!String(cell.getDisplayValue()||'').trim()){cell.setValue(c.value);report.applied++;}
        else report.conflicts.push('Ячейка заполнена после проверки: '+c.sh.getName()+'!'+c.row+':'+c.col);
      }
    }finally{lock.releaseLock();}
  }
  return report;
}
function mtsPartnersPreviewAll(){const result=mtsPartnerRun_({dryRun:true});Logger.log(JSON.stringify(result));SpreadsheetApp.getUi().alert(JSON.stringify(result,null,2).slice(0,10000));}
function mtsPartnersApplyAll(){const ui=SpreadsheetApp.getUi();const r=mtsPartnerRun_({dryRun:true});if(r.errors.length||r.conflicts.length){ui.alert('Есть конфликты или ошибки. Исправьте их до применения.\n'+JSON.stringify(r).slice(0,8000));return;}if(ui.alert('Синхронизация', 'Заполнить '+r.planned+' пустых ячеек?',ui.ButtonSet.YES_NO)!==ui.Button.YES)return;ui.alert(JSON.stringify(mtsPartnerRun_({dryRun:false}),null,2).slice(0,10000));}
function mtsPartnersPreviewSelected(){const r=mtsPartnerRun_({dryRun:true,scope:'selected'});SpreadsheetApp.getUi().alert(JSON.stringify(r,null,2).slice(0,10000));}
