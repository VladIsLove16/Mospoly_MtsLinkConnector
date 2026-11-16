/**
 * MTS recording viewer URL reconciliation (NOT MP4/convert links).
 *
 * Phase 1: independent, read-only scan of every registered record by exact
 * numeric record ID + permanent session ID, to an auxiliary audit sheet.
 * Phase 2: separately approved application of ONLY distinct, freshly
 * reverified API links, after logging the original URL.
 *
 * The original record-new page is NOT specific to one file in a permanent
 * meeting. Build only the verified /record-file/{recordID} tail when GET
 * /records returns exact record ID and session matching the sheet.
 * NEVER invent or replace "record-new/{...}" from the record ID.
 * NEVER publish/share any record or alter conversion/Yandex state.
 */
const MTS_REC_VIEW_AUDIT=Object.freeze({
  sheet:'МТС Проверка ссылок',
  headers:['Строка','ID записи','ID сессии','Дата записи','Ссылка в таблице',
    'Ссылка из API','Результат','Примечание'],
  scanKey:'MTS_REC_VIEW_SCAN_V1',
  reportKey:'MTS_REC_VIEW_REPORT_V1',
  applyKey:'MTS_REC_VIEW_APPLY_V1',
  scanHandler:'mtsRecViewerAuditContinue',
  applyHandler:'mtsRecViewerApplyContinue',
  maxMs:210000,
  marginMs:16000,
  chunk:50
});
function mtsRecViewerProps_(){return PropertiesService.getScriptProperties();}
function mtsRecViewerHash_(value){
  return Utilities.base64EncodeWebSafe(Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,JSON.stringify(value)));
}
function mtsRecViewerRunId_(){return 'mts-view-links-'+Utilities.getUuid();}
function mtsRecViewerSheet_(create){
  const book=SpreadsheetApp.getActiveSpreadsheet();
  let sh=book.getSheetByName(MTS_REC_VIEW_AUDIT.sheet);
  if(!sh&&create)sh=book.insertSheet(MTS_REC_VIEW_AUDIT.sheet);
  if(!sh)throw Error('Нет листа проверки ссылок. Сначала запустите сверку.');
  if(create){
    sh.clear();
    sh.getRange(1,1,1,MTS_REC_VIEW_AUDIT.headers.length)
      .setValues([MTS_REC_VIEW_AUDIT.headers]);
    sh.setFrozenRows(1);
  }else{
    const headings=sh.getRange(1,1,1,MTS_REC_VIEW_AUDIT.headers.length)
      .getDisplayValues()[0];
    if(headings.some((x,i)=>x!==MTS_REC_VIEW_AUDIT.headers[i]))
      throw Error('Заголовки «МТС Проверка ссылок» изменены.');
  }
  return sh;
}
function mtsRecViewerIsoDate_(text){
  const raw=String(text||'').trim();
  let m=/^(\d{4})-(\d{2})-(\d{2})/.exec(raw);
  if(!m){
    m=/^(\d{2})\.(\d{2})\.(\d{4})/.exec(raw);
    if(!m)return '';
    m=[null,m[3],m[2],m[1]];
  }
  const yyyy=Number(m[1]),month=Number(m[2]),day=Number(m[3]);
  const d=new Date(Date.UTC(yyyy,month-1,day));
  if(d.getUTCFullYear()!==yyyy||d.getUTCMonth()!==month-1||
     d.getUTCDate()!==day)return '';
  return String(m[1]).padStart(4,'0')+'-'+m[2]+'-'+m[3];
}
function mtsRecViewerFind_(id,session,date){
  if(!/^\d+$/.test(String(id||''))||!/^\d+$/.test(String(session||'')))
    return {kind:'data',reason:'Нет числового ID записи или сессии',url:''};
  const from=mtsRecViewerIsoDate_(date);
  if(!from)return {kind:'data',reason:'Дата записи не распознана',url:''};
  const uri='records?from='+encodeURIComponent(from+' 00:00:00')+
    '&id='+encodeURIComponent(id)+'&limit=10';
  const items=mtsRoomsItems_(mtsRoomsApi_('get',uri));
  const matched=items.filter(r=>String(r&&r.id||'')===String(id)&&
    String(r&&r.eventSession&&r.eventSession.id||'')===String(session));
  if(matched.length!==1)return {kind:'notfound',url:'',
    reason:matched.length>1?'API вернул несколько объектов с тем же ID':
      'API не подтвердил ID записи и sessionId'};
  const raw=matched[0].link||
    (matched[0].record&&matched[0].record.link)||'';
  const diagnostics={};
  const url=mtsRecSpecificViewerUrl_(matched[0],diagnostics);
  if(!url)return {kind:raw?'invalid-url':'no-url',url:'',
    reason:diagnostics.reason||'Не удалось определить ссылку конкретной записи.'};
  return {kind:'ok',url,reason:''};
}
function mtsRecViewerCols_(sh){
  const c=mtsRecColumns_(sh),cols={};
  for(const name of ['ID записи','ID сессии','Дата записи','МТС: просмотр записи']){
    const index=c[mtsRoomsNormalize_(name)];
    if(!index)throw Error('Нет столбца «'+name+'» на листе «МТС Записи».');
    cols[name]=index-1;
  }
  return cols;
}
function mtsRecViewerRow_(values,col){
  const get=n=>String(values[col[n]]==null?'':values[col[n]]).trim();
  return {id:get('ID записи'),session:get('ID сессии'),
    date:get('Дата записи'),saved:get('МТС: просмотр записи')};
}
function mtsRecViewerAudit_(state,status,note,id){
  if(typeof mtsAuditWrite_!=='function')return false;
  try{return !!mtsAuditWrite_(new Date(),state.runId,
    'ссылки онлайн-записей',status,String(note||'').slice(0,650),
    'Сверка ссылок МТС',String(id||''),'','просмотр онлайн-записи');}
  catch(e){
    Logger.log('Сверка ссылок МТС: журнал недоступен: '+String(e.message||e));
    return false;
  }
}
function mtsRecViewerTriggerClear_(handler){
  for(const t of ScriptApp.getProjectTriggers())
    if(t.getHandlerFunction()===handler)ScriptApp.deleteTrigger(t);
}
function mtsRecViewerTrigger_(handler){
  if(ScriptApp.getProjectTriggers().some(t=>t.getHandlerFunction()===handler))return;
  ScriptApp.newTrigger(handler).timeBased().after(60000).create();
}
function mtsRecViewerState_(key){
  const raw=mtsRecViewerProps_().getProperty(key);
  if(!raw)return null;
  let s;
  try{s=JSON.parse(raw);}catch(_){throw Error('Повреждён курсор сверки ссылок МТС.');}
  if(!s||s.version!==1||!s.runId||!Number.isSafeInteger(s.next)||
     s.next<2||!Number.isSafeInteger(s.lastRow)||s.lastRow<1||
     !Number.isSafeInteger(s.sheetId)||!s.stats)
    throw Error('Неверный курсор сверки ссылок МТС.');
  return s;
}
function mtsRecViewerRows_(report,lastRow){
  if(lastRow<=1)return [];
  return report.getRange(2,1,lastRow-1,MTS_REC_VIEW_AUDIT.headers.length)
    .getDisplayValues();
}
function mtsRecViewerFinalize_(state,report){
  const rows=mtsRecViewerRows_(report,state.lastRow),
    apiLinks=new Map(),ids=new Map(),savedLinks=new Map();
  function add(map,key,id){
    if(!key)return;
    if(!map.has(key))map.set(key,new Set());
    map.get(key).add(id);
  }
  for(const row of rows){
    const id=String(row[1]||'').trim();
    add(ids,id,String(row[0]||''));
    if(String(row[6])==='API OK')add(apiLinks,String(row[5]),id);
    add(savedLinks,String(row[4]),id);
  }
  const stats={scanned:rows.length,matched:0,replace:0,duplicateApi:0,
    duplicateSaved:0,notfound:0,noUrl:0,invalidUrl:0,invalid:0,error:0};
  const updates=[];
  for(const row of rows){
    const id=String(row[1]||''),saved=String(row[4]||''),
      apiUrl=String(row[5]||''),raw=String(row[6]||''),
      comment=String(row[7]||'');
    let status=raw,note=comment;
    if(ids.get(id)?.size>1){
      status='ДУБЛЬ ID';note='Одинаковый ID записи в нескольких строках';
      stats.invalid++;
    }
    else if(raw==='API OK'){
      if(apiLinks.get(apiUrl)?.size>1){
        status='ДУБЛЬ API';
        note='API возвращает один URL для разных ID записи: '+
          [...apiLinks.get(apiUrl)].slice(0,12).join(', ');
        stats.duplicateApi++;
      }else if(saved===apiUrl){status='СОВПАДАЕТ';stats.matched++;}
      else{status='ОБНОВИТЬ';stats.replace++;}
    }else if(raw==='НЕ НАЙДЕНО')stats.notfound++;
    else if(raw==='НЕТ ССЫЛКИ API')stats.noUrl++;
    else if(raw==='ССЫЛКА API ОТКЛОНЕНА')stats.invalidUrl++;
    else if(raw==='ОШИБКА API')stats.error++;
    else stats.invalid++;
    if(saved&&savedLinks.get(saved)?.size>1){
      stats.duplicateSaved++;
      note=(note?note+'; ':'')+'Сохранённый URL повторяется у '+
        savedLinks.get(saved).size+' записей';
    }
    updates.push([status,note.slice(0,500)]);
  }
  if(updates.length)report.getRange(2,7,updates.length,2).setValues(updates);
  state.stats=stats;
  return {
    version:1,runId:state.runId,recordingsSheetId:state.sheetId,
    reportSheetId:report.getSheetId(),lastRow:state.lastRow,
    reportFingerprint:mtsRecViewerHash_(mtsRecViewerRows_(report,state.lastRow)),
    at:new Date().toISOString(),stats
  };
}
function mtsRecViewerScanRun_(continued){
  const prop=mtsRecViewerProps_(),lock=LockService.getScriptLock();
  if(!lock.tryLock(20000))throw Error('Другая операция уже выполняется.');
  let state=null;
  try{
    if(continued)mtsRecViewerTriggerClear_(MTS_REC_VIEW_AUDIT.scanHandler);
    state=mtsRecViewerState_(MTS_REC_VIEW_AUDIT.scanKey);
    if(!state)return {skipped:true};
    const sh=mtsRecSheet_(),report=mtsRecViewerSheet_(false);
    if(sh.getSheetId()!==state.sheetId||
       report.getSheetId()!==state.reportSheetId)
      throw Error('Лист записей или сверки ссылок был заменён.');
    const cols=mtsRecViewerCols_(sh),stop=Date.now()+
      MTS_REC_VIEW_AUDIT.maxMs;
    let processed=0,blocked=false;
    while(state.next<=state.lastRow&&Date.now()<stop-MTS_REC_VIEW_AUDIT.marginMs){
      if(state.next>sh.getLastRow())
        throw Error('Основной лист записей сократился: повторите сверку.');
      const end=Math.min(state.lastRow,sh.getLastRow(),
        state.next+MTS_REC_VIEW_AUDIT.chunk-1);
      const data=sh.getRange(state.next,1,end-state.next+1,sh.getLastColumn())
        .getDisplayValues();
      for(const values of data){
        if(Date.now()>=stop-MTS_REC_VIEW_AUDIT.marginMs)break;
        const row=state.next,r=mtsRecViewerRow_(values,cols);
        let result;
        try{result=mtsRecViewerFind_(r.id,r.session,r.date);}
        catch(e){
          const code=Number(e&&e.httpCode)||0;
          result={kind:'error',url:'',httpCode:code,
            reason:'API HTTP '+(code||'?')+': '+String(e.message||e).slice(0,130)};
        }
        if(result.kind==='error'&&[401,403,429].includes(result.httpCode)){
          blocked=true;
          mtsRecViewerAudit_(state,'ошибка','Строка '+row+
            ': проверка API остановлена: '+result.reason,r.id);
          break;
        }
        const status={ok:'API OK',data:'НЕПОЛНЫЕ ДАННЫЕ',
          notfound:'НЕ НАЙДЕНО','no-url':'НЕТ ССЫЛКИ API',
          'invalid-url':'ССЫЛКА API ОТКЛОНЕНА',
          error:'ОШИБКА API'}[result.kind]||'ОШИБКА API';
        report.getRange(row,1,1,8).setValues([[
          row,r.id,r.session,r.date,r.saved,result.url||'',
          status,result.reason||''
        ]]);
        state.next++;processed++;
        prop.setProperty(MTS_REC_VIEW_AUDIT.scanKey,JSON.stringify(state));
      }
      if(blocked)break;
    }
    let complete=state.next>state.lastRow,summary='';
    if(complete){
      const outcome=mtsRecViewerFinalize_(state,report);
      prop.setProperty(MTS_REC_VIEW_AUDIT.reportKey,JSON.stringify(outcome));
      prop.deleteProperty(MTS_REC_VIEW_AUDIT.scanKey);
      mtsRecViewerTriggerClear_(MTS_REC_VIEW_AUDIT.scanHandler);
      const s=outcome.stats;
      summary='Проверено '+s.scanned+' строк; совпало: '+s.matched+
        '; можно исправить: '+s.replace+
        '; повторяющихся URL в таблице: '+s.duplicateSaved+
        '; повторяющихся URL в ответе API: '+s.duplicateApi+
        '; не найдено: '+s.notfound+
        '; без ссылки API: '+s.noUrl+
        '; неподдерживаемых ссылок API: '+s.invalidUrl+
        '; ошибки API: '+s.error+
        '; неполные/повторяющиеся ID: '+s.invalid;
    }else{
      summary='Сверено '+(state.next-2)+' из '+(state.lastRow-1)+
        ' строк'+(blocked?'; остановлено из-за доступа к API':
        '; продолжение запланировано');
      if(!blocked)mtsRecViewerTrigger_(MTS_REC_VIEW_AUDIT.scanHandler);
    }
    mtsRecViewerAudit_(state,complete?'завершено':
      blocked?'ошибка':'продолжение',summary);
    if(!continued)SpreadsheetApp.getUi().alert('Сверка ссылок МТС Линк',
      summary+'\nПодробности: лист «'+MTS_REC_VIEW_AUDIT.sheet+'». '+
      'Ссылки исходной таблицы НЕ изменены.'+
      (complete?'\nДля уникальных ссылок доступна отдельная команда применения.':
       blocked?'\nПроверьте разрешения API перед повтором.':
         '\nПродолжение выполняется автоматически.'),
      SpreadsheetApp.getUi().ButtonSet.OK);
    return {complete,blocked,processed,stats:state.stats,next:state.next};
  }catch(e){
    if(state)mtsRecViewerAudit_(state,'ошибка',String(e.message||e).slice(0,240));
    if(continued)throw e;
    SpreadsheetApp.getUi().alert('Сверка ссылок МТС остановлена: '+String(e.message||e));
    return {error:true};
  }finally{lock.releaseLock();}
}
function mtsRecViewerAuditFromMenu(){
  const ui=SpreadsheetApp.getUi(),props=mtsRecViewerProps_();
  if(props.getProperty(MTS_REC_VIEW_AUDIT.applyKey)){
    ui.alert('Сначала завершите применение ссылок. Новая сверка пока запрещена.');
    return {error:true};
  }
  let existing,sh;
  try{existing=mtsRecViewerState_(MTS_REC_VIEW_AUDIT.scanKey);sh=mtsRecSheet_();}
  catch(e){ui.alert('Сверка не подготовлена: '+String(e.message||e));return {error:true};}
  if(sh.getLastRow()<2&&!existing){ui.alert('На листе «МТС Записи» нет данных.');return;}
  if(ui.alert('Проверка ссылок конкретных онлайн-записей',
    existing?'Начать сверку заново, сбросив только курсор прежней проверки?':
      'Для КАЖДОГО ID записи запросить точную ссылку из МТС API, '+
      'сопоставить с сохранённой и обнаружить повторяющиеся URL?\n'+
      'Лист «МТС Проверка ссылок» будет создан или перезаписан; '+
      'в исходном листе ничего не изменится.\n'+
      'Весь лист обрабатывается с автоматическим продолжением.',
    ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(20000))throw Error('Сверка уже выполняется.');
  try{
    mtsRecViewerTriggerClear_(MTS_REC_VIEW_AUDIT.scanHandler);
    const report=mtsRecViewerSheet_(true);
    const state={version:1,runId:mtsRecViewerRunId_(),next:2,
      lastRow:sh.getLastRow(),sheetId:sh.getSheetId(),
      reportSheetId:report.getSheetId(),stats:{}};
    props.deleteProperty(MTS_REC_VIEW_AUDIT.reportKey);
    props.setProperty(MTS_REC_VIEW_AUDIT.scanKey,JSON.stringify(state));
  }finally{lock.releaseLock();}
  return mtsRecViewerScanRun_(false);
}
function mtsRecViewerAuditContinue(){return mtsRecViewerScanRun_(true);}

function mtsRecViewerReport_(){
  const props=mtsRecViewerProps_();
  if(props.getProperty(MTS_REC_VIEW_AUDIT.scanKey))
    throw Error('Сначала дождитесь завершения сверки всех ссылок.');
  const raw=props.getProperty(MTS_REC_VIEW_AUDIT.reportKey);
  if(!raw)throw Error('Сначала выполните «Сверить ссылки на онлайн-записи — весь лист».');
  let parsed;
  try{parsed=JSON.parse(raw);}catch(_){throw Error('Повреждён отчёт проверки.');}
  if(!parsed||parsed.version!==1||!parsed.runId||!parsed.reportFingerprint||
     !Number.isSafeInteger(parsed.lastRow)||parsed.lastRow<1||
     !Number.isSafeInteger(parsed.recordingsSheetId))
    throw Error('Неверный отчёт проверки ссылок.');
  const sh=mtsRecViewerSheet_(false);
  if(parsed.reportSheetId!==sh.getSheetId()||
     mtsRecViewerHash_(mtsRecViewerRows_(sh,parsed.lastRow))!==parsed.reportFingerprint)
    throw Error('Лист результатов сверки изменён. Повторите сверку.');
  return parsed;
}
function mtsRecViewerApplyRun_(continued){
  const props=mtsRecViewerProps_(),lock=LockService.getScriptLock();
  if(!lock.tryLock(20000))throw Error('Другая операция уже выполняется.');
  let state=null;
  try{
    if(continued)mtsRecViewerTriggerClear_(MTS_REC_VIEW_AUDIT.applyHandler);
    state=mtsRecViewerState_(MTS_REC_VIEW_AUDIT.applyKey);
    if(!state)return {skipped:true};
    const verified=mtsRecViewerReport_(),sh=mtsRecSheet_(),
      report=mtsRecViewerSheet_(false),cols=mtsRecViewerCols_(sh);
    if(sh.getSheetId()!==verified.recordingsSheetId||
       sh.getSheetId()!==state.sheetId||verified.runId!==state.reportRunId)
      throw Error('Исходная таблица или исходный отчёт изменились.');
    const column=cols['МТС: просмотр записи']+1;
    const current=sh.getLastRow()>1?
      sh.getRange(2,1,sh.getLastRow()-1,sh.getLastColumn())
        .getDisplayValues():[];
    const assigned=new Map();
    for(const row of current){
      const link=String(row[cols['МТС: просмотр записи']]||'').trim(),
        id=String(row[cols['ID записи']]||'').trim();
      if(!link)continue;
      if(!assigned.has(link))assigned.set(link,new Set());
      assigned.get(link).add(id);
    }
    let scanned=0,changed=0,skipped=0,errors=0,blocked=false;
    const stop=Date.now()+MTS_REC_VIEW_AUDIT.maxMs;
    while(state.next<=verified.lastRow&&Date.now()<stop-MTS_REC_VIEW_AUDIT.marginMs){
      const row=state.next;
      const audit=report.getRange(row,1,1,8).getDisplayValues()[0];
      if(Number(audit[0])!==row)
        throw Error('Порядок строк отчёта изменился. Сверка остановлена.');
      if(audit[6]!=='ОБНОВИТЬ'){
        skipped++;state.next++;
        props.setProperty(MTS_REC_VIEW_AUDIT.applyKey,JSON.stringify(state));
        continue;
      }
      if(row>sh.getLastRow()){errors++;state.next++;continue;}
      const value=sh.getRange(row,1,1,sh.getLastColumn()).getDisplayValues()[0],
        rec=mtsRecViewerRow_(value,cols),
        previous=String(audit[4]||''),candidate=String(audit[5]||'');
      if(rec.id!==String(audit[1])||rec.session!==String(audit[2])||
         rec.date!==String(audit[3])){
        errors++;state.next++;continue;
      }
      // A previous application may have successfully repaired this row.
      // Repeating the same approved report is intentionally idempotent.
      if(rec.saved===candidate){skipped++;state.next++;continue;}
      if(rec.saved!==previous){errors++;state.next++;continue;}
      const owners=assigned.get(candidate);
      if(owners&&[...owners].some(other=>other!==rec.id)){
        errors++;state.next++;continue;
      }
      const cell=sh.getRange(row,column);
      if(typeof cell.getFormula==='function'&&cell.getFormula()){
        errors++;state.next++;continue;
      }
      let actual;
      try{actual=mtsRecViewerFind_(rec.id,rec.session,rec.date);}
      catch(e){
        const code=Number(e&&e.httpCode)||0;
        if([401,403,429].includes(code)){blocked=true;break;}
        errors++;state.next++;continue;
      }
      if(actual.kind!=='ok'||actual.url!==candidate){
        errors++;state.next++;continue;
      }
      if(rec.saved===candidate){skipped++;state.next++;continue;}
      const note='Строка '+row+'; ID '+rec.id+'; прежняя ссылка: '+
        (previous||'(пусто)')+'; новая ссылка: '+candidate;
      if(note.length>640||
         !mtsRecViewerAudit_(state,'подготовлено',note,rec.id)){
        errors++;state.next++;continue;
      }
      cell.setValue(candidate);
      if(previous){
        const owners=assigned.get(previous);
        if(owners){owners.delete(rec.id);if(!owners.size)assigned.delete(previous);}
      }
      if(!assigned.has(candidate))assigned.set(candidate,new Set());
      assigned.get(candidate).add(rec.id);
      mtsRecViewerAudit_(state,'применено',note,rec.id);
      changed++;
      state.next++;scanned++;
      props.setProperty(MTS_REC_VIEW_AUDIT.applyKey,JSON.stringify(state));
    }
    state.stats.changed=(state.stats.changed||0)+changed;
    state.stats.errors=(state.stats.errors||0)+errors;
    state.stats.skipped=(state.stats.skipped||0)+skipped;
    const complete=state.next>verified.lastRow;
    const summary='Пройдено строк: '+(state.next-2)+' из '+(verified.lastRow-1)+
      '; ссылки исправлены: '+state.stats.changed+
      '; пропущено: '+state.stats.skipped+
      '; требует проверки: '+state.stats.errors+
      (blocked?'; остановлено из-за прав API':complete?'; готово':
        '; продолжение запланировано');
    mtsRecViewerAudit_(state,complete?'завершено':
      blocked?'ошибка':'продолжение',summary);
    if(complete){
      props.deleteProperty(MTS_REC_VIEW_AUDIT.applyKey);
      mtsRecViewerTriggerClear_(MTS_REC_VIEW_AUDIT.applyHandler);
    }else{
      props.setProperty(MTS_REC_VIEW_AUDIT.applyKey,JSON.stringify(state));
      if(!blocked)mtsRecViewerTrigger_(MTS_REC_VIEW_AUDIT.applyHandler);
    }
    if(!continued)SpreadsheetApp.getUi().alert('Исправление ссылок МТС',
      summary+'\nСсылки с повторяющимися значениями от API не изменялись. '+
      'Публичные права доступа, записи, конвертации и Яндекс не тронуты.',
      SpreadsheetApp.getUi().ButtonSet.OK);
    return {complete,blocked,next:state.next,stats:state.stats};
  }catch(e){
    if(state)mtsRecViewerAudit_(state,'ошибка',String(e.message||e));
    if(continued)throw e;
    SpreadsheetApp.getUi().alert('Применение ссылок остановлено: '+String(e.message||e));
    return {error:true};
  }finally{lock.releaseLock();}
}
function mtsRecViewerApplyFromMenu(){
  const ui=SpreadsheetApp.getUi(),props=mtsRecViewerProps_();
  let report,existing;
  try{report=mtsRecViewerReport_();
      existing=mtsRecViewerState_(MTS_REC_VIEW_AUDIT.applyKey);}
  catch(e){ui.alert('Применение не готово: '+String(e.message||e));return {error:true};}
  if(existing&&existing.reportRunId!==report.runId){
    ui.alert('Есть незавершённое применение другого отчёта. '+
      'Нужна ручная проверка прогресса.');return {error:true};
  }
  if(ui.alert('Применить уникальные ссылки из API',
    'Проверено строк: '+report.stats.scanned+
    '; API подтвердил уникальные ссылки для обновления: '+report.stats.replace+
    '; API вернул повторяющиеся ссылки: '+report.stats.duplicateApi+
    '.\nОбновить только повторно подтверждённые уникальные URL?'+
    '\nСтарые URL сохраняются в «МТС Журнал» до изменения ячейки.'+
    '\nНикакой публикации записей или изменения доступов.',
    ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
  if(!existing){
    const sh=mtsRecSheet_(),lock=LockService.getScriptLock();
    if(!lock.tryLock(20000))throw Error('Уже идёт изменение ссылок.');
    try{
      const state={version:1,runId:mtsRecViewerRunId_(),
        reportRunId:report.runId,next:2,lastRow:report.lastRow,
        sheetId:sh.getSheetId(),stats:{changed:0,skipped:0,errors:0}};
      props.setProperty(MTS_REC_VIEW_AUDIT.applyKey,JSON.stringify(state));
    }finally{lock.releaseLock();}
  }
  return mtsRecViewerApplyRun_(false);
}
function mtsRecViewerApplyContinue(){return mtsRecViewerApplyRun_(true);}
