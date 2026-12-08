/** Operator-facing routing. Never infer a different journal from an
 * archive/commission selection. Old callbacks and triggers remain callable. */
function mtsRecCommissionOpen_(){
  const book=SpreadsheetApp.getActiveSpreadsheet(),sh=book.getSheetByName('Комиссионные записи');
  if(!sh)throw Error('Лист «Комиссионные записи» не найден.');
  book.setActiveSheet(sh);
}
function mtsRecMenuDispatch_(action,scope){
  const sh=SpreadsheetApp.getActiveSheet(),name=sh.getName();
  if(name==='МТС Очередь конвертаций')
    throw Error('Это диагностический лист. Для конвертации, проверки или загрузки откройте нужный реестр записей.');
  if(name==='Комиссионные записи'){
    if(action==='convert'||action==='check')return mtsCommissionMenu_(action,scope);
    if((action==='upload'||action==='storageCheck')&&typeof mtsCommissionYdMenu_==='function')return mtsCommissionYdMenu_(sh,scope,action);
    throw Error('Комиссионные записи: неизвестная или недоступная операция. Другой лист не изменён.');
  }
  if(name==='МТС Архив записей'){
    if(action==='convert')return scope==='selected'?mtsArchiveQueueStartSelected():mtsArchiveQueueStart();
    if(action==='check')return mtsRecArchiveCheckScope_(sh,scope);
    if(action==='upload'||action==='storageCheck')return mtsRecArchiveStorageScope_(sh,scope,action);
  }
  const main={
    convert:{selected:mtsBulkConvertSelected,all:mtsBulkConvertAll},
    check:{selected:mtsBulkCheckSelected,all:mtsBulkCheckAll},
    upload:{selected:mtsBulkUploadSelected,all:mtsBulkUploadAll},
    storageCheck:{selected:mtsBulkCheckYandexSelected,all:mtsBulkCheckYandexAll}
  };
  if(!main[action]||!main[action][scope])throw Error('Неизвестная операция.');
  return main[action][scope]();
}
/** Explicit bounded check only; no POSTs or auto-start of a new queue. */
function mtsRecArchiveCheckScope_(sh,scope){
  const book=SpreadsheetApp.getActiveSpreadsheet(),ui=SpreadsheetApp.getUi();
  const selected=new Set(mtsBulkRows_(sh,scope));
  return mtsArchiveExpLock_(()=>{
    mtsArchiveQueueAssertIdle_();
    const scoped=mtsArchiveQueueRows_(sh).filter(r=>selected.has(r.row));
    const warnings=mtsArchiveRowWarnings_(scoped),rows=scoped.filter(r=>!r.issue);
    const history=mtsArchiveExpRemote_(true),began=Date.now();
    let checked=0;const errors=[];
    for(const row of rows){
      if(Date.now()-began>220000)break;
      try{
        const sel=mtsArchiveQueueSelection_(book,sh,row);
        const exact=mtsArchiveExpExact_(history,sel);
        const matches=exact.filter(mtsArchiveExpActive_);
        if(matches.length>1)throw Error('Несколько активных конвертаций одной записи.');
        const item=row.id?exact.find(x=>String(x.id)===row.id):
          matches[0]||exact.find(x=>String(x.state).toLowerCase()==='completed');
        if(item){mtsArchiveExpAdopt_(sel,item);checked++;}
        else if(row.id&&mtsArchiveQueueBinding_(sel)===row.sid+':'+row.id){
          const state=mtsRecRefresh_(sel.c);
          if(mtsArchiveQueueTerminal_(state))mtsArchiveQueueForget_(sel,row.id);
          checked++;
        }else errors.push('Строка '+row.row+': нет подтверждённой конвертации.');
      }catch(e){errors.push('Строка '+row.row+': '+mtsArchiveMetaError_(e));}
    }
    ui.alert('Проверено конвертаций: '+checked+' из '+rows.length+
      (errors.length?'\n'+errors.slice(0,20).join('\n'):'')+
      mtsArchiveWarningText_(warnings)+'\nНовые конвертации не запускались.');
    return {checked,total:scoped.length,errors:errors.length,warnings};
  });
}

/** Bounded archive-only transfer. Uses the same server-side Yandex upload;
 * never downloads MP4 bytes into GAS, never overwrites or retries unknown POSTs. */
function mtsRecArchiveStorageScope_(sh,scope,action){
  const ui=SpreadsheetApp.getUi(),book=SpreadsheetApp.getActiveSpreadsheet();
  const selected=new Set(mtsBulkRows_(sh,scope));
  const folder=mtsArchiveYdCheck_().folder;
  const scoped=mtsArchiveQueueRows_(sh).filter(row=>selected.has(row.row));
  const warnings=mtsArchiveRowWarnings_(scoped),snapshot=scoped.filter(row=>!row.issue);
  if(action==='upload'&&ui.alert('Архив — Яндекс Диск',
    'Папка: '+folder+'\nВыбрано записей: '+snapshot.length+mtsArchiveWarningText_(warnings)+'\nДо 5 готовых MP4 за запуск. Файлы не публикуются.',
    ui.ButtonSet.YES_NO)!==ui.Button.YES)return {canceled:true};
  return mtsArchiveExpLock_(()=>{
    if(mtsArchiveYdCheck_().folder!==folder)throw Error('Архивная папка изменилась после подтверждения.');
    const fresh=mtsArchiveQueueRows_(sh),byRow=new Map(fresh.map(row=>[row.row,row]));
    if(snapshot.some(row=>{const f=byRow.get(row.row);return !f||f.issue||f.rid!==row.rid||f.sid!==row.sid;}))
      throw Error('Выделенные записи изменились после подтверждения.');
    let processed=0,skipped=0,submitted=0;const issues=[],began=Date.now();
    for(const row of snapshot){
      if(Date.now()-began>160000||(action==='upload'?submitted>=5:processed>=25))break;
      const c=mtsRecContext_(sh,row.row);
      try{
        const id=c.get('ID конвертации'),status=c.get('Яндекс: статус'),path=c.get('Яндекс: путь');
        if(action==='upload'){
          if(c.get('Статус конвертации').toLowerCase()!=='completed'||!/^\d+$/.test(id)||status||c.get('Яндекс: операция')){
            skipped++;continue;
          }
          // Fresh source URL and exact size are required before an upload.
          mtsYdSource_(c);
          if(!(Number(c.get('Размер MP4, байт'))>0))throw Error('МТС не подтвердил размер MP4.');
          mtsYdSubmit_(c,true);submitted++;
        }else{
          if(!path){skipped++;continue;}
          mtsYdAssertContextPath_(c,path);
          if(!(Number(c.get('Размер MP4, байт'))>0))mtsYdSource_(c);
          if(!(Number(c.get('Размер MP4, байт'))>0))throw Error('МТС не подтвердил размер MP4.');
          mtsYdCheck_(c);
        }
        processed++;
      }catch(e){issues.push('Строка '+row.row+': '+mtsYdSafeFailureText_(e.message||e));}
    }
    ui.alert('Архивная папка: '+folder+'\nОбработано: '+processed+'\nПропущено: '+skipped+
      '\nОшибок: '+issues.length+(issues.length?'\n'+issues.slice(0,15).join('\n'):'')+
      mtsArchiveWarningText_(warnings)+'\nОстальные записи можно обработать следующим запуском.');
    return {folder,processed,skipped,submitted,errors:issues.length,warnings};
  });
}
