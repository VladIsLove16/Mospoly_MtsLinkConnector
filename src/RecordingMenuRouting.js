/** Operator-facing routing. Never infer a different journal from an
 * archive/commission selection. Old callbacks and triggers remain callable. */
function mtsRecCommissionOpen_(){
  const book=SpreadsheetApp.getActiveSpreadsheet(),sh=book.getSheetByName('Комиссионные записи');
  if(!sh)throw Error('Лист «Комиссионные записи» не найден.');
  book.setActiveSheet(sh);
}
function mtsRecMenuDispatch_(action,scope){
  const sh=SpreadsheetApp.getActiveSheet(),name=sh.getName();
  if(name==='Комиссионные записи'){
    throw Error('Комиссионные записи: сначала нужен подтверждённый поиск ID записи, сессии и владельца по исходной ссылке. Автоматический обработчик и загрузка в Облако Mail ещё не подключены. Другой лист не изменён.');
  }
  if(name==='МТС Архив записей'){
    if(action==='convert')return scope==='selected'?mtsArchiveQueueStartSelected():mtsArchiveQueueStart();
    if(action==='check')return mtsRecArchiveCheckScope_(sh,scope);
    if(action==='upload'||action==='storageCheck')
      throw Error('Отдельная архивная загрузка в Яндекс пока не подключена. Основная папка не будет использована.');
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
    const rows=mtsArchiveQueueRows_(sh).filter(r=>selected.has(r.row));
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
      '\nНовые конвертации не запускались.');
    return {checked,total:rows.length,errors:errors.length};
  });
}
