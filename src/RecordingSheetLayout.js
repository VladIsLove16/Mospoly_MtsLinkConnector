/**
 * One-time, repeatable presentation setup for the «МТС Записи» journal.
 * Moves REAL columns, not values, so existing formulas, notes and hyperlinks travel
 * with their source columns. Does not access MTS/Yandex or change recording state.
 */
const MTS_REC_LAYOUT=Object.freeze({
  visible: [
    'Дисциплина','Преподаватель','ID записи','Дата записи','Название записи',
    'МТС: просмотр записи','Длительность записи','Статус конвертации',
    'Прогресс конвертации, %','Конвертация: начало МСК','Время конвертации',
    'Размер исходной записи, МБ','Размер MP4, МБ','Яндекс: открыть файл','Яндекс: статус',
    'Яндекс: размер, МБ','Яндекс: ошибка','Аккаунт','ID сессии','ID конвертации',
    'МТС: действие','МТС: диагностика','MP4 ссылка','Комментарий'
  ],
  hidden: [
    'Размер MP4, байт',
    'Длительность записи, с','Конвертация: начало UTC',
    'Конвертация: завершение UTC','Конвертация: источник времени',
    'Размер исходной записи, байт','Яндекс: размер, байт',
    'Яндекс: путь','Яндекс: операция','Яндекс: ссылка',
    'Google Drive','МТС: проверено',
    'МТС: удаление','МТС: удалена, дата'
  ]
});

function mtsRecLayoutHeadings_(sh) {
  return sh.getLastColumn()?sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0]:[];
}

/** Reject ambiguous headers BEFORE touching existing data. Unknown columns are preserved. */
function mtsRecLayoutCheckHeadings_(headings) {
  const seen=new Set();
  for(const name of headings) {
    const key=mtsRoomsNormalize_(name);
    if (!key)continue;
    if(seen.has(key))throw new Error('Повторяющийся заголовок «'+name+
      '». Исправьте дубликат вручную перед настройкой.');
    seen.add(key);
  }
}

/** The same process block is used for all three registers. Commission
 * links have not yet been resolved: never relabel an event URL as a recording URL. */
function mtsRecLayoutForSheet_(sh){
  const name=typeof sh.getName==='function'?sh.getName():'';
  const commission=name==='Комиссионные записи';
  const storage=h=>commission?h.replace(/^Яндекс:/,'Облако Mail:'):h;
  const visible=MTS_REC_LAYOUT.visible.map(h=>commission&&h==='МТС: просмотр записи'?'МТС: исходная ссылка':storage(h));
  const hidden=MTS_REC_LAYOUT.hidden.map(storage);
  return {visible,hidden,extraVisible:commission?['МТС: просмотр записи','Статус поиска записи','Облако Mail: папка назначения']:[]};
}
/** Plan the schema migration without changing any cells. Existing unknown
 * columns are never guessed to be recording IDs, links or storage fields. */
function mtsRecLayoutPlan_(sh){
  const headings=mtsRecLayoutHeadings_(sh);
  mtsRecLayoutCheckHeadings_(headings);
  const layout=mtsRecLayoutForSheet_(sh);
  const wanted=layout.visible.concat(layout.hidden,layout.extraVisible);
  const positions=new Map(headings.map((h,i)=>[mtsRoomsNormalize_(h),i+1]));
  const missing=[],rename=[];
  for(const name of wanted){
    const col=positions.get(mtsRoomsNormalize_(name));
    if(!col)missing.push(name);
    else if(headings[col-1]!==name)rename.push({col,name});
  }
  return {sh,missing,rename};
}

/** Only header cells are written; never fill or clear existing data here. */
function mtsRecLayoutApplyPlan_(plan){
  const {sh,missing,rename}=plan;
  for(const {col,name} of rename)sh.getRange(1,col).setValue(name);
  if(!missing.length)return;
  const start=sh.getLastColumn()+1;
  const needed=start+missing.length-1-sh.getMaxColumns();
  if(needed>0)sh.insertColumnsAfter(sh.getMaxColumns(),needed);
  sh.getRange(1,start,1,missing.length).setValues([missing]).setFontWeight('bold');
}

function mtsRecLayoutArrange_(sh) {
  const headings=mtsRecLayoutHeadings_(sh);
  mtsRecLayoutCheckHeadings_(headings);
  const layout=mtsRecLayoutForSheet_(sh);
  const wanted=layout.visible.concat(layout.hidden);
  const wantedKeys=wanted.map(mtsRoomsNormalize_);
  const known=new Set(wantedKeys);
  if(known.size!==wantedKeys.length)
    throw new Error('Ошибка конфигурации порядка: повторяющийся столбец.');
  const original=headings.map(mtsRoomsNormalize_);
  const missing=wanted.filter((name,i)=>!original.includes(wantedKeys[i]));
  if(missing.length)throw new Error('Отсутствуют столбцы: '+missing.join(', '));
  // Keep all user-added columns intact at the right, even if they have no heading.
  const target=wantedKeys.concat(original.filter(key=>!known.has(key)));
  const current=original.slice();
  let moved=0;
  const originalFrozen=typeof sh.getFrozenColumns==='function'?sh.getFrozenColumns():0;
  try {
    // A frozen boundary can prevent moving columns into the left-hand region.
    if(originalFrozen>0&&typeof sh.setFrozenColumns==='function')
      sh.setFrozenColumns(0);
    for(let i=0;i<target.length;i++) {
      const from=current.indexOf(target[i],i);
      if(from<0)throw new Error('Не удалось найти столбец для перестановки.');
      if(from===i)continue;
      // from > i: destinationIndex is exactly the new (one-based) position.
      sh.moveColumns(sh.getRange(1,from+1),i+1);
      current.splice(i,0,current.splice(from,1)[0]);
      moved++;
    }
    const actual=mtsRecLayoutHeadings_(sh).map(mtsRoomsNormalize_);
    if(actual.length!==target.length||actual.some((key,i)=>key!==target[i]))
      throw new Error('Google Таблицы не подтвердили новый порядок столбцов. '+
        'Данные не очищались; повторите команду после проверки.');
  }catch(e){
    if(typeof sh.setFrozenColumns==='function')
      sh.setFrozenColumns(originalFrozen);
    throw e;
  }
  // Reapply visibility by HEADER, never by original numeric positions.
  const map=mtsRecColumns_(sh);
  for(const name of layout.visible.concat(layout.extraVisible).filter(h=>map[mtsRoomsNormalize_(h)])){
    const index=map[mtsRoomsNormalize_(name)];
    if(typeof sh.showColumns==='function')sh.showColumns(index);
  }
  for(const name of layout.hidden){
    const index=map[mtsRoomsNormalize_(name)];
    if(typeof sh.hideColumns==='function')sh.hideColumns(index);
  }
  sh.setFrozenRows(1);
  if(typeof sh.setFrozenColumns==='function')sh.setFrozenColumns(2);
  sh.getRange(1,1,1,wanted.length).setFontWeight('bold');
  // Force all user-facing sizes (including ORIGINAL recording size) to MB
  // with two displayed decimals. Stored bytes and underlying MB numbers
  // remain untouched for exact upload checks and future calculations.
  if(typeof sh.getMaxRows==='function'&&sh.getMaxRows()>1){
    for(const heading of ['Размер исходной записи, МБ','Размер MP4, МБ','Яндекс: размер, МБ','Облако Mail: размер, МБ'].filter(h=>map[mtsRoomsNormalize_(h)])){
      sh.getRange(2,map[mtsRoomsNormalize_(heading)],sh.getMaxRows()-1,1)
        .setNumberFormat('0.00');
    }
  }
  // Only visible presentation columns: never change numeric precision/values.
  if(typeof sh.setColumnWidth==='function'){
    const widths=[250,240,125,175,300,190,140,165,170,150,150,150,135,190,160,145,260,195,125,125,180,370,240,300];
    widths.forEach((width,i)=>sh.setColumnWidth(i+1,width));
  }
  return {moved,visible:layout.visible.length,hidden:layout.hidden.length,
    extra:target.length-wanted.length};
}

function mtsRecLayoutSetupFromMenu() {
  try{
    const ui=SpreadsheetApp.getUi();
    const answer=ui.alert('Настроить лист «МТС Записи»',
      'Переставить столбцы по этапам обработки и скрыть технические поля?\n\n'+
      'Существующие записи, статусы, формулы, ссылки и примечания останутся в своих столбцах.\n'+
      'Новые и ваши дополнительные столбцы не удаляются.\n'+
      'МТС Линк и Яндекс Диск при этой настройке не вызываются.',
      ui.ButtonSet.YES_NO);
    if(answer!==ui.Button.YES)return;
    const lock=typeof LockService.getScriptLock==='function'?LockService.getScriptLock():LockService.getDocumentLock();
    if(!lock.tryLock(30000))throw new Error('Другая операция уже выполняется.');
    let result,sh;
    try{
      const book=SpreadsheetApp.getActiveSpreadsheet();
      const existing=book.getSheetByName(MTS_REC.sheetName);
      if(existing)mtsRecLayoutCheckHeadings_(mtsRecLayoutHeadings_(existing));
      sh=mtsRecSheet_();
      mtsYdEnsureColumns_(sh);
      result=mtsRecLayoutArrange_(sh);
      if(typeof mtsRecTimingMoscowBackfill_==='function')mtsRecTimingMoscowBackfill_(sh);
    }finally{lock.releaseLock();}
    SpreadsheetApp.setActiveSheet(sh);
    ui.alert('Лист «МТС Записи» настроен.\n'+
      'Перемещено столбцов: '+result.moved+'\n'+
      'Видимых основных: '+result.visible+'\n'+
      'Скрытых технических: '+result.hidden+'\n'+
      'Дополнительных пользовательских: '+result.extra+'\n'+
      'Повторный запуск безопасен: данные не удаляются.');
  }catch(e){mtsRoomsError_(e);}
}

/** Operator command; all moves share the automation's ScriptLock. */
function mtsRecLayoutAllFromMenu(){
  try{
    const ui=SpreadsheetApp.getUi();
    if(ui.alert('Единый порядок столбцов',
      'Настроить три листа записей? Существующие данные и ссылки сохраняются. Комиссионные ссылки и Облако Mail остаются отдельными полями.',
      ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
    const lock=LockService.getScriptLock();
    if(!lock.tryLock(30000))throw Error('Другая операция уже выполняется.');
    const report=[];
    try{
      const book=SpreadsheetApp.getActiveSpreadsheet();
      const names=['МТС Записи','МТС Архив записей','Комиссионные записи'];
      const sheets=names.map(name=>book.getSheetByName(name));
      if(sheets.some(sh=>!sh))throw Error('Не найдены все три листа записей.');
      // Check every sheet for ambiguous headings before any writes or moves.
      const plans=sheets.map(sh=>{
        try{return mtsRecLayoutPlan_(sh);}
        catch(e){throw Error(sh.getName()+': '+e.message);}
      });
      for(const plan of plans){
        const sh=plan.sh;
        try{
          mtsRecLayoutApplyPlan_(plan);
          if(sh.getName()==='МТС Архив записей')mtsArchiveLayout_(sh);
          else{
            mtsRecLayoutArrange_(sh);
            // Commission records can already have a manually entered time;
            // this presentation command must not overwrite it with an empty UTC value.
            if(sh.getName()!=='Комиссионные записи')mtsRecTimingMoscowBackfill_(sh);
          }
          report.push(sh.getName());
        }catch(e){
          throw Error(sh.getName()+': '+e.message+
            (report.length?' (уже настроены: '+report.join(', ')+')':''));
        }
      }
    }finally{lock.releaseLock();}
    ui.alert('Единый порядок применён: '+report.join(', '));
    return {sheets:report};
  }catch(e){mtsRoomsError_(e);throw e;}
}
