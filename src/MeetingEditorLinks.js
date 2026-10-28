/**
 * Direct editor links for verified permanent meetings.
 * The public /j/<owner>/<eventId> URL does NOT contain a sessionId.
 * Only a bound eventId/sessionId pair may produce an editor URL.
 */
const MTS_EDITOR = Object.freeze({
  header: 'Редактировать',
  label: 'Открыть редактор',
  base: 'https://my.mts-link.ru/chats/meetings/meetings/meeting/'
});

function mtsEditorUrl_(state) {
  const eventId=String(state&&state.eventId||'');
  const sessionId=String(state&&state.sessionId||'');
  if(!/^[1-9]\d*$/.test(eventId)||!/^[1-9]\d*$/.test(sessionId))return '';
  return MTS_EDITOR.base+eventId+'/'+sessionId+'/edit';
}

function mtsEditorCanonicalLink_(value) {
  const m=/^https:\/\/([^/?#]+)(\/[^?#]*)?(?:[?#].*)?$/i.exec(String(value||'').trim());
  if(!m||!/(?:^|\.)(?:mts-link\.ru|webinar\.ru)$/i.test(m[1]))return '';
  return m[1].toLowerCase()+(m[2]||'').replace(/\/+$/,'');
}

function mtsEditorVerifiedUrl_(state,cellLink) {
  const requested=mtsEditorCanonicalLink_(cellLink);
  const saved=mtsEditorCanonicalLink_(state&&state.link);
  return requested&&requested===saved?mtsEditorUrl_(state):'';
}

function mtsEditorColumn_(sh) {
  const map=mtsRoomsHeaderMap_(sh);
  if(map['ссылка'].length!==1)throw Error('Нужен ровно один столбец «ссылка».');
  const linkCol=map['ссылка'][0];
  const headings=sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0];
  const editorCols=[];
  headings.forEach((value,i)=>{
    if(mtsRoomsNormalize_(value)===mtsRoomsNormalize_(MTS_EDITOR.header))editorCols.push(i+1);
  });
  if(editorCols.length>1||editorCols.length===1&&editorCols[0]!==linkCol+1)
    throw Error('Столбец «Редактировать» уже существует не сразу после «ссылка». '+
      'Переместите его вручную, чтобы избежать дублирования.');
  return {linkCol,editorCol:editorCols[0]||0};
}

function mtsEditorSet_(cell,url) {
  if(!url){cell.clearContent();return;}
  cell.setRichTextValue(SpreadsheetApp.newRichTextValue()
    .setText(MTS_EDITOR.label).setLinkUrl(url).build());
}

/** Called after saving a verified note. Never creates new columns implicitly. */
function mtsEditorUpdateForCell_(linkCell,state) {
  const sh=linkCell.getSheet();
  const cols=mtsEditorColumn_(sh);
  if(!cols.editorCol||linkCell.getColumn()!==cols.linkCol)return;
  const url=mtsEditorVerifiedUrl_(state,linkCell.getDisplayValue());
  mtsEditorSet_(sh.getRange(linkCell.getRow(),cols.editorCol),url);
}

function mtsEditorClearForRow_(sh,row) {
  const cols=mtsEditorColumn_(sh);
  if(cols.editorCol)mtsEditorSet_(sh.getRange(row,cols.editorCol),'');
}

/** Explicit, repeatable setup for the master sheet; no API writes. */
function mtsEditorSetupFromMenu() {
  const ui=SpreadsheetApp.getUi();
  const sh=mtsMeetingMaster_();
  const check=mtsEditorColumn_(sh);
  const action=check.editorCol?'Обновить ссылки':'Вставить столбец справа от «ссылка» и заполнить ссылки';
  if(ui.alert('Ссылки на редакторы',action+' на листе «'+sh.getName()+
     '»? Строки без проверенной привязки останутся пустыми.',
     ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(30000))throw Error('Не удалось получить блокировку таблицы.');
  try{
    const cols=mtsEditorColumn_(sh);
    if(!cols.editorCol){
      sh.insertColumnAfter(cols.linkCol);
      sh.getRange(1,cols.linkCol+1).setValue(MTS_EDITOR.header);
      cols.editorCol=cols.linkCol+1;
    }
    let filled=0,skipped=0,errors=0;
    for(let row=2;row<=sh.getLastRow();row++){
      const linkCell=sh.getRange(row,cols.linkCol);
      let state=null;
      try{state=mtsRoomsReadState_(linkCell);}catch(e){errors++;}
      const url=mtsEditorVerifiedUrl_(state,linkCell.getDisplayValue());
      mtsEditorSet_(sh.getRange(row,cols.editorCol),url);
      if(url)filled++;else skipped++;
    }
    ui.alert('Ссылки на редакторы готовы. Заполнено: '+filled+
      '. Без проверенной пары ID: '+skipped+'. Ошибок примечаний: '+errors+'.');
  }finally{lock.releaseLock();}
}
