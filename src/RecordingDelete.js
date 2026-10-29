/**
 * Deliberately manual, one-original-record-only deletion.
 * The official DELETE /records/{recordID} is irreversible.
 * No scheduler calls any function in this module.
 */
const MTS_REC_DELETE=Object.freeze({
  flag:'MTS_RECORD_DELETE_ENABLED',
  minimumArchiveDays:7,
  pending:'Удаление отправлено — проверить',
  done:'Удалена'
});

/** Verify conversion belongs to exactly the selected original record/session. */
function mtsRecDeleteConversion_(recordId,sessionId,conversionId,from) {
  const until=Utilities.formatDate(new Date(),'Europe/Moscow','yyyy-MM-dd');
  let found=null;
  for(let page=1;page<=4;page++){
    const uri='converted-records?from='+encodeURIComponent(from)+
      '&to='+encodeURIComponent(until)+'&isUncompleted=true&perPage=500&page='+page;
    const items=mtsRoomsItems_(mtsRoomsApi_('get',uri));
    for(const item of items){
      if(String(item.id||'')!==conversionId)continue;
      if(found)throw Error('Повторный ID конвертации в ответе API.');
      const original=item.recordFile||{};
      const remoteSession=original.eventSession||item.eventSession||{};
      if(String(original.id||'')!==recordId||
         String(remoteSession.id||'')!==sessionId||
         String(item.state||'').toLowerCase()!=='completed')
        throw Error('Конвертация не подтверждена для этой записи и сессии.');
      found=item;
    }
    if(found||items.length<500)break;
  }
  if(!found)throw Error('API не подтвердил соответствие конвертации ID записи. Удаление запрещено.');
}

/** Full independent live preflight. Called once for preview and again under lock. */
function mtsRecDeletePreflight_(c) {
  if(PropertiesService.getScriptProperties().getProperty(MTS_REC_DELETE.flag)!=='true')
    throw Error('Удаление отключено. Для осознанного включения задайте '+
      MTS_REC_DELETE.flag+'=true в свойствах скрипта.');
  const recordId=c.get('ID записи'),sessionId=c.get('ID сессии'),
    conversionId=c.get('ID конвертации');
  if(!/^\d+$/.test(recordId)||!/^\d+$/.test(sessionId)||!/^\d+$/.test(conversionId))
    throw Error('Нужны числовые ID записи, сессии и конвертации.');
  if(c.get('МТС: удаление')||c.get('МТС: удалена, дата')||
     c.get('МТС: просмотр записи')===MTS_REC_DELETE.done)
    throw Error('Удаление уже выполнено или отправлено. Повторять DELETE нельзя.');
  if(c.get('Статус конвертации').toLowerCase()!=='completed'||
     c.get('Яндекс: статус')!=='Загружено')
    throw Error('Требуется completed в МТС и подтверждённый статус «Загружено» в Яндексе.');
  const expected=Number(c.get('Размер MP4, байт'));
  if(!Number.isSafeInteger(expected)||expected<=0)
    throw Error('Точный размер MP4 в байтах отсутствует.');
  const archiveBytes=Number(c.get('Яндекс: размер, байт'));
  if(!Number.isSafeInteger(archiveBytes)||archiveBytes!==expected)
    throw Error('Размер Яндекс-архива в таблице не соответствует MP4.');
  const path=c.get('Яндекс: путь');
  if(!path||!path.startsWith(mtsYdFolder_()+'/')||!mtsYdPrivateLink_(path))
    throw Error('Путь файла должен принадлежать разрешённой папке Яндекс Диска.');
  const date=/^(\d{4}-\d{2}-\d{2})/.exec(c.get('Дата записи'));
  if(!date)throw Error('Нет корректной даты исходной записи.');
  const online=mtsRecLookupOnline_(c);
  if(!online)throw Error('МТС Линк не подтвердил исходную запись и сессию.');
  mtsRecDeleteConversion_(recordId,sessionId,conversionId,date[1]);
  const mp4=mtsRoomsApi_('get','fileSystem/file/'+encodeURIComponent(conversionId));
  if(Number(mp4.size)!==expected)
    throw Error('MP4 на МТС Линк имеет другой размер.');
  // Verify just before DELETE. This GET must not depend on previously saved status.
  const file=mtsYdGetResource_(path);
  if(!file||file.type!=='file'||Number(file.size)!==expected)
    throw Error('Яндекс Диск сейчас не подтверждает файл и точный размер MP4.');
  const uploadedAt=Date.parse(String(file.created||''));
  if(!Number.isFinite(uploadedAt)||uploadedAt>Date.now()||
     Date.now()-uploadedAt<MTS_REC_DELETE.minimumArchiveDays*86400000)
    throw Error('Архив на Яндекс Диске должен существовать не менее '+
      MTS_REC_DELETE.minimumArchiveDays+' полных дней. API должен вернуть дату создания.');
  return {recordId,sessionId,conversionId,path,bytes:expected,
    title:c.get('Дисциплина')||c.get('Название записи'),
    row:c.row,uploadedAt:new Date(uploadedAt).toISOString()};
}
/** A one-shot request: never use mtsRoomsApi_, which retries HTTP 429. */
function mtsRecDeleteCallOnce_(recordId){
  if(!/^\d+$/.test(recordId))throw Error('Некорректный ID удаляемой записи.');
  const res=UrlFetchApp.fetch(MTS_ROOMS.api+'records/'+encodeURIComponent(recordId),{
    method:'delete',
    headers:{'x-auth-token':mtsRoomsToken_()},
    contentType:'application/x-www-form-urlencoded',
    muteHttpExceptions:true,
    followRedirects:false
  });
  const code=res.getResponseCode();
  if(code!==204)throw Error('МТС Линк вернул HTTP '+code+
    '; исход операции требует отдельной проверки. Повторять DELETE нельзя.');
}

function mtsRecDeleteApply_(sh,row,preview) {
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(30000))throw Error('Другая операция выполняется.');
  try{
    const c=mtsRecContext_(sh,row);
    const live=mtsRecDeletePreflight_(c);
    if(live.recordId!==preview.recordId||live.sessionId!==preview.sessionId||
       live.conversionId!==preview.conversionId||live.path!==preview.path||
       live.bytes!==preview.bytes||live.title!==preview.title)
      throw Error('Данные записи изменились после подтверждения. Отменено.');
    const run={id:Utilities.getUuid()};
    const detail='Строка '+row+', запись '+live.recordId+', сессия '+
      live.sessionId+', конвертация '+live.conversionId+', размер '+
      live.bytes+' байт, Яндекс: '+live.path;
    if(!mtsCycleLog_(run,'удаление записи','ПЕРЕД УДАЛЕНИЕМ',detail))
      throw Error('Не удалось создать обязательную запись в «МТС Журнал».');
    // Durable state makes any uncertain outcome non-repeatable.
    c.set('МТС: удаление',MTS_REC_DELETE.pending);
    SpreadsheetApp.flush();
    try{
      mtsRecDeleteCallOnce_(live.recordId);
    }catch(e){
      mtsCycleLog_(run,'удаление записи','ИСХОД НЕИЗВЕСТЕН',detail+
        '; ошибка '+String(e.message||e).slice(0,180));
      throw Error('Исход удаления неизвестен: '+String(e.message||e)+
        ' Проверьте МТС Линк и «МТС Журнал» вручную; повтор запрещён.');
    }
    const when=new Date().toISOString();
    // No Yandex path/link/status/bytes are changed. Never remove the journal row.
    c.set('МТС: удаление',MTS_REC_DELETE.done);
    c.set('МТС: удалена, дата',when);
    c.set('МТС: просмотр записи',MTS_REC_DELETE.done);
    mtsCycleLog_(run,'удаление записи','УДАЛЕНА',detail+'; дата '+when);
    return {recordId:live.recordId,when};
  }finally{lock.releaseLock();}
}
function mtsRecDeleteSelected(){
  const ui=SpreadsheetApp.getUi();
  try{
    if(SpreadsheetApp.getActiveSheet().getName()!==MTS_REC.sheetName)
      throw Error('Выберите одну строку на листе «МТС Записи».');
    const sh=mtsRecSheet_();
    const rows=mtsBulkRows_(sh,'selected');
    if(rows.length!==1)throw Error('Удаляется только ОДНА запись за запуск. Выделите одну строку.');
    const c=mtsRecContext_(sh,rows[0]);
    const preview=mtsRecDeletePreflight_(c);
    if(ui.alert('Безвозвратное удаление онлайн-записи МТС Линк',
      'Одна запись: '+preview.title+'\nID записи: '+preview.recordId+
      '\nID сессии: '+preview.sessionId+'\nАрхив: '+preview.bytes+
      ' байт, на Яндексе более 7 дней.\n\n'+
      'Удалится ТОЛЬКО исходная онлайн-запись МТС Линк. Восстановить её нельзя. '+
      'Видео на Яндекс Диске и строка таблицы сохранятся. Продолжить?',
      ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
    const typed=ui.prompt('Последнее подтверждение удаления',
      'Введите ТОЧНО: УДАЛИТЬ '+preview.recordId,ui.ButtonSet.OK_CANCEL);
    if(typed.getSelectedButton()!==ui.Button.OK||
       typed.getResponseText().trim()!=='УДАЛИТЬ '+preview.recordId){
      ui.alert('Удаление отменено: текст подтверждения не совпал.');return;
    }
    const result=mtsRecDeleteApply_(sh,rows[0],preview);
    ui.alert('МТС Линк подтвердил удаление записи '+result.recordId+
      '\nДата: '+result.when+'\nНа Яндекс Диске файл сохранён.');
  }catch(e){mtsRoomsError_(e);}
}
