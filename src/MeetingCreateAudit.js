/**
 * Unified meeting-creation audit. "МТС История ссылок" records owner
 * transfers, NOT unsuccessful creations. All creation diagnostics belong to
 * the existing "МТС Журнал"; no new sheet or persistent per-row flags.
 */
function mtsMeetingCreateMissing_(d){
  const missing=[];
  if(!d||!d.title)missing.push('дисциплина');
  if(!d||!d.description)missing.push('преподаватель');
  if(!d||!d.teacherEmails||!d.teacherEmails.length)missing.push('почта преподавателя');
  if(!d||!d.managerEmails||!d.managerEmails.length)missing.push('почта менеджеров преподавателя');
  return missing;
}
function mtsMeetingCreateAudit_(sh,row,status,reason,operation,runId){
  const stage='создание встреч';
  const name=sh&&typeof sh.getName==='function'?sh.getName():'основной лист';
  let partner='',subject='';
  if(sh&&row>=2){
    try{
      const headers=sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0];
      for(let i=0;i<headers.length;i++){
        const column=String(headers[i]||'').replace(/ё/gi,'е').trim().toLowerCase();
        if(column==='партнер')partner=sh.getRange(row,i+1).getDisplayValue().trim();
        if(column==='дисциплина')subject=sh.getRange(row,i+1).getDisplayValue().trim();
      }
    }catch(e){Logger.log('Не удалось прочитать метаданные строки для журнала: '+String(e));}
  }
  const summary=(row>=2?'Строка '+row+'; ':'')+
    (partner?'партнёр '+partner+'; ':'')+
    (subject?'дисциплина '+subject+'; ':'')+
    String(reason||'').slice(0,420);
  Logger.log(JSON.stringify({audit:stage,status,source:operation||'',message:summary}));
  if(typeof mtsAuditWrite_!=='function')return false;
  return mtsAuditWrite_(new Date(),runId||'',stage,status,summary,
    operation||'Создание постоянной встречи','','',name);
}
