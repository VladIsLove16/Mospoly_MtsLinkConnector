/**
 * Recording discovery after transfers of permanent meetings.
 *
 * The currently bound room owns NEW recordings; OLD records may remain with
 * previously assigned MTS Link users. Resolve prior owners ONLY from:
 *  - numeric owner IDs preserved in verified meeting notes at transfer time;
 *  - completed rows of "МТС История ссылок", scoped by exact sessionId +
 *    eventId, with old email verified against organization/members.
 *
 * This never falls back to organisation-wide /records requests.
 */
function mtsRecDiscoverySources_(index){
  const groups=new Map(),warnings=[];
  function add(owner,sessionId,meeting){
    const id=String(owner||'').trim(),session=String(sessionId||'').trim();
    if(!/^\d+$/.test(id)||!/^\d+$/.test(session))
      throw Error('Для поиска записей нужен числовой ID владельца и сессии.');
    if(!groups.has(id))groups.set(id,new Map());
    groups.get(id).set(session,meeting);
  }
  for(const meeting of index.values()){
    if(!meeting.ownerId)
      throw Error('Для сессии '+meeting.sessionId+
        ' не сохранён ID аккаунта. Сначала привяжите встречу.');
    add(meeting.ownerId,meeting.sessionId,meeting);
    const ids=Array.isArray(meeting.recordingOwnerIds)?meeting.recordingOwnerIds:[];
    for(const id of ids)
      if(/^\d+$/.test(String(id))&&String(id)!==String(meeting.ownerId))
        add(id,meeting.sessionId,meeting);
  }
  // Test and dry-run environments with no spreadsheet history still support
  // current, verified owners. Production Apps Script always has SpreadsheetApp.
  if(typeof SpreadsheetApp==='undefined'||
     typeof SpreadsheetApp.getActiveSpreadsheet!=='function')
    return {groups,warnings,historical:0};
  const book=SpreadsheetApp.getActiveSpreadsheet();
  if(!book||typeof book.getSheetByName!=='function')
    return {groups,warnings,historical:0};
  const history=book.getSheetByName('МТС История ссылок');
  if(!history||history.getLastRow()<2)
    return {groups,warnings,historical:0};
  const rows=history.getDataRange().getDisplayValues();
  const normalize=s=>String(s||'').trim().toLowerCase();
  const header=rows[0].map(normalize);
  const column=name=>header.indexOf(normalize(name));
  const sid=column('sessionId'),eid=column('eventId');
  const old=column('Старый владелец'),status=column('Статус');
  if([sid,eid,old,status].some(x=>x<0)){
    warnings.push('В «МТС История ссылок» не найдены столбцы истории владельцев.');
    return {groups,warnings,historical:0};
  }
  // Never resolve user IDs from guessed usernames or the new owner's email.
  const oldByEmail=new Map();
  for(const row of rows.slice(1)){
    if(normalize(row[status])!=='готово')continue;
    const sessionId=String(row[sid]||'').trim(),meeting=index.get(sessionId);
    if(!meeting||String(meeting.eventId||'')!==String(row[eid]||'').trim())continue;
    const email=normalize(row[old]);
    if(!/^[^@\s]+@[^@\s]+$/.test(email)){
      warnings.push('Сессия '+sessionId+': прежний владелец не имеет корректного email.');
      continue;
    }
    if(!oldByEmail.has(email))oldByEmail.set(email,new Set());
    oldByEmail.get(email).add(sessionId);
  }
  if(!oldByEmail.size)return {groups,warnings,historical:0};
  const members=mtsRoomsListAll_('organization/members');
  const byEmail=new Map();
  for(const m of members){
    const email=normalize(m&&m.email),id=String(m&&m.id||'');
    if(!email||!/^\d+$/.test(id))continue;
    if(byEmail.has(email)&&byEmail.get(email)!==id)
      throw Error('У двух пользователей API одинаковый email '+email);
    byEmail.set(email,id);
  }
  let historical=0;
  for(const [email,sessions] of oldByEmail){
    const ownerId=byEmail.get(email);
    if(!ownerId){
      warnings.push('Исторический владелец '+email+
        ' отсутствует в organization/members; его архив не был проверен.');
      continue;
    }
    for(const sessionId of sessions){
      const before=groups.get(ownerId)?.has(sessionId);
      add(ownerId,sessionId,index.get(sessionId));
      if(!before&&String(index.get(sessionId).ownerId)!==ownerId)historical++;
    }
  }
  return {groups,warnings,historical};
}
