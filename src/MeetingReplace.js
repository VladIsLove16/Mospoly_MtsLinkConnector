/** Manual repair of a mistaken meeting reference. No MTS writes or owner transfers.
 * Both distinct sessions are searched, before the old reference is replaced.
 * All existing IDs in the three source registers are preserved.
 */
function mtsMeetingReplaceId_(v){return /^[1-9]\d*$/.test(String(v||''))?String(v):'';}
function mtsMeetingReplaceResolve_(link,index,members){
  const found=mtsBulkMatchMeeting_(link,index).meeting;
  if(!found)throw Error('Ссылка не подтверждена списком постоянных встреч МТС: '+link);
  const eventId=mtsMeetingReplaceId_(found.eventId),sessionId=mtsMeetingReplaceId_(found.id);
  if(!eventId||!sessionId||(index.byEvent.get(eventId)||[]).length!==1)
    throw Error('Неоднозначная пара мероприятие/сессия.');
  const ownerId=mtsMeetingReplaceId_(found.createdByUser?.id);
  const ownerEmail=String(members.get(ownerId)?.email||'').trim().toLowerCase();
  if(!ownerId||!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(ownerEmail))
    throw Error('МТС не подтвердил аккаунт владельца.');
  if(found.createdByUser?.email&&String(found.createdByUser.email).trim().toLowerCase()!==ownerEmail)
    throw Error('Email владельца в ответах API различается.');
  const apiLink=String(found.link||'').trim();
  if(!apiLink||String(mtsBulkMatchMeeting_(apiLink,index).meeting?.id||'')!==sessionId)
    throw Error('МТС не подтвердил актуальную ссылку сессии.');
  const event=mtsRoomsApi_('get','organization/events/'+eventId);
  if(String(event?.id||'')!==eventId)throw Error('МТС не подтвердил ID мероприятия.');
  const eventOwner=mtsMeetingReplaceId_(event.createUserId||event.createUser?.id||event.createdByUser?.id);
  if(eventOwner&&eventOwner!==ownerId)throw Error('Владелец мероприятия и сессии различаются.');
  return {link,apiLink,eventId,sessionId,ownerId,ownerEmail,
    title:String(found.name||event.name||''),description:String(found.description||event.description||''),
    created:String(event.createAt||event.createdAt||'')};
}
function mtsMeetingReplaceDate_(value){
  const s=String(value||'').trim(),date=new Date(s+'T00:00:00Z');
  if(!/^\d{4}-\d{2}-\d{2}$/.test(s)||!Number.isFinite(date.getTime())||date.toISOString().slice(0,10)!==s)
    throw Error('Дата должна быть действительной датой ГГГГ-ММ-ДД.');
  return s;
}
function mtsMeetingReplaceInventory_(from,to,targets,deadline,api=mtsRoomsApi_){
  const limit=500,seen=new Set(),records=[];
  let offset=0;
  for(let page=0;page<500;page++){
    if(Date.now()>deadline)throw Error('Полный поиск не завершён: лимит времени. Ссылка не заменена.');
    const route='records?from='+encodeURIComponent(from+' 00:00:00')+
      '&to='+encodeURIComponent(to+' 23:59:59')+'&limit='+limit+'&offset='+offset;
    const batch=mtsRoomsItems_(api('get',route,undefined,{retry429:false}));
    if(batch.length>limit)throw Error('API нарушил лимит страницы.');
    if(!batch.length)return records;
    for(const record of batch){
      const id=mtsMeetingReplaceId_(record?.id);
      if(!id||seen.has(id))throw Error('Повторный или неверный ID в API; полнота не подтверждена.');
      seen.add(id);
      const sid=String(record.eventSession?.id||'');
      if(!targets.has(sid))continue;
      if([true,1,'true','1'].includes(record.isDeleted))continue;
      const date=String(record.createAt||record.createdAt||'');
      if(!date||!mtsWorkHistoryLocalDay_(date))throw Error('У записи '+id+' отсутствует распознанная дата.');
      records.push(record);
    }
    // A short page may be a server cap, not the end of the inventory.
    offset+=batch.length;
  }
  throw Error('Полный поиск не завершён: лимит страниц. Ссылка не заменена.');
}
function mtsMeetingReplaceExisting_(book){
  const ids=new Set();
  for(const name of [MTS_REC.sheetName,'МТС Архив записей','Комиссионные записи']){
    const sh=book.getSheetByName(name);
    if(!sh)continue;
    const col=mtsRecColumns_(sh)[mtsRoomsNormalize_('ID записи')];
    if(!col)throw Error('В листе «'+name+'» нет столбца ID записи.');
    for(const id of mtsRecExistingIds_(sh))ids.add(id);
  }
  return ids;
}
function mtsMeetingReplaceSnapshot_(sh,row,map){
  const d=mtsRoomsRow_(sh,row,map),cell=sh.getRange(row,map['ссылка'][0]);
  return {d,linkNote:cell.getNote(),date:sh.getRange(row,map['дата создания'][0]).getDisplayValue()};
}
function mtsMeetingReplaceAssertUnique_(sh,row,map,next,index){
  const col=map['ссылка'][0],count=sh.getLastRow()-1;
  if(count<1)return;
  const range=sh.getRange(2,col,count,1),values=range.getDisplayValues(),notes=range.getNotes();
  for(let i=0;i<count;i++){
    if(i+2===row)continue;
    const v=values[i][0],note=notes[i][0];
    const matched=mtsBulkMatchMeeting_(v,index).meeting;
    const ids=mtsBulkLinkIds_(v);
    let state=null;
    if(note&&note.startsWith(MTS_ROOMS.statePrefix)){
      try{state=JSON.parse(note.slice(MTS_ROOMS.statePrefix.length));}
      catch(_){throw Error('Повреждена привязка строки '+(i+2)+'.');}
    }
    if(String(matched?.id||'')===next.sessionId||ids?.sessionId===next.sessionId||
      mtsBulkLegacyEventId_(v)===next.eventId||String(state?.sessionId||'')===next.sessionId||
      String(state?.eventId||'')===next.eventId)
      throw Error('Новая встреча уже привязана к строке '+(i+2)+'. Замена запрещена.');
  }
}
function mtsMeetingReplaceFromMenu(){
  const ui=SpreadsheetApp.getUi(),sh=mtsMeetingMaster_(),book=SpreadsheetApp.getActiveSpreadsheet();
  if(SpreadsheetApp.getActiveSheet().getSheetId()!==sh.getSheetId())
    throw Error('Откройте основной лист встреч.');
  const selected=SpreadsheetApp.getActiveRange();
  if(!selected||selected.getNumRows()!==1||selected.getRow()<2)throw Error('Выберите одну строку дисциплины.');
  const row=selected.getRow(),map=mtsRoomsHeaderMap_(sh);
  for(const k of ['ссылка','аккаунт','дата создания','дисциплина','преподаватель'])
    if(map[k].length!==1)throw Error('Нужен ровно один столбец «'+k+'».');
  const snapshot=mtsMeetingReplaceSnapshot_(sh,row,map),d=snapshot.d;
  if(!d.title||!d.description||!d.link)throw Error('В строке нет дисциплины, преподавателя или текущей ссылки.');
  const input=ui.prompt('Замена ссылки существующей встречей',
    'Строка '+row+': '+d.title+'\n'+d.description+'\nВставьте ранее выданную постоянную ссылку МТС.',ui.ButtonSet.OK_CANCEL);
  if(input.getSelectedButton()!==ui.Button.OK)return {aborted:true};
  const link=String(input.getResponseText()).trim();
  const period=ui.prompt('Начало поиска записей','Введите дату начала поиска (ГГГГ-ММ-ДД), не позднее создания старой встречи.',ui.ButtonSet.OK_CANCEL);
  if(period.getSelectedButton()!==ui.Button.OK)return {aborted:true};
  const from=mtsMeetingReplaceDate_(period.getResponseText()),
    to=Utilities.formatDate(new Date(),'Europe/Moscow','yyyy-MM-dd');
  if(from>to)throw Error('Дата начала позже сегодняшней.');
  const begin=Date.now();
  const meetings=mtsRoomsListAll_('eventsessions/endless'),index=mtsBulkMeetingIndex_(meetings);
  const members=mtsAccountsMembers_(mtsRoomsListAll_('organization/members')).byId;
  const old=mtsMeetingReplaceResolve_(d.link,index,members),next=mtsMeetingReplaceResolve_(link,index,members);
  if(old.sessionId===next.sessionId||old.eventId===next.eventId)throw Error('Это уже та же встреча.');
  const oldState=mtsRoomsReadState_(sh.getRange(row,map['ссылка'][0]));
  if(oldState&&(String(oldState.sessionId||'')!==old.sessionId||String(oldState.eventId||'')!==old.eventId||
     mtsBulkCanonicalLink_(oldState.link)!==mtsBulkCanonicalLink_(d.link)))
    throw Error('Текущая привязка конфликтует с API.');
  mtsMeetingReplaceAssertUnique_(sh,row,map,next,index);
  // Retain recordings from the discarded current meeting as well.
  const targets=new Map([[old.sessionId,old],[next.sessionId,next]]);
  const records=mtsMeetingReplaceInventory_(from,to,targets,begin+200000);
  const existing=mtsMeetingReplaceExisting_(book);
  const count=sid=>records.filter(r=>String(r.eventSession.id)===sid).length;
  const missing=records.filter(r=>!existing.has(String(r.id))).length;
  const summary='Строка '+row+': '+d.title+'\n'+d.description+
    '\nТекущая встреча: '+old.eventId+' / '+old.sessionId+' · '+old.ownerEmail+' · записей '+count(old.sessionId)+
    '\nЗамена: '+next.apiLink+'\nНазвание в МТС: '+next.title+'\nОписание: '+next.description+
    '\nВладелец: '+next.ownerEmail+'\nID: '+next.eventId+' / '+next.sessionId+
    '\nПериод: '+from+' — '+to+'\nЗаписей замены: '+count(next.sessionId)+
    '\nНовых ID обеих встреч: '+missing+
    '\nСмена ссылки и аккаунта в ППС, импорт найденных записей, сохранение прежней привязки в журнале. '+
    'Встречи на сервере, права, внешние листы и конвертации не изменяются.';
  if(ui.alert('Подтвердите принадлежность и замену',summary,ui.ButtonSet.YES_NO)!==ui.Button.YES)return {aborted:true};
  const result=mtsBulkLock_(()=>{
    if(JSON.stringify(mtsMeetingReplaceSnapshot_(sh,row,map))!==JSON.stringify(snapshot))
      throw Error('Строка изменилась после подтверждения.');
    const freshIndex=mtsBulkMeetingIndex_(mtsRoomsListAll_('eventsessions/endless'));
    const freshMembers=mtsAccountsMembers_(mtsRoomsListAll_('organization/members')).byId;
    const freshOld=mtsMeetingReplaceResolve_(d.link,freshIndex,freshMembers),
      freshNext=mtsMeetingReplaceResolve_(link,freshIndex,freshMembers);
    if(JSON.stringify([freshOld,freshNext])!==JSON.stringify([old,next]))
      throw Error('Данные МТС изменились после подтверждения. Повторите проверку.');
    mtsMeetingReplaceAssertUnique_(sh,row,map,next,freshIndex);
    const ids=mtsMeetingReplaceExisting_(book),dest=mtsRecSheet_();
    let audit=book.getSheetByName('МТС Замена ссылок');
    if(!audit){audit=book.insertSheet('МТС Замена ссылок');audit.appendRow(['Время','Лист','Строка','Дисциплина','Преподаватель','Прежняя ссылка','Прежний аккаунт','Прежнее примечание','Прежняя дата создания','Новая ссылка','Новый аккаунт','eventId','sessionId','Период поиска','Записей найдено','Добавлено','Статус']);audit.setFrozenRows(1);}
    const header=audit.getRange(1,1,1,17).getDisplayValues()[0];
    if(header[0]!=='Время'||header[16]!=='Статус')throw Error('Неизвестный формат журнала замены.');
    audit.appendRow([new Date(),sh.getName(),row,d.title,d.description,d.link,d.account,snapshot.linkNote,snapshot.date,
      next.apiLink,next.ownerEmail,next.eventId,next.sessionId,from+' — '+to,records.length,0,'Начато']);
    const ar=audit.getLastRow();SpreadsheetApp.flush();
    let added=0;
    try{
      for(const r of records){
        const id=String(r.id),m=targets.get(String(r.eventSession.id));
        if(ids.has(id))continue;
        mtsRecAppend_(dest,{'Дисциплина':d.title,'Преподаватель':mtsRecTeacherValue_(d.description),
          'Аккаунт':m.ownerEmail,'ID сессии':m.sessionId,'ID записи':id,
          'Дата записи':String(r.createAt||r.createdAt||''),'Название записи':String(r.name||d.title),
          'Статус конвертации':'Найдена, не конвертирована',...mtsRecSourceFields_(r),
          'Комментарий':'Импорт при замене ссылки · мероприятие '+m.eventId});
        ids.add(id);added++;
      }
      const state={title:next.title||d.title,description:next.description,ownerId:next.ownerId,ownerEmail:next.ownerEmail,
        eventId:next.eventId,sessionId:next.sessionId,link:next.apiLink,eventPostStarted:false,sessionPostStarted:false,imported:true};
      const cell=sh.getRange(row,map['ссылка'][0]);
      // Keep old metadata in the audit; never reuse old meeting IDs.
      cell.setValue(next.apiLink);
      sh.getRange(row,map['аккаунт'][0]).setValue(next.ownerEmail);
      const date=new Date(next.created);
      if(next.created&&Number.isFinite(date.getTime()))
        sh.getRange(row,map['дата создания'][0]).setValue(date);
      mtsRoomsSaveState_(cell,state);
      SpreadsheetApp.flush();
      audit.getRange(ar,16,1,2).setValues([[added,'Готово']]);
    }catch(e){
      audit.getRange(ar,16,1,2).setValues([[added,'Ошибка — проверить журнал и строку: '+String(e.message||e).slice(0,300)]]);
      throw e;
    }
    const result={complete:true,old:count(old.sessionId),replacement:count(next.sessionId),added,owner:next.ownerEmail};
    return result;
  });
  ui.alert('Замена завершена. Владелец: '+result.owner+'; записей новой встречи: '+result.replacement+'; прежней: '+result.old+'; добавлено в МТС Записи: '+result.added+'.');
  return result;
}
