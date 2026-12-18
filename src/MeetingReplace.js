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
function mtsMeetingReplaceShiftDay_(day,delta){
  return new Date(Date.parse(day+'T00:00:00Z')+delta*86400000).toISOString().slice(0,10);
}
function mtsMeetingReplaceInventory_(from,to,targets,deadline,api=mtsRoomsApi_,sleep=ms=>Utilities.sleep(ms)){
  const limit=250,records=[],seen=new Set();let pages=0;
  function guard(){
    if(Date.now()>deadline)throw Error('Полный поиск не завершён: лимит времени. Ссылка не заменена.');
    if(++pages>500)throw Error('Полный поиск не завершён: лимит страниц. Ссылка не заменена.');
  }
  function scan(a,b){
    const localSeen=new Set(),localRecords=[];let offset=0;
    for(;;){
      const route='records?from='+encodeURIComponent(a+' 00:00:00')+
        '&to='+encodeURIComponent(b+' 23:59:59')+'&limit='+limit+'&offset='+offset;
      let batch;
      for(let attempt=0;;attempt++){
        guard();
        try{batch=mtsRoomsItems_(api('get',route,undefined,{retry429:false}));break;}
        catch(e){
          const status=/\bHTTP\s+(408|429|500|502|503|504)\b/i.exec(String(e.message||e));
          if(!status)throw e;
          // Discard the unfinished interval before splitting; never skip a failed page.
          if(a!==b&&status[1]!=='429'){
            const middle=mtsMeetingReplaceShiftDay_(a,Math.floor((Date.parse(b)-Date.parse(a))/172800000));
            scan(a,middle);scan(mtsMeetingReplaceShiftDay_(middle,1),b);return;
          }
          if(attempt>=2||Date.now()+1000*(attempt+1)>deadline)
            throw Error('МТС Линк временно не отвечает (HTTP '+status[1]+'). Период '+a+' — '+b+
              ', смещение '+offset+'. Проверка не завершена; ссылка не заменена.');
          sleep(1000*(attempt+1));
        }
      }
      if(batch.length>limit)throw Error('API нарушил лимит страницы.');
      if(!batch.length){
        for(const id of localSeen){
          if(seen.has(id))throw Error('Повторный ID между периодами API; полнота не подтверждена.');
          seen.add(id);
        }
        records.push(...localRecords);return;
      }
      for(const record of batch){
        const id=mtsMeetingReplaceId_(record?.id);
        if(!id||localSeen.has(id))throw Error('Повторный или неверный ID в API; полнота не подтверждена.');
        localSeen.add(id);
        const sid=String(record.eventSession?.id||'');
        if(!targets.has(sid))continue;
        if([true,1,'true','1'].includes(record.isDeleted))continue;
        const date=String(record.createAt||record.createdAt||'');
        if(!date||!mtsWorkHistoryLocalDay_(date))throw Error('У записи '+id+' отсутствует распознанная дата.');
        localRecords.push(record);
      }
      // A short page may be a server cap, not the end of the inventory.
      offset+=batch.length;
    }
  }
  scan(from,to);return records;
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
  const values=sh.getRange(row,1,1,sh.getLastColumn()).getDisplayValues()[0];
  const d=mtsRoomsRow_(sh,row,map,values),cell=sh.getRange(row,map['ссылка'][0]);
  return {d,linkNote:cell.getNote(),date:String(values[map['дата создания'][0]-1]||'')};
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
// Separate HTML callbacks: never suspend a server execution in ui.prompt/alert.
function mtsMeetingReplaceCache_(){return CacheService.getUserCache();}
function mtsMeetingReplaceSave_(token,p){
  const value=JSON.stringify(p);
  if(Utilities.newBlob(value).getBytes().length>90000)
    throw Error('Слишком много данных для одного подтверждения. Уточните период.');
  mtsMeetingReplaceCache_().put('mts-replace:'+token,value,1200);
}
function mtsMeetingReplaceLoad_(token,phase){
  if(!/^[a-f0-9-]{36}$/i.test(String(token||'')))throw Error('Неверный ID проверки.');
  const raw=mtsMeetingReplaceCache_().get('mts-replace:'+token);
  if(!raw)throw Error('Срок проверки истёк. Повторите проверку, ничего не изменяя вручную.');
  const p=JSON.parse(raw);
  if(p.phase!==phase)throw Error('Неверный этап проверки.');
  return p;
}
function mtsMeetingReplaceRead_(fn){
  for(let i=0;;i++){
    try{return fn();}
    catch(e){
      if(i>=2||!/слишком долго|timeout|timed out|service spreadsheets failed|временно недоступ|internal error/i.test(String(e.message||e)))throw e;
      Utilities.sleep(750*(i+1));
    }
  }
}
function mtsMeetingReplaceAt_(row,bookId,sheetId){
  const book=SpreadsheetApp.getActiveSpreadsheet();
  if(!book||book.getId()!==bookId)throw Error('Открыта другая таблица.');
  const name=PropertiesService.getScriptProperties().getProperty('MTS_MASTER_SHEET');
  const sh=name?book.getSheetByName(name):book.getSheets().find(s=>s.getSheetId()===sheetId);
  if(!sh||sh.getSheetId()!==sheetId||!Number.isInteger(row)||row<2||row>sh.getLastRow())throw Error('Исходный лист или строка изменились.');
  const map=mtsRoomsHeaderMap_(sh);
  for(const k of ['ссылка','аккаунт','дата создания','дисциплина','преподаватель'])
    if(map[k].length!==1)throw Error('Нужен ровно один столбец «'+k+'».');
  return {book,sh,map,snapshot:mtsMeetingReplaceSnapshot_(sh,row,map)};
}
function mtsMeetingReplaceFromMenu(){
  const ui=SpreadsheetApp.getUi(),sh=mtsMeetingMaster_(),book=SpreadsheetApp.getActiveSpreadsheet();
  if(SpreadsheetApp.getActiveSheet().getSheetId()!==sh.getSheetId())throw Error('Откройте основной лист встреч.');
  const selected=SpreadsheetApp.getActiveRange();
  if(!selected||selected.getNumRows()!==1||selected.getRow()<2)throw Error('Выберите одну строку дисциплины.');
  const row=selected.getRow(),bookId=book.getId(),sheetId=sh.getSheetId();
  const t=mtsMeetingReplaceRead_(()=>mtsMeetingReplaceAt_(row,bookId,sheetId)),d=t.snapshot.d;
  if(!d.title||!d.description||!d.link)throw Error('В строке нет дисциплины, преподавателя или текущей ссылки.');
  const token=Utilities.getUuid();
  mtsMeetingReplaceSave_(token,{phase:'input',row,bookId,sheetId,snapshot:t.snapshot});
  const html=HtmlService.createTemplateFromFile('MeetingReplaceDialog');
  html.token=token;html.caption='Строка '+row+' · '+d.title+' · '+d.description;
  ui.showModalDialog(html.evaluate().setWidth(590).setHeight(540),'Замена ссылки существующей встречей');
}
function mtsMeetingReplacePrepare(token,link,from){
  const p=mtsMeetingReplaceLoad_(token,'input'),d=p.snapshot.d;
  link=String(link||'').trim();from=mtsMeetingReplaceDate_(from);
  const to=Utilities.formatDate(new Date(),'Europe/Moscow','yyyy-MM-dd');
  if(from>to)throw Error('Дата начала позже сегодняшней.');
  // All spreadsheet reads are grouped before the long inventory callback.
  const t=mtsMeetingReplaceRead_(()=>mtsMeetingReplaceAt_(p.row,p.bookId,p.sheetId));
  if(JSON.stringify(t.snapshot)!==JSON.stringify(p.snapshot))throw Error('Строка изменилась. Откройте команду заново.');
  const index=mtsBulkMeetingIndex_(mtsRoomsListAll_('eventsessions/endless'));
  const members=mtsAccountsMembers_(mtsRoomsListAll_('organization/members')).byId;
  const old=mtsMeetingReplaceResolve_(d.link,index,members),next=mtsMeetingReplaceResolve_(link,index,members);
  if(old.sessionId===next.sessionId||old.eventId===next.eventId)throw Error('Это уже та же встреча.');
  const oldState=mtsRoomsReadState_(t.sh.getRange(p.row,t.map['ссылка'][0]));
  if(oldState&&(String(oldState.sessionId||'')!==old.sessionId||String(oldState.eventId||'')!==old.eventId||
     mtsBulkCanonicalLink_(oldState.link)!==mtsBulkCanonicalLink_(d.link)))throw Error('Текущая привязка конфликтует с API.');
  mtsMeetingReplaceRead_(()=>mtsMeetingReplaceAssertUnique_(t.sh,p.row,t.map,next,index));
  const existing=mtsMeetingReplaceRead_(()=>[...mtsMeetingReplaceExisting_(t.book)]);
  mtsMeetingReplaceSave_(token,{...p,phase:'scan',from,to,old,next,existing});
  return {owner:next.ownerEmail,title:next.title,description:next.description,link:next.apiLink,
    eventId:next.eventId,sessionId:next.sessionId};
}
function mtsMeetingReplaceScan(token){
  const p=mtsMeetingReplaceLoad_(token,'scan'),targets=new Map([[p.old.sessionId,p.old],[p.next.sessionId,p.next]]);
  // One bounded calendar interval per HTML callback; no SpreadsheetApp operations.
  const from=p.nextDay||p.from,weekEnd=mtsMeetingReplaceShiftDay_(from,6),to=weekEnd<p.to?weekEnd:p.to;
  const records=p.records||[],ids=new Set(records.map(r=>r.id));
  const batch=mtsMeetingReplaceInventory_(from,to,targets,Date.now()+220000);
  for(const r of batch){
    const id=String(r.id);
    if(ids.has(id))throw Error('Повторный ID записи между периодами API; полнота не подтверждена.');
    ids.add(id);records.push({id,sid:String(r.eventSession.id),date:String(r.createAt||r.createdAt||''),
      name:String(r.name||''),fields:mtsRecSourceFields_(r)});
  }
  const count=sid=>records.filter(r=>r.sid===sid).length;
  if(to<p.to){
    mtsMeetingReplaceSave_(token,{...p,records,nextDay:mtsMeetingReplaceShiftDay_(to,1)});
    return {pending:true,checkedThrough:to,to:p.to,old:count(p.old.sessionId),replacement:count(p.next.sessionId)};
  }
  const existing=new Set(p.existing),missing=records.filter(r=>!existing.has(r.id)).length;
  delete p.existing;delete p.nextDay;
  mtsMeetingReplaceSave_(token,{...p,phase:'ready',records});
  return {old:count(p.old.sessionId),replacement:count(p.next.sessionId),missing,from:p.from,to:p.to,
    owner:p.next.ownerEmail,title:p.next.title,description:p.next.description,link:p.next.apiLink,
    eventId:p.next.eventId,sessionId:p.next.sessionId};
}
function mtsMeetingReplaceSafe_(v){return typeof v==='string'&&/^[=+\-@]/.test(v)?"'"+v:v;}
function mtsMeetingReplaceBatchRows_(headers,records,ids,d,targets,urls){
  const cols=new Map(headers.map((h,i)=>[mtsRoomsNormalize_(h),i]));
  const rows=[];
  for(const r of records){
    if(ids.has(r.id))continue;
    const m=targets.get(r.sid);
    if(!m)throw Error('Неизвестный ID сессии при импорте.');
    const values={'Дисциплина':d.title,'Преподаватель':mtsRecTeacherValue_(d.description),
      'Аккаунт':m.ownerEmail,'ID сессии':r.sid,'ID записи':r.id,'Дата записи':r.date,
      'Название записи':r.name||d.title,'Статус конвертации':'Найдена, не конвертирована',
      ...r.fields,'Комментарий':'Импорт при замене ссылки · мероприятие '+m.eventId};
    const url=String(values['МТС: просмотр записи']||'').trim();
    if(url&&urls.has(url)&&urls.get(url)!==r.id)values['МТС: просмотр записи']='';
    else if(url)urls.set(url,r.id);
    for(const [raw,display] of MTS_REC_MB_PAIRS)
      if(cols.has(mtsRoomsNormalize_(display))&&Object.hasOwn(values,raw))values[display]=mtsRecMegabytes_(values[raw]);
    if(cols.has(mtsRoomsNormalize_('Длительность записи')))
      values['Длительность записи']=mtsRecDurationDisplay_(values['Длительность записи, с']);
    const row=Array(headers.length).fill('');
    for(const [k,v] of Object.entries(values)){
      const i=cols.get(mtsRoomsNormalize_(k));
      if(i==null)throw Error('В «МТС Записи» отсутствует столбец «'+k+'».');
      row[i]=mtsMeetingReplaceSafe_(v);
    }
    rows.push(row);ids.add(r.id);
  }
  return rows;
}
function mtsMeetingReplaceAppend_(dest,records,ids,d,targets){
  const width=dest.getLastColumn(),last=dest.getLastRow(),headers=dest.getRange(1,1,1,width).getDisplayValues()[0];
  const idCol=headers.findIndex(x=>mtsRoomsNormalize_(x)===mtsRoomsNormalize_('ID записи')),
    urlCol=headers.findIndex(x=>mtsRoomsNormalize_(x)===mtsRoomsNormalize_('МТС: просмотр записи'));
  if(idCol<0||urlCol<0)throw Error('Не найдены столбцы ID и просмотра записей.');
  const urls=new Map();
  if(last>1){
    const min=Math.min(idCol,urlCol),data=dest.getRange(2,min+1,last-1,Math.abs(idCol-urlCol)+1).getDisplayValues();
    for(const x of data){
      const url=String(x[urlCol-min]||'').trim(),id=String(x[idCol-min]||'').trim();
      if(url)urls.set(url,urls.has(url)&&urls.get(url)!==id?'!collision':id);
    }
  }
  const rows=mtsMeetingReplaceBatchRows_(headers,records,ids,d,targets,urls);
  if(!rows.length)return 0;
  if(last+rows.length>dest.getMaxRows())dest.insertRowsAfter(dest.getMaxRows(),last+rows.length-dest.getMaxRows());
  dest.getRange(last+1,1,rows.length,width).setValues(rows);
  return rows.length;
}
// Recover an empty sheet left behind by a failed insert/header write.
function mtsMeetingReplaceAudit_(book){
  const headers=['Время','Лист','Строка','Дисциплина','Преподаватель','Прежняя ссылка','Прежний аккаунт','Прежнее примечание','Прежняя дата создания','Новая ссылка','Новый аккаунт','eventId','sessionId','Период поиска','Записей найдено','Добавлено','Статус','Прежний eventId','Прежний sessionId','Прежний ownerId'];
  let audit=book.getSheetByName('МТС Замена ссылок');
  if(!audit)audit=book.insertSheet('МТС Замена ссылок');
  const last=audit.getLastRow();
  if(last===0){
    if(audit.getMaxColumns()<headers.length)audit.insertColumnsAfter(audit.getMaxColumns(),headers.length-audit.getMaxColumns());
    audit.getRange(1,1,1,headers.length).setValues([headers]);
    audit.setFrozenRows(1);
    SpreadsheetApp.flush();
  }else{
    if(audit.getMaxColumns()<17)throw Error('Неизвестный формат журнала замены: недостаточно столбцов.');
    const width=Math.min(audit.getMaxColumns(),headers.length);
    const header=audit.getRange(1,1,1,width).getDisplayValues()[0];
    const clean=v=>String(v||'').trim();
    // Only repair a partial header if the sheet contains no history and all
    // populated headings already match the expected positions.
    if(last===1&&header.every((v,i)=>!clean(v)||clean(v)===headers[i])){
      if(audit.getMaxColumns()<headers.length)audit.insertColumnsAfter(audit.getMaxColumns(),headers.length-audit.getMaxColumns());
      audit.getRange(1,1,1,headers.length).setValues([headers]);
      audit.setFrozenRows(1);
      SpreadsheetApp.flush();
    }else{
      const bad=headers.slice(0,17).findIndex((v,i)=>clean(header[i])!==v);
      const tail=header.slice(17).findIndex((v,i)=>clean(v)&&clean(v)!==headers[i+17]);
      if(bad>=0||tail>=0){
        const i=bad>=0?bad:tail+17;
        throw Error('Неизвестный формат журнала замены: столбец '+(i+1)+' должен называться «'+headers[i]+'». История не изменена.');
      }
      if(audit.getMaxColumns()<headers.length)audit.insertColumnsAfter(audit.getMaxColumns(),headers.length-audit.getMaxColumns());
      if(headers.slice(17).some((v,i)=>!clean(header[i+17])))audit.getRange(1,18,1,3).setValues([headers.slice(17)]);
    }
  }
  return audit;
}
function mtsMeetingReplaceApply(token){
  const p=mtsMeetingReplaceLoad_(token,'ready'),{old,next,row,records}=p,d=p.snapshot.d;
  const index=mtsBulkMeetingIndex_(mtsRoomsListAll_('eventsessions/endless'));
  const members=mtsAccountsMembers_(mtsRoomsListAll_('organization/members')).byId;
  const freshOld=mtsMeetingReplaceResolve_(d.link,index,members),freshNext=mtsMeetingReplaceResolve_(next.link,index,members);
  if(JSON.stringify([freshOld,freshNext])!==JSON.stringify([old,next]))throw Error('Данные МТС изменились после проверки.');
  const targets=new Map([[old.sessionId,old],[next.sessionId,next]]);
  const result=mtsBulkLock_(()=>{
    const {book,sh,map,snapshot}=mtsMeetingReplaceRead_(()=>mtsMeetingReplaceAt_(row,p.bookId,p.sheetId));
    if(JSON.stringify(snapshot)!==JSON.stringify(p.snapshot))throw Error('Строка изменилась после подтверждения.');
    mtsMeetingReplaceRead_(()=>mtsMeetingReplaceAssertUnique_(sh,row,map,next,index));
    const ids=mtsMeetingReplaceRead_(()=>mtsMeetingReplaceExisting_(book)),dest=book.getSheetByName(MTS_REC.sheetName);
    if(!dest)throw Error('Нет листа «МТС Записи».');
    const audit=mtsMeetingReplaceAudit_(book);
    audit.appendRow([new Date(),sh.getName(),row,d.title,d.description,d.link,d.account,snapshot.linkNote,snapshot.date,
      next.apiLink,next.ownerEmail,next.eventId,next.sessionId,p.from+' — '+p.to,records.length,0,'Начато',
      old.eventId,old.sessionId,old.ownerId].map(mtsMeetingReplaceSafe_));
    const ar=audit.getLastRow();SpreadsheetApp.flush();
    let added=0;
    try{
      added=mtsMeetingReplaceAppend_(dest,records,ids,d,targets);
      SpreadsheetApp.flush();
      const state={title:next.title||d.title,description:next.description,ownerId:next.ownerId,ownerEmail:next.ownerEmail,
        eventId:next.eventId,sessionId:next.sessionId,link:next.apiLink,eventPostStarted:false,sessionPostStarted:false,imported:true};
      const cell=sh.getRange(row,map['ссылка'][0]);
      cell.setValue(next.apiLink);
      sh.getRange(row,map['аккаунт'][0]).setValue(next.ownerEmail);
      const date=new Date(next.created);
      if(next.created&&Number.isFinite(date.getTime()))sh.getRange(row,map['дата создания'][0]).setValue(date);
      mtsRoomsSaveState_(cell,state);
      SpreadsheetApp.flush();
      audit.getRange(ar,16,1,2).setValues([[added,'Готово']]);
    }catch(e){
      // Never blindly retry a write with an unknown outcome.
      try{audit.getRange(ar,16,1,2).setValues([[added,'Ошибка — проверить журнал и строку: '+String(e.message||e).slice(0,300)]]);}catch(_){}
      throw Error('Этап записи в таблицу: '+String(e.message||e)+'. Проверьте «МТС Замена ссылок» перед повтором.');
    }
    return {complete:true,old:records.filter(r=>r.sid===old.sessionId).length,
      replacement:records.filter(r=>r.sid===next.sessionId).length,added,owner:next.ownerEmail};
  });
  mtsMeetingReplaceCache_().remove('mts-replace:'+token);
  return result;
}
