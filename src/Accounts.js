/**
 * Visible owner allowlist. MTS Link display name and "Использовать" are
 * user inputs; email, ID and meeting count come from an explicit API refresh.
 * The selection is identical in test and production projects.
 */
const MTS_ACCOUNTS=Object.freeze({
  sheet:'МТС Аккаунты',
  headers:['Имя в МТС Линк','Email','ID аккаунта','Использовать','Постоянных встреч']
});
function mtsAccountsEmail_(value){return String(value||'').trim().toLowerCase();}
function mtsAccountsName_(member){
  const full=[member.name,member.secondName].filter(Boolean).join(' ').trim();
  return String(member.nickname||full||member.email||'').trim();
}
function mtsAccountsMembers_(members){
  const byEmail=new Map(),byId=new Map();
  for(const m of members){
    const email=mtsAccountsEmail_(m.email);
    if(!email||m.id==null)continue;
    const id=String(m.id);
    if(byEmail.has(email)&&String(byEmail.get(email).id)!==id)
      throw Error('API вернул один email у разных аккаунтов: '+email);
    if(byId.has(id)&&mtsAccountsEmail_(byId.get(id).email)!==email)
      throw Error('API вернул один ID у разных email: '+id);
    byEmail.set(email,m);byId.set(id,m);
  }
  return {byEmail,byId};
}
/** Persist only a bounded last-observed API finding for the existing monitor.
 * Same names are legal; only name-only resolution and automatic enrollment
 * of an ambiguous numbered room need human selection by email. */
function mtsAccountsRecordNameConflicts_(members){
  const groups=new Map();
  for(const r of mtsRoomsFindMembers_(members)){
    if(!groups.has(r.number))groups.set(r.number,new Map());
    groups.get(r.number).set(String(r.id),r.email);
  }
  const conflicts=[...groups].filter(([,g])=>g.size>1).map(([number,g])=>({
    number,total:g.size,detail:[...g].slice(0,5).map(([id,email])=>email+' (ID '+id+')').join('; ').slice(0,280)
  }));
  try{
    const p=PropertiesService.getScriptProperties();
    p.setProperty('MTS_ACCOUNT_NAME_CONFLICTS_V1',JSON.stringify({at:new Date().toISOString(),total:conflicts.length,items:conflicts.slice(0,15)}));
  }catch(_){/* Optional diagnostics must not block verified account selection. */}
  return conflicts;
}
function mtsAccountsNameConflicts_(){
  const raw=PropertiesService.getScriptProperties().getProperty('MTS_ACCOUNT_NAME_CONFLICTS_V1');
  return raw?JSON.parse(raw):null;
}

/** Never use fuzzy search: a display name must resolve to exactly one member. */
function mtsAccountsResolve_(name,members){
  const wanted=mtsRoomsNormalize_(name);
  const matches=new Map();
  const numbered=/^комната\s*№?\s*(\d+)$/.exec(wanted);
  for(const member of members){
    if(member.id==null||!member.email)continue;
    const first=String(member.name||'').trim(),last=String(member.secondName||'').trim();
    const variants=[member.nickname,member.name,member.secondName,
      first+' '+last,last+' '+first,member.email].map(mtsRoomsNormalize_).filter(Boolean);
    if(variants.includes(wanted)||numbered&&mtsRoomsNumbers_(member).includes(Number(numbered[1])))
      matches.set(String(member.id),member);
  }
  if(matches.size===0)throw Error('Аккаунт «'+name+'» не найден по имени в API МТС Линк.');
  if(matches.size>1)throw Error('Имя «'+name+'» неоднозначно: '+matches.size+
    ' аккаунта: '+[...matches.values()].slice(0,8).map(m=>mtsAccountsEmail_(m.email)+' (ID '+m.id+')').join('; ')+
    '. Укажите email в столбце «Email» (B).');
  return [...matches.values()][0];
}
/** Email is the identity when available; display names are optional and non-unique. */
function mtsAccountsResolveRow_(row,members){
  if(row.email){
    const member=mtsAccountsMembers_(members).byEmail.get(row.email);
    if(!member)throw Error('Аккаунт с email '+row.email+' не найден в организации.');
    return member;
  }
  if(row.id){
    const member=mtsAccountsMembers_(members).byId.get(String(row.id));
    if(!member)throw Error('Аккаунт с ID '+row.id+' не найден в организации.');
    return member;
  }
  return mtsAccountsResolve_(row.name,members);
}
function mtsAccountsEnsureSheet_(){
  const book=SpreadsheetApp.getActiveSpreadsheet();
  let sh=book.getSheetByName(MTS_ACCOUNTS.sheet);
  if(sh&&sh.getLastRow()>0)return sh;
  if(!sh)sh=book.insertSheet(MTS_ACCOUNTS.sheet);
  if(sh.getMaxColumns()<MTS_ACCOUNTS.headers.length)
    sh.insertColumnsAfter(sh.getMaxColumns(),MTS_ACCOUNTS.headers.length-sh.getMaxColumns());
  sh.getRange(1,1,1,MTS_ACCOUNTS.headers.length)
    .setValues([MTS_ACCOUNTS.headers]).setFontWeight('bold');
  sh.setFrozenRows(1);
  return sh;
}
function mtsAccountsRead_(){
  const sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(MTS_ACCOUNTS.sheet);
  if(!sh)throw Error('Нет листа «'+MTS_ACCOUNTS.sheet+
    '». Создайте его через «Создать листы тестовой таблицы» или команду обновления аккаунтов.');
  if(sh.getLastRow()===0)throw Error('Лист «'+MTS_ACCOUNTS.sheet+'» пуст: нужны заголовки.');
  const headings=sh.getRange(1,1,1,Math.max(sh.getLastColumn(),MTS_ACCOUNTS.headers.length))
    .getDisplayValues()[0];
  if(MTS_ACCOUNTS.headers.some((h,i)=>mtsRoomsNormalize_(headings[i])!==mtsRoomsNormalize_(h)))
    throw Error('Неверные заголовки «'+MTS_ACCOUNTS.sheet+'». Ожидаются: '+MTS_ACCOUNTS.headers.join(', '));
  const n=sh.getLastRow()-1;
  const values=n?sh.getRange(2,1,n,MTS_ACCOUNTS.headers.length).getDisplayValues():[];
  const rows=[],seenIds=new Set(),seenEmails=new Set();
  values.forEach((v,i)=>{
    const name=String(v[0]||'').trim();
    const email=mtsAccountsEmail_(v[1]);
    if(!name&&!email){
      // Empty/reserved rows are not accounts, even if they contain a flag or old count.
      return;
    }
    if(email&&!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email))
      throw Error('Строка '+(i+2)+': некорректный email из API.');
    // Names are labels, not unique identifiers. Different emails may share one name.
    if(email&&seenEmails.has(email))throw Error('Повторяющийся email аккаунта: '+email);
    if(email)seenEmails.add(email);
    const value=mtsRoomsNormalize_(v[3]);
    if(value&&!['да','нет','true','false','1','0'].includes(value))
      throw Error('Строка '+(i+2)+': «Использовать» должно быть Да или Нет.');
    const id=String(v[2]||'').trim();
    if(id&&seenIds.has(id))throw Error('Повтор ID аккаунта: '+id);
    if(id)seenIds.add(id);
    rows.push({row:i+2,name,email,id,
      use:['да','true','1'].includes(value),raw:v});
  });
  return {sh,rows,values};
}
function mtsAccountsCount_(meetings){
  const counts=new Map(),seen=new Map();
  for(const m of meetings){
    const id=m.createdByUser&&m.createdByUser.id;
    if(id==null)throw Error('В списке постоянных встреч отсутствует createdByUser.id.');
    const key=String(id),session=String(m.id??'').trim();
    if(session){
      if(seen.has(session)){
        if(seen.get(session)!==key)throw Error('API вернул разных владельцев постоянной встречи '+session+'; счётчики не обновлены.');
        continue;
      }
      seen.set(session,key);
    }
    counts.set(key,(counts.get(key)||0)+1);
  }
  return counts;
}
/**
 * After a confirmed permanent meeting, refresh ONLY its owner's count from
 * the same remote endless-session list that confirmed the session and owner.
 * Never change the manual
 * «Использовать» flag or account identity. No nested script lock: meeting
 * creation already holds its own lock and the row is already committed.
 */
function mtsAccountsRefreshCreatedOwner_(room,verifiedMeetings){
  if(!room||room.id==null||!room.email)return false;
  const {sh,rows}=mtsAccountsRead_();
  const matches=rows.filter(r=>r.id===String(room.id)&&
    r.email===mtsAccountsEmail_(room.email));
  if(matches.length!==1)throw Error('МТС Аккаунты: созданная встреча принадлежит аккаунту, не найденному однозначно в реестре.');
  const meetings=Array.isArray(verifiedMeetings)?verifiedMeetings:mtsRoomsListAll_('eventsessions/endless');
  const counts=mtsAccountsCount_(meetings);
  const actual=counts.get(String(room.id))||0;
  const cell=sh.getRange(matches[0].row,5);
  cell.setValue(actual); // Always overwrite from the verified API snapshot, including decreases.
  if(typeof SpreadsheetApp.flush==='function')SpreadsheetApp.flush();
  return true;
}

/** Explicit read-only API refresh + update to account registry only. */
function mtsAccountsRefresh_(){
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(30000))throw Error('Обновление аккаунтов: другая операция выполняется.');
  try{
    mtsAccountsEnsureSheet_();
    const {sh,rows,values}=mtsAccountsRead_();
    const members=mtsRoomsListAll_('organization/members');
    mtsAccountsMembers_(members);
    mtsAccountsRecordNameConflicts_(members);
    const meetings=mtsRoomsListAll_('eventsessions/endless');
    const counts=mtsAccountsCount_(meetings);
    const warnings=[],errors=[],changes=new Map(),resolvedIds=new Set();
    for(const r of rows){
      let member;
      try{member=mtsAccountsResolveRow_(r,members);}
      catch(e){
        // Unknown/ambiguous display names are not a reason to abandon valid rows.
        // An unresolved row is left intact and cannot authorize meeting creation.
        warnings.push('Строка '+r.row+': '+String(e.message||e));
        continue;
      }
      const id=String(member.id);
      const email=mtsAccountsEmail_(member.email);
      if(resolvedIds.has(id)){
        warnings.push('Строка '+r.row+': аккаунт уже указан в другой строке; повтор пропущен.');
        continue;
      }
      if((r.id&&r.id!==id)||(r.email&&r.email!==email)){
        errors.push('Строка '+r.row+': email не совпадает с сохранённым ID/email. '+
          'Проверьте изменение аккаунта и очистите старые ID/email вручную.');
        continue;
      }
      resolvedIds.add(id);
      changes.set(r.row,{name:mtsAccountsName_(member),email,id,
        count:counts.get(id)||0});
    }
    if(errors.length)throw Error('Аккаунты не обновлены:\n'+errors.slice(0,8).join('\n'));
    const countChanges=[];
    for(const r of rows){const update=changes.get(r.row);if(update&&String(r.raw[4]??'').trim()!==String(update.count))
      countChanges.push({email:update.email,before:String(r.raw[4]??''),after:update.count});}
    const n=values.length;
    if(n){
      const names=values.map((v,i)=>{
        const update=changes.get(i+2);
        return [update?update.name:v[0]];
      });
      const emailsAndIds=values.map((v,i)=>{
        const update=changes.get(i+2);
        return update?[update.email,update.id]:[v[1],v[2]];
      });
      const usage=values.map((v,i)=>{
        const update=changes.get(i+2);
        return [update?update.count:v[4]];
      });
      sh.getRange(2,3,n,1).setNumberFormat('@'); // IDs must stay exact text.
      sh.getRange(2,1,n,1).setValues(names);
      sh.getRange(2,2,n,2).setValues(emailsAndIds);
      sh.getRange(2,5,n,1).setValues(usage);
      if(typeof SpreadsheetApp.flush==='function')SpreadsheetApp.flush();
    }
    const totalMeetings=[...changes.values()].reduce((sum,x)=>sum+x.count,0);
    return {updated:changes.size,countChanged:countChanges.length,countChanges,totalMeetings,
      eligible:rows.filter(r=>r.use&&changes.has(r.row)).length,warnings};
  }finally{lock.releaseLock();}
}
function mtsAccountsRefreshFromMenu(){
  const ui=SpreadsheetApp.getUi();
  try{
    const r=mtsAccountsRefresh_();
    const summary='Проверено аккаунтов: '+r.updated+'; счётчиков изменено: '+r.countChanged+'; постоянных встреч у проверенных аккаунтов: '+r.totalMeetings;
    if(typeof mtsAuditWrite_==='function')try{mtsAuditWrite_(new Date(),'','аккаунты','обновлено',summary,'Обновить аккаунты из МТС Линк','','','МТС Аккаунты');}catch(_){}
    ui.alert('Реестр аккаунтов обновлён.\nПроверено существующих: '+r.updated+
      '\nСчётчиков перезаписано из API: '+r.updated+'; изменилось: '+r.countChanged+
      '\nПостоянных встреч у проверенных аккаунтов: '+r.totalMeetings+
      (r.countChanges.length?'\nИзменения:\n'+r.countChanges.slice(0,10).map(x=>x.email+': '+(x.before||'пусто')+' → '+x.after).join('\n'):'\nЧисла проверенных аккаунтов совпали с API.')+
      '\nПодтверждено разрешённых: '+r.eligible+
      '\nПропущено неоднозначных/ненайденных: '+r.warnings.length+
      (r.warnings.length?'\n'+r.warnings.slice(0,10).join('\n'):'')+
      '\nДля пропущенных укажите email в столбце B. '+
      'Чтобы дополнить реестр, выполните «Добавить первую свободную комнату» или «Добавить комнаты массово».');
  }catch(e){ui.alert('Аккаунты: '+String(e.message||e));throw e;}
}
/** Source of truth for all meeting creation; fails closed on incomplete IDs. */
function mtsAccountsSelected_(members,allowEmpty){
  const {rows}=mtsAccountsRead_();
  const enabled=rows.filter(r=>r.use);
  if(!enabled.length){
    if(allowEmpty)return [];
    throw Error('На листе «МТС Аккаунты» нет строк с «Использовать» = Да.');
  }
  const {byEmail}=mtsAccountsMembers_(members);
  return enabled.map(r=>{
    const member=mtsAccountsResolveRow_(r,members);
    if(!r.email||!r.id||mtsAccountsEmail_(member.email)!==r.email||
      String(member.id)!==r.id||byEmail.get(r.email)!==member)
      throw Error('Строка '+r.row+': аккаунт '+(r.name||r.email)+
        ' не подтверждён. Выполните «Обновить аккаунты из МТС Линк».');
    const first=String(member.name||'').trim(),last=String(member.secondName||'').trim();
    const labels=[member.nickname,member.name,member.secondName,
      first+' '+last,last+' '+first].map(mtsRoomsNormalize_).filter(Boolean);
    const numbers=mtsRoomsNumbers_(member);
    return {email:r.email,id:String(member.id),number:numbers.length===1?numbers[0]:null,labels};
  });
}

/** Select only numbered, existing organization members with free capacity.
 * Existing rows (including disabled and unrefreshed ones) are reserved. */
function mtsAccountsFreeCandidates_(members,counts){
  const {byId}=mtsAccountsMembers_(members);
  mtsAccountsEnsureSheet_();
  const {sh,rows}=mtsAccountsRead_();
  const occupied=new Set(rows.map(r=>r.id).filter(Boolean));
  const emails=new Set(rows.map(r=>r.email).filter(Boolean));
  for(const row of rows){
    if(row.id)continue;
    const member=mtsAccountsResolveRow_(row,members);
    occupied.add(String(member.id));
    emails.add(mtsAccountsEmail_(member.email));
  }
  const candidates=[],numbered=mtsRoomsFindMembers_(members),groups=new Map();
  for(const r of numbered){if(!groups.has(r.number))groups.set(r.number,new Set());groups.get(r.number).add(String(r.id));}
  for(const room of numbered){
    // Auto-enrol only unambiguous numbered labels. Explicit email enrollment is allowed.
    if(groups.get(room.number).size!==1)continue;
    const id=String(room.id),email=mtsAccountsEmail_(room.email);
    if(occupied.has(id)||emails.has(email)||(counts.get(id)||0)>=MTS_ROOMS.standardLimit)continue;
    const member=byId.get(id);
    if(!member||!/^[1-9]\d*$/.test(id)||!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email))
      throw Error('Комната '+room.number+': некорректный ID или email в API.');
    occupied.add(id);emails.add(email);
    candidates.push({email,id,number:room.number,name:mtsAccountsName_(member),
      count:counts.get(id)||0,
      labels:[member.nickname,member.name,member.secondName].map(mtsRoomsNormalize_).filter(Boolean)});
  }
  return {sh,candidates};
}
/** A single Sheets batch; caller owns the shared ScriptLock. */
function mtsAccountsAppendCandidates_(sh,candidates){
  if(!candidates.length)return [];
  const first=sh.getLastRow()+1,last=first+candidates.length-1;
  if(last>sh.getMaxRows())sh.insertRowsAfter(sh.getMaxRows(),last-sh.getMaxRows());
  sh.getRange(first,3,candidates.length,1).setNumberFormat('@');
  sh.getRange(first,1,candidates.length,MTS_ACCOUNTS.headers.length).setValues(
    candidates.map(x=>[x.name,x.email,x.id,'Да',x.count]));
  return candidates.map(x=>({email:x.email,id:x.id,number:x.number,labels:x.labels}));
}
function mtsAccountsAppendFirstFree_(members,counts){
  const {sh,candidates}=mtsAccountsFreeCandidates_(members,counts);
  return mtsAccountsAppendCandidates_(sh,candidates.slice(0,1))[0]||null;
}
function mtsAccountsReadFree_(){
  const members=mtsRoomsListAll_('organization/members');
  mtsAccountsRecordNameConflicts_(members);
  const counts=mtsAccountsCount_(mtsRoomsListAll_('eventsessions/endless'));
  return mtsAccountsFreeCandidates_(members,counts);
}
function mtsAccountsLocked_(fn){
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(30000))throw Error('Другая операция уже выполняется.');
  try{return fn();}finally{lock.releaseLock();}
}
function mtsAccountsAddFirstFreeFromMenu(){
  const ui=SpreadsheetApp.getUi();
  if(ui.alert('Добавить аккаунт',
    'Найти первую свободную комнату с номером от 1 и добавить её на лист '+
    '«МТС Аккаунты» с «Использовать» = Да? Встречи не создаются. '+
    'Настройки профиля МТС этим действием не меняются.',
    ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
  const added=mtsAccountsLocked_(()=>{
    const {sh,candidates}=mtsAccountsReadFree_();
    return mtsAccountsAppendCandidates_(sh,candidates.slice(0,1))[0]||null;
  });
  ui.alert(added?'Добавлена Комната '+added.number+' — '+added.email+
    '. Аккаунт разрешён для создания встреч. Проверьте доступ к записям по умолчанию в профиле МТС.':
    'Нет свободной комнаты с номером от 1, отсутствующей в реестре.');
  return added;
}
/** Explicit operator preview; the selection is recalculated under lock. */
function mtsAccountsBulkCount_(input){
  const value=String(input||'').trim().toLowerCase();
  if(value==='все')return Infinity;
  const n=Number(value);
  if(!/^[1-9]\d*$/.test(value)||!Number.isSafeInteger(n))
    throw Error('Введите положительное целое количество комнат или слово «все».');
  return n;
}
function mtsAccountsBulkSignature_(items){
  return JSON.stringify(items.map(x=>[x.id,x.email,x.number,x.count,x.name]));
}
function mtsAccountsAddBulkFromMenu(){
  const ui=SpreadsheetApp.getUi();
  try{
    const answer=ui.prompt('Добавить комнаты массово',
      'Сколько свободных комнат добавить, начиная с наименьшего номера от 1? '+
      'Введите количество или «все». Уже внесённые и заполненные комнаты пропускаются.',
      ui.ButtonSet.OK_CANCEL);
    if(answer.getSelectedButton()!==ui.Button.OK)return {canceled:true};
    const limit=mtsAccountsBulkCount_(answer.getResponseText());
    const preview=mtsAccountsLocked_(()=>mtsAccountsReadFree_().candidates.slice(0,limit));
    if(!preview.length){ui.alert('Нет новых свободных комнат.');return {added:0};}
    const summary=preview.slice(0,15).map(x=>'Комната '+x.number+' — '+x.email+' ('+x.count+'/'+MTS_ROOMS.standardLimit+')').join('\n');
    if(ui.alert('Подтвердить добавление '+preview.length+' аккаунтов',
      summary+(preview.length>15?'\n… и ещё '+(preview.length-15):'')+
      '\n\nВсе новые строки получат «Использовать» = Да. Существующие строки не меняются. '+
      'Встречи, аккаунты в МТС и группы не создаются. Настройки профиля МТС не изменяются.',
      ui.ButtonSet.YES_NO)!==ui.Button.YES)return {canceled:true};
    const added=mtsAccountsLocked_(()=>{
      const {sh,candidates}=mtsAccountsReadFree_(),actual=candidates.slice(0,limit);
      if(mtsAccountsBulkSignature_(actual)!==mtsAccountsBulkSignature_(preview))
        throw Error('Список свободных комнат изменился после подтверждения. Запустите команду снова.');
      return mtsAccountsAppendCandidates_(sh,actual);
    });
    ui.alert('Добавлено аккаунтов: '+added.length+
      '\nКомнаты: '+added[0].number+' — '+added[added.length-1].number+
      '\nПроверьте доступ к записям по умолчанию в профилях добавленных аккаунтов.');
    return {added:added.length,accounts:added};
  }catch(e){mtsRoomsError_(e);throw e;}
}
