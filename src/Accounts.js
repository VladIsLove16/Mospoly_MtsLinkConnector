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
/** Never use fuzzy search: a display name must resolve to exactly one member. */
function mtsAccountsResolve_(name,members){
  const wanted=mtsRoomsNormalize_(name);
  const matches=new Map();
  for(const member of members){
    if(member.id==null||!member.email)continue;
    const first=String(member.name||'').trim(),last=String(member.secondName||'').trim();
    const variants=[member.nickname,member.name,member.secondName,
      first+' '+last,last+' '+first,member.email].map(mtsRoomsNormalize_).filter(Boolean);
    if(variants.includes(wanted))matches.set(String(member.id),member);
  }
  const numbered=/^комната\s*№?\s*(\d{3})$/.exec(wanted);
  if(numbered)for(const room of mtsRoomsFindMembers_(members))
    if(room.number===Number(numbered[1])){
      const candidate=members.find(m=>String(m.id)===String(room.id));
      if(candidate)matches.set(String(room.id),candidate);
    }
  if(matches.size===0)throw Error('Аккаунт «'+name+'» не найден по имени в API МТС Линк.');
  if(matches.size>1)throw Error('Имя «'+name+'» неоднозначно: '+matches.size+
    ' аккаунта. Укажите email в столбце «Email» (B).');
  return [...matches.values()][0];
}
/** Email is the identity when available; display names are optional and non-unique. */
function mtsAccountsResolveRow_(row,members){
  if(row.email){
    const member=mtsAccountsMembers_(members).byEmail.get(row.email);
    if(!member)throw Error('Аккаунт с email '+row.email+' не найден в организации.');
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
  const counts=new Map();
  for(const m of meetings){
    const id=m.createdByUser&&m.createdByUser.id;
    if(id==null)throw Error('В списке постоянных встреч отсутствует createdByUser.id.');
    const key=String(id);
    counts.set(key,(counts.get(key)||0)+1);
  }
  return counts;
}
/**
 * After a confirmed permanent meeting, refresh ONLY its owner's count from
 * the verified remote endless-session list. Never change the manual
 * «Использовать» flag or account identity. No nested script lock: meeting
 * creation already holds its own lock and the row is already committed.
 */
function mtsAccountsRefreshCreatedOwner_(room){
  if(!room||room.id==null||!room.email)return false;
  const {sh,rows}=mtsAccountsRead_();
  const matches=rows.filter(r=>r.id===String(room.id)&&
    r.email===mtsAccountsEmail_(room.email));
  if(matches.length!==1)throw Error('МТС Аккаунты: созданная встреча принадлежит аккаунту, не найденному однозначно в реестре.');
  const counts=mtsAccountsCount_(mtsRoomsListAll_('eventsessions/endless'));
  const actual=counts.get(String(room.id))||0;
  const cell=sh.getRange(matches[0].row,5);
  const prior=Number(cell.getDisplayValue());
  // The MTS API can be eventually consistent; never replace a newer count
  // with a lower figure until the explicit full registry refresh is used.
  if(!Number.isFinite(prior)||actual>prior)cell.setValue(actual);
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
    }
    return {updated:changes.size,
      eligible:rows.filter(r=>r.use&&changes.has(r.row)).length,warnings};
  }finally{lock.releaseLock();}
}
function mtsAccountsRefreshFromMenu(){
  const ui=SpreadsheetApp.getUi();
  try{
    const r=mtsAccountsRefresh_();
    ui.alert('Реестр аккаунтов обновлён.\nПроверено существующих: '+r.updated+
      '\nПодтверждено разрешённых: '+r.eligible+
      '\nПропущено неоднозначных/ненайденных: '+r.warnings.length+
      (r.warnings.length?'\n'+r.warnings.slice(0,10).join('\n'):'')+
      '\nДля пропущенных укажите email в столбце B. '+
      'Чтобы дополнить реестр, выполните «Добавить первую свободную комнату».');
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
  const numbered=mtsRoomsFindMembers_(members);
  const numbers=new Map(numbered.map(r=>[String(r.id),r.number]));
  return enabled.map(r=>{
    const member=mtsAccountsResolveRow_(r,members);
    if(!r.email||!r.id||mtsAccountsEmail_(member.email)!==r.email||
      String(member.id)!==r.id||byEmail.get(r.email)!==member)
      throw Error('Строка '+r.row+': аккаунт '+(r.name||r.email)+
        ' не подтверждён. Выполните «Обновить аккаунты из МТС Линк».');
    const first=String(member.name||'').trim(),last=String(member.secondName||'').trim();
    const labels=[member.nickname,member.name,member.secondName,
      first+' '+last,last+' '+first].map(mtsRoomsNormalize_).filter(Boolean);
    return {email:r.email,id:String(member.id),number:numbers.get(r.id)||null,labels};
  });
}

/** Adds only the FIRST genuinely free, unlisted room. Never re-enables 'Нет'. */
function mtsAccountsAppendFirstFree_(members,counts){
  mtsAccountsEnsureSheet_();
  const {sh,rows}=mtsAccountsRead_();
  const occupied=new Set(rows.map(r=>r.id).filter(Boolean));
  for(const row of rows){
    // A manually entered but not yet refreshed name also reserves its account.
    if(row.id)continue;
    const member=mtsAccountsResolveRow_(row,members);
    occupied.add(String(member.id));
  }
  const candidates=mtsRoomsFindMembers_(members);
  const first=candidates.find(r=>!occupied.has(String(r.id))&&
    (counts.get(String(r.id))||0)<MTS_ROOMS.standardLimit);
  if(!first)return null;
  const member=members.find(m=>String(m.id)===String(first.id));
  const newRow=sh.getLastRow()+1;
  sh.getRange(newRow,3,1,1).setNumberFormat('@');
  sh.getRange(newRow,1,1,MTS_ACCOUNTS.headers.length).setValues([[
    mtsAccountsName_(member),first.email,String(first.id),'Да',
    counts.get(String(first.id))||0
  ]]);
  return {email:first.email,id:String(first.id),number:first.number,
    labels:[member.nickname,member.name,member.secondName]
      .map(mtsRoomsNormalize_).filter(Boolean)};
}
function mtsAccountsAddFirstFreeFromMenu(){
  const ui=SpreadsheetApp.getUi();
  if(ui.alert('Добавить аккаунт',
    'Найти первую свободную комнату с номером 270–350 и добавить её на лист '+
    '«МТС Аккаунты» с «Использовать» = Да? Встречи при этом НЕ создаются.',
    ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(30000))throw Error('Другая операция уже выполняется.');
  try{
    const members=mtsRoomsListAll_('organization/members');
    const counts=mtsAccountsCount_(mtsRoomsListAll_('eventsessions/endless'));
    const added=mtsAccountsAppendFirstFree_(members,counts);
    ui.alert(added?'Добавлена Комната '+added.number+' — '+added.email+
      '. Аккаунт разрешён для создания встреч.':
      'Нет свободной комнаты 270–350, отсутствующей в реестре.');
    return added;
  }finally{lock.releaseLock();}
}
