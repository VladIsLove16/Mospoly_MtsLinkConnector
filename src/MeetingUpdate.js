/**
 * MeetingUpdate.js — independent MTS Link reconciliation, no Sheets/UI dependency.
 *
 * Options: sessionId, eventId, title, description, teachers[], managers[],
 * previousTeachers[] (explicit permission to remove only these addresses),
 * dryRun=true, removeFormerTeachers=false, sendInvitation=true,
 * changeDetails=true, changeParticipants=true (legacy-only combined behavior).
 * New callers must explicitly set one responsibility false.
 * api(method,path,data) and participants(sessionId) can be injected in tests.
 *
 * IMPORTANT: editing idle EventSessions is unsupported by MTS API. We update Event,
 * then only update an ACTIVE/START EventSession; if propagation to an idle Session
 * is not confirmed, the function fails BEFORE touching participants.
 */
function mtsUpdateMeeting(input) {
  const o=input||{};
  const sessionId=String(o.sessionId||'').trim();
  const eventId=String(o.eventId||'').trim();
  if(!/^\d+$/.test(sessionId)||!/^\d+$/.test(eventId))
    throw Error('Нужны числовые sessionId и eventId из проверенной связи.');
  const api=o.api||((method,path,body)=>mtsRoomsApi_(method,path,body));
  const list=o.participants||((id)=>mtsRoomsParticipants_(id));
  const normEmail=v=>String(v||'').trim().toLowerCase();
  const asEmails=a=>[...new Set((Array.isArray(a)?a:[]).map(normEmail).filter(Boolean))].sort();
  const teachers=asEmails(o.teachers),managers=asEmails(o.managers);
  const previous=asEmails(o.previousTeachers);
  for(const email of [...teachers,...managers,...previous])
    if(!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email))throw Error('Неверный email '+email);
  const isRun=o.dryRun===false;
  // Explicit responsibilities: metadata changes do not touch participants.
  // Legacy direct callers still run both, but menu and cycle set each flag.
  const changeDetails=o.changeDetails!==false;
  const changeParticipants=o.changeParticipants!==false;
  if(!changeDetails&&!changeParticipants)
    throw Error('Не выбрана операция изменения встречи.');
  const wanted=changeParticipants?[...new Set(teachers.concat(managers))].sort():[];
  const keep=new Set(wanted);
  const old=previous.filter(x=>!keep.has(x));
  const session=api('get','eventsessions/'+sessionId);
  if(changeDetails)api('get','organization/events/'+eventId);
  const currentTitle=String(session.name||'');
  const currentDescription=String(session.description||'');
  const title=o.title==null?currentTitle:String(o.title).trim();
  const description=o.description==null?currentDescription:String(o.description).trim();
  if(!title)throw Error('Пустое название встречи.');
  const sessionStatus=String(session.status||'').toUpperCase();
  // A template update does not automatically guarantee an update to an idle session.
  const shouldChange=changeDetails&&
    (title!==currentTitle||description!==currentDescription);
  const existing=changeParticipants?list(sessionId):[];
  const valid=existing.filter(p=>p&&p.email&&p.id!=null&&!['DELETED','REMOVED'].includes(String(p.status||'').toUpperCase()));
  const byEmail=new Map();
  valid.forEach(p=>{const key=normEmail(p.email);if(byEmail.has(key))throw Error('Повтор зарегистрированной почты '+key);byEmail.set(key,p);});
  const add=wanted.filter(email=>!byEmail.has(email));
  const promote=wanted.filter(email=>byEmail.has(email)&&String(byEmail.get(email).role||'').toUpperCase()!=='ADMIN');
  const remove=(changeParticipants&&o.removeFormerTeachers===true)?
    old.filter(email=>byEmail.has(email)):[];
  const report={sessionId,eventId,dryRun:!isRun,sessionStatus,title,description,
    updateDetails:shouldChange,addAdmins:add,promoteAdmins:promote,removeFormerTeachers:remove,
    steps:[],warnings:[]};
  if(changeParticipants&&old.length&&!o.removeFormerTeachers)
    report.warnings.push('Старые преподаватели не удаляются без явного разрешения.');
  if(shouldChange&&!['ACTIVE','START'].includes(sessionStatus))
    report.warnings.push('Сессия '+sessionStatus+': API не гарантирует обновление названия и описания. Изменения могут потребовать ручной проверки.');
  if(!isRun)return report;

  // First update template; only use the session endpoint when the documented status allows it.
  if(shouldChange) {
    const body={name:title,description};
    api('put','organization/events/'+eventId,body);
    report.steps.push('template-updated');
    if(['ACTIVE','START'].includes(sessionStatus)) {
      api('put','eventsessions/'+sessionId,{...body,sendEmail:'false'});
      report.steps.push('session-updated');
    }
    const checked=api('get','eventsessions/'+sessionId);
    if(String(checked.name||'')!==title||String(checked.description||'')!==description)
      throw Error('Название/описание сессии не подтверждены API. Участники не изменялись; шаблон мог уже обновиться.');
    report.steps.push('details-verified');
  }

  // Add/promote and verify all intended admins before any removal.
  for(const email of add){
    try{api('post','eventsessions/'+sessionId+'/register',{
      email,role:'ADMIN',sendEmail:o.sendInvitation===false?'false':'true'
    });}catch(e){if(Number(e.httpCode)!==409)throw e;}
    report.steps.push('invite:'+email);
  }
  for(const email of promote){
    const p=byEmail.get(email);
    api('put','participations/update',{'participationIds[0]':p.id,role:'ADMIN'});
    report.steps.push('promote:'+email);
  }
  if(add.length||promote.length){
    let missing=[];
    for(let attempt=0;attempt<3;attempt++){
      const all=list(sessionId);
      const found=new Map(all.filter(p=>p.email).map(p=>[normEmail(p.email),p]));
      missing=wanted.filter(e=>!found.has(e)||String(found.get(e).role||'').toUpperCase()!=='ADMIN');
      if(!missing.length)break;
      if(attempt<2)Utilities.sleep(800);
    }
    if(missing.length)throw Error('Не подтверждены новые администраторы: '+missing.join(', ')+'. Старые участники сохранены.');
    report.steps.push('admins-verified');
  }
  // Изменение доступа к записям выполняется только в модуле записей.
  if(remove.length){
    const now=list(sessionId);
    const nowMap=new Map(now.filter(p=>p.email&&p.id!=null).map(p=>[normEmail(p.email),p]));
    for(const email of remove){
      const p=nowMap.get(email);
      if(!p||String(p.role||'').toUpperCase()!=='ADMIN')continue;
      if(keep.has(email))continue;
      api('post','participations/delete',{'participationIds[0]':p.id});
      report.steps.push('removed:'+email);
    }
  }
  report.dryRun=false;
  return report;
}
