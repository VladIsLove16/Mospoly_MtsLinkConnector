/** Monthly report reconciliation. Read-only inputs, stable date keys, independent decisions.
 * No recording/conversion changes, no writes to the reporting project's assignments. */
const MTS_REPORT_MONTH=Object.freeze({
  assignmentsBook:'1N7OsKNJyDrgcj9CPW9GEEzulXIadybDym_7Y-kaZzdE',
  partnerId:'P001',headerRow:5,
  headers:['Преподаватель','Дисциплина','Дата занятия','В отчёте РТК ИТ','Жёлтым в DOCX',
    'В расписании','Ссылка на постоянную встречу','МТС: просмотр записи','Расшифровка',
    'Длительность записи','Примечание из справки','Решение партнёра','Решение МПУ',
    'Комментарий РТК ИТ','Дополнительное подтверждение','Результат согласования',
    'Проверка источников','ID записей','ID сессий','Зелёным в DOCX']
});
function mtsReportMonthKey_(r,day){return mtsReportPair_(r)+'\n'+day;}
function mtsReportMonthRoster_(p,assignments){
  const pairs=new Map(),add=(r,source)=>{
    if(!mtsReportNorm_(r.teacher)||!mtsReportNorm_(r.subject))return;
    const k=mtsReportPair_(r);
    if(!pairs.has(k))pairs.set(k,{teacher:r.teacher,subject:r.subject,dates:new Map(),sources:new Set()});
    const z=pairs.get(k);z.sources.add(source);return z;
  };
  for(const a of assignments)add(a,'Назначения');
  for(const r of p.rows){
    const z=add(r,'DOCX');if(!z)continue;
    for(const d of r.dates){
      const old=z.dates.get(d.date);
      z.dates.set(d.date,{yellow:!!(old?.yellow||d.yellow),green:!!(old?.green||d.green),
        note:[...new Set([old?.note,r.note].filter(Boolean))].join('\n')});
    }
  }
  return pairs;
}
function mtsReportMonthAssignments_(book,p){
  const props=PropertiesService.getScriptProperties();
  const id=props.getProperty('MTS_REPORT_ASSIGNMENTS_BOOK_ID')||MTS_REPORT_MONTH.assignmentsBook;
  const other=book.getSheetByName('Назначения')?book:SpreadsheetApp.openById(id);
  const partner=props.getProperty('MTS_REPORT_ASSIGNMENTS_PARTNER_ID')||MTS_REPORT_MONTH.partnerId;
  const read=(name,required)=>{
    const sh=other.getSheetByName(name);if(!sh){if(required)throw Error('Нет листа '+name);return [];}
    if(sh.getLastRow()<2)return [];
    const v=sh.getDataRange().getDisplayValues(),h=v[0].map(mtsReportNorm_),at=k=>h.indexOf(k);
    if(['ид партнера','дисциплина','преподаватель'].some(k=>at(k)<0)&&
      ['id партнера','дисциплина','преподаватель'].some(k=>at(k)<0))throw Error('Неизвестные заголовки '+name);
    const pid=at('id партнера')>=0?at('id партнера'):at('ид партнера');
    return v.slice(1).filter(r=>r[pid]===partner).map(r=>({teacher:r[at('преподаватель')],subject:r[at('дисциплина')],day:mtsWorkHistoryLocalDay_(r[at('дата')])})).filter(r=>r.teacher&&r.subject);
  };
  const assignments=read('Назначения',true),schedule=read('Занятия',false).filter(r=>r.day&&r.day>=p.from&&r.day<=p.to);
  let periodStatus='Рабочие периоды: не найдены';
  try{
    const registry=other.getSheetByName('Реестр отчётных периодов');
    if(registry&&registry.getLastRow()>1){
      const sheets=new Map(other.getSheets().map(sh=>[String(sh.getSheetId()),sh]));
      const current=mtsReportMonthPeriodSchedule_(registry.getDataRange().getDisplayValues(),sid=>sheets.get(sid)?.getDataRange().getDisplayValues(),p,partner);
      schedule.push(...current.rows);periodStatus='Рабочие периоды: '+current.periods+'; строк расписания '+current.rows.length+(current.unavailable?'; недоступно листов '+current.unavailable:'');
    }
  }catch(e){periodStatus='Рабочие периоды не проверены: '+String(e.message||e).slice(0,100);}
  return {assignments,schedule,periodStatus};
}
// The reporting project's registered period sheets are authoritative for
// observed schedule slots. Do not copy decisions or count hours from them.
function mtsReportMonthPeriodSchedule_(registry,read,p,partner){
  const h=(registry[0]||[]).map(mtsReportNorm_),ix=k=>h.indexOf(mtsReportNorm_(k));
  if(['ID партнёра','Начало','Конец','ID листа преподавания'].some(k=>ix(k)<0))throw Error('Неизвестный реестр периодов');
  const rows=[],seen=new Set();let periods=0,unavailable=0;
  for(const r of registry.slice(1)){
    if(r[ix('ID партнёра')]!==partner)continue;
    const from=mtsWorkHistoryLocalDay_(r[ix('Начало')]),to=mtsWorkHistoryLocalDay_(r[ix('Конец')]);
    if(!from||!to||from>p.to||to<p.from)continue;
    const sid=String(r[ix('ID листа преподавания')]||'');if(!/^\d+$/.test(sid)||seen.has(sid)){unavailable++;continue;}
    seen.add(sid);const v=read(sid);if(!v?.length){unavailable++;continue;}
    const hh=v[0].map(mtsReportNorm_),at=k=>hh.indexOf(mtsReportNorm_(k));
    if(['ID партнёра','Дисциплина','Преподаватель','Дата по расписанию','Состояние расписания'].some(k=>at(k)<0)){unavailable++;continue;}
    periods++;
    for(const z of v.slice(1)){
      if(z[at('ID партнёра')]!==partner||mtsReportNorm_(z[at('Состояние расписания')])!=='в расписании')continue;
      const day=mtsWorkHistoryLocalDay_(z[at('Дата по расписанию')]);
      if(day&&day>=p.from&&day<=p.to&&day>=from&&day<=to&&z[at('Дисциплина')]&&z[at('Преподаватель')])rows.push({teacher:z[at('Преподаватель')],subject:z[at('Дисциплина')],day});
    }
  }
  return {rows,periods,unavailable};
}
function mtsReportMonthSchedule_(p,pairs,local){
  const dates=new Set();
  for(const r of local)if(pairs.has(mtsReportPair_(r)))dates.add(mtsReportMonthKey_(r,r.day));
  let status='Расписание из отчётности: '+dates.size+' дат';
  try{
    const candidates=new Map([...pairs].map(([key,z])=>[key,{key,teacher:z.teacher,subject:z.subject,subjectKey:mtsWfSubject_(z.subject)}]));
    const out=mtsWfExpand_(mtsWfFetch_(),candidates,{from:p.from,to:p.to});
    for(const x of out.rows)dates.add(mtsReportMonthKey_(x.c,x.day));
    status+='; MosRasp: '+out.rows.length+' блоков, не сопоставлено пар '+out.diag.unmatched+', неоднозначных '+out.diag.ambiguous+', отклонено '+out.diag.rejected;
  }catch(e){status+='; MosRasp не проверен: '+String(e.message||e).slice(0,100);}
  return {dates,status};
}
function mtsReportMonthBindings_(book,pairs,api){
  const master=mtsReportSessions_(book),byPair=new Map(),bySid=new Map(),links=new Map(),notes=new Map();
  const add=(map,k,v)=>{if(!map.has(k))map.set(k,new Set());map.get(k).add(v);};
  for(const [sid,zs] of master.map)for(const z of zs){
    const key=mtsReportPair_(z);if(pairs.has(key))add(byPair,key,String(sid));
    add(bySid,String(sid),key);
  }
  const sh=book.getSheetByName('ППС и расписание');
  if(sh&&sh.getLastRow()>1){
    const v=sh.getDataRange().getDisplayValues(),h=v[0].map(mtsReportNorm_),ix=k=>h.indexOf(k);
    for(const row of v.slice(1)){
      const key=mtsReportPair_({teacher:row[ix('преподаватель')],subject:row[ix('дисциплина')]});
      if(!pairs.has(key))continue;
      const link=row[ix('ссылка')];if(/^https:\/\//i.test(link||''))add(links,key,link);
    }
  }
  if(!api)return {byPair,bySid,links,notes,verified:false,status:'МТС: только реестры'};
  try{
    // Verify actual server metadata, not row position or account alias. This
    // also discovers duplicate or older rooms with the exact same pair.
    const all=mtsRoomsListAll_('eventsessions/endless'),index=mtsBulkMeetingIndex_(all);
    const actualBySid=new Map(),actualByPair=new Map(),actualLinks=new Map();
    for(const m of all){
      const sid=mtsReportIdentityId_(m.id),key=mtsReportPair_({teacher:m.description,subject:m.name});
      if(!sid||!mtsReportNorm_(m.description)||!mtsReportNorm_(m.name))continue;
      add(actualBySid,sid,key);
      if(!pairs.has(key))continue;
      add(actualByPair,key,sid);
      if(/^https:\/\//i.test(m.link||''))add(actualLinks,key,m.link);
    }
    // Preserve all API-confirmed exact room identities. Unverified or stale
    // assigned URLs are displayed only as warnings, never as proof.
    for(const [key,ls] of links)for(const link of ls){
      const m=mtsBulkMatchMeeting_(link,index).meeting;
      if(!m||!actualBySid.get(String(m.id))?.has(key))add(notes,key,'Постоянная ссылка требует сверки с МТС');
    }
    return {byPair:actualByPair,bySid:actualBySid,links:actualLinks,notes,verified:true,status:'МТС: список постоянных встреч проверен'};
  }catch(e){return {byPair,bySid,links,notes,verified:false,status:'МТС: встречи не проверены ('+String(e.message||e).slice(0,100)+')'};}
}
function mtsReportMonthRemote_(p,b,today,deadline){
  const items=[],days=new Set(),errors=[],targets=new Set([...b.byPair.values()].flatMap(x=>[...x]));
  if(!targets.size)return {items,days,status:'Нет подтверждённых ID встреч'};
  const to=p.to<today?p.to:today;
  for(let from=p.from;from<=to;){
    const end=mtsMeetingReplaceShiftDay_(from,6),last=end<to?end:to;
    if(Date.now()>=deadline){errors.push('лимит времени');break;}
    try{
      const data=mtsMeetingReplaceInventory_(from,last,targets,deadline);
      items.push(...data);
      for(let d=from;d<=last;d=mtsMeetingReplaceShiftDay_(d,1))days.add(d);
    }catch(e){errors.push(String(e.message||e).slice(0,120));break;}
    from=mtsMeetingReplaceShiftDay_(last,1);
  }
  return {items,days,status:'Записи API: '+days.size+' дат проверено'+(errors.length?'; частично: '+errors.join('; '):'')};
}
function mtsReportMonthTranscripts_(p,b,today,deadline){
  const byKey=new Map(),complete=new Set(),errors=[];
  const maxDay=p.to<today?p.to:today;
  // The documented list gives creation time, not the date when speech was
  // recorded. Retain the basis explicitly; do not retrieve or store speech.
  for(const [sid,keys] of b.bySid){
    if(keys.size!==1)continue;
    const key=[...keys][0];if(!b.byPair.get(key)?.has(sid))continue;
    if(Date.now()>=deadline){errors.push('лимит времени');break;}
    let cursor='',seen=new Set(),ids=new Set(),finished=false;
    try{
      for(let page=0;page<50;page++){
        if(Date.now()>=deadline)throw Error('лимит времени');
        const q='eventsessions/'+encodeURIComponent(sid)+'/transcript/list?perPage=500'+(cursor?'&cursor='+encodeURIComponent(cursor):'');
        const response=mtsRoomsApi_('get',q,undefined,{retry429:false}),data=response?.data||response;
        if(!Array.isArray(data?.items))throw Error('неизвестный формат списка');
        for(const x of data.items){
          const id=mtsReportIdentityId_(x.id),day=mtsWorkHistoryLocalDay_(x.createdAt),status=String(x.status||'');
          if(!id||ids.has(id)||!day||!['published','unpublished','preparing'].includes(status))throw Error('неизвестные данные расшифровки');
          ids.add(id);
          if(day<p.from||day>maxDay)continue;
          const k=key+'\n'+day;
          if(!byKey.has(k))byKey.set(k,[]);
          byKey.get(k).push({id,sid,status});
        }
        const next=data.nextPageCursor;
        if(!next){finished=true;break;}
        if(typeof next!=='string'||seen.has(next))throw Error('повтор курсора');
        seen.add(next);cursor=next;
      }
      if(!finished)throw Error('лимит страниц');
      complete.add(sid);
    }catch(e){errors.push('сессия '+sid+': '+String(e.message||e).slice(0,80));}
  }
  return {byKey,complete,status:'Расшифровки: '+complete.size+' сессий полностью проверено'+(errors.length?'; частично: '+errors.slice(0,3).join('; '):'')};
}
function mtsReportMonthRecords_(p,pairs,local,remote,b){
  const byKey=new Map(),recordKeys=new Map();
  const put=(key,x)=>{
    if(!pairs.has(key)||x.day<p.from||x.day>p.to)return;
    const row=key+'\n'+x.day;if(!byKey.has(row))byKey.set(row,new Map());
    const old=byKey.get(row).get(x.id);byKey.get(row).set(x.id,{...old,...x,link:x.link||old?.link||'',duration:x.duration||old?.duration||''});
    if(!recordKeys.has(x.id))recordKeys.set(x.id,new Set());recordKeys.get(x.id).add(row);
  };
  for(const x of local.values()){
    const key=mtsReportPair_(x),actual=b.bySid.get(String(x.sid));
    if(!pairs.has(key)||!x.link||actual&&(actual.size!==1||!actual.has(key)))continue;
    put(key,x);
  }
  for(const x of remote.items){
    const sid=String(x.eventSession?.id||''),keys=b.bySid.get(sid),day=mtsWorkHistoryLocalDay_(x.createAt||x.createdAt),id=mtsReportIdentityId_(x.id);
    if(!id||!day||keys?.size!==1)continue;
    const key=[...keys][0];if(!b.byPair.get(key)?.has(sid))continue;
    put(key,{id,sid,day,link:mtsRecSpecificViewerUrl_(x),duration:x.duration?mtsRecDurationText_(x.duration):''});
  }
  // An ID assigned to different dates or pairs must not auto-approve either.
  for(const [id,keys] of recordKeys)if(keys.size>1)for(const k of keys)byKey.get(k).delete(id);
  return byKey;
}
function mtsReportMonthRows_(p,pairs,schedule,records,transcripts,bindings,remote,today,prior=new Map()){
  const keys=new Set([...schedule.dates,...records.keys(),...transcripts.byKey.keys(),...prior.keys()]);
  for(const [key,z] of pairs)for(const day of z.dates.keys())keys.add(key+'\n'+day);
  const out=[],unique=a=>[...new Set(a.filter(Boolean))].join('\n');
  for(const k of [...keys].sort((a,b)=>a.localeCompare(b,'ru'))){
    const sep=k.lastIndexOf('\n'),pair=k.slice(0,sep),day=k.slice(sep+1),z=pairs.get(pair),old=prior.get(k);
    if(day<p.from||day>p.to||!z&&!old)continue;
    const d=z?.dates.get(day),r=[...(records.get(k)?.values()||[])],tr=transcripts.byKey.get(k)||[],sids=[...(bindings.byPair.get(pair)||[])];
    const verified=bindings.verified&&sids.length>0&&sids.every(id=>transcripts.complete.has(id));
    const future=day>=today;
    const trStatus=tr.some(x=>x.status!=='preparing')?'Есть (по дате создания)':tr.length?'Готовится (по дате создания)':
      future?'Ещё рано проверять':verified?'Не найдено (по дате создания)':'Не проверено';
    const checks=[];
    if(future)checks.push(day>today?'Предстоящее занятие':'Сегодня — данные могут появиться позже');
    else if(r.length)checks.push('Запись найдена');
    else if(remote.days.has(day)&&bindings.verified&&sids.length)checks.push('Запись не найдена в доступных данных');
    else checks.push('Поиск записей не завершён / только реестр');
    if(!z)checks.push('Пара отсутствует в новом источнике');
    if(!r.length&&old?.[7])checks.push('Ссылка из предыдущей сверки, повторно не подтверждена');
    checks.push(...(bindings.notes.get(pair)||[]));
    const row=[z?.teacher||old[0],z?.subject||old[1],day,d?'Да':'Нет',d?.yellow?'Да':d?'Нет':'',
      schedule.dates.has(k)?'Да':old?.[5]==='Да'?'Да':'',unique([...(bindings.links.get(pair)||[])])||old?.[6]||'',
      unique(r.map(x=>x.link))||old?.[7]||'',trStatus==='Не проверено'&&old?.[8]==='Есть'?'Есть (по дате создания)':trStatus,unique(r.map(x=>x.duration))||old?.[9]||'',d?.note||'',
      old?old[11]:d?'Да':'',old?old[12]:r.length?'Да':'',old?.[13]||'',old?.[14]||'','',
      checks.join('; '),unique(r.map(x=>x.id))||old?.[17]||'',unique(sids)||old?.[18]||'',d?.green?'Да':''];
    out.push(row);
  }
  return out;
}
function mtsReportMonthName_(p){
  if(p.from.slice(0,7)!==p.to.slice(0,7))throw Error('Загрузите отдельный отчёт за каждый календарный месяц.');
  return 'РТК ИТ — занятия '+p.from.slice(5,7)+'.'+p.from.slice(0,4);
}
function mtsReportMonthPrior_(sh){
  const out=new Map();if(!sh||!sh.getLastRow())return out;
  const cfg=MTS_REPORT_MONTH,h=sh.getRange(cfg.headerRow,1,1,cfg.headers.length).getDisplayValues()[0];
  if(cfg.headers.some((x,i)=>h[i]!==x))throw Error('Лист уже существует с другой структурой. Не перезаписываем данные.');
  const n=sh.getLastRow()-cfg.headerRow;if(n<=0)return out;
  for(const r of sh.getRange(cfg.headerRow+1,1,n,h.length).getDisplayValues()){
    if(!r[0]&&!r[1]&&!r[2])throw Error('В таблице сверки есть пустая строка внутри данных. Удалите пустую строку перед обновлением.');
    const day=mtsWorkHistoryLocalDay_(r[2]);if(!r[0]||!r[1]||!day)throw Error('Некорректная строка существующей сверки.');
    const k=mtsReportMonthKey_({teacher:r[0],subject:r[1]},day);
    if(out.has(k))throw Error('Повтор даты в существующей сверке.');
    out.set(k,r);
  }
  return out;
}
function mtsReportMonthStableRows_(prior,fresh){
  const next=new Map(fresh.map(r=>[mtsReportMonthKey_({teacher:r[0],subject:r[1]},r[2]),r])),rows=[];
  for(const k of prior.keys()){
    if(!next.has(k))throw Error('Новый период исключает существующую дату. Исходные решения не перезаписываются.');
    rows.push(next.get(k));next.delete(k);
  }
  rows.push(...next.values());return rows;
}
function mtsReportMonthRichLink_(value){
  const s=String(value||''),builder=SpreadsheetApp.newRichTextValue().setText(s);let offset=0;
  for(const line of s.split('\n')){
    if(/^https:\/\/(?:[a-z0-9-]+\.)*(?:mts-link\.ru|webinar\.ru)\/[^\s]+$/i.test(line))builder.setLinkUrl(offset,offset+line.length,line);
    offset+=line.length+1;
  }
  return builder.build();
}
// Flat SWITCH avoids the mixed locale delimiters seen with nested IF/AND.
function mtsReportMonthAgreementFormula_(row,locale){
  const sep=/^ru/i.test(locale)?';':',';
  return '=SWITCH(L'+row+'&"|"&M'+row+sep+['"Да|Да"','"Согласовано: включить"','"Нет|Нет"','"Согласовано: не включать"','"Да|Нет"','"Разногласие"','"Нет|Да"','"Разногласие"','"Ожидает решения"'].join(sep)+')';
}
function mtsReportMonthTranscriptDisplay_(status){
  return /^Есть(?:\s|$)/.test(status)?'Есть':/^Не найдено(?:\s|$)/.test(status)?'Нет':'';
}
function mtsReportMonthWrite_(book,p,fileName,coverage,pairs,schedule,records,transcripts,b,remote,today){
  const cfg=MTS_REPORT_MONTH,name=mtsReportMonthName_(p),width=cfg.headers.length,hr=cfg.headerRow;
  const lock=LockService.getScriptLock();if(!lock.tryLock(5000))throw Error('Другая операция записывает данные. Повторите загрузку.');
  try{
    let sh=book.getSheetByName(name);
    // Re-read decisions immediately before the write, never clear the old
    // report or its manually maintained fields when a source is incomplete.
    const prior=mtsReportMonthPrior_(sh),fresh=mtsReportMonthRows_(p,pairs,schedule,records,transcripts,b,remote,today,prior),rows=mtsReportMonthStableRows_(prior,fresh);
    if(!sh)sh=book.insertSheet(name);
    const exact=rows.filter(r=>r[17]).length,tr=rows.filter(r=>/^Есть/.test(r[8])).length;
    const summary=[['Сверка занятий РТК ИТ',fileName,p.from+' — '+p.to],
      ['Пар преподаватель — дисциплина',pairs.size,'Дат в отчёте',p.dateCount,'','','Всего дат сверки',rows.length,'Акад. часов в отчёте',p.hours],
      ['Есть запись',exact,'Есть расшифровка (дата создания)',tr,'','','','','Вне отчёта',rows.filter(r=>r[3]==='Нет').length],
      ['Источники',coverage],cfg.headers];
    const n=hr+rows.length;
    if(sh.getMaxColumns()<width)sh.insertColumnsAfter(sh.getMaxColumns(),width-sh.getMaxColumns());
    if(sh.getMaxRows()<n)sh.insertRowsAfter(sh.getMaxRows(),n-sh.getMaxRows());
    const safe=v=>typeof v==='string'&&/^[=+\-@]/.test(v)?"'"+v:v;
    // Keep typed cells as text. Set agreement formulas separately, respecting locale.
    sh.getRange(1,1,hr,width).setNumberFormat('@').setValues(summary.map(r=>Array.from({length:width},(_,i)=>safe(r[i]??'')))).setWrap(true);
    if(rows.length){
      // Existing rows retain their positions. Never rewrite human input L:O,
      // including notes, rich links and formulas; only append initial values.
      sh.getRange(hr+1,1,rows.length,11).setNumberFormat('@').setValues(rows.map(r=>{const cells=r.slice(0,11);cells[8]=mtsReportMonthTranscriptDisplay_(r[8]);return cells.map(safe);})).setWrap(true);
      sh.getRange(hr+1,17,rows.length,4).setNumberFormat('@').setValues(rows.map(r=>r.slice(16,20).map(safe))).setWrap(true);
      const added=rows.slice(prior.size);
      if(added.length)sh.getRange(hr+prior.size+1,12,added.length,4).setNumberFormat('@').setValues(added.map(r=>r.slice(11,15).map(safe))).setWrap(true);
      for(const col of [7,8]){
        const rich=rows.map(r=>[mtsReportMonthRichLink_(r[col-1])]);
        sh.getRange(hr+1,col,rows.length,1).setRichTextValues(rich);
      }
    }
    if(rows.length){
      const locale=book.getSpreadsheetLocale(),formulas=rows.map((_,i)=>[mtsReportMonthAgreementFormula_(hr+i+1,locale)]);
      sh.getRange(hr+1,16,rows.length,1).setNumberFormat('General').setFormulas(formulas);
      const rule=SpreadsheetApp.newDataValidation().requireValueInList(['Да','Нет'],true).setAllowInvalid(false).build();
      if(rows.length>prior.size)sh.getRange(hr+prior.size+1,12,rows.length-prior.size,2).setDataValidation(rule);
      sh.getRange(hr+1,5,rows.length,1).setBackgrounds(rows.map(r=>[r[4]==='Да'?'#fff176':'#ffffff']));
      sh.getRange(hr+1,20,rows.length,1).setBackgrounds(rows.map(r=>[r[19]==='Да'?'#b7e1a1':'#ffffff']));
      sh.getRange(hr+1,9,rows.length,1).setNotes(rows.map(r=>[r[8]+'. Проверяется дата создания; пусто — проверка не завершена или расшифровка готовится. Текст не загружается.']));
    }
    const filter=sh.getFilter();if(filter)filter.remove();
    sh.getRange(hr,1,Math.max(1,n-hr+1),width).createFilter();
    sh.setFrozenRows(hr);sh.setFrozenColumns(3);
    sh.getRange(hr,1,1,width).setBackground('#e4ebf3').setFontWeight('bold');
    [210,310,110,105,90,150,300,350,125,120,240,125,125,260,280,210,310,120,130,100].forEach((w,i)=>sh.setColumnWidth(i+1,w));
    sh.getRange(hr,9).setNote('Есть/Нет — результат проверки по дате создания. Пусто — проверка не завершена или расшифровка готовится.');
    sh.getRange(hr,6).setNote('Да — занятие найдено в источнике расписания; пусто — отсутствие не подтверждено. Ранее найденные даты сохранены.');
    sh.showColumns(6);
    sh.hideColumns(18,2);
    book.setActiveSheet(sh);return {name,dates:rows.length,exact,transcripts:tr,coverage};
  }finally{lock.releaseLock();}
}
function mtsReportMonthRun_(book,p,fileName,api,deadline){
  mtsReportMonthName_(p);
  const today=Utilities.formatDate(new Date(),'Europe/Moscow','yyyy-MM-dd');
  let source={assignments:[],schedule:[]},status='';
  try{source=mtsReportMonthAssignments_(book,p);status='Назначения: '+source.assignments.length+(source.periodStatus?'; '+source.periodStatus:'');}
  catch(e){status='Назначения не прочитаны: '+String(e.message||e).slice(0,120);}
  const pairs=mtsReportMonthRoster_(p,source.assignments),schedule=mtsReportMonthSchedule_(p,pairs,source.schedule);
  const local=mtsReportRead_(book,p),b=mtsReportMonthBindings_(book,pairs,api);
  const emptyRemote={items:[],days:new Set(),status:'Записи API не проверены'};
  const emptyTr={byKey:new Map(),complete:new Set(),status:'Расшифровки не проверены'};
  // Reserve independent time for transcripts and final sheet writes; a
  // partial response must not be interpreted as absence.
  const remote=api&&b.verified?mtsReportMonthRemote_(p,b,today,Math.min(deadline-60000,Date.now()+90000)):emptyRemote;
  const tr=api&&b.verified?mtsReportMonthTranscripts_(p,b,today,deadline-15000):emptyTr;
  const records=mtsReportMonthRecords_(p,pairs,local,remote,b);
  const result=mtsReportMonthWrite_(book,p,fileName,[status,schedule.status,b.status,remote.status,tr.status].join(' · '),pairs,schedule,records,tr,b,remote,today);
  if(typeof mtsReportScheduleEnqueue_==='function'){
    try{result.scheduleJob=mtsReportScheduleEnqueue_(book,book.getSheetByName(result.name));}
    catch(e){result.scheduleJobError=String(e.message||e);Logger.log('MosRasp: '+result.scheduleJobError);}
  }
  return result;
}
