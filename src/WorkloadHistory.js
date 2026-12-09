/** History of organization-visible conversion requests. GET only.
 * One record row, distinct conversion IDs in a compact cell note.
 * The note is replaced for a new observation window, not accumulated forever.
 * Never equate conversion submitter with lecturer. No external download URLs.
 */
const MTS_WORK_HISTORY=Object.freeze({source:'История конвертаций МТС',pageSize:25,prefix:'MTS_HISTORY_V1:',days:14,version:2});
const MTS_HISTORY_ACCOUNT=Object.freeze({
  own:'В списке МТС Аккаунты',external:'Вне списка МТС Аккаунты',
  related:'Аккаунт встречается в наших исходных реестрах',unknown:'Не подтверждён',conflict:'Конфликт аккаунтов'
});
function mtsWorkHistoryAccounts_(book,registry){
  const ids=new Map(),emails=new Map(),localIds=new Set(),localEmails=new Set(),sh=book.getSheetByName('МТС Аккаунты');
  if(!sh||sh.getLastRow()<2)return {ids,emails,localIds,localEmails,valid:false};
  const v=sh.getRange(1,1,sh.getLastRow(),sh.getLastColumn()).getDisplayValues(),h=v[0];
  const i=h.indexOf('ID аккаунта'),e=h.indexOf('Email');
  if(i<0||e<0)return {ids,emails,localIds,localEmails,valid:false};
  for(const row of v.slice(1)){
    const id=mtsWorkloadId_(row[i]),email=String(row[e]||'').trim().toLowerCase();
    if(id)ids.set(id,email);
    if(email){if(emails.has(email)&&emails.get(email)!==id)emails.set(email,null);else emails.set(email,id);}
  }
  // A local archive/commission account may not be configured for permanent
  // meetings. Treat it as related, not as a verified external account.
  const first=MTS_WORKLOAD.headerRow+1,n=registry?registry.getLastRow()-first+1:0;
  if(n>0){
    const at=mtsWorkloadAt_(MTS_WORKLOAD.headers),read=k=>registry.getRange(first,at(k)+1,n,1).getDisplayValues().map(r=>r[0]);
    const src=read('Источник данных'),owner=read('Аккаунт'),ownerId=read('ID аккаунта');
    for(let i=0;i<n;i++)if(MTS_WORKLOAD.sources.includes(src[i])){
      const id=mtsWorkloadId_(ownerId[i]),email=String(owner[i]||'').trim().toLowerCase();
      if(id)localIds.add(id);if(email.includes('@'))localEmails.add(email);
    }
  }
  return {ids,emails,localIds,localEmails,valid:ids.size>0};
}
function mtsWorkHistoryUser_(user){
  const id=mtsWorkloadId_(user?.id),email=String(user?.email||'').trim();
  return {id,email,label:email||String(user?.name||user?.nickname||'').trim()||(id?'ID '+id:'')};
}
function mtsWorkHistoryAccountScope_(user,accounts){
  if(!accounts?.valid||!user?.id)return MTS_HISTORY_ACCOUNT.unknown;
  const email=String(user.email||'').toLowerCase(),known=accounts.ids.get(user.id);
  if(accounts.ids.has(user.id)){
    if(known&&email&&known!==email)return MTS_HISTORY_ACCOUNT.conflict;
    return MTS_HISTORY_ACCOUNT.own;
  }
  if(email&&accounts.emails.has(email))return MTS_HISTORY_ACCOUNT.conflict;
  if(accounts.localIds?.has(user.id)||email&&accounts.localEmails?.has(email))return MTS_HISTORY_ACCOUNT.related;
  return MTS_HISTORY_ACCOUNT.external;
}
function mtsWorkHistoryAccountCategory_(jobs){
  const scopes=new Set(Object.values(jobs).map(j=>j.accountScope||MTS_HISTORY_ACCOUNT.unknown));
  if(scopes.size===1&&scopes.has(MTS_HISTORY_ACCOUNT.external))return 'Сторонние аккаунты';
  if(scopes.size===1&&scopes.has(MTS_HISTORY_ACCOUNT.own))return 'Наш аккаунт вне реестров';
  if(scopes.size===1&&scopes.has(MTS_HISTORY_ACCOUNT.related))return 'Связанный аккаунт вне реестров';
  return 'Вне реестров — аккаунт не подтверждён';
}
function mtsWorkHistoryDay_(value){
  const iso=mtsRecTimingIso_(value);
  return iso?Utilities.formatDate(new Date(iso),'Europe/Moscow','yyyy-MM-dd'):'';
}
function mtsWorkHistoryBounds_(now){
  const today=Utilities.formatDate(new Date(now),'Europe/Moscow','yyyy-MM-dd'),ms=Date.parse(today+'T00:00:00Z');
  return {from:new Date(ms-14*86400000).toISOString().slice(0,10),to:today};
}
function mtsWorkHistoryInit_(s){
  if(!s.history||s.history.version!==MTS_WORK_HISTORY.version)s.history={...mtsWorkHistoryBounds_(Date.now()),version:MTS_WORK_HISTORY.version,page:1,seen:0,skipped:0,metadataErrors:0,retries:0,mode:'all',valid:0,completed:0,diagnostics:{}};
  if(!s.history.mode)s.history.mode='legacy';
  return s.history;
}
function mtsWorkHistoryJob_(x,bounds,accounts){
  const id=mtsWorkloadId_(x?.id),rid=mtsWorkloadId_(x?.recordFile?.id),sid=mtsWorkloadId_(x?.recordFile?.eventSession?.id);
  const started=mtsRecTimingIso_(x?.fileSystem?.createAt||x?.createAt||x?.createdAt),day=mtsWorkHistoryDay_(started);
  const state=String(x?.state||'').trim().toLowerCase(),end=mtsRecTimingIso_(x?.convertedAt),endDay=mtsWorkHistoryDay_(end);
  const inWindow=d=>!!d&&d>=bounds.from&&d<=bounds.to;
  if(!id||!rid||!sid||!day||!inWindow(day)&&!(state==='completed'&&inWindow(endDay)))return null;
  const user=mtsWorkHistoryUser_(x.fileSystem?.user||x.user);
  const accountScope=mtsWorkHistoryAccountScope_(user,accounts);
  const p=x.progress==null||x.progress===''?NaN:Number(x.progress);
  return {id,rid,sid,started,day,state:state||'unknown',end:state==='completed'&&end&&Date.parse(end)>=Date.parse(started)?end:'',
    accountId:user.id,accountEmail:user.email,accountLabel:user.label,accountScope,
    progress:Number.isFinite(p)&&p>=0&&p<=100?p:'',
    subject:String(x.recordFile.eventSession.name||'').trim(),teacher:String(x.recordFile.eventSession.description||'').trim()};
}
function mtsWorkHistoryNote_(raw,generation){
  if(!String(raw||'').startsWith(MTS_WORK_HISTORY.prefix))return {generation,jobs:{}};
  const old=JSON.parse(raw.slice(MTS_WORK_HISTORY.prefix.length));
  return old.generation===generation?old:{generation,jobs:{}};
}
function mtsWorkHistoryRemember_(note,job){
  const previous=note.jobs[job.id];
  if(previous&&(previous.rid!==job.rid||previous.sid!==job.sid||previous.started!==job.started))
    throw Error('ID конвертации связан с разными записями или временем запуска.');
  const conflict=previous?.accountConflict||!!(previous?.accountId&&job.accountId&&previous.accountId!==job.accountId);
  note.jobs[job.id]={rid:job.rid,sid:job.sid,started:job.started,day:job.day,state:job.state,end:job.end,
    accountId:conflict?'':job.accountId||previous?.accountId||'',
    accountEmail:conflict?'':job.accountEmail||previous?.accountEmail||'',
    accountLabel:conflict?'':job.accountLabel||previous?.accountLabel||'',
    accountScope:conflict?MTS_HISTORY_ACCOUNT.conflict:(job.accountId?job.accountScope:previous?.accountScope)||MTS_HISTORY_ACCOUNT.unknown,
    accountConflict:conflict};
  if(Object.keys(note.jobs).length>200)throw Error('Более 200 попыток для одной записи; необходима сверка.');
  return note;
}
function mtsWorkHistoryMeta_(job,old,forceOwnerLookup){
  const h=MTS_WORKLOAD.headers,at=mtsWorkloadAt_(h);
  const data={subject:job.subject||old[at('Дисциплина')]||'',teacher:job.teacher||old[at('Преподаватель')]||'',
    owner:forceOwnerLookup?'':old[at('Аккаунт')]||'',ownerId:forceOwnerLookup?'':mtsWorkloadId_(old[at('ID аккаунта')]),
    date:old[at('Дата фактической записи')]||'',seconds:mtsWorkloadSeconds_(old[at('Длительность записи, с')],old[at('Длительность записи')]),size:old[at('Размер исходной записи, МБ')]||'',errors:0};
  if(forceOwnerLookup||!data.seconds||!data.date||!data.subject||!data.teacher||!data.owner||!data.ownerId){
    try{
      const f=mtsRoomsApi_('get','fileSystem/file/'+job.rid);
      if(String(f?.id||'')!==job.rid||job.sid&&f.eventSession?.id!=null&&String(f.eventSession.id)!==job.sid)
        throw Error('Не подтверждён исходный файл.');
      const owner=mtsWorkHistoryUser_(f.user);
      if(owner.id&&data.ownerId&&data.ownerId!==owner.id){data.errors++;}
      else if(owner.id){data.ownerId=owner.id;data.owner=owner.email||data.owner||owner.label;}
      const fields=mtsRecSourceFields_(f);
      const iso=mtsRecTimingIso_(f.createAt||f.createdAt);
      data.date=data.date||(iso?Utilities.formatDate(new Date(iso),'Europe/Moscow','yyyy-MM-dd HH:mm:ss'):'');
      data.seconds=data.seconds||fields['Длительность записи, с'];
      data.size=data.size||mtsRecMegabytes_(fields['Размер исходной записи, байт']);
      data.subject=data.subject||String(f.eventSession?.name||'');
      data.teacher=data.teacher||String(f.eventSession?.description||'');
    }catch(_){data.errors++;}
  }
  if(job.sid&&(!data.teacher||!data.subject)){
    try{
      const session=mtsRoomsApi_('get','eventsessions/'+job.sid);
      if(String(session?.id||'')!==job.sid)throw Error('Не подтверждена сессия.');
      data.subject=data.subject||String(session.name||'');
      data.teacher=data.teacher||String(session.description||'');
    }catch(_){data.errors++;}
  }
  return data;
}
function mtsWorkHistoryApply_(old,job,note,meta,generation){
  const h=MTS_WORKLOAD.headers,at=mtsWorkloadAt_(h),row=old.slice(),get=k=>row[at(k)],set=(k,v)=>row[at(k)]=typeof v==='number'?v:mtsWorkloadText_(v);
  const external=!get('Источник данных')||get('Источник данных')===MTS_WORK_HISTORY.source;
  if(get('ID записи')&&String(get('ID записи'))!==job.rid||get('ID сессии')&&String(get('ID сессии'))!==job.sid)
    throw Error('История МТС не совпадает с ID записи/сессии реестра.');
  mtsWorkHistoryRemember_(note,job);
  const account=note.jobs[job.id];
  const setAccount=a=>{
    set('Аккаунт конвертации',a.accountLabel||'');
    set('ID аккаунта конвертации',a.accountId||'');
    set('Принадлежность аккаунта конвертации',a.accountScope||MTS_HISTORY_ACCOUNT.unknown);
  };
  if(meta.owner)set('Аккаунт',meta.owner);
  if(meta.ownerId)set('ID аккаунта',meta.ownerId);
  if(!external){
    if(String(get('ID конвертации'))===job.id)setAccount(account);
    // Local registers are authoritative for our operational status; only fill
    // missing source metadata, never adopt another job or change the issuer.
    if(!get('Длительность записи, с')&&meta.seconds)set('Длительность записи, с',meta.seconds);
    if(!get('Длительность записи')&&meta.seconds)set('Длительность записи',mtsRecDurationText_(meta.seconds));
    return row;
  }
  const latest=Object.entries(note.jobs).sort((a,b)=>b[1].started.localeCompare(a[1].started)||b[0].localeCompare(a[0]))[0];
  set('Категория',mtsWorkHistoryAccountCategory_(note.jobs));set('Требуется наша конвертация','Нет');
  set('Источник данных',MTS_WORK_HISTORY.source);set('Ключ реестра','record:'+job.rid);set('ID записи',job.rid);set('ID сессии',job.sid);
  set('Состояние записи','Запись найдена');set('Дисциплина',meta.subject);set('Преподаватель',meta.teacher);
  set('Дата фактической записи',meta.date);set('Длительность записи, с',meta.seconds||'');
  set('Длительность записи',meta.seconds?mtsRecDurationText_(meta.seconds):'');set('Размер исходной записи, МБ',meta.size);
  set('Источник прогноза','История МТС; запись отсутствует в трёх исходных реестрах');
  set('Отметка импорта',generation);
  set('Сверка источника',meta.errors?'История МТС: метаданные получены частично.':'История МТС; аккаунт конвертации из API, преподаватель — описание встречи, если доступно.');
  if(latest[0]===job.id){
    setAccount(account);
    set('ID конвертации',job.id);set('Статус конвертации',job.state);
    set('Прогресс конвертации, %',job.progress);
    set('Время запроса, МСК',Utilities.formatDate(new Date(job.started),'Europe/Moscow','dd.MM.yyyy HH:mm:ss'));
    set('Время конвертации',job.end?mtsRecTimingText_(Date.parse(job.end)-Date.parse(job.started)):'');
  }
  return row;
}
function mtsWorkHistoryPath_(b){
  // The documented "to" boundary has not been verified on our tenant.
  // Use the same from-only route as the live organization queue and enforce
  // the exact fourteen complete Moscow days locally. The alternative flag
  // is a diagnostic fallback, not an assertion of its server-side semantics.
  return 'converted-records?from='+b.from+'&isUncompleted='+(b.mode==='completedProbe'?'false':'true')+
    '&perPage='+MTS_WORK_HISTORY.pageSize+'&page='+b.page;
}
function mtsWorkHistoryObserve_(b,item,job){
  const d=b.diagnostics||(b.diagnostics={});
  const state=String(item?.state||'unknown').toLowerCase();
  const states=d.states||(d.states={});
  states[state]=(states[state]||0)+1;
  if(job){b.valid=(b.valid||0)+1;if(job.state==='completed')b.completed=(b.completed||0)+1;return;}
  if(!mtsWorkloadId_(item?.id)||!mtsWorkloadId_(item?.recordFile?.id)||!mtsWorkloadId_(item?.recordFile?.eventSession?.id))d.missingIdentity=(d.missingIdentity||0)+1;
  else if(!mtsRecTimingIso_(item?.fileSystem?.createAt||item?.createAt||item?.createdAt))d.missingTime=(d.missingTime||0)+1;
  else d.outsideWindow=(d.outsideWindow||0)+1;
}
function mtsWorkHistoryAdvance_(b,list,fingerprint){
  b.seen+=list.length;b.previous=fingerprint;b.page++;b.retries=0;
  if(list.length>=MTS_WORK_HISTORY.pageSize){b.done=false;return;}
  if(b.mode!=='completedProbe'){
    b.mode='completedProbe';b.page=1;b.previous='';b.done=false;return;
  }
  b.done=true;
}
function mtsWorkHistoryLocalDay_(value){
  const s=String(value||'').trim(),m=/^(\d{2})\.(\d{2})\.(\d{4})(?:\s|$)/.exec(s);
  if(m)return m[3]+'-'+m[2]+'-'+m[1];
  // Date-only and local display timestamps use the workbook's Moscow date;
  // offset-aware timestamps are converted explicitly.
  if(/^\d{4}-\d{2}-\d{2}(?:$| \d{2}:)/.test(s))return s.slice(0,10);
  return mtsWorkHistoryDay_(s);
}
function mtsWorkHistoryCoverage_(expected,ids,b){
  const missing=[...expected].filter(id=>!ids.has(id)).length;
  return {expected:expected.size,matched:expected.size-missing,missing,
    status:!b.valid?'Нет подтверждённых данных':missing?'Неполная история':expected.size?'Сверено с локальными ID':'Полнота не проверена'};
}
function mtsWorkHistoryPage_(sh,s,book,accounts){
  const b=mtsWorkHistoryInit_(s),h=MTS_WORKLOAD.headers,at=mtsWorkloadAt_(h),width=h.length;
  if(b.page>500)throw Error('История МТС: превышена граница 500 страниц; полнота не подтверждена.');
  const list=mtsRoomsItems_(mtsRoomsApi_('get',mtsWorkHistoryPath_(b),undefined,{retry429:false}));
  if(list.length>MTS_WORK_HISTORY.pageSize)throw Error('МТС вернул превышение размера страницы.');
  const fingerprint=list.map(x=>String(x?.id||'')).join(',');
  if(list.length&&fingerprint===b.previous)throw Error('МТС повторяет страницу истории; импорт остановлен.');
  const idx=mtsWorkloadIndex_(sh),groups=new Map();
  accounts=accounts||mtsWorkHistoryAccounts_(book,sh);
  for(const item of list){
    const job=mtsWorkHistoryJob_(item,b,accounts);
    mtsWorkHistoryObserve_(b,item,job);
    if(!job){b.skipped++;continue;}
    if(!groups.has(job.rid))groups.set(job.rid,[]);
    groups.get(job.rid).push(job);
  }
  const writes=[],append=[];
  for(const [rid,jobs] of groups){
    const dest=idx.byKey.get('record:'+rid),range=dest?sh.getRange(dest,1,1,width):null,
      old=range?range.getDisplayValues()[0]:Array(width).fill('');
    const noteCell=dest?sh.getRange(dest,at('Источник прогноза')+1):null;
    const note=mtsWorkHistoryNote_(noteCell?noteCell.getNote():'',s.generation);
    const meta=mtsWorkHistoryMeta_(jobs[0],old);b.metadataErrors+=meta.errors;
    let row=old;
    for(const job of jobs)row=mtsWorkHistoryApply_(row,job,note,meta,s.generation);
    const text=MTS_WORK_HISTORY.prefix+JSON.stringify(note);
    if(dest)writes.push({dest,row,text});else append.push({row,text});
  }
  // Existing plan/issuer values are read as displayed text; escape formula
  // prefixes to prevent external API strings from becoming executable cells.
  const safe=row=>row.map(v=>typeof v==='string'&&v.startsWith('=')?"'"+v:v);
  for(const w of writes){
    sh.getRange(w.dest,1,1,width).setValues([safe(w.row)]);
    sh.getRange(w.dest,at('Источник прогноза')+1).setNote(w.text);
  }
  if(append.length){
    const first=Math.max(sh.getLastRow()+1,MTS_WORKLOAD.headerRow+1),end=first+append.length-1;
    if(end>sh.getMaxRows())sh.insertRowsAfter(sh.getMaxRows(),end-sh.getMaxRows());
    const range=sh.getRange(first,1,append.length,width);
    range.setNumberFormat('@');range.setValues(append.map(x=>safe(x.row)));
    sh.getRange(first,at('Источник прогноза')+1,append.length,1).setNotes(append.map(x=>[x.text]));
  }
  SpreadsheetApp.flush();mtsWorkHistoryAdvance_(b,list,fingerprint);
  return b;
}
function mtsWorkHistorySummary_(sh,s,book){
  const b=s.history;if(!b?.done)return;
  const h=MTS_WORKLOAD.headers,at=mtsWorkloadAt_(h),first=MTS_WORKLOAD.headerRow+1,n=sh.getLastRow()-first+1;
  const empty=()=>({jobs:0,records:0,seconds:0,unknown:0});
  const totals={own:empty(),external:empty(),unclassified:empty()},ids=new Map(),expected=new Set(),queueExpected=new Set();
  if(n>0){
    const read=k=>sh.getRange(first,at(k)+1,n,1).getDisplayValues().map(x=>x[0]);
    const scope=read('Требуется наша конвертация'),duration=read('Длительность записи, с'),localIds=read('ID конвертации'),localDates=read('Время запроса, МСК'),localStates=read('Статус конвертации'),notes=sh.getRange(first,at('Источник прогноза')+1,n,1).getNotes();
    for(let i=0;i<n;i++){
      const day=mtsWorkHistoryLocalDay_(localDates[i]),id=mtsWorkloadId_(localIds[i]);
      if(scope[i]==='Да'&&id&&localStates[i].toLowerCase()==='completed'&&day>=b.from&&day<=b.to)expected.add(id);
      const note=mtsWorkHistoryNote_(notes[i][0],s.generation),jobs=Object.entries(note.jobs);
      if(!jobs.length)continue;
      const t=scope[i]==='Да'?totals.own:mtsWorkHistoryAccountCategory_(note.jobs)==='Сторонние аккаунты'?totals.external:totals.unclassified;
      for(const [id,j] of jobs){
        if(ids.has(id)&&ids.get(id)!==j.rid)throw Error('Один ID конвертации в нескольких исходных записях.');
        ids.set(id,j.rid);t.jobs++;
      }
      if(!jobs.some(([,j])=>['completed','processing','waiting'].includes(j.state)))continue;
      t.records++;
      const sec=Number(duration[i]);if(sec>0)t.seconds+=sec;else t.unknown++;
    }
  }
  // Compare the history traversal against the separate visible queue snapshot.
  // The snapshot is a witness, not a proof of complete API visibility.
  const queue=book?.getSheetByName('МТС Очередь конвертаций');
  if(queue&&queue.getLastRow()>6){
    const v=queue.getRange(6,1,queue.getLastRow()-5,Math.min(queue.getLastColumn(),19)).getDisplayValues(),h=v[0];
    const c=h.indexOf('ID конвертации'),d=h.indexOf('Дата и время запроса, МСК'),st=h.indexOf('Статус конвертации');
    if(c>=0&&d>=0&&st>=0)for(const r of v.slice(1)){
      const id=mtsWorkloadId_(r[c]),day=mtsWorkHistoryLocalDay_(r[d]);
      if(id&&day>=b.from&&day<=b.to&&['waiting','processing'].includes(String(r[st]).toLowerCase())){
        queueExpected.add(id);expected.add(id);
      }
    }
  }
  const coverage=mtsWorkHistoryCoverage_(expected,ids,b);
  coverage.queueExpected=queueExpected.size;coverage.queueMatched=[...queueExpected].filter(id=>ids.has(id)).length;b.coverage=coverage;
  sh.getRange(3,10,5,5).setValues([
    ['История МТС',b.from+' — '+b.to,'Заданий API','Уникальных записей*','Известные ч видео'],
    ['Наши','',''+totals.own.jobs,totals.own.records,Math.round(totals.own.seconds/360)/10],
    ['Сторонние аккаунты вне реестров','',''+totals.external.jobs,totals.external.records,Math.round(totals.external.seconds/360)/10],
    ['Прочие записи вне реестров','',''+totals.unclassified.jobs,totals.unclassified.records,Math.round(totals.unclassified.seconds/360)/10],
    [coverage.status,'Известные ID: '+coverage.matched+'/'+coverage.expected,'Очередь: совпало',coverage.queueMatched+'/'+coverage.queueExpected,'']
  ]);
  sh.getRange(3,10,1,5).setFontWeight('bold').setBackground('#e4ebf3');
  sh.getRange(3,10,5,5).setWrap(true);
  sh.getRange(7,10).setNote('Проверено ответов: '+b.seen+'; принято строк: '+(b.valid||0)+'; диагностика: '+JSON.stringify(b.diagnostics||{})+'; пропущено ответов: '+b.skipped+'; ошибок метаданных: '+b.metadataErrors+'; записей без длительности: '+JSON.stringify({own:totals.own.unknown,external:totals.external.unknown,unclassified:totals.unclassified.unknown})+'. Повторные выдачи двух запросов не являются отдельными заданиями. Ноль не считается доказательством отсутствия нагрузки. Время от запроса до MP4 включает ожидание.');
  s.historyTotals=totals;
}
