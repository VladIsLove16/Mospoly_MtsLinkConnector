/** History of organization-visible conversion requests. GET only.
 * One record row, distinct conversion IDs in a compact cell note.
 * The note is replaced for a new observation window, not accumulated forever.
 * Never equate conversion submitter with lecturer. No external download URLs.
 */
const MTS_WORK_HISTORY=Object.freeze({source:'История конвертаций МТС',pageSize:25,prefix:'MTS_HISTORY_V1:',days:14});
function mtsWorkHistoryDay_(value){
  const iso=mtsRecTimingIso_(value);
  return iso?Utilities.formatDate(new Date(iso),'Europe/Moscow','yyyy-MM-dd'):'';
}
function mtsWorkHistoryBounds_(now){
  const today=Utilities.formatDate(new Date(now),'Europe/Moscow','yyyy-MM-dd'),ms=Date.parse(today+'T00:00:00Z');
  return {from:new Date(ms-14*86400000).toISOString().slice(0,10),to:new Date(ms-86400000).toISOString().slice(0,10)};
}
function mtsWorkHistoryInit_(s){
  if(!s.history)s.history={...mtsWorkHistoryBounds_(Date.now()),page:1,seen:0,skipped:0,metadataErrors:0,retries:0,mode:'all',valid:0,completed:0,diagnostics:{}};
  if(!s.history.mode)s.history.mode='legacy';
  return s.history;
}
function mtsWorkHistoryJob_(x,bounds){
  const id=mtsWorkloadId_(x?.id),rid=mtsWorkloadId_(x?.recordFile?.id),sid=mtsWorkloadId_(x?.recordFile?.eventSession?.id);
  const started=mtsRecTimingIso_(x?.fileSystem?.createAt||x?.createAt||x?.createdAt),day=mtsWorkHistoryDay_(started);
  if(!id||!rid||!sid||!day||day<bounds.from||day>bounds.to)return null;
  const state=String(x.state||'').trim().toLowerCase(),end=mtsRecTimingIso_(x.convertedAt);
  const p=x.progress==null||x.progress===''?NaN:Number(x.progress);
  return {id,rid,sid,started,day,state:state||'unknown',end:state==='completed'&&end&&Date.parse(end)>=Date.parse(started)?end:'',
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
  note.jobs[job.id]={rid:job.rid,sid:job.sid,started:job.started,day:job.day,state:job.state,end:job.end};
  if(Object.keys(note.jobs).length>200)throw Error('Более 200 попыток для одной записи; необходима сверка.');
  return note;
}
function mtsWorkHistoryMeta_(job,old){
  const h=MTS_WORKLOAD.headers,at=mtsWorkloadAt_(h);
  const data={subject:job.subject||old[at('Дисциплина')]||'',teacher:job.teacher||old[at('Преподаватель')]||'',
    date:old[at('Дата фактической записи')]||'',seconds:mtsWorkloadSeconds_(old[at('Длительность записи, с')],old[at('Длительность записи')]),size:old[at('Размер исходной записи, МБ')]||'',errors:0};
  if(!data.seconds||!data.date||!data.subject||!data.teacher){
    try{
      const f=mtsRoomsApi_('get','fileSystem/file/'+job.rid);
      if(String(f?.id||'')!==job.rid||f.eventSession?.id!=null&&String(f.eventSession.id)!==job.sid)
        throw Error('Не подтверждён исходный файл.');
      const fields=mtsRecSourceFields_(f);
      const iso=mtsRecTimingIso_(f.createAt||f.createdAt);
      data.date=data.date||(iso?Utilities.formatDate(new Date(iso),'Europe/Moscow','yyyy-MM-dd HH:mm:ss'):'');
      data.seconds=data.seconds||fields['Длительность записи, с'];
      data.size=data.size||mtsRecMegabytes_(fields['Размер исходной записи, байт']);
      data.subject=data.subject||String(f.eventSession?.name||'');
      data.teacher=data.teacher||String(f.eventSession?.description||'');
    }catch(_){data.errors++;}
  }
  if(!data.teacher||!data.subject){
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
  if(!external){
    // Local registers are authoritative for our operational status; only fill
    // missing source metadata, never adopt another job or change the issuer.
    if(!get('Длительность записи, с')&&meta.seconds)set('Длительность записи, с',meta.seconds);
    if(!get('Длительность записи')&&meta.seconds)set('Длительность записи',mtsRecDurationText_(meta.seconds));
    return row;
  }
  const latest=Object.entries(note.jobs).sort((a,b)=>b[1].started.localeCompare(a[1].started)||b[0].localeCompare(a[0]))[0];
  set('Категория','Сторонние преподаватели');set('Требуется наша конвертация','Нет');
  set('Источник данных',MTS_WORK_HISTORY.source);set('Ключ реестра','record:'+job.rid);set('ID записи',job.rid);set('ID сессии',job.sid);
  set('Состояние записи','Запись найдена');set('Дисциплина',meta.subject);set('Преподаватель',meta.teacher);
  set('Дата фактической записи',meta.date);set('Длительность записи, с',meta.seconds||'');
  set('Длительность записи',meta.seconds?mtsRecDurationText_(meta.seconds):'');set('Размер исходной записи, МБ',meta.size);
  set('Источник прогноза','История МТС; принадлежность вне трёх наших реестров');
  set('Отметка импорта',generation);
  set('Сверка источника',meta.errors?'История МТС: метаданные получены частично.':'История МТС; преподаватель — описание встречи, если доступно.');
  if(latest[0]===job.id){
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
  if(b.mode!=='completedProbe'&&!b.completed){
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
function mtsWorkHistoryPage_(sh,s){
  const b=mtsWorkHistoryInit_(s),h=MTS_WORKLOAD.headers,at=mtsWorkloadAt_(h),width=h.length;
  if(b.page>500)throw Error('История МТС: превышена граница 500 страниц; полнота не подтверждена.');
  const list=mtsRoomsItems_(mtsRoomsApi_('get',mtsWorkHistoryPath_(b),undefined,{retry429:false}));
  if(list.length>MTS_WORK_HISTORY.pageSize)throw Error('МТС вернул превышение размера страницы.');
  const fingerprint=list.map(x=>String(x?.id||'')).join(',');
  if(list.length&&fingerprint===b.previous)throw Error('МТС повторяет страницу истории; импорт остановлен.');
  const idx=mtsWorkloadIndex_(sh),groups=new Map();
  for(const item of list){
    const job=mtsWorkHistoryJob_(item,b);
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
function mtsWorkHistorySummary_(sh,s){
  const b=s.history;if(!b?.done)return;
  const h=MTS_WORKLOAD.headers,at=mtsWorkloadAt_(h),first=MTS_WORKLOAD.headerRow+1,n=sh.getLastRow()-first+1;
  const totals={own:{jobs:0,records:0,seconds:0,unknown:0},external:{jobs:0,records:0,seconds:0,unknown:0}},ids=new Map(),expected=new Set();
  if(n>0){
    const read=k=>sh.getRange(first,at(k)+1,n,1).getDisplayValues().map(x=>x[0]);
    const scope=read('Требуется наша конвертация'),duration=read('Длительность записи, с'),localIds=read('ID конвертации'),localDates=read('Время запроса, МСК'),localStates=read('Статус конвертации'),notes=sh.getRange(first,at('Источник прогноза')+1,n,1).getNotes();
    for(let i=0;i<n;i++){
      const day=mtsWorkHistoryLocalDay_(localDates[i]),id=mtsWorkloadId_(localIds[i]);
      if(scope[i]==='Да'&&id&&localStates[i].toLowerCase()==='completed'&&day>=b.from&&day<=b.to)expected.add(id);
      const note=mtsWorkHistoryNote_(notes[i][0],s.generation),jobs=Object.entries(note.jobs);
      if(!jobs.length)continue;
      const t=scope[i]==='Да'?totals.own:totals.external;
      for(const [id,j] of jobs){
        if(ids.has(id)&&ids.get(id)!==j.rid)throw Error('Один ID конвертации в нескольких исходных записях.');
        ids.set(id,j.rid);t.jobs++;
      }
      if(!jobs.some(([,j])=>['completed','processing','waiting'].includes(j.state)))continue;
      t.records++;
      const sec=Number(duration[i]);if(sec>0)t.seconds+=sec;else t.unknown++;
    }
  }
  const coverage=mtsWorkHistoryCoverage_(expected,ids,b);b.coverage=coverage;
  sh.getRange(3,10,5,5).setValues([
    ['История МТС',b.from+' — '+b.to,'Заданий API','Уникальных записей*','Известные ч видео'],
    ['Наши','',''+totals.own.jobs,totals.own.records,Math.round(totals.own.seconds/360)/10],
    ['Вне реестров','',''+totals.external.jobs,totals.external.records,Math.round(totals.external.seconds/360)/10],
    ['Без длительности: наши / вне реестров',totals.own.unknown+' / '+totals.external.unknown,'Пропущено строк',b.skipped,''],
    [coverage.status,'Локальные ID: '+coverage.matched+'/'+coverage.expected,'Ошибок метаданных',b.metadataErrors,'']
  ]);
  sh.getRange(3,10,1,5).setFontWeight('bold').setBackground('#e4ebf3');
  sh.getRange(3,10,5,5).setWrap(true);
  sh.getRange(7,10).setNote('Проверено ответов: '+b.seen+'; принято строк: '+(b.valid||0)+'; диагностика: '+JSON.stringify(b.diagnostics||{})+'. Ноль не считается доказательством отсутствия нагрузки. Время от запроса до MP4 включает ожидание.');
  s.historyTotals=totals;
}
