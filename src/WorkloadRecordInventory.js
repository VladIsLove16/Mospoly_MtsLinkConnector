/** Organization online-record inventory, independent of conversion jobs.
 * GET /records with offset/limit. Match by original record ID, never by title.
 * Missing conversion history means unknown, not proof that no MP4 exists.
 */
const MTS_RECORD_SCAN=Object.freeze({limit:500,maxPages:500,runBudgetMs:270000});
function mtsWrPagePath_(from,to,offset){
  return 'records?from='+encodeURIComponent(from+' 00:00:00')+'&to='+encodeURIComponent(to+' 23:59:59')+
    '&offset='+offset+'&limit='+MTS_RECORD_SCAN.limit;
}
function mtsWrRecord_(x,bounds){
  const rid=mtsWorkloadId_(x?.id),sid=mtsWorkloadId_(x?.eventSession?.id);
  const day=mtsWorkHistoryLocalDay_(x?.createAt||x?.createdAt);
  if(!rid||!day||day<bounds.from||day>bounds.to)return null;
  const u=mtsWorkHistoryUser_(x.eventSession?.createUser);
  return {rid,sid,day,date:String(x.createAt||x.createdAt||''),subject:String(x.eventSession?.name||x.name||'').trim(),
    teacher:String(x.eventSession?.description||'').trim(),organizer:u,link:String(x.link||''),raw:x};
}
function mtsWrOwnerCategory_(scope){
  if(scope===MTS_HISTORY_ACCOUNT.own)return 'Наш аккаунт вне реестров';
  if(scope===MTS_HISTORY_ACCOUNT.related)return 'Связанный аккаунт вне реестров';
  if(scope===MTS_HISTORY_ACCOUNT.external)return 'Сторонние аккаунты';
  return 'Вне реестров — аккаунт не подтверждён';
}
function mtsWrApply_(old,r,note,meta,accounts,generation){
  const at=mtsWorkloadAt_(MTS_WORKLOAD.headers),row=old.slice(),get=k=>row[at(k)],set=(k,v)=>row[at(k)]=typeof v==='number'?v:mtsWorkloadText_(v);
  if(get('ID записи')&&String(get('ID записи'))!==r.rid||r.sid&&get('ID сессии')&&String(get('ID сессии'))!==r.sid)throw Error('Несовпадение ID записи/сессии.');
  const local=MTS_WORKLOAD.sources.includes(get('Источник данных'));
  const ownerId=mtsWorkloadId_(meta.ownerId),ownerEmail=String(meta.owner||'').includes('@')?String(meta.owner):'';
  const organizer=r.organizer||{},person=ownerId?{id:ownerId,email:ownerEmail,label:meta.owner}:organizer;
  const role=ownerId?'Владелец файла':organizer.id?'Создатель сессии (не подтверждён владелец файла)':'Аккаунт неизвестен';
  const scope=mtsWorkHistoryAccountScope_(person,accounts);
  note.recordObserved=true;note.recordDay=r.day;note.ownerScope=scope;note.ownerRole=role;
  // Do not change operational values or manually assigned local categories.
  if(!local||!get('Аккаунт'))set('Аккаунт',person.label||'');
  if(!local||!get('ID аккаунта'))set('ID аккаунта',person.id||'');
  if(!get('Длительность записи, с')&&meta.seconds)set('Длительность записи, с',meta.seconds);
  if(!get('Длительность записи')&&meta.seconds)set('Длительность записи',mtsRecDurationText_(meta.seconds));
  if(local)return row;
  set('Категория',mtsWrOwnerCategory_(scope));set('Требуется наша конвертация','Нет');
  set('Источник данных',MTS_WORK_HISTORY.source);set('Ключ реестра','record:'+r.rid);
  set('ID записи',r.rid);if(r.sid)set('ID сессии',r.sid);
  set('Отметка импорта',generation);set('Состояние записи','Запись найдена');
  if(!get('Дата фактической записи'))set('Дата фактической записи',meta.date||r.date);
  if(!get('Дисциплина'))set('Дисциплина',meta.subject||r.subject);
  if(!get('Преподаватель'))set('Преподаватель',meta.teacher||r.teacher);
  if(!get('Размер исходной записи, МБ')&&meta.size)set('Размер исходной записи, МБ',meta.size);
  if(!get('МТС: просмотр записи')&&/^https:\/\/(?:my\.mts-link\.ru|events\.webinar\.ru)\//i.test(r.link))set('МТС: просмотр записи',r.link);
  if(!Object.keys(note.jobs).length){
    for(const k of ['ID конвертации','Аккаунт конвертации','ID аккаунта конвертации','Принадлежность аккаунта конвертации','Прогресс конвертации, %','Время запроса, МСК','Время конвертации'])set(k,'');
    set('Статус конвертации','Не подтверждена историей');
  }
  set('Источник прогноза','GET /records; исходная запись, независимо от конвертации');
  set('Сверка источника',role+'; '+scope+(meta.errors?'; метаданные частичные':'')+'. Отсутствие задания не доказывает отсутствие MP4.');
  return row;
}
function mtsWrPage_(sh,s,accounts,deadline,shouldYield){
  const b=s.recordScan||(s.recordScan={offset:0,seen:0,valid:0,skipped:0,metadataErrors:0});
  if(b.done)return b;
  if((b.requests||0)>=MTS_RECORD_SCAN.maxPages)throw Error('Лимит страниц /records; полнота не подтверждена.');
  const items=mtsRoomsItems_(mtsRoomsApi_('get',mtsWrPagePath_(s.history.from,s.history.to,b.offset),undefined,{retry429:false}));
  if(items.length>MTS_RECORD_SCAN.limit)throw Error('API /records превышает limit.');
  const fingerprint=items.map(x=>String(x?.id||'')).join(',');
  if(items.length&&fingerprint===b.previous)throw Error('API /records повторяет страницу.');
  // One bulk read, one grouped write per contiguous range. Do not lose
  // the existing cursor when deploying a larger page size mid-import.
  const stop=deadline||Date.now()+MTS_RECORD_SCAN.runBudgetMs,h=MTS_WORKLOAD.headers,at=mtsWorkloadAt_(h),first=MTS_WORKLOAD.headerRow+1,n=Math.max(0,sh.getLastRow()-first+1);
  const rows=n?sh.getRange(first,1,n,h.length).getDisplayValues():[],notes=n?sh.getRange(first,at('Источник прогноза')+1,n,1).getNotes():[];
  const idx=new Map(),append=[],updates=[],seen=new Set();let consumed=0;
  for(let i=0;i<rows.length;i++){const key=rows[i][at('Ключ реестра')];if(!key)continue;if(idx.has(key))throw Error('Повтор ключа реестра.');idx.set(key,i);}
  for(const item of items){
    // Offset advances only for consumed results, even on a partial page.
    if(consumed&&(Date.now()>=stop||(shouldYield&&shouldYield())))break;
    consumed++;
    const r=mtsWrRecord_(item,s.history);if(!r){b.skipped++;continue;}
    if(seen.has(r.rid))continue;seen.add(r.rid);b.valid++;
    const i=idx.get('record:'+r.rid),old=i===undefined?Array(h.length).fill(''):rows[i];
    const note=mtsWorkHistoryNote_(i===undefined?'':notes[i]?.[0],s.generation);
    const meta=mtsWorkHistoryMeta_(r,old,!MTS_WORKLOAD.sources.includes(old[at('Источник данных')]));b.metadataErrors+=meta.errors;
    const row=mtsWrApply_(old,r,note,meta,accounts,s.generation).map(v=>typeof v==='string'&&v.startsWith('=')?"'"+v:v),text=MTS_WORK_HISTORY.prefix+JSON.stringify(note);
    if(i===undefined)append.push({row,text});else updates.push({dest:first+i,row,text});
  }
  updates.sort((a,b)=>a.dest-b.dest);
  for(let i=0;i<updates.length;){
    let j=i+1;while(j<updates.length&&updates[j].dest===updates[j-1].dest+1)j++;
    const part=updates.slice(i,j),dest=part[0].dest;
    sh.getRange(dest,1,part.length,h.length).setValues(part.map(x=>x.row));
    sh.getRange(dest,at('Источник прогноза')+1,part.length,1).setNotes(part.map(x=>[x.text]));
    i=j;
  }
  if(append.length){
    const dest=Math.max(sh.getLastRow()+1,first),end=dest+append.length-1;
    if(end>sh.getMaxRows())sh.insertRowsAfter(sh.getMaxRows(),end-sh.getMaxRows());
    const range=sh.getRange(dest,1,append.length,h.length);range.setNumberFormat('@');range.setValues(append.map(x=>x.row));
    sh.getRange(dest,at('Источник прогноза')+1,append.length,1).setNotes(append.map(x=>[x.text]));
  }
  SpreadsheetApp.flush();b.seen+=consumed;b.previous=consumed===items.length?fingerprint:'';b.offset+=consumed;b.requests=(b.requests||0)+1;
  // A short response is not proof of exhaustion (server may cap limit).
  b.done=items.length===0;return b;
}
