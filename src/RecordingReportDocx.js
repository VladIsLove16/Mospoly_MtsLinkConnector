/** Read a partner's DOCX report, preserve date-level yellow and optional green markup, compare
 * with existing registers and optionally GET /records. Never start conversion. */
const MTS_REPORT_DOCX=Object.freeze({limit:500,maxPages:500,maxMs:230000,maxBytes:2000000,maxExpanded:12000000,
  sources:[['МТС Записи',1],['МТС Архив записей',1],['Комиссионные записи',1],['МТС Единый реестр записей',9]],
  exact:'Совпадение по реквизитам',remote:'Найдена в МТС — вне реестра',candidate:'Кандидат — проверить',missing:'Не найдено в доступных данных МТС — проверить',unchecked:'Поиск МТС не завершён / не выполнен'});
function mtsReportNorm_(s){return String(s??'').toLowerCase().replace(/ё/g,'е').replace(/[\s\u00a0]+/g,' ').replace(/[–—]/g,'-').trim();}
function mtsReportDate_(s){
  const m=/^(\d\d)\.(\d\d)\.(\d{4})$/.exec(String(s||'').trim());
  if(!m)throw Error('Не распознана дата: '+s);
  const iso=m[3]+'-'+m[2]+'-'+m[1],t=Date.parse(iso+'T00:00:00Z');
  if(!Number.isFinite(t)||new Date(t).toISOString().slice(0,10)!==iso)throw Error('Некорректная дата: '+s);
  return iso;
}
// Mark only date characters, not highlighted whitespace or a note in another cell.
function mtsReportMarkedDates_(runs){
  let s='',marks=[],greens=[];for(const r of runs){s+=r.text;for(let i=0;i<r.text.length;i++){marks.push(r.yellow);greens.push(r.green);}}
  return Array.from(s.matchAll(/\d{2}\.\d{2}\.\d{4}/g),m=>({date:mtsReportDate_(m[0]),yellow:marks.slice(m.index,m.index+m[0].length).some(Boolean),...(greens.slice(m.index,m.index+m[0].length).some(Boolean)?{green:true}:{})}));
}
function mtsReportParseRows_(tables,bodyText){
  const period=/отч[её]тный\s+период\s+с\s*(\d{2}\.\d{2}\.\d{4})\s+по\s*(\d{2}\.\d{2}\.\d{4})/i.exec(bodyText);
  if(!period)throw Error('Не найден отчётный период.');
  const from=mtsReportDate_(period[1]),to=mtsReportDate_(period[2]),days=(Date.parse(to)-Date.parse(from))/86400000+1;
  if(days<1||days>93)throw Error('Отчётный период должен быть от 1 до 93 дней.');
  const hits=tables.filter(t=>{const h=(t[0]||[]).map(c=>mtsReportNorm_(c.text));return h.length===5&&h[0]==='№'&&h[1]==='дисциплина'&&/дат.*проведен.*занят/.test(h[2])&&/час/.test(h[3])&&h[4]==='фио';});
  if(hits.length!==1)throw Error('Нужна ровно одна таблица: №, Дисциплина, Даты проведения занятий, Кол-во ак. часов, ФИО.');
  const rows=[],seen=new Set();let hours=0,dateCount=0;
  for(const cells of hits[0].slice(1)){
    if(cells.every(c=>!c.text.trim()))continue;
    if(cells.length!==5)throw Error('Некорректное число ячеек.');
    const [n,subject,rawDates,rawHours,person]=cells.map(c=>c.text.trim());
    if(!/^[1-9]\d*$/.test(n)||seen.has(n))throw Error('Повтор или неверный №: '+n);
    const people=person.split(/\n+/).map(x=>x.trim()).filter(Boolean),teacher=people.shift()||'';
    const dates=mtsReportMarkedDates_(cells[2].runs);
    if(!subject||!teacher||!dates.length||new Set(dates.map(x=>x.date)).size!==dates.length||
       dates.some(d=>d.date<from||d.date>to)||rawDates.replace(/\d{2}\.\d{2}\.\d{4}/g,'').replace(/[\s,;]+/g,''))
      throw Error('Строка '+n+': проверьте дисциплину, ФИО и даты занятий.');
    const h=Number(rawHours.replace(',','.'));
    if(!/^\d+(?:[,.]\d+)?$/.test(rawHours)||!Number.isFinite(h)||h<=0)throw Error('Строка '+n+': не распознаны академические часы.');
    seen.add(n);hours+=h;dateCount+=dates.length;
    rows.push({n:Number(n),teacher,subject:subject.replace(/\s+/g,' '),dates,hours:h,note:people.join('\n')});
  }
  if(!rows.length||rows.length>600||dateCount>3000)throw Error('Пустой или слишком большой отчёт.');
  const declared=/итого\s*:\s*(\d+(?:[,.]\d+)?)\s*академическ/i.exec(bodyText);
  if(declared&&Math.abs(Number(declared[1].replace(',','.'))-hours)>0.001)throw Error('Итог часов не совпадает с суммой строк.');
  return {from,to,rows,hours,dateCount};
}
// Bound the expanded ZIP size before extraction, including the other DOCX parts.
function mtsReportZipGuard_(raw){
  const b=raw.map(x=>x&255),u16=i=>b[i]+b[i+1]*256,u32=i=>b[i]+b[i+1]*256+b[i+2]*65536+b[i+3]*16777216;
  let e=-1;for(let i=b.length-22;i>=Math.max(0,b.length-65557);i--)if(u32(i)===0x06054b50&&i+22+u16(i+20)===b.length){e=i;break;}
  if(e<0||u16(e+4)!==0||u16(e+6)!==0||u16(e+8)!==u16(e+10))throw Error('DOCX: повреждённый или многотомный ZIP.');
  const count=u16(e+10),size=u32(e+12),start=u32(e+16);
  if(!count||count>150||start+size!==e)throw Error('DOCX: неподдерживаемая структура ZIP.');
  let total=0,p=start;
  for(let i=0;i<count;i++){
    if(p+46>e||u32(p)!==0x02014b50||u16(p+8)&1)throw Error('DOCX: повреждённый или зашифрованный ZIP.');
    total+=u32(p+24);if(total>MTS_REPORT_DOCX.maxExpanded)throw Error('DOCX: слишком большой объём распакованных данных.');
    p+=46+u16(p+28)+u16(p+30)+u16(p+32);
  }
  if(p!==e)throw Error('DOCX: неверный размер каталога ZIP.');
}
function mtsReportDocxParse_(blob){
  if(!blob||typeof blob.getBytes!=='function'||!/\.docx$/i.test(blob.getName()||''))throw Error('Выберите файл .docx.');
  const bytes=blob.getBytes();if(bytes.length<22||bytes.length>MTS_REPORT_DOCX.maxBytes)throw Error('Размер DOCX должен быть не более 2 МБ.');
  mtsReportZipGuard_(bytes);
  const xmls=Utilities.unzip(blob.copyBlob().setContentType('application/zip')).filter(x=>x.getName()==='word/document.xml');
  if(xmls.length!==1||xmls[0].getBytes().length>4000000)throw Error('DOCX: не найден однозначный word/document.xml.');
  const xml=xmls[0].getDataAsString('UTF-8');
  if(/<!DOCTYPE|<!ENTITY/i.test(xml))throw Error('DOCX: запрещённые XML-объявления.');
  const root=XmlService.parse(xml).getRootElement(),ns=root.getNamespace(),body=root.getChild('body',ns);
  if(!body)throw Error('DOCX: не найдено содержимое документа.');
  const runs=e=>{
    const out=[];
    const visit=(x,yellow,green)=>{
      const name=x.getName();
      if(name==='r'){const h=x.getChild('rPr',ns)?.getChild('highlight',ns),color=h?.getAttribute('val',ns)?.getValue();yellow=color==='yellow';green=color==='green'||color==='darkGreen';}
      if(name==='t'){out.push({text:x.getText(),yellow,green});return;}
      if(['br','cr','tab'].includes(name)){out.push({text:name==='tab'?' ':'\n',yellow,green});return;}
      if(name==='rPr'||name==='pPr'||name==='tcPr')return;
      for(const child of x.getChildren())visit(child,yellow,green);
      if(name==='p')out.push({text:'\n',yellow:false,green:false});
    };
    visit(e,false,false);return out;
  };
  const cell=e=>{const r=runs(e);return {text:r.map(x=>x.text).join('').trim(),runs:r};};
  const tables=body.getChildren('tbl',ns).map(t=>t.getChildren('tr',ns).map(r=>r.getChildren('tc',ns).map(cell)));
  return mtsReportParseRows_(tables,body.getChildren('p',ns).map(x=>cell(x).text).join('\n'));
}
function mtsReportRead_(book,p){
  const map=new Map();
  for(const [name,hr] of MTS_REPORT_DOCX.sources){
    const sh=book.getSheetByName(name);if(!sh||sh.getLastRow()<=hr)continue;
    const h=sh.getRange(hr,1,1,sh.getLastColumn()).getDisplayValues()[0],get=(r,...ks)=>{for(const k of ks){const x=r[h.indexOf(k)];if(x)return x;}return '';};
    for(const [i,r] of sh.getRange(hr+1,1,sh.getLastRow()-hr,h.length).getDisplayValues().entries()){
      const id=get(r,'ID записи'),date=get(r,'Дата записи','Дата фактической записи'),day=mtsWorkHistoryLocalDay_(date);
      if(!/^\d+$/.test(id)||!day||day<p.from||day>p.to)continue;
      const x={id,day,date,teacher:get(r,'Преподаватель','Преподаватель / заметка'),subject:get(r,'Дисциплина','Дисциплина / название'),sid:get(r,'ID сессии'),link:get(r,'МТС: просмотр записи'),duration:get(r,'Длительность записи'),status:get(r,'Статус конвертации'),yd:get(r,'Яндекс: статус'),source:name+'!'+(hr+i+1)};
      const old=map.get(id);if(!old)map.set(id,x);else for(const k of Object.keys(x))if(!old[k]&&x[k])old[k]=x[k];
    }
  }
  return map;
}
function mtsReportPair_(x){return mtsReportNorm_(x.teacher)+'\n'+mtsReportNorm_(x.subject);}
function mtsReportExact_(x,r){
  return mtsReportPair_(x)===mtsReportPair_(r)&&!x.sessionOnly&&
    (x.remoteVerified===true||/^https?:\/\//i.test(x.link));
}
function mtsReportMatch_(p,records,sessions,checkedDays=new Set(),identity=null){
  const out=[],summary=[],exactIds=new Set();let exact=0,remote=0,candidate=0,missing=0,unchecked=0,yellow=0;
  const byDay=new Map();for(const x of records){if(!byDay.has(x.day))byDay.set(x.day,[]);byDay.get(x.day).push(x);}
  for(const r of p.rows){
    let a=0,b=0,c=0,y=0,ar=0,u=0;
    for(const d of r.dates){
      const pair=mtsReportPair_(r),same=(byDay.get(d.date)||[]).filter(x=>!identity||x.identityPairs?.includes(pair)),eq=x=>mtsReportPair_(x)===pair;
      const matches=same.filter(x=>mtsReportExact_(x,r));
      const possible=same.filter(x=>!matches.includes(x)&&(eq(x)||
        (mtsReportNorm_(x.teacher)&&mtsReportNorm_(x.teacher)===mtsReportNorm_(r.teacher))||
        sessions.get(x.sid)?.some(eq)||x.possiblePairs?.includes(mtsReportPair_(r))));
      let selected=matches.length?matches:possible,result;
      if(matches.length){
        a++;exact++;matches.forEach(x=>exactIds.add(x.id));
        if(matches.some(x=>x.remoteVerified&&x.outsideRegistry)){ar++;remote++;}
        result=MTS_REPORT_DOCX.exact;
      }else if(possible.length){b++;candidate++;result=MTS_REPORT_DOCX.candidate;}
      else if(checkedDays.has(d.date)&&(!identity||identity.byPair.get(pair)?.size)){c++;missing++;result=MTS_REPORT_DOCX.missing;selected=[{}];}
      else{u++;unchecked++;result=MTS_REPORT_DOCX.unchecked;selected=[{}];}
      if(d.yellow){y++;yellow++;}
      for(const x of selected){
        const status=result===MTS_REPORT_DOCX.exact&&x.remoteVerified&&x.outsideRegistry?MTS_REPORT_DOCX.remote:result;
        out.push([r.n,r.teacher,r.subject,d.date,status,d.yellow?'Да':'Нет',x.id||'',x.link||'',x.teacher||'',x.subject||'',x.date||'',x.duration||'',x.status||'',x.yd||'',x.source||'',r.note,d.green?'Да':'']);
      }
    }
    summary.push([r.n,r.teacher,r.subject,r.hours,r.dates.length,a,b,c,y,r.note,ar,u]);
  }
  return {out,summary,exact,remote,candidate,missing,unchecked,yellow,ids:exactIds.size};
}
function mtsReportSessions_(book){
  const sh=book.getSheetByName('ППС и расписание'),map=new Map(),names=new Set(),byLink=new Map(),historical=new Map();
  if(!sh||sh.getLastRow()<2)return {map,names,historical};
  const h=sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0].map(mtsReportNorm_),ix=k=>h.indexOf(k);
  if(['преподаватель','дисциплина','ссылка'].some(k=>ix(k)<0)||(ix('партнер')<0&&ix('партнёр')<0))throw Error('Не найдены поля ППС.');
  const add=(target,key,z)=>{
    if(!key)return;
    const a=target.get(key)||[];
    if(!a.some(x=>mtsReportPair_(x)===mtsReportPair_(z)))a.push(z);
    target.set(key,a);
  };
  const n=sh.getLastRow()-1,notes=sh.getRange(2,ix('ссылка')+1,n,1).getNotes();
  for(const [i,r] of sh.getRange(2,1,n,h.length).getDisplayValues().entries()){
    const teacher=r[ix('преподаватель')],subject=r[ix('дисциплина')],link=r[ix('ссылка')],z={teacher,subject};
    if(!teacher||teacher==='-'||!subject)continue;
    const ids=mtsBulkLinkIds_(link),canonical=mtsBulkCanonicalLink_(link);
    let sid=ids?.sessionId||'';
    const note=notes[i]?.[0]||'';
    // Legacy invitation links may lack a session ID. Use a saved binding only
    // when it describes the exact current link, not an old row position.
    if(!sid&&typeof MTS_ROOMS!=='undefined'&&note.startsWith(MTS_ROOMS.statePrefix)){
      try{const state=JSON.parse(note.slice(MTS_ROOMS.statePrefix.length));
        if(canonical&&mtsBulkCanonicalLink_(state.link)===canonical&&/^\d+$/.test(String(state.sessionId||'')))sid=String(state.sessionId);
      }catch(_){}
    }
    // Include all disciplines in the identity map to detect conflicting
    // assignments. Only RTK IT teachers count toward report roster coverage.
    if(mtsReportNorm_(r[ix('партнер')]||r[ix('партнёр')])==='ртк ит')names.add(mtsReportNorm_(teacher));
    add(map,sid,z);add(byLink,canonical,z);
  }
  const history=book.getSheetByName('МТС История ссылок');
  if(history&&history.getLastRow()>1){
    const rows=history.getDataRange().getDisplayValues(),hh=rows[0].map(mtsReportNorm_),at=k=>hh.indexOf(mtsReportNorm_(k));
    if(['Статус','Старая ссылка','Новая ссылка','sessionId'].every(k=>at(k)>=0)){
      for(const row of rows.slice(1)){
        if(mtsReportNorm_(row[at('Статус')])!=='готово')continue;
        const next=byLink.get(mtsBulkCanonicalLink_(row[at('Новая ссылка')])),old=mtsBulkLinkIds_(row[at('Старая ссылка')]);
        if(next?.length!==1)continue;
        // A changed session ID is historical evidence, not proof of the
        // lecturer's identity on the old date: retain as a candidate.
        for(const sid of [old?.sessionId,String(row[at('sessionId')]||'')])
          if(/^\d+$/.test(sid||''))add(historical,sid,next[0]);
      }
    }
  }
  return {map,names,historical};
}
function mtsReportUnresolved_(p,records){
  const byDay=new Map();for(const x of records.values()){if(!byDay.has(x.day))byDay.set(x.day,[]);byDay.get(x.day).push(x);}
  const need=new Map();
  for(const r of p.rows)for(const d of r.dates){
    if((byDay.get(d.date)||[]).some(x=>mtsReportExact_(x,r)))continue;
    if(!need.has(d.date))need.set(d.date,[]);
    need.get(d.date).push(r);
  }
  return need;
}
function mtsReportDateRanges_(days){
  const ranges=[];
  for(const day of [...days].sort()){
    const last=ranges[ranges.length-1];
    if(last&&Date.parse(day)-Date.parse(last.to)===86400000){last.to=day;last.days.push(day);}
    else ranges.push({from:day,to:day,days:[day]});
  }
  return ranges;
}
// Candidate-only identity graph. A routing number in a URL is not assumed
// to be the API eventId; keep them separate. Owner aliases are never keys.
// Alternate spreadsheet links may be stale or misplaced, so they cannot
// by themselves confirm the identity of a lecturer.
function mtsReportIdentityId_(v){const s=String(v??'').trim();return /^\d+$/.test(s)?s:'';}
function mtsReportIdentityLink_(link){
  const u=mtsBulkCanonicalLink_(link);
  if(!/^(?:[a-z0-9-]+\.)*(?:mts-link\.ru|webinar\.ru)\//.test(u))return [];
  const keys=['url:'+u],m=/\/(?:j\/)?[^/]+\/(\d+)(?:\/session\/(\d+)|\/record-new\/(\d+)(?:\/record-file\/\d+)?)?$/.exec(u);
  if(m){keys.push('room:'+m[1]);if(m[2])keys.push('session:'+m[2]);}
  return keys;
}
function mtsReportIdentityApiKeys_(x,viewer){
  const session=x.eventSession||{},id=mtsReportIdentityId_(session.id),event=mtsReportIdentityId_(session.eventId??session.event?.id??x.eventId);
  return [...new Set([...(id?['session:'+id]:[]),...(event?['event:'+event]:[]),
    ...mtsReportIdentityLink_(session.link),...mtsReportIdentityLink_(viewer)])];
}
function mtsReportIdentityIndex_(masterRows,historyRows){
  const graph=new Map(),assignments=[];
  const join=keys=>{
    const a=[...new Set(keys.filter(Boolean))];if(!a.length)return [];
    for(const k of a)if(!graph.has(k))graph.set(k,new Set());
    for(const k of a.slice(1)){graph.get(a[0]).add(k);graph.get(k).add(a[0]);}
    return a;
  };
  const idKey=(kind,v)=>{const s=mtsReportIdentityId_(v);return s?kind+':'+s:'';};
  for(const z of masterRows){
    const pair=mtsReportPair_(z);
    if(!mtsReportNorm_(z.teacher)||!mtsReportNorm_(z.subject))continue;
    const keys=join([...mtsReportIdentityLink_(z.link),idKey('session',z.sessionId),idKey('event',z.eventId)]);
    if(keys.length)assignments.push({pair,keys});
    // An alternative link is a separate hypothesis, not proof the two
    // meetings are identical. In particular do not merge two rooms merely
    // because they were pasted into the same row of the roster.
    for(const link of z.alternates||[]){
      const a=join(mtsReportIdentityLink_(link));if(a.length)assignments.push({pair,keys:a});
    }
  }
  for(const z of historyRows){
    if(mtsReportNorm_(z.status)!=='готово')continue;
    const a=mtsReportIdentityLink_(z.oldLink),b=mtsReportIdentityLink_(z.newLink);
    if(!a.length||!b.length)continue;
    join([...a,...b,idKey('session',z.sessionId),idKey('event',z.eventId)]);
  }
  const byKey=new Map(),byPair=new Map();
  for(const a of assignments){
    const seen=new Set(),pending=[...a.keys];
    while(pending.length){
      const k=pending.pop();if(seen.has(k))continue;seen.add(k);
      for(const next of graph.get(k)||[])if(!seen.has(next))pending.push(next);
    }
    if(!byPair.has(a.pair))byPair.set(a.pair,new Set());
    for(const k of seen){
      byPair.get(a.pair).add(k);
      if(!byKey.has(k))byKey.set(k,new Set());
      byKey.get(k).add(a.pair);
    }
  }
  return {byKey,byPair};
}
function mtsReportIdentityFromBook_(book){
  const sh=book.getSheetByName('ППС и расписание'),masters=[],history=[];
  if(sh&&sh.getLastRow()>1){
    const width=sh.getLastColumn(),n=sh.getLastRow()-1,h=sh.getRange(1,1,1,width).getDisplayValues()[0].map(mtsReportNorm_),ix=k=>h.indexOf(k);
    if(['преподаватель','дисциплина','ссылка'].some(k=>ix(k)<0))throw Error('Не найдены поля ППС для проверки ссылок.');
    const alt=h.map((x,i)=>x==='постоянная ссылка'?i:-1).filter(i=>i>=0);
    const notes=sh.getRange(2,ix('ссылка')+1,n,1).getNotes();
    for(const [i,r] of sh.getRange(2,1,n,width).getDisplayValues().entries()){
      const link=r[ix('ссылка')],z={teacher:r[ix('преподаватель')],subject:r[ix('дисциплина')],link,alternates:alt.map(j=>r[j])};
      const note=notes[i]?.[0]||'';
      if(typeof MTS_ROOMS!=='undefined'&&note.startsWith(MTS_ROOMS.statePrefix)){
        try{const state=JSON.parse(note.slice(MTS_ROOMS.statePrefix.length));
          if(mtsBulkCanonicalLink_(link)&&mtsBulkCanonicalLink_(state.link)===mtsBulkCanonicalLink_(link)){
            z.sessionId=state.sessionId;z.eventId=state.eventId;
          }
        }catch(_){}
      }
      masters.push(z);
    }
  }
  const hs=book.getSheetByName('МТС История ссылок');
  if(hs&&hs.getLastRow()>1){
    const v=hs.getDataRange().getDisplayValues(),h=v[0].map(mtsReportNorm_),ix=k=>h.indexOf(mtsReportNorm_(k));
    for(const r of v.slice(1))history.push({status:r[ix('Статус')],oldLink:r[ix('Старая ссылка')],newLink:r[ix('Новая ссылка')],eventId:r[ix('eventId')],sessionId:r[ix('sessionId')]});
  }
  return mtsReportIdentityIndex_(masters,history);
}
function mtsReportIdentityEvidence_(index,keys){
  const pairs=new Set(),matched=[];
  if(index)for(const k of keys){
    const a=index.byKey.get(k);if(!a?.size)continue;
    matched.push(k);for(const p of a)pairs.add(p);
  }
  return {pairs,matched};
}
function mtsReportApi_(p,records,sessions,historical=new Map(),deadline=Date.now()+MTS_REPORT_DOCX.maxMs,identity=null){
  const need=mtsReportUnresolved_(p,records),checkedDays=new Set();let added=0,pages=0,error='',scanned=0;
  for(const range of mtsReportDateRanges_(need.keys())){
    let offset=0;const seen=new Set();
    while(Date.now()<deadline&&pages<MTS_REPORT_DOCX.maxPages){
      let items;
      try{
        items=mtsRoomsItems_(mtsRoomsApi_('get','records?from='+encodeURIComponent(range.from+' 00:00:00')+'&to='+encodeURIComponent(range.to+' 23:59:59')+'&limit='+MTS_REPORT_DOCX.limit+'&offset='+offset,undefined,{retry429:false}));
        pages++;scanned+=items.length;
        if(items.length>MTS_REPORT_DOCX.limit)throw Error('API превышает размер страницы.');
        if(!items.length){range.days.forEach(d=>checkedDays.add(d));break;}
        for(const item of items){
          const id=String(item?.id||'');
          if(!/^\d+$/.test(id)||seen.has(id))throw Error('API вернул неверный или повторный ID; полнота не подтверждена.');
          seen.add(id);
        }
        for(const x of items){
          const id=String(x.id),sid=String(x.eventSession?.id||''),date=String(x.createAt||x.createdAt||''),day=mtsWorkHistoryLocalDay_(date),wanted=need.get(day);
          if(!day)throw Error('API вернул запись без распознанной даты; полнота не подтверждена.');
          if(!wanted)continue;
          const linked=sessions.get(sid)||[],old=historical.get(sid)||[];
          const title=String(x.eventSession?.name||x.name||''),description=String(x.eventSession?.description||'');
          const link=mtsRecSpecificViewerUrl_(x),ev=mtsReportIdentityEvidence_(identity,identity?mtsReportIdentityApiKeys_(x,link):[]);
          // Strict repeat check: only identities traced to supplied meeting
          // links are eligible. Text is display context, never a search key.
          const possible=wanted.filter(r=>identity?ev.pairs.has(mtsReportPair_(r)):
            [...linked,...old].some(z=>mtsReportPair_(z)===mtsReportPair_(r))||
            (mtsReportNorm_(title)&&mtsReportNorm_(title)===mtsReportNorm_(r.subject))||
            (mtsReportNorm_(description)&&mtsReportNorm_(description)===mtsReportNorm_(r.teacher)));
          if(!possible.length)continue;
          const z=linked.length===1?linked[0]:null;
          const verified=!!z&&possible.some(r=>mtsReportPair_(z)===mtsReportPair_(r))&&(!identity||!([...ev.pairs].some(p=>p!==mtsReportPair_(z))));
          const existing=records.get(id);
          const source={id,sid,day,date,teacher:z?.teacher||description,subject:z?.subject||title,link,
            duration:x.duration?mtsRecDurationText_(x.duration):'',status:'MP4 не проверен',
            remoteVerified:verified,sessionOnly:!verified,outsideRegistry:!existing,
            possiblePairs:possible.map(mtsReportPair_),identityPairs:identity?possible.map(mtsReportPair_):undefined,source:'МТС API · ID сессии '+(sid||'не указан')+(link?'':' · ссылка просмотра не получена')+(ev.matched.length?' · идентификаторы: '+ev.matched.filter(k=>!k.startsWith('url:')).join(', '):'')};
          if(existing){
            // Do not turn contradictory registry evidence into a confirmed match.
            if(existing.day!==day||existing.sid&&existing.sid!==sid)continue;
            if(verified&&(!existing.teacher||mtsReportNorm_(existing.teacher)===mtsReportNorm_(z.teacher))&&
              (!existing.subject||mtsReportNorm_(existing.subject)===mtsReportNorm_(z.subject))){
              Object.assign(existing,{teacher:z.teacher,subject:z.subject,remoteVerified:true,sessionOnly:false,
                link:existing.link||link,possiblePairs:source.possiblePairs,identityPairs:source.identityPairs,source:existing.source+'; '+source.source});
            }else{
              existing.possiblePairs=[...new Set([...(existing.possiblePairs||[]),...source.possiblePairs])];
              if(identity)existing.identityPairs=[...new Set([...(existing.identityPairs||[]),...source.identityPairs])];
              if(!existing.link&&link)existing.link=link;
            }
            continue;
          }
          records.set(id,source);added++;
        }
        // A short page may be a server-side cap. Only an empty page proves
        // exhaustion; advance by the actual response length.
        offset+=items.length;
      }catch(e){error=String(e.message||e).replace(/https?:\/\/\S+/gi,'[URL]').slice(0,150);break;}
    }
    if(error||!range.days.every(d=>checkedDays.has(d)))break;
  }
  return {complete:checkedDays.size===need.size,added,checkedDays,totalDays:need.size,error,pages,scanned};
}
function mtsReportWrite_(book,p,m,fileName,coverage,master){
  const name='РТК ИТ — сверка '+p.from.slice(0,7)+' '+Utilities.formatDate(new Date(),'Europe/Moscow','MMdd-HHmmss')+' '+Utilities.getUuid().slice(0,5);
  const rows=[['Сверка отчёта РТК ИТ',fileName,p.from+' — '+p.to],
    ['Преподавателей',new Set(p.rows.map(r=>mtsReportNorm_(r.teacher))).size,'Строк',p.rows.length,'Акад. часов',p.hours,'Дат',p.dateCount],
    ['Совпало',m.exact,'Кандидаты',m.candidate,'Не найдено',m.missing,'Жёлтых дат',m.yellow,'Уникальных ID',m.ids],
    ['Проверка API',coverage,'Отсутствие записи не означает 0 часов. Совпадение не подтверждает полноту видео или воспроизведение.','Найдено в МТС вне реестра (дат)',m.remote,'Не проверено (дат)',m.unchecked],
    ['№','ФИО по справке','Дисциплина по справке','Дата занятия','Результат сверки','Жёлтым в DOCX','ID записи','Ссылка на запись МТС','ФИО в источнике','Дисциплина в источнике','Дата записи','Длительность видео','Статус MP4','Яндекс','Источник','Примечание','Зелёным в DOCX'],...m.out];
  const sh=book.insertSheet(name),width=17,n=rows.length;
  if(sh.getMaxColumns()<width)sh.insertColumnsAfter(sh.getMaxColumns(),width-sh.getMaxColumns());
  if(sh.getMaxRows()<n)sh.insertRowsAfter(sh.getMaxRows(),n-sh.getMaxRows());
  const safe=v=>typeof v==='string'&&/^[=+\-@]/.test(v)?"'"+v:v;
  sh.getRange(1,1,n,width).setNumberFormat('@').setValues(rows.map(r=>Array.from({length:width},(_,i)=>safe(r[i]??'')))).setWrap(true);
  sh.getRange(5,1,1,width).setFontWeight('bold').setBackground('#e4ebf3');sh.setFrozenRows(5);
  sh.getRange(5,1,n-4,width).createFilter();
  const widths=[65,210,310,110,220,110,125,350,210,260,150,110,130,130,180,200,110];
  widths.forEach((w,i)=>sh.setColumnWidth(i+1,w));
  const colors=m.out.map(r=>[r[5]==='Да'?'#fff176':'#ffffff']);if(colors.length)sh.getRange(6,6,colors.length,1).setBackgrounds(colors);
  const greens=m.out.map(r=>[r[16]==='Да'?'#b7e1a1':'#ffffff']);if(greens.length)sh.getRange(6,17,greens.length,1).setBackgrounds(greens);
  const ss=[['Сводка по дисциплинам'],['№','ФИО','Дисциплина','Ак. ч','Дат','Совпало','Кандидаты','Не найдено','Жёлтых дат','Примечание','Из совпадений: МТС вне реестра','Поиск не завершён / не выполнен'],...m.summary];
  if(sh.getMaxColumns()<29)sh.insertColumnsAfter(sh.getMaxColumns(),29-sh.getMaxColumns());
  sh.getRange(5,18,ss.length,12).setNumberFormat('@').setValues(ss.map(r=>Array.from({length:12},(_,i)=>safe(r[i]??'')))).setWrap(true);
  sh.getRange(6,18,1,12).setFontWeight('bold').setBackground('#e4ebf3');
  const absent=[...new Set(p.rows.filter(r=>!master.names.has(mtsReportNorm_(r.teacher))).map(r=>r.teacher))];
  sh.getRange(3,12).setValue('Нет точного ФИО в ППС: '+absent.length).setNote(absent.join('\n'));
  book.setActiveSheet(sh);return {name,exact:m.exact,candidate:m.candidate,missing:m.missing,unchecked:m.unchecked,remote:m.remote,yellow:m.yellow,coverage};
}
function mtsReportDocxUpload(form){
  const deadline=Date.now()+MTS_REPORT_DOCX.maxMs;
  const p=mtsReportDocxParse_(form?.report),book=SpreadsheetApp.getActiveSpreadsheet();
  return mtsReportMonthRun_(book,p,form.report.getName(),!!form.api,deadline);
}
function mtsReportDocxDialog_(){
  const html=HtmlService.createHtmlOutput('<div style="font:14px Arial;padding:16px"><p>Загрузите справку DOCX. Будет создан или обновлён лист занятий за месяц. Решения и комментарии сохраняются. Назначения, записи и конвертации не изменяются.</p><form id="f"><input type="file" name="report" accept=".docx" required><p><label><input type="checkbox" name="api" checked> Проверить записи и расшифровки непосредственно в МТС</label></p><button id="b">Сверить</button></form><p id="s"></p></div><script>document.getElementById("f").onsubmit=function(e){e.preventDefault();var b=document.getElementById("b"),s=document.getElementById("s");b.disabled=true;s.textContent="Сверка...";google.script.run.withSuccessHandler(function(r){s.textContent="Лист: "+r.name+". Дат: "+r.dates+", с записью: "+r.exact+", с расшифровкой: "+r.transcripts+". "+r.coverage;b.disabled=false;}).withFailureHandler(function(e){s.textContent=e.message;b.disabled=false;}).mtsReportDocxUpload(this);};</script>').setWidth(540).setHeight(270);
  SpreadsheetApp.getUi().showModalDialog(html,'Сверка отчёта DOCX');
}


/** One-time independent API check from an already generated report.
 * Keep the original report and its totals intact; no DOCX, registry writes,
 * conversion, upload, or recurring job. Results sit beside its summary.
 */
const MTS_REPORT_RECHECK=Object.freeze({col:30,headers:[
  'Повторная проверка МТС','ID найденных записей','Ссылки на записи МТС',
  'Реквизиты найденных записей','Полнота проверки даты','Время проверки, МСК']});
function mtsReportRecheckPlan_(v,prior=new Map()){
  // Both the original manually generated November report and the newer
  // DOCX-generated sheets have this title prefix but different header rows.
  if(!/^сверка отчета ртк ит(?:\s|$)/.test(mtsReportNorm_(v[0]?.[0])))
    throw Error('Откройте лист ранее сформированной сверки РТК ИТ.');
  const required=['фио по справке','дисциплина по справке','дата занятия','результат сверки'];
  const candidates=[];
  for(let i=1;i<Math.min(v.length,20);i++){
    const h=v[i].map(mtsReportNorm_),num=h.findIndex(x=>/^№(?:\s+(?:в\s+)?справк[еи])?$/.test(x));
    if(num<0||!required.every(k=>h.filter(x=>x===k).length===1))continue;
    const [teacher,subject,date,status]=required.map(k=>h.indexOf(k)),yellow=h.findIndex(x=>/^желтым в docx$/.test(x));
    candidates.push({headerRow:i+1,num,teacher,subject,date,status,yellow});
  }
  if(candidates.length!==1)throw Error('Не найдена однозначная строка заголовков сверки РТК ИТ (ФИО, дисциплина, дата, результат).');
  const h=candidates[0],rows=[];
  for(let i=h.headerRow;i<v.length;i++){
    const x=v[i],status=mtsReportNorm_(x[h.status]);
    if(mtsReportNorm_(prior.get(i+1))==='найдена в мтс'||mtsReportNorm_(prior.get(i+1))===mtsReportNorm_(MTS_REPORT_DOCX.exact))continue;
    if(!/^не найдено(?:\s|$)/.test(status)&&!/^поиск(?: мтс)? не заверш[её]н(?:\s|$)/.test(status))continue;
    const day=mtsWorkHistoryLocalDay_(x[h.date]);
    if(!/^\d+$/.test(String(x[h.num]))||!String(x[h.teacher]||'').trim()||!String(x[h.subject]||'').trim()||
      !/^\d{4}-\d{2}-\d{2}$/.test(day||'')||!Number.isFinite(Date.parse(day))||
      new Date(Date.parse(day)).toISOString().slice(0,10)!==day)
      throw Error('Проверьте реквизиты строки '+(i+1)+' отчёта.');
    rows.push({n:i+1,teacher:x[h.teacher],subject:x[h.subject],dates:[{date:day,yellow:x[h.yellow]==='Да'}],note:'',hours:0});
  }
  if(rows.length>3000)throw Error('Слишком много строк для разовой проверки.');
  const days=rows.map(r=>r.dates[0].date).sort();
  return {from:days[0],to:days[days.length-1],rows,dateCount:rows.length,headerRow:h.headerRow};
}
function mtsReportRecheckOutputCol_(header,lastCol){
  const cfg=MTS_REPORT_RECHECK,found=[];
  for(let i=cfg.col-1;i<=header.length-cfg.headers.length;i++){
    if(cfg.headers.every((k,j)=>header[i+j]===k))found.push(i+1);
  }
  if(found.length>1)throw Error('Найдено несколько блоков повторной проверки; проверьте заголовки.');
  return found[0]||Math.max(cfg.col,lastCol+1);
}
function mtsReportRecheckResults_(p,m,checkedDays,stamp,identity=null){
  const byRow=new Map();
  for(const x of m.out){if(!byRow.has(x[0]))byRow.set(x[0],[]);byRow.get(x[0]).push(x);}
  return p.rows.map(r=>{
    const a=byRow.get(r.n)||[],unique=values=>[...new Set(values.filter(Boolean))].join('\n');
    const keys=identity?[...(identity.byPair.get(mtsReportPair_(r))||[])]:[];
    const binding=identity?(keys.length?' · известные ID: '+(keys.filter(k=>!k.startsWith('url:')).join(', ')||'только ссылка'):' · исходная ссылка/ID не установлены') :'';
    return {row:r.n,values:[unique(a.map(x=>x[4]===MTS_REPORT_DOCX.remote?'Найдена в МТС':x[4])),unique(a.map(x=>x[6])),unique(a.map(x=>x[7])),
      unique(a.filter(x=>x[6]).map(x=>[x[6],x[8],x[9],x[10],x[14]].filter(Boolean).join(' · '))),
      (checkedDays.has(r.dates[0].date)?'Обход доступных данных завершён':'Обход не завершён')+binding,stamp]};
  });
}
function mtsReportRecheckFromMenu(){
  const book=SpreadsheetApp.getActiveSpreadsheet(),sh=book.getActiveSheet(),ui=SpreadsheetApp.getUi();
  const deadline=Date.now()+MTS_REPORT_DOCX.maxMs;
  if(/^РТК ИТ — занятия \d{2}\.\d{4}$/.test(sh.getName())){
    if(ui.alert('Обновить месячную сверку?','Повторно проверить записи, расшифровки и расписание, используя сохранённые строки отчёта. Решения и комментарии не изменяются.',ui.ButtonSet.YES_NO)!==ui.Button.YES)return {skipped:true};
    const p=mtsReportMonthFromSheet_(sh),result=mtsReportMonthRun_(book,p,p.fileName,true,deadline);
    ui.alert('Сверка обновлена: '+result.dates+' дат; записи '+result.exact+'; расшифровки '+result.transcripts+'; проверка групп MosRasp: '+(result.scheduleJobError||'поставлена в очередь')+'.');return result;
  }
  const n=sh.getLastRow(),read=()=>sh.getRange(1,1,n,16).getDisplayValues();
  if(n<6)throw Error('Откройте лист ранее сформированной сверки РТК ИТ.');
  const original=read(),plan=mtsReportRecheckPlan_(original);
  const cfg=MTS_REPORT_RECHECK,width=cfg.headers.length,hr=plan.headerRow;
  const lastCol=sh.getLastColumn(),header=sh.getRange(hr,1,1,lastCol).getDisplayValues()[0];
  const col=mtsReportRecheckOutputCol_(header,lastCol),last=col+width-1;
  const priorRead=()=>col<=sh.getLastColumn()&&sh.getRange(hr,col).getDisplayValue()===cfg.headers[0]&&n>hr?sh.getRange(hr+1,col,n-hr,1).getDisplayValues():[];
  const prior=priorRead(),p=mtsReportRecheckPlan_(original,new Map(prior.map((x,i)=>[hr+i+1,x[0]])));
  if(!p.rows.length){ui.alert('Нет оставшихся ненайденных строк для проверки.');return {checked:0};}
  const verifyOutput=()=>{
    if(sh.getMaxColumns()<col)return;
    const w=Math.min(width,sh.getMaxColumns()-col+1);
    const range=sh.getRange(1,col,Math.max(hr,sh.getLastRow()),w);
    const v=range.getDisplayValues();
    if(w===width&&cfg.headers.every((x,i)=>v[hr-1][i]===x))return;
    if(v.some(r=>r.some(Boolean))||range.getFormulas().some(r=>r.some(Boolean)))
      throw Error('Столбцы результатов заняты другими данными. Проверка не перезаписывает их.');
  };
  verifyOutput();
  const master=mtsReportSessions_(book),records=new Map(),identity=mtsReportIdentityFromBook_(book);
  // Empty local map deliberately forces a fresh API lookup for every target
  // date; never treat an old register match as proof of this remote check.
  const a=mtsReportApi_(p,records,master.map,master.historical,deadline,identity);
  const m=mtsReportMatch_(p,[...records.values()],master.map,a.checkedDays,identity);
  const results=mtsReportRecheckResults_(p,m,a.checkedDays,Utilities.formatDate(new Date(),'Europe/Moscow','dd.MM.yyyy HH:mm:ss'),identity);
  if(sh.getLastRow()!==n||JSON.stringify(read())!==JSON.stringify(original)||JSON.stringify(priorRead())!==JSON.stringify(prior))
    throw Error('Исходные строки отчёта изменились во время проверки. Запустите снова.');
  verifyOutput();
  if(sh.getMaxColumns()<last)sh.insertColumnsAfter(sh.getMaxColumns(),last-sh.getMaxColumns());
  const safe=v=>typeof v==='string'&&/^[=+\-@]/.test(v)?"'"+v:v;
  sh.getRange(hr,col,1,width).setValues([cfg.headers]).setFontWeight('bold').setBackground('#e4ebf3').setWrap(true);
  // Only target rows are written. Adjacent runs are batched.
  for(let i=0;i<results.length;){
    let j=i+1;while(j<results.length&&results[j].row===results[j-1].row+1)j++;
    sh.getRange(results[i].row,col,j-i,width).setNumberFormat('@')
      .setValues(results.slice(i,j).map(x=>x.values.map(safe))).setWrap(true);
    i=j;
  }
  [240,150,360,360,210,160].forEach((w,i)=>sh.setColumnWidth(col+i,w));
  sh.setActiveRange(sh.getRange(results[0].row,col,1,width));
  ui.alert('Повторная проверка МТС: '+p.rows.length+' строк. Найдено: '+m.exact+
    '; кандидаты: '+m.candidate+'; не найдено: '+m.missing+'; поиск не завершён: '+m.unchecked+
    '. Дат проверено '+a.checkedDays.size+'/'+a.totalDays+'; записей получено из API: '+a.scanned+'. Результаты в столбцах '+sh.getRange(hr,col,1,width).getA1Notation()+'. Исходная сводка не изменена.'+
    (a.error?'\nОшибка API: '+a.error:''));
  return {checked:p.rows.length,exact:m.exact,candidate:m.candidate,missing:m.missing,unchecked:m.unchecked,complete:a.complete};
}
