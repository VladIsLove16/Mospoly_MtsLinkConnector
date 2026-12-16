/** Read-only schedule forecast. Adapted from AutomationTeachingReport
 * mosrasp.py and apps_script/MosRasp.gs. The full public response is ephemeral;
 * only matching dated intervals are retained. No MTS submission or upload.
 */
const MTS_WF=Object.freeze({source:'MosRasp',url:'https://rasp.dmami.ru/semester.json',
  bells:[['09:00','10:30'],['10:40','12:10'],['12:20','13:50'],['14:30','16:00'],['16:10','17:40'],['17:50','19:20'],['19:30','21:00']]});
function mtsWfName_(s){return (mtsWorkloadNorm_(s).match(/[а-яa-z-]+/g)||[]);}
function mtsWfSameName_(a,b){
  a=mtsWfName_(a);b=mtsWfName_(b);
  if(a.length!==3||b.length!==3||a[0]!==b[0])return false;
  return a.slice(1).every((x,i)=>x===b[i+1]||Math.min(x.length,b[i+1].length)===1&&x[0]===b[i+1][0]);
}
function mtsWfDay_(v){
  const s=String(v||'').trim(),m=/^(\d{2})\.(\d{2})\.(\d{4})(?:\s|$)/.exec(s);
  const d=m?m[3]+'-'+m[2]+'-'+m[1]:s.slice(0,10);
  if(!/^\d{4}-\d{2}-\d{2}$/.test(d))return '';
  const n=Date.parse(d+'T00:00:00Z');
  return Number.isFinite(n)&&new Date(n).toISOString().slice(0,10)===d?d:'';
}
function mtsWfAddDay_(day,n){return new Date(Date.parse(day+'T00:00:00Z')+n*86400000).toISOString().slice(0,10);}
function mtsWfBounds_(now){
  const today=Utilities.formatDate(new Date(now),'Europe/Moscow','yyyy-MM-dd');
  const end=today.slice(5,7)==='12'?(Number(today.slice(0,4))+1)+'-01-31':mtsWfAddDay_(today,42);
  return {today,from:today,to:end,weekEnd:mtsWfAddDay_(today,6)};
}
function mtsWfDates_(event,weekday,lo,hi){
  const from=mtsWfDay_(event.df),to=mtsWfDay_(event.dt),direct=mtsWfDay_(weekday);
  if(direct&&String(weekday).length===10)return direct>=lo&&direct<=hi?[direct]:[];
  if(!from||!to||from>to||!/^[1-7]$/.test(String(weekday)))throw Error('Неизвестный интервал/день расписания');
  if(![null,undefined,'',0,'0',false].includes(event.week)||event.weeks&&String(event.weeks)!=='')throw Error('Непроверенное правило чередования недель');
  const a=from>lo?from:lo,b=to<hi?to:hi;
  if(a>b)return [];
  const dts=event.dts;
  if(dts!=null&&dts!==''&&!(Array.isArray(dts)&&!dts.length)){
    const list=Array.isArray(dts)?dts:String(dts).split(/[,;\s]+/).filter(Boolean);
    const explicit=list.map(mtsWfDay_);
    if(explicit.length&&explicit.every(Boolean)){
      if(explicit.some(d=>d<from||d>to||new Date(d+'T00:00:00Z').getUTCDay()!==Number(weekday)%7))throw Error('Даты противоречат сетке');
      return [...new Set(explicit)].filter(d=>d>=a&&d<=b);
    }
    const label=/^(\d{1,2})\s+([а-яё]+)\.?\s*[-–—]\s*(\d{1,2})\s+([а-яё]+)\.?$/i.exec(String(dts).trim());
    const months=['янв','фев','мар','апр','ма','июн','июл','авг','сен','окт','ноя','дек'];
    if(!label||Number(label[1])!==Number(from.slice(8))||Number(label[3])!==Number(to.slice(8))||
      !label[2].toLowerCase().startsWith(months[Number(from.slice(5,7))-1])||
      !label[4].toLowerCase().startsWith(months[Number(to.slice(5,7))-1]))throw Error('Непроверенный формат dts');
  }
  const dates=[];
  for(let d=a;d<=b;d=mtsWfAddDay_(d,1))if(new Date(d+'T00:00:00Z').getUTCDay()===Number(weekday)%7)dates.push(d);
  return dates;
}
// Remove only known activity prefixes, not arbitrary title fragments.
function mtsWfSubject_(v){
  return mtsWorkloadNorm_(String(v||'').replace(/^\s*\[(?:лекция|лек\.?|практика|практ\.?|лабораторная работа|лаб\.?\s*работа|лаб\.?|семинар|зач[её]т|экзамен)\]\s*/i,''));
}
function mtsWfObservations_(rows,notes,s){
  const at=mtsWorkloadAt_(MTS_WORKLOAD.headers),out=[],seen=new Set();
  for(let i=0;i<rows.length;i++){
    const r=rows[i],get=k=>r[at(k)],cat=get('Категория'),src=get('Источник данных'),id=mtsWorkloadId_(get('ID записи'));
    if(!id||seen.has(id)||get('Отметка импорта')!==s.generation)continue;
    const own=src==='МТС Записи'&&['Партнёрские занятия','Проектная деятельность РТК ИТ'].includes(cat);
    // Every actual external recording is relevant, not just requested MP4s.
    const external=src===MTS_WORK_HISTORY.source&&cat==='Сторонние аккаунты';
    if(!own&&!external)continue;
    const note=mtsWorkHistoryNote_(notes[i]?.[0],s.generation);
    const day=mtsWfDay_(get('Дата фактической записи'))||note.recordDay;
    if(!day||day<s.history.from||day>s.history.to)continue;
    const subject=mtsWfSubject_(get('Дисциплина'));if(!subject)continue;
    const raw=String(get('Преподаватель')||'').trim();
    // Never use an account's name or email as the lecturer's identity.
    const teacher=mtsWfName_(raw).length===3&&!raw.includes('@')?raw:'';
    seen.add(id);out.push({id,day,subject,rawSubject:String(get('Дисциплина')),teacher,rawTeacher:raw,category:cat,partner:get('Партнёр / проект'),own});
  }
  return out;
}
function mtsWfCandidates_(sh,s,payload){
  const h=MTS_WORKLOAD.headers,at=mtsWorkloadAt_(h),first=MTS_WORKLOAD.headerRow+1,n=sh.getLastRow()-first+1;
  if(n<=0)return {candidates:new Map(),diag:{observations:0,identified:0,unidentified:0}};
  const rows=sh.getRange(first,1,n,h.length).getDisplayValues(),notes=sh.getRange(first,at('Источник прогноза')+1,n,1).getNotes();
  return mtsWfResolveCandidates_(mtsWfObservations_(rows,notes,s),payload,s.history);
}
function mtsWfResolveCandidates_(observations,payload,bounds){
  const byDay=new Map(),wanted=new Map(),unresolved=new Set(),out=new Map(),
    diag={observations:observations.length,identified:0,inferred:0,unidentified:0,ambiguous:0,invalidHistoricalSlots:0};
  for(const x of observations)if(!x.teacher){if(!wanted.has(x.subject))wanted.set(x.subject,new Set());wanted.get(x.subject).add(x.day);}
  // Match a missing lecturer only where the historical schedule identifies
  // a unique teacher for the entire discipline/day across all groups.
  // Unknown grid rules make the relevant day ineligible for inference.
  for(const entry of Object.values(payload?.contents||{})){
    const g=entry?.group,grid=entry?.grid;if(!g||!grid)continue;
    const gf=mtsWfDay_(g.dateFrom),gt=mtsWfDay_(g.dateTo);
    if(!gf||!gt||gf>gt)continue;
    const lo=gf>bounds.from?gf:bounds.from,hi=gt<bounds.to?gt:bounds.to;if(lo>hi)continue;
    for(const [weekday,periods] of Object.entries(grid))for(const events of Object.values(periods||{})){
      if(!Array.isArray(events))continue;
      for(const e of events){
        const subject=mtsWfSubject_(e?.sbj||e?.subject),days=wanted.get(subject);if(!days)continue;
        let dates;try{dates=mtsWfDates_(e,weekday,lo,hi);}catch(_){
          diag.invalidHistoricalSlots++;for(const d of days)if(d>=lo&&d<=hi)unresolved.add(subject+'\n'+d);continue;
        }
        for(const day of dates){if(!days.has(day))continue;const key=subject+'\n'+day;
          if(!byDay.has(key))byDay.set(key,[]);
          const names=String(e.teacher||'').split(',').map(x=>x.trim()).filter(Boolean);
          if(!names.length||names.some(n=>mtsWfName_(n).length!==3)){unresolved.add(key);continue;}
          for(const name of names){const pool=byDay.get(key);
            // Do not collapse two full names sharing initials.
            if(!pool.some(n=>mtsWfName_(n).join(' ')===mtsWfName_(name).join(' ')))pool.push(name);
          }
        }
      }
    }
  }
  const resolved=[];
  for(const x of observations){
    let teacher=x.teacher,inferred=false;
    if(!teacher){
      const k=x.subject+'\n'+x.day,pool=byDay.get(k)||[];
      const full=pool.filter(n=>mtsWfName_(n).slice(1).every(p=>p.length>1));
      const canonical=full.length===1&&pool.every(n=>mtsWfSameName_(n,full[0]))?full:pool;
      if(!unresolved.has(k)&&canonical.length===1){teacher=canonical[0];inferred=true;diag.inferred++;}
      else {diag.unidentified++;if(pool.length>1||unresolved.has(k))diag.ambiguous++;continue;}
    }else diag.identified++;
    resolved.push({...x,teacher,inferred});
  }
  // Prefer a complete name where initials unambiguously identify it.
  // Never merge two different full names merely through shared initials.
  resolved.sort((a,b)=>Number(mtsWfName_(b.teacher).slice(1).every(p=>p.length>1))-Number(mtsWfName_(a.teacher).slice(1).every(p=>p.length>1)));
  for(const x of resolved){
    const teacher=x.teacher,inferred=x.inferred;
    const matching=[...out.values()].filter(c=>c.subjectKey===x.subject&&mtsWfSameName_(c.teacher,teacher));
    if(matching.length>1){diag.ambiguous++;diag.unidentified++;continue;}
    const old=matching[0],key=old?.key||x.subject+'\n'+mtsWfName_(teacher).join(' ');
    if(old){if(old.category!==x.category||old.own!==x.own)old.conflict=true;old.days.add(x.day);old.recordIds.add(x.id);old.inferredOnly=old.inferredOnly&&inferred;}
    else out.set(key,{key,subjectKey:x.subject,subject:x.rawSubject,teacher,category:x.category,partner:x.partner,own:x.own,
      days:new Set([x.day]),recordIds:new Set([x.id]),inferredOnly:inferred,conflict:false});
  }
  return {candidates:out,diag};
}
function mtsWfExpand_(payload,candidates,bounds){
  const contents=payload?.contents;
  if(!contents||typeof contents!=='object'||!Object.keys(contents).length)throw Error('MosRasp: пустой или неизвестный формат contents');
  const bySubject=new Map(),seen=new Set(),slots=new Map(),diag={groups:0,matched:0,rejected:0,ambiguous:0,unmatched:0};
  for(const c of candidates.values()){if(c.conflict)continue;const k=c.subjectKey||mtsWfSubject_(c.subject);if(!bySubject.has(k))bySubject.set(k,[]);bySubject.get(k).push(c);}
  const started=Date.now();
  for(const entry of Object.values(contents)){
    if(Date.now()-started>60000)throw Error('MosRasp: превышен бюджет разбора; частичный прогноз не опубликован');
    const g=entry?.group,grid=entry?.grid;if(!g||!grid||typeof grid!=='object'){diag.rejected++;continue;}
    const gfrom=mtsWfDay_(g.dateFrom),gto=mtsWfDay_(g.dateTo);
    if(!gfrom||!gto||gfrom>gto){diag.rejected++;continue;}
    const lo=gfrom>bounds.from?gfrom:bounds.from,hi=gto<bounds.to?gto:bounds.to;if(lo>hi)continue;
    diag.groups++;
    for(const [weekday,periods] of Object.entries(grid))for(const [pair,events] of Object.entries(periods||{})){
      if(!Array.isArray(events))continue;
      for(const event of events){
        const subject=mtsWfSubject_(event?.sbj||event?.subject),pool=bySubject.get(subject)||[];
        if(!pool.length)continue;
        const names=String(event.teacher||'').split(',');
        const matches=pool.filter(c=>names.some(n=>mtsWfSameName_(c.teacher,n)));
        if(matches.length>1){diag.ambiguous++;continue;}if(!matches.length)continue;
        const c=matches[0],p=Number(pair);
        if(!Number.isInteger(p)||p<1||p>7||g.evening&&String(g.evening)!=='0'&&p>=6){diag.rejected++;continue;}
        let dates;try{dates=mtsWfDates_(event,weekday,lo,hi);}catch(_){diag.rejected++;continue;}
        if(!dates.length)continue;
        seen.add(c.key);
        for(const day of dates){
          const key=c.key+'\n'+day+'\n'+p;
          if(slots.has(key))continue; // same teacher/discipline/slot across groups
          slots.set(key,{c,day,p});diag.matched++;
        }
      }
    }
  }
  diag.unmatched=[...candidates.values()].filter(c=>!seen.has(c.key)).length;
  // Consecutive pairs of the same discipline/teacher are one expected block;
  // sum actual teaching minutes, excluding the break.
  const groups=new Map();
  for(const x of slots.values()){const k=x.c.key+'\n'+x.day;if(!groups.has(k))groups.set(k,[]);groups.get(k).push(x);}
  const result=[];
  for(const xs of groups.values()){
    xs.sort((a,b)=>a.p-b.p);let block=null;
    for(const x of xs){
      if(!block||x.p!==block.last+1){block={c:x.c,day:x.day,start:MTS_WF.bells[x.p-1][0],last:x.p,seconds:5400};result.push(block);}
      else{block.last=x.p;block.seconds+=5400;}
    }
  }
  result.sort((a,b)=>(a.day+a.start+a.c.key).localeCompare(b.day+b.start+b.c.key));
  return {rows:result,diag};
}
function mtsWfKey_(x){
  return 'mos:'+Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,x.c.key+'\n'+x.day+'\n'+x.start)).replace(/=+$/,'');
}
function mtsWfRow_(old,x,s,key){
  const h=MTS_WORKLOAD.headers,at=mtsWorkloadAt_(h),r=old?old.slice():Array(h.length).fill('');
  const set=(k,v)=>r[at(k)]=mtsWorkloadText_(v);
  if(old&&old[at('Источник данных')]!==MTS_WF.source)throw Error('Ключ прогноза принадлежит другому источнику.');
  for(const [k,v] of Object.entries({'Категория':x.c.category,'Партнёр / проект':x.c.partner,'Дисциплина':x.c.subject,
    'Преподаватель':x.c.teacher,'Плановая дата занятия':x.day,'Плановое время начала':x.start,
    'Плановая длительность':mtsRecDurationText_(x.seconds),'Состояние записи':'Прогнозируется',
    'Источник прогноза':x.c.inferredOnly?'MosRasp: преподаватель предположен по единственному совпадению дисциплины и даты прошлой записи; условный прогноз':'MosRasp + фактические записи за 14 дней; условный прогноз',
    'Требуется наша конвертация':x.c.own?'Да':'Нет','Источник данных':MTS_WF.source,
    'Ключ реестра':key,'Отметка импорта':s.generation,'Сверка источника':x.c.inferredOnly?'Преподаватель предположен по прошлому расписанию; не подтверждён МТС':'Совпадение дисциплины и ФИО/инициалов'}))set(k,v);
  if(x.c.own&&!r[at('Инициатор поручения')])set('Инициатор поручения','Григорий Николаевич');
  return r;
}
function mtsWfFetch_(){
  const response=UrlFetchApp.fetch(MTS_WF.url,{muteHttpExceptions:true,headers:{Accept:'application/json',Referer:'https://rasp.dmami.ru/'}});
  const code=response.getResponseCode();
  if(code!==200){const e=Error('MosRasp HTTP '+code);e.httpCode=code;throw e;}
  return JSON.parse(response.getContentText().replace(/^\uFEFF/,''));
}
// The exam source is independent of the semester endpoint. A failed
// probe is explicit uncertainty, never interpreted as an empty January.
function mtsWfSessionProbe_(){
  try{
    const response=UrlFetchApp.fetch('https://rasp.dmami.ru/session.json',{muteHttpExceptions:true,headers:{Accept:'application/json',Referer:'https://rasp.dmami.ru/session'}});
    if(response.getResponseCode()!==200)return {status:'Сессия: HTTP '+response.getResponseCode(),payload:null};
    const payload=JSON.parse(response.getContentText().replace(/^\uFEFF/,''));
    if(!payload?.contents||typeof payload.contents!=='object'||!Object.keys(payload.contents).length)
      return {status:'Сессия: нет подтверждённых данных',payload:null};
    return {status:'Сессия: JSON получен; проверяются даты и совпадения',payload};
  }catch(_){return {status:'Сессия: источник недоступен или формат не подтверждён',payload:null};}
}
// Check the complete partner roster, including staff whose first MTS
// recording has not appeared. Only an explicit PD discipline is sufficient;
// do not treat all classes taught by the same person or available slots as PD.
function mtsWfPdRosterName_(v){
  return String(v||'').replace(/^\s*замена(?:\s+на)?\s*:\s*/i,'').trim();
}
function mtsWfPdNameMatch_(roster,teacher){
  const a=mtsWfName_(roster),b=mtsWfName_(teacher);
  if(a.length===3)return mtsWfSameName_(roster,teacher);
  // Two-part names are not expanded from initials.
  return a.length===2&&b.length>=2&&b.length<=3&&a[0]===b[0]&&a[1].length>1&&a[1]===b[1];
}
function mtsWfPdSchedule_(payload,source,bounds){
  if(!source)return {status:'ПД: план партнёра недоступен',days:[]};
  const roster=source.names.map((name,i)=>({name:mtsWfPdRosterName_(name),
    hours:Number(String(source.plans[i]??'').trim().replace(',','.'))*.75,i}))
    .filter(x=>x.name&&x.hours>0&&Number.isFinite(x.hours));
  const matched=new Set(),slots=new Map(),conflicts=new Set();let rejected=0,ambiguous=0;
  // A two-part roster name is usable only if the schedule never associates
  // it with two distinct patronymics. No inference from account emails.
  const identities=new Map();
  for(const entry of Object.values(payload?.contents||{})){
    for(const periods of Object.values(entry?.grid||{}))for(const events of Object.values(periods||{})){
      if(!Array.isArray(events))continue;
      for(const event of events)for(const name of String(event?.teacher||'').split(',')){
        const n=mtsWfName_(name);if(n.length!==3||n[1].length<2||n[2].length<2)continue;
        const k=n.slice(0,2).join(' ');if(!identities.has(k))identities.set(k,new Set());identities.get(k).add(n[2]);
      }
    }
  }
  for(const entry of Object.values(payload?.contents||{})){
    const g=entry?.group,grid=entry?.grid;if(!g||!grid)continue;
    const gf=mtsWfDay_(g.dateFrom),gt=mtsWfDay_(g.dateTo);if(!gf||!gt||gf>gt)continue;
    const lo=gf>bounds.from?gf:bounds.from,hi=gt<bounds.to?gt:bounds.to;if(lo>hi)continue;
    for(const [weekday,periods] of Object.entries(grid))for(const [pair,events] of Object.entries(periods||{})){
      if(!Array.isArray(events))continue;
      for(const event of events){
        const subject=mtsWfSubject_(event?.sbj||event?.subject);
        if(!/^проектная деятельность(?:$|[\s.,:;(\-—–])/i.test(subject))continue;
        const names=String(event.teacher||'').split(',');
        const people=roster.filter(x=>names.some(n=>mtsWfPdNameMatch_(x.name,n)));
        if(people.length!==1){if(people.length>1)ambiguous++;continue;}
        const person=people[0],parts=mtsWfName_(person.name);
        if(parts.length===2&&(identities.get(parts.join(' '))?.size||0)>1){ambiguous++;continue;}
        const p=Number(pair);
        if(!Number.isInteger(p)||p<1||p>7||g.evening&&String(g.evening)!=='0'&&p>=6){rejected++;continue;}
        let dates;try{dates=mtsWfDates_(event,weekday,lo,hi);}catch(_){rejected++;continue;}
        for(const day of dates){
          const key=person.i+'\n'+day+'\n'+p,old=slots.get(key);
          if(old&&old.subject!==subject){conflicts.add(key);continue;}
          if(!old)slots.set(key,{person,day,subject});
        }
      }
    }
  }
  const byDay=new Map();let total=0;
  for(const [key,x] of slots){if(conflicts.has(key))continue;matched.add(x.person.i);total+=1.5;byDay.set(x.day,(byDay.get(x.day)||0)+1.5);}
  const days=[...byDay].sort((a,b)=>a[0].localeCompare(b[0])),unmatchedPlanHours=roster.filter(x=>!matched.has(x.i)).reduce((a,x)=>a+x.hours,0);
  return {status:days.length?'ПД: совпавшие занятия MosRasp, полнота не подтверждена':'ПД: однозначных совпадений MosRasp нет',
    from:bounds.from,to:bounds.to,roster:roster.length,matched:matched.size,matchedHours:total,
    unmatchedPlanHours,rejected,ambiguous:ambiguous+conflicts.size,days};
}
function mtsWfRun_(sh,s,book){
  const bounds=mtsWfBounds_(Date.now());bounds.from=mtsWfAddDay_(bounds.today,1);bounds.weekEnd=mtsWfAddDay_(bounds.today,7);
  const h=MTS_WORKLOAD.headers,at=mtsWorkloadAt_(h),first=MTS_WORKLOAD.headerRow+1,width=h.length;
  // Fetch once, discard semester payload after filtering, write only a bounded set.
  const semester=mtsWfFetch_(),session=mtsWfSessionProbe_(),contents={...semester.contents};
  if(session.payload)for(const [k,v] of Object.entries(session.payload.contents))contents['exam:'+k]=v;
  let pdSchedule;
  try{pdSchedule=mtsWfPdSchedule_({contents},book?mtsWfPdRead_(book):null,bounds);}
  catch(e){pdSchedule={status:'ПД: сверка с MosRasp не завершена',error:String(e.message||e).slice(0,180),days:[]};}
  const resolved=mtsWfCandidates_(sh,s,{contents}),candidates=resolved.candidates;
  if(!candidates.size)return {status:'Нет однозначно сопоставимых дисциплин и преподавателей. '+session.status,from:bounds.from,to:bounds.to,diag:{observations:resolved.diag,candidates:0},own:null,external:null,pdSchedule};
  const expanded=mtsWfExpand_({contents},candidates,bounds);
  Object.assign(expanded.diag,{observations:resolved.diag,candidates:candidates.size});
  const january=expanded.rows.filter(x=>x.day.slice(5,7)==='01').length;
  const sessionStatus=session.status+'; январских совпадений: '+january;
  if(!expanded.rows.length)return {status:'MosRasp: совпадения не найдены. '+sessionStatus,from:bounds.from,to:bounds.to,diag:expanded.diag,own:null,external:null,pdSchedule};
  if(expanded.rows.length>5000)throw Error('MosRasp: более 5000 подходящих блоков; сократите горизонт.');
  const index=mtsWorkloadIndex_(sh),n=sh.getLastRow()-first+1,rows=n>0?sh.getRange(first,1,n,width).getDisplayValues():[];
  const actual=new Map(),oldPlans=new Map(),planned=new Map();
  const dayKey=(r,day)=>mtsWfSubject_(r[at('Дисциплина')])+'\n'+mtsWfName_(r[at('Преподаватель')]).join(' ')+'\n'+day;
  for(let i=0;i<rows.length;i++){
    const r=rows[i],src=r[at('Источник данных')],day=mtsWfDay_(r[at('Дата фактической записи')]),plan=mtsWfDay_(r[at('Плановая дата занятия')]);
    if(r[at('ID записи')]&&day&&['Партнёрские занятия','Проектная деятельность РТК ИТ','Сторонние аккаунты'].includes(r[at('Категория')])){const k=dayKey(r,day);if(!actual.has(k))actual.set(k,[]);actual.get(k).push(i);}
    if(src===MTS_WF.source&&plan){const k=dayKey(r,plan);if(!oldPlans.has(k))oldPlans.set(k,[]);oldPlans.get(k).push(i);}
  }
  for(const x of expanded.rows){const k=x.c.key+'\n'+x.day;planned.set(k,(planned.get(k)||0)+1);}
  const updates=new Map(),append=[],freshKeys=new Set();let own=0,external=0,matched=0,ambiguous=0;const monthly={};
  // Retain expired forecasts. Reconcile only a unique same-day, subject,
  // full name and scope match; no guesses if there are several recordings.
  for(const [k,ii] of oldPlans){
    if(ii.some(i=>mtsWfDay_(rows[i][at('Плановая дата занятия')])>=bounds.today))continue;
    const aa=actual.get(k)||[];
    if(ii.length!==1||aa.length!==1)continue;
    const p=rows[ii[0]],a=rows[aa[0]];
    if(p[at('Категория')]!==a[at('Категория')]||p[at('Требуется наша конвертация')]!==a[at('Требуется наша конвертация')])continue;
    const next=a.slice();for(const name of ['Плановая дата занятия','Плановое время начала','Плановая длительность','Источник прогноза'])if(!next[at(name)])next[at(name)]=p[at(name)];
    updates.set(aa[0]+first,next);
    const retired=p.slice();retired[at('Состояние записи')]='Сопоставлена с фактической записью';
    retired[at('Сверка источника')]='Факт ID '+a[at('ID записи')]+'. Не учитывается повторно.';
    updates.set(ii[0]+first,retired);matched++;
  }
  for(const x of expanded.rows){
    const key=mtsWfKey_(x),k=x.c.key+'\n'+x.day;freshKeys.add(key);
    const aa=actual.get(k)||[],dest=index.byKey.get(key);
    if(aa.length){
      if(aa.length===1&&planned.get(k)===1&&rows[aa[0]][at('Категория')]===x.c.category){
        const r=(updates.get(aa[0]+first)||rows[aa[0]]).slice();
        for(const [name,v] of [['Плановая дата занятия',x.day],['Плановое время начала',x.start],['Плановая длительность',mtsRecDurationText_(x.seconds)],['Источник прогноза','MosRasp; совпадение ФИО, дисциплины и даты']])if(!r[at(name)])r[at(name)]=v;
        updates.set(aa[0]+first,r);
        if(dest){const retired=(updates.get(dest)||rows[dest-first]).slice();retired[at('Состояние записи')]='Сопоставлена с фактической записью';retired[at('Сверка источника')]='Факт ID '+r[at('ID записи')]+'. Не учитывается повторно.';updates.set(dest,retired);}
      }else {ambiguous++;if(dest){const unresolved=rows[dest-first].slice();unresolved[at('Состояние записи')]='Требует сверки с фактом';updates.set(dest,unresolved);}}
      continue; // don't count a known actual day twice
    }
    const r=mtsWfRow_(dest?rows[dest-first]:null,x,s,key);
    if(dest)updates.set(dest,r);else append.push(r);
    const month=x.day.slice(0,7),m=monthly[month]||(monthly[month]={partner:0,external:0,pd:0,blocks:0,inferred:0});
    m[x.c.category==='Проектная деятельность РТК ИТ'?'pd':x.c.own?'partner':'external']+=x.seconds/3600;m.blocks++;if(x.c.inferredOnly)m.inferred++;
    if(x.day<=bounds.weekEnd&&x.c.category!=='Проектная деятельность РТК ИТ'){if(x.c.own)own+=x.seconds;else external+=x.seconds;}
  }
  for(let i=0;i<rows.length;i++){
    const r=rows[i],key=r[at('Ключ реестра')];
    if(r[at('Источник данных')]!==MTS_WF.source||freshKeys.has(key)||updates.has(i+first)||r[at('Состояние записи')]==='Сопоставлена с фактической записью')continue;
    const next=r.slice(),day=mtsWfDay_(r[at('Плановая дата занятия')]);
    next[at('Состояние записи')]=day&&day<bounds.today?'Запись не обнаружена':'Не подтверждена новым расписанием';
    updates.set(i+first,next);
  }
  const safe=r=>r.map(v=>typeof v==='string'&&v.startsWith('=')?"'"+v:v);
  const ordered=[...updates].sort((a,b)=>a[0]-b[0]);
  for(let i=0;i<ordered.length;){
    let j=i+1;while(j<ordered.length&&j-i<100&&ordered[j][0]===ordered[j-1][0]+1)j++;
    sh.getRange(ordered[i][0],1,j-i,width).setValues(ordered.slice(i,j).map(x=>safe(x[1])));i=j;
  }
  if(append.length){
    const start=sh.getLastRow()+1,end=start+append.length-1;
    if(end>sh.getMaxRows())sh.insertRowsAfter(sh.getMaxRows(),end-sh.getMaxRows());
    for(let i=0;i<append.length;i+=100){const part=append.slice(i,i+100),range=sh.getRange(start+i,1,part.length,width);range.setNumberFormat('@');range.setValues(part.map(safe));}
  }
  SpreadsheetApp.flush();
  const diag=expanded.diag,partial=!!(diag.rejected||diag.ambiguous||diag.unmatched||resolved.diag.unidentified||ambiguous||s.history?.coverage?.status!=='Сверено с локальными ID');
  // Known matched schedules are lower-coverage scenarios, not a complete
  // organization forecast. Do not silently fill editable weekly totals.
  return {status:(partial?'MosRasp: частичный прогноз':'MosRasp: прогноз по наблюдавшимся занятиям')+'. '+sessionStatus,from:bounds.from,to:bounds.to,
    weekEnd:bounds.weekEnd,own:Math.round(own/360)/10,external:Math.round(external/360)/10,blocks:expanded.rows.length,
    added:append.length,matched,ambiguous,diag,monthly,pdSchedule};
}

function mtsWfSummary_(sh,f){
  const values=[f.status||'MosRasp: нет данных',f.from&&f.weekEnd?f.from+' — '+f.weekEnd:'',
    f.own==null?'':f.own,f.external==null?'':f.external,f.blocks==null?'':f.blocks];
  const r=sh.getRange(8,10,1,5);
  r.setValues([values.map(v=>typeof v==='number'?v:mtsWorkloadText_(v))]);
  r.setWrap(true);
  r.setNotes([[
    (f.error||'Частичный прогноз по наблюдавшимся занятиям, не гарантия записи. Не включает ПД и нераспознанное расписание. Не подставляется автоматически вместо полной недельной нагрузки.').slice(0,500),
    'Ближайшие семь календарных дней, начиная с текущего дня.',
    'Наши часы видео по совпавшим занятиям MosRasp, без ПД.',
    'Часы сторонних занятий по совпавшим фактическим записям; не вся организация.',
    'Число блоков за полный горизонт до '+(f.to||'—')+'. Диагностика: '+JSON.stringify(f.diag||{})
  ]]);
}
function mtsWfPdRead_(book){
  const registry=book.getSheetByName('МТС Партнёры');if(!registry||registry.getLastRow()<2)return null;
  const data=registry.getRange(1,1,registry.getLastRow(),registry.getLastColumn()).getDisplayValues(),h=data[0].map(mtsWorkloadNorm_);
  const at=k=>h.indexOf(k),p=data.slice(1).filter(r=>mtsWorkloadNorm_(r[at('партнер')])==='ртк ит пд');
  if(p.length!==1)return null;
  const u=String(p[0][at('таблица')]||''),m=/^https:\/\/docs\.google\.com\/spreadsheets\/d\/([\w-]+)/.exec(u),
    tab=p[0][at('лист')];if(!m||!tab)return null;
  const src=SpreadsheetApp.openById(m[1]).getSheetByName(tab);if(!src||src.getLastRow()<2)return null;
  const header=src.getRange(1,1,1,src.getLastColumn()).getDisplayValues()[0].map(mtsWorkloadNorm_);
  const teacher=header.indexOf('фио'),plan=header.findIndex(k=>/^плановое количество ак\.?\s*часов/.test(k)),
    mon=header.indexOf('понедельник'),wed=header.indexOf('среда'),weeks=header.indexOf('кол-во недель');
  if(teacher<0||plan<0||mon<0||wed<0)return null;
  const n=src.getLastRow()-1,read=i=>src.getRange(2,i+1,n,1).getDisplayValues().map(x=>x[0]);
  const names=read(teacher),plans=read(plan),monday=read(mon),wednesday=read(wed);
  return {names,plans,monday,wednesday,weeks:weeks>=0?read(weeks):[],label:header[plan]};
}
// Forecast is based on the partner's individual plan, independent of how
// many days MTS has recorded or MosRasp happens to match. Slots are capacity
// and weights, not evidence that every slot will be used.
function mtsWfPdSlotMinutes_(value){
  const intervals=[];
  for(const line of String(value||'').split(/\n+/).filter(x=>x.trim())){
    const m=/^\s*(\d{1,2})[:.](\d{2})\s*[-–—]\s*(\d{1,2})[:.](\d{2})\s*$/.exec(line);
    if(!m||Number(m[1])>23||Number(m[3])>23||Number(m[2])>59||Number(m[4])>59)return null;
    const a=Number(m[1])*60+Number(m[2]),b=Number(m[3])*60+Number(m[4]);
    if(b<=a)return null;intervals.push([a,b]);
  }
  intervals.sort((a,b)=>a[0]-b[0]);let minutes=0,end=-1;
  for(const [a,b] of intervals){minutes+=Math.max(0,b-Math.max(a,end));end=Math.max(end,b);}
  return minutes;
}
function mtsWfPdPlanStart_(label,today){
  const m=/выход\s+с\s+(\d{1,2})\.(\d{1,2})(?:\.(\d{4}))?(?!\d)/i.exec(String(label||''));
  if(!m||!mtsWfDay_(today))return '';
  const date=y=>mtsWfDay_(y+'-'+m[2].padStart(2,'0')+'-'+m[1].padStart(2,'0'));
  if(m[3])return date(Number(m[3]));
  const year=Number(today.slice(0,4)),at=Date.parse(today+'T00:00:00Z');
  const possible=[year-1,year,year+1].map(date).filter(Boolean).sort((a,b)=>Math.abs(Date.parse(a)-at)-Math.abs(Date.parse(b)-at));
  return possible[0]&&Math.abs(Date.parse(possible[0])-at)<=90*86400000?possible[0]:'';
}
function mtsWfPdScenario_(source,start,defaultWeeks,from,to){
  const out={from,to,start,defaultWeeks,days:[],hours:null,knownHours:0,plannedHours:0,people:0,unknown:0,assumedWeeks:0,explicitWeeks:0};
  if(!mtsWfDay_(start)||!mtsWfDay_(from)||!mtsWfDay_(to)||from>to||
     !Number.isInteger(defaultWeeks)||defaultWeeks<1||defaultWeeks>52)
    return {...out,status:'ПД: не подтверждены начало или длительность плана'};
  const days=new Map();
  for(let i=0;i<source.names.length;i++){
    if(!String(source.names[i]||'').trim())continue;
    const raw=String(source.plans[i]??'').trim().replace(',','.'),h=Number(raw);
    if(!raw||!Number.isFinite(h)||h<0){out.unknown++;continue;}
    if(h===0)continue;
    out.people++;out.plannedHours+=h*.75;
    const explicit=String(source.weeks?.[i]??'').trim(),n=explicit?Number(explicit):defaultWeeks;
    if(!Number.isInteger(n)||n<1||n>52){out.unknown++;continue;}
    const mon=mtsWfPdSlotMinutes_(source.monday[i]),wed=mtsWfPdSlotMinutes_(source.wednesday[i]);
    if(mon===null||wed===null||mon+wed<=0){out.unknown++;continue;}
    const end=mtsWfAddDay_(start,7*n-1),eligible=[];
    let capacity=0;
    for(let day=start;day<=end;day=mtsWfAddDay_(day,1)){
      const weekday=new Date(day+'T00:00:00Z').getUTCDay(),weight=weekday===1?mon:weekday===3?wed:0;
      if(weight>0){eligible.push([day,weight]);capacity+=weight;}
    }
    if(capacity<h*45){out.unknown++;continue;}
    if(explicit)out.explicitWeeks++;else out.assumedWeeks++;
    for(const [day,weight] of eligible)if(day>=from&&day<=to)
      days.set(day,(days.get(day)||0)+h*.75*weight/capacity);
  }
  out.days=[...days].sort((a,b)=>a[0].localeCompare(b[0]));
  out.knownHours=out.days.reduce((n,x)=>n+x[1],0);
  out.hours=out.unknown?null:out.knownHours;
  out.status=out.unknown?'ПД: частичный плановый сценарий, есть строки без подтверждённых параметров':
    'ПД: сценарий по плану партнёра и доступным слотам, не подтверждённое расписание';
  return out;
}
function mtsWfPdPlan_(book){
  const p=mtsWfPdRead_(book);
  if(!p)return null;
  const result=mtsWfPdTotals_(p.names,p.plans,p.monday,p.wednesday,p.label);
  const today=Utilities.formatDate(new Date(),'Europe/Moscow','yyyy-MM-dd'),registry=book.getSheetByName(MTS_WORKLOAD.sheet);
  const settings=registry&&registry.getRange(1,15,1,2).getDisplayValues()[0];
  const weeks=settings?.[0]==='ПД: период плана, недель'?Number(settings[1]):4;
  const start=mtsWfPdPlanStart_(p.label,today);
  result.scenario=mtsWfPdScenario_(p,start,weeks,mtsWfAddDay_(today,1),mtsWfAddDay_(today,14));
  return result;
}
function mtsWfPdTotals_(names,plans,monday,wednesday,label){
  let hours=0,unknown=0,people=0,slotSeconds=0,invalid=0;
  for(let i=0;i<names.length;i++){
    if(!String(names[i]||'').trim())continue;people++;
    const p=String(plans[i]??'').trim().replace(',','.'),v=Number(p);
    if(p!==''&&Number.isFinite(v)&&v>=0)hours+=v;else unknown++;
    for(const text of [monday[i],wednesday[i]]){
      const seen=new Set();
      for(const line of String(text||'').split(/\n+/).filter(x=>x.trim())){
        const m=/^\s*(\d{1,2})[:.](\d{2})\s*[-–—]\s*(\d{1,2})[:.](\d{2})\s*$/.exec(line);
        if(!m){invalid++;continue;}
        const a=Number(m[1])*60+Number(m[2]),b=Number(m[3])*60+Number(m[4]),k=a+':'+b;
        if(a<0||b<=a||Number(m[1])>23||Number(m[3])>23||Number(m[2])>59||Number(m[4])>59){invalid++;continue;}
        if(!seen.has(k)){slotSeconds+=(b-a)*60;seen.add(k);}
      }
    }
  }
  return {people,academic:hours,videoHours:hours*.75,slotsPerWeek:slotSeconds/3600,unknown,invalid,label};
}
function mtsWfPdSummary_(sh,p){
  const r=sh.getRange(1,10,1,5);
  if(!p){r.setValues([['ПД: план не подтверждён','','','','']]);return;}
  r.setValues([['ПД: план из таблицы партнёра',p.people,p.academic,p.videoHours,p.slotsPerWeek]]);
  r.setNotes([['Плановые часы не распределены по датам. Средняя нагрузка рассчитывается отдельно по допущению о числе недель.','Преподавателей в источнике.',
    'Академических часов: '+p.label+'. Без плана: '+p.unknown,'Астрономические часы всего плана; не остаток и не фактическое видео.',
    'Максимальный объём доступных слотов за неделю, не ожидаемая нагрузка. Нераспознанных интервалов: '+p.invalid]]);
  r.setWrap(true);
}

function mtsWfPdAverageFormulas_(separator){
  const sep=separator===';'?';':',';
  const pd='=IFERROR(IF(AND(ISNUMBER(M1),ISNUMBER(P1),P1>0,M1>=0),M1/P1,""),"")';
  const own='=IFERROR(IF(AND(ISNUMBER(L8),ISNUMBER(R1),L8>=0,R1>=0),L8+R1,""),"")';
  return [pd,own].map(x=>sep===';'?x.replace(/,/g,';'):x);
}
function mtsWfPdWeeklySummary_(book,sh,p){
  // Keep the editable assumption outside the existing inputs B4/D4.
  // Never publish a partial subtotal as the total organization load.
  const range=sh.getRange(1,15,1,4),old=range.getValues()[0];
  const label='ПД: период плана, недель',result='ПД: средние ч/нед';
  if(old[0]!==''&&old[0]!==label||old[2]!==''&&old[2]!==result||
    old[0]===''&&old[1]!==''||old[2]===''&&old[3]!=='')return {skipped:'Заняты ячейки O1:R1'};
  const weeks=old[0]===label?old[1]:4;
  const sep=typeof book.getSpreadsheetLocale==='function'&&/^ru/i.test(book.getSpreadsheetLocale())?';':',';
  const [pd,own]=mtsWfPdAverageFormulas_(sep);
  range.setValues([[label,weeks,result,p&&p.unknown===0?pd:'']]);
  range.setNotes([[
    'Допущение: четыре недели с 07.12, подтверждено только для одной строки источника. Измените период при уточнении плана.',
    'Редактируемое допущение, не фактическое расписание. Среднее за весь период плана.',
    'Плановые астрономические часы / число недель. Не остаток и не гарантированный объём записи.',
    p&&p.unknown?'Часть планов не заполнена: среднее не подтверждено.':'Равномерное распределение плана; не определяет даты отдельных занятий.'
  ]]);
  range.setWrap(true);
  sh.getRange(1,16).setBackground('#fff2cc');
  sh.getRange(1,18).setNumberFormat('0.0');
  const summary=sh.getRange(8,15,1,2),existing=summary.getValues()[0],title='Партнёры + ПД, ч/нед (сценарий)';
  if(existing[0]!==''&&existing[0]!==title||existing[0]===''&&existing[1]!=='')return {skipped:'Заняты ячейки O8:P8'};
  summary.setValues([[title,own]]);
  summary.setNotes([[
    'Частичный сценарий: совпавшие занятия MosRasp на ближайшие семь дней + средний план ПД за весь период. Не полный прогноз.',
    'Не включает нераспознанные партнёрские занятия, комиссии, архив и стороннюю нагрузку. Не подставляется в B4 автоматически.'
  ]]);
  summary.setWrap(true);
  sh.getRange(8,16).setNumberFormat('0.0');
  return {weeks};
}
