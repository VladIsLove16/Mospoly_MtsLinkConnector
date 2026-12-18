/** Independent group-by-group schedule lookup. No meeting/recording writes.
 * Progress is stored separately per monthly report and resumed by one trigger.
 * Only positive evidence is written; incomplete group coverage never means No.
 */
const MTS_REPORT_SCHEDULE_JOB=Object.freeze({prefix:'MTS_REPORT_SCHEDULE_JOB_V1:',lease:'MTS_REPORT_SCHEDULE_LEASE_V1',handler:'mtsReportScheduleTick'});
function mtsReportMonthFromSheet_(sh){
  const prior=mtsReportMonthPrior_(sh),title=sh.getRange(1,1,1,3).getDisplayValues()[0],
    range=/^(\d{4}-\d{2}-\d{2})\s+[—–-]\s+(\d{4}-\d{2}-\d{2})$/.exec(title[2]||'');
  if(!range||mtsWfDay_(range[1])!==range[1]||mtsWfDay_(range[2])!==range[2]||range[1]>range[2])throw Error('Не подтверждён период месячной сверки.');
  const p={from:range[1],to:range[2],rows:[],dateCount:0,fileName:title[1],hours:Number(String(sh.getRange(2,10).getDisplayValue()).replace(',','.'))||0};
  if(mtsReportMonthName_(p)!==sh.getName())throw Error('Название листа и период расходятся.');
  for(const r of prior.values())if(r[3]==='Да'){
    const date=mtsWorkHistoryLocalDay_(r[2]);
    if(date<p.from||date>p.to)throw Error('Дата отчёта вне периода.');
    p.rows.push({teacher:r[0],subject:r[1],dates:[{date,yellow:r[4]==='Да',green:r[19]==='Да'}],note:r[10]||'',hours:0});p.dateCount++;
  }
  if(!p.rows.length)throw Error('Нет сохранённых дат исходного отчёта.');
  return p;
}
function mtsReportScheduleGroupIds_(values){
  const groups=new Set();
  for(const cell of values)for(const m of String(cell||'').matchAll(/(?:^|[^\p{L}\d])([1-9]\d{2}-\d{3,5}[А-Яа-яA-Za-z]?)(?![\p{L}\d])/gu))groups.add(m[1]);
  return [...groups].sort();
}
function mtsReportScheduleGroups_(book){
  const props=PropertiesService.getScriptProperties(),name=props.getProperty('MTS_MASTER_SHEET'),sh=book.getSheetByName(name);
  if(!sh||sh.getLastRow()<2)throw Error('Нет основного листа для проверки групп.');
  const v=sh.getDataRange().getDisplayValues(),h=v[0].map(mtsReportNorm_),ix=h.map((x,i)=>/^(учебная группа|группа(?: \d+)?)$/.test(x)?i:-1).filter(i=>i>=0);
  const partner=h.indexOf('партнер');
  if(partner<0||!ix.length)throw Error('Нет столбцов партнёра или групп.');
  const scoped=v.slice(1).filter(r=>mtsReportNorm_(r[partner])==='ртк ит');
  const groups=new Set(mtsReportScheduleGroupIds_(scoped.flatMap(r=>ix.map(i=>r[i]))));
  // Optional verified source catalog. The master list is not assumed exhaustive.
  const source=props.getProperty('MTS_REPORT_SCHEDULE_GROUPS_BOOK_ID');
  if(source){
    const g=SpreadsheetApp.openById(source).getSheetByName('Группы');
    if(!g||g.getLastRow()<2)throw Error('Не найден настроенный справочник групп.');
    const data=g.getDataRange().getDisplayValues(),at=data[0].map(mtsReportNorm_).indexOf('группа');
    if(at<0)throw Error('В справочнике отсутствует «Группа».');
    for(const row of data.slice(1)){
      const id=String(row[at]||'').trim();if(!id)continue;
      if(!/^[\p{L}\d._-]{1,40}$/u.test(id))throw Error('Некорректная группа справочника.');
      groups.add(id);
    }
  }
  if(!groups.size)throw Error('Ни одной точной группы не найдено.');
  return [...groups].sort();
}
function mtsReportScheduleJobs_(){
  const p=PropertiesService.getScriptProperties();
  return Object.entries(p.getProperties()).filter(([k])=>k.startsWith(MTS_REPORT_SCHEDULE_JOB.prefix)).map(([key,v])=>({key,...JSON.parse(v)}));
}
function mtsReportScheduleSave_(job){
  const {key,...data}=job;PropertiesService.getScriptProperties().setProperty(key,JSON.stringify(data));
}
function mtsReportScheduleTrigger_(enable){
  const cfg=MTS_REPORT_SCHEDULE_JOB,all=ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()===cfg.handler);
  if(!enable){all.forEach(t=>ScriptApp.deleteTrigger(t));return;}
  if(all.length)return;
  ScriptApp.newTrigger(cfg.handler).timeBased().everyMinutes(5).create();
}
function mtsReportScheduleEnqueue_(book,sh){
  const p=mtsReportMonthFromSheet_(sh),groups=mtsReportScheduleGroups_(book),key=MTS_REPORT_SCHEDULE_JOB.prefix+sh.getSheetId();
  const lock=LockService.getDocumentLock();if(!lock||!lock.tryLock(1000))throw Error('Очередь проверки расписания занята.');
  try{
    const old=mtsReportScheduleJobs_().find(j=>j.key===key);
    if(old&&old.status==='pending'){mtsReportScheduleTrigger_(true);return {groups:old.groups.length,next:old.next};}
    const job={key,id:Utilities.getUuid(),bookId:book.getId(),sheetId:sh.getSheetId(),name:sh.getName(),from:p.from,to:p.to,
      groups,next:0,checked:0,partial:0,failed:0,matched:0,status:'pending',startedAt:new Date().toISOString()};
    mtsReportScheduleSave_(job);mtsReportScheduleTrigger_(true);
    return {groups:groups.length,next:0};
  }finally{lock.releaseLock();}
}
function mtsReportScheduleFetch_(group,response,p,pairs){
  if(response.getResponseCode()!==200)throw Error('HTTP '+response.getResponseCode());
  const data=JSON.parse(response.getContentText().replace(/^\uFEFF/,'').trim());
  if(!data?.group||!data.grid||String(data.group.title||'').trim()!==group)throw Error('Ответ не соответствует группе.');
  const from=mtsWfDay_(data.group.dateFrom),to=mtsWfDay_(data.group.dateTo);
  if(!from||!to||from>p.to||to<p.from)throw Error('Ответ не покрывает период.');
  const candidates=new Map([...pairs].map(([key,z])=>[key,{key,teacher:z.teacher,subject:z.subject,subjectKey:mtsWfSubject_(z.subject)}]));
  const x=mtsWfExpand_({contents:{[group]:data}},candidates,p);
  return {rows:x.rows,partial:from>p.from||to<p.to||x.diag.rejected>0||x.diag.ambiguous>0};
}
function mtsReportSchedulePatch_(prior,pairs,matches){
  const additions=[],updates=[];
  for(const [key,groups] of matches){
    const cut=key.lastIndexOf('\n'),pair=pairs.get(key.slice(0,cut)),day=key.slice(cut+1);
    if(!pair)continue;
    const note='MosRasp: '+[...groups].sort().join(', ');
    if(prior.has(key))updates.push({key,note});
    else additions.push({key,note,row:[pair.teacher,pair.subject,day,'Нет','','Да','','','','','','','','','','','Занятие найдено в расписании; запись и расшифровка ещё не проверены','','','']});
  }
  return {updates,additions};
}
function mtsReportScheduleApply_(book,sh,job,matches,pairs){
  const lock=LockService.getScriptLock();if(!lock.tryLock(1000))return false;
  try{
    const prior=mtsReportMonthPrior_(sh),p=mtsReportMonthFromSheet_(sh);
    if(p.from!==job.from||p.to!==job.to||sh.getSheetId()!==job.sheetId)throw Error('Отчёт изменился; требуется новый запуск.');
    const patch=mtsReportSchedulePatch_(prior,pairs,matches),keys=[...prior.keys()],hr=MTS_REPORT_MONTH.headerRow;
    const index=new Map(keys.map((k,i)=>[k,i]));
    if(keys.length){
      const range=sh.getRange(hr+1,6,keys.length,1),v=range.getDisplayValues(),notes=range.getNotes();
      for(const x of patch.updates){const i=index.get(x.key);v[i][0]='Да';notes[i][0]=(x.note+'; проверка '+job.startedAt).slice(0,500);}
      for(let i=0;i<v.length;i++)if(v[i][0]==='Не найдено / не проверено')v[i][0]='';
      range.setValues(v).setNotes(notes);
    }
    const add=patch.additions,first=hr+keys.length+1;
    if(add.length){
      const last=first+add.length-1;if(sh.getMaxRows()<last)sh.insertRowsAfter(sh.getMaxRows(),last-sh.getMaxRows());
      const safe=v=>typeof v==='string'&&/^[=+\-@]/.test(v)?"'"+v:v;
      sh.getRange(first,1,add.length,20).setNumberFormat('@').setValues(add.map(x=>x.row.map(safe))).setWrap(true);
      sh.getRange(first,6,add.length,1).setNotes(add.map(x=>[x.note+'; проверка '+job.startedAt]));
      sh.getRange(first,16,add.length,1).setNumberFormat('General').setFormulas(add.map((_,i)=>[mtsReportMonthAgreementFormula_(first+i,book.getSpreadsheetLocale())]));
      const rule=SpreadsheetApp.newDataValidation().requireValueInList(['Да','Нет'],true).setAllowInvalid(false).build();
      sh.getRange(first,12,add.length,2).setDataValidation(rule);
      const filter=sh.getFilter();if(filter)filter.remove();
      sh.getRange(hr,1,keys.length+add.length+1,20).createFilter();
      sh.getRange(2,8).setValue(keys.length+add.length);
      sh.getRange(3,10).setValue([...prior.values()].filter(r=>r[3]==='Нет').length+add.length);
    }
    sh.showColumns(6);
    sh.getRange(hr,6).setNote('MosRasp: проверено '+job.checked+' групп из '+job.groups.length+'; частично '+job.partial+'; ошибки '+job.failed+'; обработано '+job.next+'/'+job.groups.length+'. Да — найдено в источнике; пусто — отсутствие не подтверждено. Ранее найденные даты сохранены.');
    return true;
  }finally{lock.releaseLock();}
}
function mtsReportScheduleTick(){
  const cfg=MTS_REPORT_SCHEDULE_JOB,p=PropertiesService.getScriptProperties(),lock=LockService.getDocumentLock();
  if(!lock||!lock.tryLock(1000))return;
  let job,lease;
  try{
    const old=JSON.parse(p.getProperty(cfg.lease)||'null');
    if(old&&old.until>Date.now())return;
    job=mtsReportScheduleJobs_().filter(j=>j.status==='pending').sort((a,b)=>a.startedAt.localeCompare(b.startedAt))[0];
    if(!job){mtsReportScheduleTrigger_(false);return;}
    lease={id:Utilities.getUuid(),until:Date.now()+6*60000};p.setProperty(cfg.lease,JSON.stringify(lease));
  }finally{lock.releaseLock();}
  try{
    const book=SpreadsheetApp.openById(job.bookId),sh=book.getSheets().find(s=>s.getSheetId()===job.sheetId);
    if(!sh||sh.getName()!==job.name)throw Error('Лист отчёта отсутствует или переименован.');
    const p0=mtsReportMonthFromSheet_(sh),prior=mtsReportMonthPrior_(sh);
    if(p0.from!==job.from||p0.to!==job.to)throw Error('Период отчёта изменился.');
    const pairs=mtsReportMonthRoster_(p0,[...prior.values()].map(r=>({teacher:r[0],subject:r[1]})));
    const end=Math.min(job.groups.length,job.next+8),groups=job.groups.slice(job.next,end),matches=new Map(),progress={...job};
    let responses=[];
    try{responses=UrlFetchApp.fetchAll(groups.map(g=>({url:'https://rasp.dmami.ru/site/group?group='+encodeURIComponent(g)+'&session=0',muteHttpExceptions:true,headers:{Accept:'application/json',Referer:'https://rasp.dmami.ru/'}})));}
    catch(e){
      job.attempts=(job.attempts||0)+1;
      if(job.attempts<3){mtsReportScheduleSave_(job);return;}
      throw Error('MosRasp: запрос группы не завершён: '+String(e.message||e).slice(0,180));
    }
    for(let i=0;i<groups.length;i++){
      const group=groups[i];
      try{
        const result=mtsReportScheduleFetch_(group,responses[i],p0,pairs);
        progress.checked++;if(result.partial)progress.partial++;
        for(const x of result.rows){
          const k=mtsReportMonthKey_(x.c,x.day);
          if(!matches.has(k))matches.set(k,new Set());matches.get(k).add(group);
        }
      }catch(e){progress.failed++;Logger.log('MosRasp '+group+': '+String(e.message||e).slice(0,180));}
    }
    progress.next=end;progress.matched+=matches.size;
    if(!mtsReportScheduleApply_(book,sh,progress,matches,pairs))return;
    progress.status=end>=job.groups.length?'done':'pending';
    progress.updatedAt=new Date().toISOString();delete progress.error;delete progress.attempts;
    mtsReportScheduleSave_(progress);
    if(typeof mtsAuditWrite_==='function')mtsAuditWrite_(new Date(),job.id,'MosRasp',progress.status==='done'?'проверка завершена':'продолжение',
      job.name+'; групп проверено '+progress.checked+'/'+job.groups.length+'; ошибок '+progress.failed+'; частично '+progress.partial+'; найдено совпадений порции '+matches.size,
      'Проверка расписания','','','MosRasp');
    return progress;
  }catch(e){
    job.error=String(e.message||e).slice(0,250);job.status='error';mtsReportScheduleSave_(job);
    Logger.log('MosRasp: '+job.error);
    if(typeof mtsAuditWrite_==='function')mtsAuditWrite_(new Date(),job.id,'MosRasp','ошибка',job.name+'; '+job.error,'Проверка расписания','','','MosRasp');
  }finally{
    const l=LockService.getDocumentLock();if(l&&l.tryLock(1000))try{
      const latest=JSON.parse(p.getProperty(cfg.lease)||'null');if(latest?.id===lease?.id)p.deleteProperty(cfg.lease);
      mtsReportScheduleTrigger_(mtsReportScheduleJobs_().some(j=>j.status==='pending'));
    }finally{l.releaseLock();}
  }
}
