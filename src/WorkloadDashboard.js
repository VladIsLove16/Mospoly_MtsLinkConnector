/** Refresh the existing workload dashboard inputs, leaving user assumptions,
 * formulas, chart and original registers untouched. No MTS mutations.
 * A missing dashboard is deliberately not created by a background trigger.
 */
const MTS_WD=Object.freeze({sheet:'МТС Нагрузка',marker:'МТС — Нагрузка и календарный прогноз',first:41,days:180,
  categories:['Партнёрские занятия','Проектная деятельность РТК ИТ','Архив ДПО 2025','Комиссионные записи'],
  labels:['Партнёрские занятия','Проектная деятельность','Архив ДПО 2025','Комиссии']});
// Request-to-MP4 latency includes queue time. Never use as pure service rate.
function mtsWdLatency_(rows,notes,generation){
  const at=mtsWorkloadAt_(MTS_WORKLOAD.headers),ids=new Set(),ratios=[],times=[];let video=0,elapsed=0;
  for(let i=0;i<rows.length;i++){
    const r=rows[i],sec=mtsWorkloadSeconds_(r[at('Длительность записи, с')],r[at('Длительность записи')]);
    if(!(sec>0))continue;
    const n=mtsWorkHistoryNote_(notes[i]?.[0],generation);
    for(const [id,j] of Object.entries(n.jobs)){
      if(ids.has(id)||j.state!=='completed'||!j.end)continue;
      const t=(Date.parse(j.end)-Date.parse(j.started))/1000;if(!(t>0))continue;
      ids.add(id);video+=sec;elapsed+=t;ratios.push(t/sec);times.push(t/3600);
    }
  }
  ratios.sort((a,b)=>a-b);times.sort((a,b)=>a-b);
  const q=(a,p)=>a.length?a[Math.floor((a.length-1)*p)]:'';
  return {n:ids.size,video:video/3600,elapsed:elapsed/3600,median:q(ratios,.5),p25:q(ratios,.25),p75:q(ratios,.75),p90:q(ratios,.9),medianHours:q(times,.5),weighted:video>0?elapsed/video:''};
}
// Distinct jobs, grouped independently by submission and completion date.
// Counts are jobs, not distinct recordings; retries consume capacity too.
function mtsWdDailyConversion_(rows,notes,generation,today){
  const at=mtsWorkloadAt_(MTS_WORKLOAD.headers),days=new Map(),seen=new Set();let unknown=0;
  for(let i=14;i>=0;i--)days.set(mtsWfAddDay_(today,-i),Array(8).fill(0));
  for(let i=0;i<rows.length;i++){
    const r=rows[i],hours=(mtsWorkloadSeconds_(r[at('Длительность записи, с')],r[at('Длительность записи')])||0)/3600;
    const note=mtsWorkHistoryNote_(notes[i]?.[0],generation);
    for(const [id,j] of Object.entries(note.jobs)){
      if(seen.has(id))continue;seen.add(id);
      const outside=j.accountScope===MTS_HISTORY_ACCOUNT.external,
        requested=['completed','processing','waiting'].includes(j.state)&&days.has(j.day),
        ended=j.state==='completed'&&j.end?mtsWorkHistoryDay_(j.end):'',
        completed=days.has(ended);
      if(!requested&&!completed)continue;
      if(!hours)unknown++;
      if(requested){const a=days.get(j.day);a[4]++;a[5]+=hours;if(outside){a[0]++;a[1]+=hours;}else{a[2]++;a[3]+=hours;}}
      if(completed){const a=days.get(ended);a[6]++;a[7]+=hours;}
    }
  }
  const data=[...days],sum=Array(8).fill(0);
  for(const [,a] of data.slice(0,14))for(let i=0;i<8;i++)sum[i]+=a[i];
  return {data,sum,unknown};
}
function mtsWdDailyConversionWrite_(sh,rows,notes,s,today){
  const marker='История конвертаций по дням — часы видео',area=sh.getRange(3,19,20,9),old=area.getDisplayValues();
  if(old[0][0]!==marker&&!old.every(r=>r.every(v=>!v)))return {skipped:'Заняты S3:AA22'};
  if(!s.history?.done||s.history.from>mtsWfAddDay_(today,-14)||s.history.to<today)return {skipped:'Недостаточный период истории'};
  const d=mtsWdDailyConversion_(rows,notes,s.generation,today);
  const values=[[marker,'','','','','','','',''],
    ['Дата','Сторонние: запросы, шт.','Сторонние: запросы, ч','Прочие: запросы, шт.','Прочие: запросы, ч','Все: запросы, шт.','Все: запросы, ч','Все: готово, шт.','Все: готово, ч'],
    ...d.data.map(([day,a])=>[day,...a]),['Среднее / 14 дней',...d.sum.map(v=>v/14)],['Итого / 14 дней',...d.sum],
    ['Выборка доступной истории; сегодня исключено из среднего. Без длительности: '+d.unknown+' заданий.','','','','','','','','']];
  // The live block has merged title/footer; write only their top-left cells.
  sh.getRange(3,19).setValue(values[0][0]);
  sh.getRange(4,19,17,9).setValues(values.slice(1,18));
  sh.getRange(21,19,1,9).setValues([values[18]]);
  sh.getRange(22,19).setValue(values[19][0]);
  sh.getRange(3,19,2,9).setFontWeight('bold').setBackground('#e4ebf3').setWrap(true);
  sh.getRange(20,19,2,9).setFontWeight('bold').setBackground('#e4ebf3');
  sh.getRange(5,20,17,8).setNumberFormat('0.0');
  return {updated:true,unknown:d.unknown};
}
// Submission workload by direction, independent of recording creation date.
// Archive and commission requests are finite work, not the recurring inflow.
function mtsWdDirections_(rows,notes,generation,today){
  const at=mtsWorkloadAt_(MTS_WORKLOAD.headers),from=mtsWfAddDay_(today,-14),seen=new Set(),h=Array(7).fill(0);
  let done=0,unknown=0;
  for(let i=0;i<rows.length;i++){
    const r=rows[i],get=k=>r[at(k)],hours=(mtsWorkloadSeconds_(get('Длительность записи, с'),get('Длительность записи'))||0)/3600;
    for(const [id,j] of Object.entries(mtsWorkHistoryNote_(notes[i]?.[0],generation).jobs)){
      if(seen.has(id))continue;seen.add(id);
      const ended=j.state==='completed'&&j.end?mtsWorkHistoryDay_(j.end):'';
      if(ended>=from&&ended<today)done+=hours;
      if(j.day<from||j.day>=today||!['completed','processing','waiting'].includes(j.state))continue;
      if(!hours)unknown++;
      let k=6;const cat=get('Категория'),own=get('Требуется наша конвертация')==='Да';
      if(j.accountScope===MTS_HISTORY_ACCOUNT.external)k=5;
      else if(own&&cat==='Партнёрские занятия')k=mtsWorkloadNorm_(get('Партнёр / проект'))==='ртк ит'?0:2;
      else if(own&&cat==='Проектная деятельность РТК ИТ')k=1;
      else if(own&&cat==='Архив ДПО 2025')k=3;
      else if(own&&cat==='Комиссионные записи')k=4;
      h[k]+=hours;
    }
  }
  return {hours:h,done,unknown};
}
function mtsWdOverviewRefresh_(book,sh,rows,notes,s,today,data){
  if(!s.recordScan?.done||!s.history?.done||s.history.from>data.from||s.history.to<today)return;
  const marker=sh.getRange(3,29).getDisplayValue();
  if(!marker.startsWith('Входящая нагрузка и мощность — снимок '))return;
  const d=mtsWdDirections_(rows,notes,s.generation,today),g=data.groups,actual=g.reduce((n,x)=>n+x[4],0);
  const stamp=Utilities.formatDate(new Date(),'Europe/Moscow','dd.MM.yyyy HH:mm');
  sh.getRange(3,29).setValue('Входящая нагрузка и мощность — снимок '+stamp);
  sh.getRange(5,30,7,1).setValues(d.hours.map(v=>[v]));
  sh.getRange(7,29).setValue('Другие партнёры');
  sh.getRange(11,29).setValue('Связанные / прочие вне реестров');
  sh.getRange(14,30).setValue(d.done);
  sh.getRange(17,30,3,1).setValues([[actual],[g[3][6]],[g[3][7]]]);
  if(s.pd&&s.pd.unknown===0&&Number.isFinite(s.pd.videoHours))sh.getRange(21,30).setValue(s.pd.videoHours);
  const o=book.getSheetByName('МТС Нагрузка — обзор');
  if(!o||o.getRange(1,1).getDisplayValue()!=='МТС Линк: состояние нагрузки')return;
  // Update values only; formulas, navigation, layout and chart remain intact.
  for(const [r,v] of [[5,g[2][4]],[6,g[3][4]],[8,g[0][4]],[9,g[1][4]]])o.getRange(r,9).setValue(v);
  o.getRange(2,1).setValue('Снимок '+stamp+' МСК • история '+data.from+' — '+mtsWfAddDay_(today,-1)+' • полнота не подтверждена; сценарный прогноз');
  const p=s.forecast?.pdSchedule;
  o.getRange(33,6).setValue((p?p.status+'. Совпали преподаватели с положительным планом: '+(p.matched??0)+' из '+(p.roster??'—')+'; будущие часы по совпадениям: '+(p.matchedHours??'—')+'. ':'ПД: сверка MosRasp не завершена. ')+
    'Полный план не равен остатку. '+
    (s.pd?.scenario?.hours!=null?'Отдельно: плановый сценарий ПД '+s.pd.scenario.from+' — '+s.pd.scenario.to+': '+Math.round(s.pd.scenario.hours*10)/10+' ч видео, '+s.pd.scenario.days.length+' учебных дней. ':'')+
    'Даты и объём непокрытых занятий требуют сверки; не суммировать плановый сценарий с MosRasp.');
}
function mtsWdPdCalendar_(book,s){
  const p=s.forecast?.pdSchedule,scenario=s.pd?.scenario;
  if(!p&&!scenario)return {skipped:'ПД: расписание и план не получены'};
  const name='МТС ПД — расписание',marker='ПД РТК ИТ — сверка плана с MosRasp';
  let sh=book.getSheetByName(name);
  if(!sh)sh=book.insertSheet(name);
  if(sh.getLastRow()&&sh.getRange(1,1).getDisplayValue()!==marker)return {skipped:'Чужое содержимое листа ПД'};
  const rows=[[marker,'',''],[p?.status||'MosRasp не проверен','',''],
    ['Преподавателей с положительным планом',p?.roster??'',''],
    ['Преподавателей с совпадениями',p?.matched??'',''],
    ['Часы будущих занятий по совпадениям',p?.matchedHours??'',''],
    ['Полный план преподавателей без совпадений, ч',p?.unmatchedPlanHours??'',''],
    ['Период',p?.from||'',p?.to||''],
    ['Данные неполные; отсутствие совпадений не означает отсутствие занятий.','',''],
    ['Дата','Часы совпавших занятий','Источник']];
  for(const [day,hours] of p?.days||[])rows.push([day,hours,'MosRasp: совпадение ПД и ФИО']);
  if(scenario){
    rows.push(['','',''],['ПД — плановый сценарий на ближайшие 14 полных дней','',''],
      [scenario.status,'',''],['Период',scenario.from,scenario.to],
      ['Начало плана (год по текущему периоду)',scenario.start,''],
      ['Недель по умолчанию',scenario.defaultWeeks,'Для строк без указанного периода'],
      ['Индивидуальный план, ч видео',scenario.plannedHours,'Не остаток'],
      ['Строк с неполными параметрами',scenario.unknown,''],
      ['Итого прогноз, ч видео',scenario.hours??'',scenario.hours==null?'Только известная часть: '+scenario.knownHours:'Не складывать с MosRasp'],
      ['Дата','Прогноз, ч видео','Источник']);
    for(const [day,hours] of scenario.days)rows.push([day,Math.round(hours*100)/100,'План партнёра; пропорция длительности слотов']);
  }
  const n=Math.max(rows.length,sh.getLastRow());
  if(n>sh.getMaxRows())sh.insertRowsAfter(sh.getMaxRows(),n-sh.getMaxRows());
  while(rows.length<n)rows.push(['','','']);
  sh.getRange(1,1,n,3).setValues(rows).setWrap(true);
  sh.getRange(1,1,1,3).setFontWeight('bold').setBackground('#e4ebf3');
  sh.getRange(9,1,1,3).setFontWeight('bold').setBackground('#e4ebf3');
  sh.setColumnWidth(1,330);sh.setColumnWidth(2,160);sh.setColumnWidth(3,320);sh.setFrozenRows(9);
  return {matched:p?.matched??0,days:(p?.days||[]).length,scenarioHours:scenario?.hours??null};
}
function mtsWdSerial_(day){return (Date.parse(day+'T00:00:00Z')-Date.UTC(1899,11,30))/86400000;}
function mtsWdCollect_(rows,notes,s,today){
  const at=mtsWorkloadAt_(MTS_WORKLOAD.headers),next=mtsWfAddDay_(today,1);
  const groups=MTS_WD.labels.map(label=>[label,0,0,0,0,0,0,0,0,0]),dated=new Map(),
    outside=['Вне реестров: история',0,0,0,0,'','','',0,0],
    history=[0,0,0,0],partnerCounts=[{completed:0,incomplete:0,unknown:0},{completed:0,incomplete:0,unknown:0}],ownRecords=new Set();
  const from=mtsWfAddDay_(today,-14),middle=mtsWfAddDay_(today,-7);
  const add=(day,col,hours)=>{if(!dated.has(day))dated.set(day,[mtsWdSerial_(day),0,0,0]);dated.get(day)[col]+=hours;};
  for(let i=0;i<rows.length;i++){
    const r=rows[i],get=k=>r[at(k)],src=get('Источник данных'),cat=get('Категория'),mark=get('Отметка импорта'),
      own=get('Требуется наша конвертация')==='Да',id=mtsWorkloadId_(get('ID записи')),
      actual=mtsWorkloadSeconds_(get('Длительность записи, с'),get('Длительность записи'))||0,
      planned=mtsWorkloadSeconds_('',get('Плановая длительность'))||0,
      day=mtsWfDay_(get('Плановая дата занятия')),status=String(get('Статус конвертации')||'').toLowerCase();
    if(!get('Ключ реестра'))continue;
    if(src==='MosRasp'){
      if(mark===s.generation&&get('Состояние записи')==='Прогнозируется'&&day>=next&&planned>0&&cat!=='Проектная деятельность РТК ИТ')
        add(day,own?2:3,planned/3600);
      continue;
    }
    const local=MTS_WORKLOAD.sources.includes(src)&&own&&mark===s.generation;
    if(local&&id)ownRecords.add(id);
    if(local&&!/^Конфликт/.test(String(get('Сверка источника')||''))){
      const j=MTS_WD.categories.indexOf(cat);
      if(j>=0){
        const g=groups[j];
        if(status==='completed'){g[1]++;g[2]+=actual/3600;}
        else if(id&&actual>0){g[3]++;g[4]+=actual/3600;if(status==='не проверена')g[5]+=actual/3600;if(['waiting','processing'].includes(status))g[9]+=actual/3600;}
        else if(planned>0){if(day&&day>=next){g[7]+=planned/3600;add(day,1,planned/3600);}else g[6]+=planned/3600;}
        else g[8]++;
      }
    }
    if(src===MTS_WORK_HISTORY.source&&mark===s.generation&&!own){if(status==='completed'){outside[1]++;outside[2]+=actual/3600;}else if(actual>0){outside[3]++;outside[4]+=actual/3600;}else outside[8]++;}
    // Partner inflow is measured by recording date, regardless of conversion status.
    if(local&&cat==='Партнёрские занятия'&&id){
      const recorded=mtsWfDay_(get('Дата фактической записи'));
      if(recorded&&recorded>=from&&recorded<today){const i=recorded<middle?0:1;history[i]+=actual/3600;
        partnerCounts[i][status==='completed'?'completed':'incomplete']++;if(!actual)partnerCounts[i].unknown++;}
    }
    // External recordings are not comprehensively visible; use request-date
    // conversion history as an explicitly partial proxy, not all lessons.
    if(src!==MTS_WORK_HISTORY.source||mark!==s.generation||own||!s.history?.done||!actual)continue;
    const note=mtsWorkHistoryNote_(notes[i]?.[0],s.generation);
    const jobs=Object.values(note.jobs).filter(j=>['completed','waiting','processing'].includes(j.state)&&j.day>=from&&j.day<today).sort((a,b)=>a.started.localeCompare(b.started));
    if(jobs.length)history[2+(jobs[0].day<middle?0:1)]+=actual/3600;
  }
  return {groups,outside,history,partnerCounts,dated:[...dated.values()].sort((a,b)=>a[0]-b[0]),ownRecords,from,middle,next};
}
function mtsWdQueue_(book,ownRecords){
  const sh=book.getSheetByName('МТС Очередь конвертаций');
  if(!sh||sh.getLastRow()<7)return null;
  const stamp=sh.getRange(3,2).getDisplayValue();
  const rows=sh.getRange(6,1,sh.getLastRow()-5,19).getDisplayValues(),h=rows.shift(),
    a=h.indexOf('ID записи'),b=h.indexOf('Статус конвертации'),c=h.indexOf('Длительность записи'),j=h.indexOf('ID конвертации');
  if([a,b,c,j].some(x=>x<0))return null;
  const jobs=new Set(),records=new Set(),externalRecords=new Set();let hours=0,external=0,unknown=0;
  for(const row of rows){
    if(!['waiting','processing'].includes(String(row[b]).toLowerCase()))continue;
    const id=mtsWorkloadId_(row[a]),job=mtsWorkloadId_(row[j]);if(!job||jobs.has(job))continue;
    jobs.add(job);const sec=mtsWorkloadSeconds_('',row[c])||0;
    if(!id||!sec)unknown++;
    // Count each actual video once, even if it has several active jobs.
    if(id&&!records.has(id)){records.add(id);hours+=sec/3600;}
    if(id&&!ownRecords.has(id)&&!externalRecords.has(id)){externalRecords.add(id);external+=sec/3600;}
  }
  return {stamp,jobs:jobs.size,hours,external,unknown};
}
function mtsWorkloadDashboardRefresh_(book,registry,s){
  const sh=book.getSheetByName(MTS_WD.sheet);if(!sh)return {skipped:'Лист нагрузки отсутствует'};
  if(sh.getRange(1,1).getDisplayValue()!==MTS_WD.marker||sh.getMaxRows()<220||sh.getMaxColumns()<35||
     sh.getRange(39,32).getDisplayValue()!=='Дата источника')
    throw Error('Структура листа нагрузки изменена; данные не перезаписаны.');
  const today=Utilities.formatDate(new Date(),'Europe/Moscow','yyyy-MM-dd'),first=MTS_WORKLOAD.headerRow+1,n=registry.getLastRow()-first+1;
  if(n<=0)throw Error('Пустой реестр; прежний снимок сохранён.');
  const h=MTS_WORKLOAD.headers,at=mtsWorkloadAt_(h);
  const rows=registry.getRange(first,1,n,h.length).getDisplayValues(),notes=registry.getRange(first,at('Источник прогноза')+1,n,1).getNotes();
  const data=mtsWdCollect_(rows,notes,s,today),latency=mtsWdLatency_(rows,notes,s.generation);
  if(data.dated.length>MTS_WD.days)throw Error('Слишком много дат: увеличьте календарный горизонт.');
  const queue=mtsWdQueue_(book,data.ownRecords);
  // Never silently substitute missing queue/history measurements with zero.
  if(!queue)throw Error('Нет читаемого снимка очереди; прежний снимок сохранён.');
  if(!s.history?.done)throw Error('История не завершена; прежний снимок сохранён.');
  const status='Снимок обновлён '+Utilities.formatDate(new Date(),'Europe/Moscow','dd.MM.yyyy HH:mm:ss')+' МСК. История: '+(s.history.coverage?.status||'полнота не проверена')+'. '+(s.forecast?.status||'Расписание не проверено')+'. Очередь: '+queue.stamp+'; без ID/длительности '+queue.unknown+'.';
  data.outside[9]=queue.external;
  const dated=Array.from({length:MTS_WD.days},(_,i)=>data.dated[i]||['','','','']);
  sh.getRange(5,1,4,10).setValues(data.groups);
  sh.getRange(10,1,2,10).setValues([data.outside,['Вся очередь (снимок '+queue.stamp+')','','',queue.jobs,queue.hours,'','','','',queue.hours]]);
  sh.getRange(41,32,MTS_WD.days,4).setValues(dated);
  sh.getRange(14,2).setValue(mtsWdSerial_(data.next));
  // Refresh only historical inputs, not the user's scenario multipliers or horizons.
  if(s.history.from<=data.from&&s.history.to>=mtsWfAddDay_(today,-1)){
    [2,4,6,8].forEach((col,i)=>sh.getRange(17,col-1,1,2).setValues([[
      (i<2?'Партнёры: записи ':'Вне реестров: запросы ')+(i%2===0?data.from+' — '+mtsWfAddDay_(data.middle,-1):data.middle+' — '+mtsWfAddDay_(today,-1)),data.history[i]
    ]]));
  }else sh.getRange(2,1).setNote('Период истории не покрывает последние 14 полных дней; прошлые недельные значения сохранены.');
  sh.getRange(37,1).setValue('180 дней. Все имеющиеся видео и доля старого плана условно доступны с начала; поиск/проверка/загрузка не моделируются. Партнёры: '+data.partnerCounts.map(x=>(x.completed+x.incomplete)+' записей ('+x.incomplete+' не завершено, '+x.unknown+' без длительности)').join(' / ')+'.');
  if(sh.getRange(24,11).getDisplayValue()==='Производительность: запрос → готовый MP4'){
    const a=latency;
    sh.getRange(25,11,8,2).setValues([['Завершённых заданий',a.n],['Часов видео',a.video],
      ['Часов от запроса до MP4 (сумма)',a.elapsed],['Медиана, ч/ч видео',a.median],
      ['25-й процентиль, ч/ч',a.p25],['75-й процентиль, ч/ч',a.p75],['90-й процентиль, ч/ч',a.p90],['Медиана времени задания, ч',a.medianHours]]);
  }
  // Separate matched schedule from the historical extrapolation; no
  // automatic zero or replacement of user assumptions on incomplete coverage.
  const area=sh.getRange(24,13,11,4),old=area.getDisplayValues(),marker='MosRasp: фактическое расписание (частичное покрытие)';
  if(old[0][0]===marker||old.every(r=>r.every(v=>!v))){
    const f=s.forecast||{},d=f.diag||{},o=d.observations||{},months=Object.entries(f.monthly||{}).sort((a,b)=>a[0].localeCompare(b[0]));
    const lines=[[marker,'','',''],['Месяц','Партнёры, ч','Внешние, ч','ПД, ч']];
    for(const [month,m] of months.slice(0,3))lines.push([month,m.partner,m.external,m.pd]);
    while(lines.length<5)lines.push(['','','','']);
    lines.push(['Записей в выборке',o.observations??'','Пар дисциплина/ФИО',d.candidates??''],
      ['ФИО из записи',o.identified??'','ФИО предположено',o.inferred??''],
      ['Без однозначного ФИО',o.unidentified??'','Пар без занятий',d.unmatched??''],
      ['Статус',f.status||'Не проверено','',''],
      ['ПД отдельно: не суммировать повторно с полным планом.','','',''],
      ['Не найдено ≠ нет занятий; историческая оценка отдельно.','','','']);
    area.setValues(lines).setWrap(true);
    sh.getRange(24,13,2,4).setFontWeight('bold').setBackground('#e4ebf3');
    sh.getRange(26,14,3,3).setNumberFormat('0.0');
  }
  mtsWdDailyConversionWrite_(sh,rows,notes,s,today);
  mtsWdOverviewRefresh_(book,sh,rows,notes,s,today,data);
  mtsWdPdCalendar_(book,s);
  sh.getRange(2,1).setValue(status+' Онлайн-записи: '+(s.recordScan?.done?s.recordScan.valid+' ответов с ID и датой; полнота не доказана.':'выборка не завершена.'));
  SpreadsheetApp.flush();return {updated:true,dated:data.dated.length,queue:queue.jobs};
}
