/** Unified planning/recording view. Existing registers remain authoritative.
 * Only reads source sheets. Never submits, cancels, downloads or uploads.
 * A persistent cursor and bounded batches make the import resumable.
 */
const MTS_WORKLOAD=Object.freeze({
  sheet:'МТС Единый реестр записей',marker:'МТС — единый реестр записей / v1',
  key:'MTS_WORKLOAD_JOB_V1',handler:'mtsWorkloadContinue',headerRow:9,chunk:100,
  sources:['МТС Записи','МТС Архив записей','Комиссионные записи'],
  headers:['Категория','Партнёр / проект','Дисциплина','Преподаватель',
    'Плановая дата занятия','Плановое время начала','Плановая длительность',
    'Дата фактической записи','Состояние записи','МТС: просмотр записи',
    'Длительность записи','Статус конвертации','Прогресс конвертации, %',
    'Время запроса, МСК','Время конвертации','Размер исходной записи, МБ',
    'Размер MP4, МБ','Яндекс: открыть файл','Яндекс: статус',
    'ID записи','ID сессии','ID конвертации','Источник прогноза',
    'Требуется наша конвертация','Прогнозируемая дата завершения','Пакет записей',
    'Источник данных','Строка источника','МТС: исходная ссылка','MP4 ссылка',
    'МТС: диагностика','Яндекс: ошибка','Длительность записи, с',
    'Ключ реестра','Отметка импорта','Сверка источника','Приоритет поручения','Комментарий','Инициатор поручения',
    'Аккаунт','ID аккаунта','Аккаунт конвертации','ID аккаунта конвертации','Принадлежность аккаунта конвертации']
});
const MTS_WORKLOAD_CANONICAL=Object.freeze(MTS_WORKLOAD.headers.slice());
const MTS_WORKLOAD_ACCOUNT_HEADERS=Object.freeze(MTS_WORKLOAD_CANONICAL.slice(-5));
const MTS_WORKLOAD_LEGACY_HEADERS=Object.freeze(MTS_WORKLOAD_CANONICAL.slice(0,-5));
// Ownership of the recording and the user associated with a conversion are distinct.
function mtsWorkloadAccountIdFromLink_(link,rid,sid){
  const m=/^https:\/\/my\.mts-link\.ru\/(\d+)\/\d+\/record-new\/(\d+)\/record-file\/(\d+)(?:[/?#]|$)/i.exec(String(link||''));
  return m&&m[3]===rid&&(!sid||m[2]===sid)?mtsWorkloadId_(m[1]):'';
}
function mtsWorkloadAt_(h){return name=>h.indexOf(name);}
function mtsWorkloadSingleLine_(v){
  return String(v??'').replace(/[\r\n\u2028\u2029]+/g,' ').replace(/[ \t]+/g,' ').trim();
}
function mtsWorkloadText_(v){
  const s=mtsWorkloadSingleLine_(v);
  return /^[=+@\-\t\r]/.test(s)?"'"+s:s;
}
function mtsWorkloadNorm_(v){return String(v??'').replace(/ё/gi,'е').replace(/\s+/g,' ').trim().toLowerCase();}
function mtsWorkloadId_(v){return /^[1-9]\d*$/.test(String(v||''))?String(v):'';}
function mtsWorkloadSeconds_(raw,display){
  const n=Number(String(raw??'').replace(',','.'));
  if(n>0&&Number.isFinite(n))return n;
  const m=/^(\d+):([0-5]\d):([0-5]\d)$/.exec(String(display||''));
  return m?Number(m[1])*3600+Number(m[2])*60+Number(m[3]):'';
}
function mtsWorkloadMaster_(book){
  const masterName=PropertiesService.getScriptProperties().getProperty('MTS_MASTER_SHEET');
  const sh=masterName?book.getSheetByName(masterName):null;
  const out=new Map();
  if(!sh||sh.getLastRow()<2)return out;
  const v=sh.getRange(1,1,sh.getLastRow(),sh.getLastColumn()).getDisplayValues(),h=v[0].map(mtsWorkloadNorm_);
  const idx=name=>h.indexOf(name),title=idx('дисциплина'),teacher=idx('преподаватель'),partner=idx('партнер');
  if(title<0||teacher<0||partner<0)return out;
  for(const row of v.slice(1)){
    const p=String(row[partner]||'').trim(),t=mtsWorkloadNorm_(row[title]),u=mtsWorkloadNorm_(row[teacher]);
    if(!p||!t||!u)continue;
    const k=t+'\n'+u,old=out.get(k);
    if(!old)out.set(k,{partner:p,conflict:false});
    else if(mtsWorkloadNorm_(old.partner)!==mtsWorkloadNorm_(p))old.conflict=true;
  }
  return out;
}
function mtsWorkloadSourceRow_(name,h,row,number,master){
  const at=mtsWorkloadAt_(h),get=k=>String(row[at(k)]??'').trim();
  const rid=mtsWorkloadId_(get('ID записи')),original=get('МТС: исходная ссылка'),
    sid=mtsWorkloadId_(get('ID сессии')),link=get('МТС: просмотр записи');
  if(!rid&&!original&&!link)return null;
  const key=rid?'record:'+rid:'link:'+(original||link);
  let category='Партнёрские занятия',partner='',initiator='Григорий Николаевич',note='';
  if(name==='МТС Архив записей'){
    category='Архив ДПО 2025';initiator='Екатерина Сергеевна';
  }else if(name==='Комиссионные записи'){
    category='Комиссионные записи';initiator=get('Инициатор поручения')||'Дмитрий Григорьевич';
  }else{
    const found=master.get(mtsWorkloadNorm_(get('Дисциплина'))+'\n'+mtsWorkloadNorm_(get('Преподаватель')));
    if(found&&!found.conflict){
      if(mtsWorkloadNorm_(found.partner)==='ртк ит пд'){
        category='Проектная деятельность РТК ИТ';partner='РТК ИТ';
      }else partner=found.partner;
    }else note='Партнёр не подтверждён однозначным совпадением основного листа.';
  }
  const planDate=get('Комиссия: плановая дата'),planStart=get('Комиссия: начало'),planSeconds=Number(get('Комиссия: длительность, с'));
  const plan=planDate?{'Плановая дата занятия':planDate,'Плановое время начала':planStart,
    'Плановая длительность':planSeconds>0?mtsRecDurationText_(planSeconds):'','Источник прогноза':get('Комиссия: источник графика'),
    'Пакет записей':get('Пакет записей')}:{};
  return {key,original:original||(!rid?link:''),rid,sid,name,number,category,partner,initiator,plan,
    values:{
      'Дисциплина':get('Дисциплина')||get('Название записи'),'Преподаватель':get('Преподаватель'),
      'Дата фактической записи':get('Дата записи'),'Состояние записи':rid?'Запись найдена':planDate&&Date.parse(planDate+'T'+(get('Комиссия: окончание')||'23:59')+':00+03:00')>Date.now()?'Прогнозируется':get('Статус поиска записи')||'Ожидается поиск записи',
      'МТС: просмотр записи':link||original,'Длительность записи':get('Длительность записи'),
      'Статус конвертации':get('Статус конвертации'),'Прогресс конвертации, %':get('Прогресс конвертации, %'),
      'Время запроса, МСК':get('Дата и время запроса, МСК')||get('Конвертация: начало МСК')||get('Время запроса, МСК'),
      'Время конвертации':get('От запроса до MP4 (включая ожидание)')||get('Время конвертации'),'Начало конвертации, МСК':get('Начало конвертации, МСК'),'Продолжительность конвертации':get('Продолжительность конвертации'),'Размер исходной записи, МБ':get('Размер исходной записи, МБ'),
      'Размер MP4, МБ':get('Размер MP4, МБ'),'Яндекс: открыть файл':get('Яндекс: открыть файл'),
      'Яндекс: статус':get('Яндекс: статус'),'ID записи':rid,'ID сессии':sid,'ID конвертации':get('ID конвертации'),
      'Требуется наша конвертация':'Да','Источник данных':name,'Строка источника':number,
      'МТС: исходная ссылка':original,'MP4 ссылка':get('MP4 ссылка'),
      'Аккаунт':get('Аккаунт')||get('Владелец по API'),
      'ID аккаунта':mtsWorkloadId_(get('ID аккаунта'))||mtsWorkloadAccountIdFromLink_(link,rid,sid),
      'МТС: диагностика':get('МТС: диагностика')||get('Комментарий'),'Яндекс: ошибка':get('Яндекс: ошибка'),
      'Длительность записи, с':mtsWorkloadSeconds_(get('Длительность записи, с'),get('Длительность записи')),
      'Сверка источника':note||'Подтверждена исходным листом'
    }};
}
function mtsWorkloadBootstrapValues_(separator=','){
  const h=MTS_WORKLOAD.headers,n=h.length,hr=MTS_WORKLOAD.headerRow;
  const rows=Array.from({length:hr},()=>Array(n).fill(''));
  const put=(r,v)=>v.forEach((x,i)=>rows[r-1][i]=x);
  put(1,[MTS_WORKLOAD.marker]);put(2,['Импорт не начат']);
  put(3,['Конвертеров (сценарий)',3,'Обработка × мин',1,'Обработка × макс',2,'Обслуживание, %',10]);
  put(4,['Наши новые ч/нед (прогноз)','','Сторонние ч/нед (прогноз)','','Накоплено ч к конвертации','','Без длительности, записей','']);
  put(5,['Сценарий','Часов работы/нед','Мощность мин, ч видео','Мощность макс, ч видео','Резерв мин, ч/нед','Резерв макс, ч/нед','Срок остатка мин, кал. дн.','Срок остатка макс, кал. дн.']);
  put(6,['Рабочие дни (24 ч × 5)',120]);put(7,['Круглосуточно (24 × 7)',168]);
  for(const r of [6,7]){
    const x=rows[r-1];
    x[2]='=IFERROR(IF(AND(B3>0,D3>0,F3>=D3,H3>=0,H3<=100),$B$3*B'+r+'*(1-$H$3/100)/$F$3,""),"")';
    x[3]='=IFERROR(IF(AND(B3>0,D3>0,F3>=D3,H3>=0,H3<=100),$B$3*B'+r+'*(1-$H$3/100)/$D$3,""),"")';
    x[4]='=IF(OR(B4="",D4="",C'+r+'=""),"",C'+r+'-$B$4-$D$4)';
    x[5]='=IF(OR(B4="",D4="",D'+r+'=""),"",D'+r+'-$B$4-$D$4)';
    x[6]='=IF(OR(F4="",F'+r+'=""),"",IF(F'+r+'<=0,"Нет резерва",ROUNDUP($F$4/F'+r+'*7,0)))';
    x[7]='=IF(OR(F4="",E'+r+'=""),"",IF(E'+r+'<=0,"Нет резерва",ROUNDUP($F$4/E'+r+'*7,0)))';
  }
  if(separator===';')for(const r of [6,7])for(let i=2;i<8;i++)rows[r-1][i]=rows[r-1][i].replace(/,/g,';');
  put(8,['Жёлтые ячейки — допущения. Срок остатка — грубая оценка в календарных днях; приоритеты пока не моделируются. Прогнозные нагрузки необходимо заполнить.']);
  put(hr,h);return rows;
}
function mtsWorkloadSheet_(book,create){
  let sh=book.getSheetByName(MTS_WORKLOAD.sheet);
  const h=MTS_WORKLOAD.headers,n=MTS_WORKLOAD_CANONICAL.length,hr=MTS_WORKLOAD.headerRow;
  if(!sh){if(!create)return null;sh=book.insertSheet(MTS_WORKLOAD.sheet);}
  const width=sh.getMaxColumns(),last=sh.getLastRow();
  if(width>=MTS_WORKLOAD_LEGACY_HEADERS.length&&last>=hr&&sh.getRange(1,1).getDisplayValue()===MTS_WORKLOAD.marker){
    let actual=sh.getRange(hr,1,1,Math.min(width,n+2)).getDisplayValues()[0];
    const aliases={'Дисциплина / название':'Дисциплина','Преподаватель / заметка':'Преподаватель','Дата и время запроса, МСК':'Время запроса, МСК','От запроса до MP4 (включая ожидание)':'Время конвертации'};
    actual=actual.map(x=>aliases[x]||x);
    // Recover the existing v1 schema by adding columns at its right edge;
    // never move the user's reordered columns or overwrite existing data.
    const oldN=MTS_WORKLOAD_LEGACY_HEADERS.length,legacy=actual.slice(0,oldN);
    if(legacy.filter(x=>!x).length===1&&!legacy.includes('Дисциплина')){
      const i=legacy.indexOf('');if(sh.getRange(1,i+1).getDisplayValue()==='Дисциплина'){
        legacy[i]='Дисциплина';actual[i]='Дисциплина';sh.getRange(hr,i+1).setValue('Дисциплина');
      }
    }
    if(new Set(legacy).size===oldN&&MTS_WORKLOAD_LEGACY_HEADERS.every(k=>legacy.includes(k))&&
       actual.slice(oldN).every(x=>!x)&&sh.getLastColumn()<=oldN){
      if(width<n)sh.insertColumnsAfter(width,n-width);
      sh.getRange(hr,oldN+1,1,MTS_WORKLOAD_ACCOUNT_HEADERS.length).setValues([MTS_WORKLOAD_ACCOUNT_HEADERS.slice()]);
      actual=legacy.concat(MTS_WORKLOAD_ACCOUNT_HEADERS);
      SpreadsheetApp.flush();
    }
    const missing=MTS_WORKLOAD_CANONICAL.filter(k=>!actual.includes(k));
    // Recover only the precisely observed accidental displacement of the
    // discipline heading: the values are still in the corresponding column.
    if(missing.length===1&&missing[0]==='Дисциплина'&&actual.filter(x=>!x).length===1){
      const i=actual.indexOf('');
      if(sh.getRange(1,i+1).getDisplayValue()==='Дисциплина'){
        actual[i]='Дисциплина';sh.getRange(hr,i+1).setValue(actual[i]);
      }
    }
    while(actual.length>n&&!actual[actual.length-1])actual.pop();
    const extra=['Начало конвертации, МСК','Продолжительность конвертации'];
    if((actual.length===n||actual.length===n+2&&extra.every(k=>actual.includes(k)))&&new Set(actual).size===actual.length&&MTS_WORKLOAD_CANONICAL.every(k=>actual.includes(k))){
      h.splice(0,h.length,...actual);
      return sh;
    }
  }
  // A timed-out insertSheet may have committed the empty tab. Only recover
  // a genuinely empty sheet or our own exact partial bootstrap. Never clear
  // a populated sheet or overwrite manually edited cells.
  if(!create||last>hr)throw Error('Лист единого реестра имеет другую структуру; ничего не изменено.');
  h.splice(0,n,...MTS_WORKLOAD_CANONICAL);
  const template=mtsWorkloadBootstrapValues_(typeof book.getSpreadsheetLocale==='function'&&/^ru/i.test(book.getSpreadsheetLocale())?';':',');
  if(last){
    const range=sh.getRange(1,1,last,Math.min(width,n)),v=range.getValues(),formulas=range.getFormulas();
    if(v[0][0]!==MTS_WORKLOAD.marker||sh.getLastColumn()>n)
      throw Error('Лист единого реестра имеет другую структуру; ничего не изменено.');
    for(let i=0;i<v.length;i++)for(let j=0;j<v[i].length;j++){
      const actual=formulas[i][j]||v[i][j];
      if(actual!==''&&actual!==template[i][j])throw Error('Частично заполненный реестр содержит изменённые данные; ничего не изменено.');
    }
  }
  if(width<n)sh.insertColumnsAfter(width,n-width);
  // One rectangular write, not dozens of individual calls. If it commits
  // but the response is lost, the exact header proves completion on retry.
  sh.getRange(1,1,hr,n).setValues(template);
  SpreadsheetApp.flush();
  return sh;
}
function mtsWorkloadDisplayHeaders_(sh){
  const h=MTS_WORKLOAD.headers,hr=MTS_WORKLOAD.headerRow;
  const display={'Дисциплина':'Дисциплина / название','Преподаватель':'Преподаватель / заметка'};
  for(const [key,label] of Object.entries(display)){
    const cell=sh.getRange(hr,h.indexOf(key)+1);
    if(cell.getDisplayValue()!==label)cell.setValue(label);
  }
}
function mtsWorkloadCompactRows_(sh,first,count){
  if(count<=0)return;
  sh.getRange(first,1,count,MTS_WORKLOAD.headers.length)
    .setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP).setVerticalAlignment('middle');
  sh.setRowHeightsForced(first,count,24);
}
function mtsWorkloadFormat_(sh){
  const n=MTS_WORKLOAD.headers.length,hr=MTS_WORKLOAD.headerRow;
  sh.getRange(1,1).setFontWeight('bold');
  sh.getRange(hr,1,1,n).setFontWeight('bold').setBackground('#234b6b').setFontColor('#ffffff').setWrap(true);
  sh.setFrozenRows(hr);sh.setFrozenColumns(2);
  sh.setColumnWidths(1,n,140);sh.setColumnWidth(3,300);sh.setColumnWidth(4,230);
  sh.setColumnWidth(10,240);sh.setColumnWidth(18,240);sh.setColumnWidth(n,190);
  sh.getRange(3,1,5,8).setWrap(true);
  sh.getRange(5,1,1,8).setFontWeight('bold').setBackground('#e4ebf3');
  sh.getRange(6,3,2,4).setNumberFormat('0.0');
  sh.getRange(3,2).setNote('Наблюдаемое число, не подтверждённый лимит МТС.');
  sh.getRange(3,8).setNote('10% — начальное условное значение; замените фактической оценкой.');
  for(const r of ['B3','D3','F3','H3','B4','D4','B6:B7'])sh.getRange(r).setBackground('#fff2cc');
  for(const name of ['Длительность записи, с','Ключ реестра','Отметка импорта'])sh.hideColumns(MTS_WORKLOAD.headers.indexOf(name)+1);
  mtsWorkloadCompactRows_(sh,hr+1,Math.max(0,sh.getLastRow()-hr));
  SpreadsheetApp.flush();
}
function mtsWorkloadTransient_(e){
  const code=Number(e?.httpCode)||0;
  return [429,502,503,504].includes(code)||
    /слишком долго|timed?\s*out|timeout|service unavailable|internal error|internal server error|внутренн.*ошибк|ошибка сервера|повторите попытку позже|временно недоступ|service spreadsheets failed|сервис.*таблиц.*не удалось/i.test(String(e?.message||e));
}
/** Observe the existing checkpoint without changing the generation, cursor
 * or trigger. The API does not expose a reliable total page count: percentage
 * refers to completed stages, not volume of records or elapsed time.
 */
function mtsWorkloadProgress_(s,now=Date.now()){
  const stages=['Импорт исходных реестров','История конвертаций МТС','Онлайн-записи МТС','Расписание MosRasp','План ПД','Итоговые расчёты и обзор'];
  const done=[Number(s.source)>=MTS_WORKLOAD.sources.length,!!s.history?.done,!!s.recordScan?.done,!!s.forecast,!!s.pdChecked,s.phase==='done'];
  const completed=done.filter(Boolean).length,idx=done.findIndex(x=>!x),at=Date.parse(s.updatedAt||'');
  const stale=s.phase==='running'&&Number.isFinite(at)&&now-at>15*60000;
  const partial=!!(s.dashboard?.error||s.dashboard?.skipped||s.pdError||s.forecast?.error);
  const status=s.phase==='done'?(partial?'Завершено с ограничениями':'Завершено'):s.phase==='error'?'Ошибка':
    stale?'Нет свежего подтверждения прогресса':s.waitingForManualConversion?'Ожидает ручной конвертации':s.retries?'Ожидает автоматического повтора':'В процессе / между порциями';
  const detail=idx===0?'Источник '+(Number(s.source||0)+1)+'/'+MTS_WORKLOAD.sources.length+'; следующая строка '+(s.next||2)+'; просмотрено '+(s.scanned||0):
    idx===1?'Страница '+(s.history?.page||1)+'; получено ответов '+(s.history?.seen||0)+(s.history?.mode==='completedProbe'?'; проверка завершённых':''):
    idx===2?'Получено записей '+(s.recordScan?.seen||0)+'; смещение '+(s.recordScan?.offset||0):
    idx<0?'Просмотрено '+(s.scanned||0)+'; обновлено '+(s.updated||0):'';
  const stamp=Number.isFinite(at)?Utilities.formatDate(new Date(at),'Europe/Moscow','dd.MM.yyyy HH:mm:ss')+' МСК':'нет отметки (старый checkpoint)';
  return {stage:idx<0?'Завершение':stages[idx],step:idx<0?stages.length:idx+1,total:stages.length,completed,
    percent:Math.floor(100*completed/stages.length),remaining:stages.length-completed,status,stale,partial,stamp,detail};
}
function mtsWorkloadProgressText_(p){
  return 'Этап '+p.step+'/'+p.total+' — '+p.stage+'; завершено '+p.completed+'/'+p.total+' ('+p.percent+'% этапов); осталось '+p.remaining+
    '; последнее сохранение: '+p.stamp+(p.detail?'; '+p.detail:'');
}
function mtsWorkloadStatusSafe_(sh,note,s){
  if(!sh)return;
  try{
    const progress=s?mtsWorkloadProgressText_(mtsWorkloadProgress_(s)):'';
    sh.getRange(2,1).setValue(note+(progress?' | '+progress:''));
  }catch(_){/* Persisted state and trigger take precedence over a display write. */}
}
function mtsWorkloadState_(){const raw=PropertiesService.getScriptProperties().getProperty(MTS_WORKLOAD.key);return raw?JSON.parse(raw):null;}
function mtsWorkloadSave_(s){s.updatedAt=new Date().toISOString();PropertiesService.getScriptProperties().setProperty(MTS_WORKLOAD.key,JSON.stringify(s));}
function mtsWorkloadIndex_(sh){
  const h=MTS_WORKLOAD.headers,at=mtsWorkloadAt_(h),first=MTS_WORKLOAD.headerRow+1,n=sh.getLastRow()-first+1;
  const byKey=new Map(),byLink=new Map(),linkRows=new Map(),rows=[];
  if(n<=0)return {byKey,byLink,linkRows,rows};
  // Read only identity columns, not the full technical table.
  const key=sh.getRange(first,at('Ключ реестра')+1,n,1).getDisplayValues();
  const link=sh.getRange(first,at('МТС: исходная ссылка')+1,n,1).getDisplayValues();
  for(let i=0;i<n;i++){
    const k=String(key[i][0]||''),l=String(link[i][0]||''),r=first+i;
    if(k){if(byKey.has(k))throw Error('Повтор ключа в едином реестре: '+k.slice(0,100));byKey.set(k,r);rows.push(r);}
    if(l){if(byLink.has(l))byLink.set(l,0);else byLink.set(l,r);
      if(!linkRows.has(l))linkRows.set(l,[]);linkRows.get(l).push(r);}
  }
  return {byKey,byLink,linkRows,rows};
}
function mtsWorkloadMerge_(previous,item,generation){
  const h=MTS_WORKLOAD.headers,at=mtsWorkloadAt_(h),row=previous?previous.slice():Array(h.length).fill('');
  const oldKey=String(row[at('Ключ реестра')]||''),oldSource=row[at('Источник данных')];
  if(oldKey&&oldKey!==item.key&&!(oldKey.startsWith('link:')&&item.rid))
    throw Error('Нельзя заменить привязку другой записи.');
  const wasExternal=oldSource==='История конвертаций МТС';
  if(oldSource&&!wasExternal&&(oldSource!==item.name||row[at('Отметка импорта')]===generation&&Number(row[at('Строка источника')])!==item.number)){
    row[at('Сверка источника')]='Конфликт: один ID в '+oldSource+' (строка '+row[at('Строка источника')]+') и '+item.name+' (строка '+item.number+')';
    row[at('Отметка импорта')]=generation;
    return row.map(v=>typeof v==='string'&&v.startsWith('=')?"'"+v:v);
  }
  // Manual classification and planning fields survive refresh. A blank
  // partner can be filled from an exact, unambiguous master match later.
  for(const [k,v] of [['Категория',item.category],['Партнёр / проект',item.partner],['Инициатор поручения',item.initiator]])
    if(wasExternal||!row[at(k)])row[at(k)]=mtsWorkloadText_(v);
  for(const [k,v] of Object.entries(item.plan||{}))if(!row[at(k)])row[at(k)]=mtsWorkloadText_(v);
  if(item.values['ID конвертации']!==undefined&&String(row[at('ID конвертации')]||'')!==String(item.values['ID конвертации']||'')){
    for(const k of ['Аккаунт конвертации','ID аккаунта конвертации','Принадлежность аккаунта конвертации'])row[at(k)]='';
  }
  for(const [k,v] of Object.entries(item.values)){
    // Preserve independently fetched ownership when a source has no value.
    if((k==='Аккаунт'||k==='ID аккаунта')&&!v)continue;
    if(at(k)>=0)row[at(k)]=typeof v==='number'?v:mtsWorkloadText_(v);
  }
  row[at('Ключ реестра')]=item.key;row[at('Отметка импорта')]=generation;
  return row.map(v=>typeof v==='string'&&v.startsWith('=')?"'"+v:v);
}
/** Coalesce a previously planned source row with its independently
 * discovered record, but only when the current source proves both identities.
 * Never merge two record IDs or two distinct source rows by link alone.
 */
function mtsWorkloadCoalesce_(exact,placeholder,item,generation){
  const at=mtsWorkloadAt_(MTS_WORKLOAD.headers),val=(row,k)=>String(row[at(k)]??'').trim();
  const fail=reason=>{throw Error('Неоднозначная привязка исходной ссылки: '+item.name+' строка '+item.number+'; '+reason);};
  const fromHistory=val(exact,'Источник данных')==='История конвертаций МТС';
  const sameSource=val(exact,'Источник данных')===item.name&&Number(val(exact,'Строка источника'))===item.number;
  if(!item.rid||!item.sid||!item.original||val(exact,'Ключ реестра')!==item.key||
     val(exact,'ID записи')!==item.rid||val(exact,'ID сессии')!==item.sid||
     (!fromHistory&&!sameSource)||
     val(placeholder,'Ключ реестра')!=='link:'+item.original||
     val(placeholder,'МТС: исходная ссылка')!==item.original||
     val(placeholder,'ID записи')||val(placeholder,'ID конвертации')||
     val(placeholder,'ID сессии')&&val(placeholder,'ID сессии')!==item.sid||
     val(placeholder,'Источник данных')!==item.name||Number(val(placeholder,'Строка источника'))!==item.number||
     val(exact,'МТС: исходная ссылка')&&val(exact,'МТС: исходная ссылка')!==item.original)
    fail('не совпадают ID записи, сессия или происхождение плановой строки');
  const next=mtsWorkloadMerge_(exact,item,generation);
  if(/^Конфликт/.test(val(next,'Сверка источника')))fail('конфликт источников');
  for(const name of ['Категория','Партнёр / проект','Инициатор поручения','Плановая дата занятия','Плановое время начала',
    'Плановая длительность','Источник прогноза','Прогнозируемая дата завершения','Пакет записей','Приоритет поручения','Комментарий']){
    const i=at(name),a=val(exact,name),b=val(placeholder,name);
    if(!b)continue;
    const historyDefault=fromHistory&&['Категория','Партнёр / проект','Инициатор поручения','Источник прогноза'].includes(name);
    if(a&&a!==b&&!historyDefault)fail('разные значения поля «'+name+'»; нужна ручная сверка');
    next[i]=typeof placeholder[i]==='string'?mtsWorkloadText_(placeholder[i]):placeholder[i];
  }
  for(const name of ['Дисциплина','Преподаватель'])if(!val(next,name)&&val(placeholder,name))
    next[at(name)]=mtsWorkloadText_(placeholder[at(name)]);
  return next;
}
function mtsWorkloadChunk_(book,sh,s){
  const name=MTS_WORKLOAD.sources[s.source],source=book.getSheetByName(name);
  if(!source)throw Error('Отсутствует исходный лист '+name);
  const last=source.getLastRow();
  if(s.next>last){s.source++;s.next=2;return 0;}
  const width=source.getLastColumn(),h=source.getRange(1,1,1,width).getDisplayValues()[0];
  if(!h.includes('ID записи'))throw Error('Нет ID записи на '+name);
  const count=Math.min(MTS_WORKLOAD.chunk,last-s.next+1),data=source.getRange(s.next,1,count,width).getDisplayValues();
  const master=name==='МТС Записи'?mtsWorkloadMaster_(book):new Map(),index=mtsWorkloadIndex_(sh),items=new Map();
  for(let i=0;i<data.length;i++){
    const item=mtsWorkloadSourceRow_(name,h,data[i],s.next+i,master);
    if(!item)continue;
    if(items.has(item.key))throw Error('Повтор ID в пакете '+name+'; проверьте исходные строки.');
    items.set(item.key,item);
  }
  const updates=[],append=[],coalesced=[],claimed=new Set(),aliases=new Set(),widthOut=MTS_WORKLOAD.headers.length;
  for(const item of items.values()){
    const exact=index.byKey.get(item.key),alias=item.original?index.byLink.get(item.original):undefined;
    if(item.original&&aliases.has(item.original))throw Error('Несколько строк претендуют на одну исходную ссылку: '+name+' строка '+item.number);
    if(item.original)aliases.add(item.original);
    if(alias===0||exact&&alias&&exact!==alias){
      const other=(index.linkRows.get(item.original)||[]).filter(row=>row!==exact);
      if(!exact||other.length!==1||claimed.has(exact)||claimed.has(other[0]))
        throw Error('Неоднозначная привязка исходной ссылки: '+name+' строка '+item.number);
      const old=sh.getRange(exact,1,1,widthOut),pending=sh.getRange(other[0],1,1,widthOut);
      const merged=mtsWorkloadCoalesce_(old.getValues()[0],pending.getValues()[0],item,s.generation);
      // Preserve cell notes as well as manual values. A conflicting note is
      // not silently discarded; the history notes on the exact row stay put.
      const notes=old.getNotes()[0],pendingNotes=pending.getNotes()[0];
      for(let i=0;i<notes.length;i++)if(pendingNotes[i]&&notes[i]&&notes[i]!==pendingNotes[i])
        throw Error('Разные примечания в объединяемых строках: '+name+' строка '+item.number);
      coalesced.push({exact,placeholder:other[0],item,merged,notes:notes.map((v,i)=>v||pendingNotes[i]||'')});
      claimed.add(exact);claimed.add(other[0]);continue;
    }
    const dest=exact||alias;
    if(dest&&claimed.has(dest))throw Error('Несколько строк претендуют на одну запись реестра: '+name+' строка '+item.number);
    if(dest)claimed.add(dest);
    if(dest)updates.push({dest,item});else append.push(mtsWorkloadMerge_(null,item,s.generation));
  }
  // Write the canonical exact ID first. If execution stops before retiring
  // the planned alias, next pass can prove the same local source and finish.
  // Never delete source rows or API history, only an absorbed analytical row.
  for(const x of coalesced){
    const target=sh.getRange(x.exact,1,1,widthOut),old=sh.getRange(x.placeholder,1,1,widthOut);
    const fresh=mtsWorkloadCoalesce_(target.getValues()[0],old.getValues()[0],x.item,s.generation);
    if(JSON.stringify(fresh)!==JSON.stringify(x.merged))throw Error('Строки изменились во время сверки: '+name+' строка '+x.item.number);
    target.setValues([x.merged]).setNotes([x.notes]);SpreadsheetApp.flush();
    const at=mtsWorkloadAt_(MTS_WORKLOAD.headers),written=target.getDisplayValues()[0];
    if(String(written[at('Ключ реестра')])!==x.item.key||String(written[at('ID сессии')])!==x.item.sid||
       String(written[at('Источник данных')])!==x.item.name||Number(written[at('Строка источника')])!==x.item.number)
      throw Error('Не подтверждено сохранение объединённой строки: '+name+' строка '+x.item.number);
    old.clearContent();old.clearNote();
  }
  updates.sort((a,b)=>a.dest-b.dest);
  for(let i=0;i<updates.length;){
    let j=i+1;while(j<updates.length&&updates[j].dest===updates[j-1].dest+1)j++;
    const range=sh.getRange(updates[i].dest,1,j-i,MTS_WORKLOAD.headers.length);
    const old=range.getValues(),v=old.map((r,k)=>mtsWorkloadMerge_(r,updates[i+k].item,s.generation));
    range.setValues(v);i=j;
  }
  if(append.length){
    const first=Math.max(sh.getLastRow()+1,MTS_WORKLOAD.headerRow+1),end=first+append.length-1;
    if(end>sh.getMaxRows())sh.insertRowsAfter(sh.getMaxRows(),end-sh.getMaxRows());
    const range=sh.getRange(first,1,append.length,MTS_WORKLOAD.headers.length);
    range.setNumberFormat('@');range.setValues(append);
  }
  SpreadsheetApp.flush();s.next+=count;s.scanned+=count;s.updated+=updates.length+append.length+coalesced.length;
  return count;
}
function mtsWorkloadSummaryRepair_(book,sh){
  const before=sh.getRange(3,1,5,9).getValues();
  const template=mtsWorkloadBootstrapValues_(typeof book.getSpreadsheetLocale==='function'&&/^ru/i.test(book.getSpreadsheetLocale())?';':',');
  // Recover editable inputs by their labels, even if the user moved a
  // column through the summary. Do not copy stale formula errors.
  for(const r of [3,4]){
    for(let i=0;i<8;i+=2){
      const label=template[r-1][i],at=before[r-3].indexOf(label);
      if(at>=0&&at+1<9)template[r-1][i+1]=before[r-3][at+1];
    }
  }
  for(const r of [6,7]){
    const v=before[r-3][1];if(typeof v==='number'&&v>0)template[r-1][1]=v;
  }
  // Summary is independent of the order of the record columns.
  sh.getRange(3,1,5,9).setValues(template.slice(2,7).map(row=>row.slice(0,9)));
  SpreadsheetApp.flush();
}
function mtsWorkloadRemainingSeconds_(actual,plan){
  const n=Number(String(actual||'').replace(',','.'));
  if(Number.isFinite(n)&&n>0)return {seconds:n,estimated:false};
  const p=mtsWorkloadSeconds_('',plan);
  return {seconds:p||0,estimated:!!p};
}
function mtsWorkloadFinish_(sh,s){
  const h=MTS_WORKLOAD.headers,at=mtsWorkloadAt_(h),first=MTS_WORKLOAD.headerRow+1,n=sh.getLastRow()-first+1;
  let sec=0,unknown=0,stale=0,conflicts=0,estimated=0;
  if(n>0){
    // Summary and stale marker use a few columns only; do not read MP4 URLs.
    const read=k=>sh.getRange(first,at(k)+1,n,1).getDisplayValues().map(x=>x[0]);
    const keys=read('Ключ реестра'),marks=read('Отметка импорта'),source=read('Источник данных'),
      scope=read('Требуется наша конвертация'),status=read('Статус конвертации'),
      durations=read('Длительность записи, с'),plans=read('Плановая длительность'),notes=read('Сверка источника');
    for(let i=0;i<n;i++){
      if(!keys[i])continue;
      if(MTS_WORKLOAD.sources.includes(source[i])&&marks[i]!==s.generation){
        stale++;notes[i]='Не найдено при последнем полном импорте; строка сохранена.';continue;
      }
      if(/^Конфликт/.test(notes[i])){conflicts++;continue;}
      if(source[i]==='История конвертаций МТС'&&marks[i]!==s.generation){
        notes[i]='История: не подтверждено в текущей выборке; строка сохранена.';continue;
      }
      if(source[i]==='MosRasp')continue; // recurring forecast is a separate inflow, never the existing backlog
      if(scope[i]!=='Да'||status[i].toLowerCase()==='completed')continue;
      const d=mtsWorkloadRemainingSeconds_(durations[i],plans[i]);if(d.seconds>0){sec+=d.seconds;if(d.estimated)estimated++;}else unknown++;
    }
    sh.getRange(first,at('Сверка источника')+1,n,1).setValues(notes.map(x=>[x]));
    const range=sh.getRange(MTS_WORKLOAD.headerRow,1,n+1,h.length);
    const filter=sh.getFilter();
    if(!filter)range.createFilter();
    else if(filter.getRange().getLastRow()<range.getLastRow()||filter.getRange().getLastColumn()<h.length){
      const criteria=[];for(let i=1;i<=filter.getRange().getNumColumns();i++)criteria.push(filter.getColumnFilterCriteria(i));
      filter.remove();const next=range.createFilter();criteria.forEach((v,i)=>{if(v)next.setColumnFilterCriteria(i+1,v);});
    }
  }
  sh.getRange(4,6).setValue(Math.round(sec/360)/10);
  sh.getRange(4,8).setValue(unknown);
  sh.getRange(4,6).setNote('Включает плановую длительность '+estimated+' записей без фактической длительности. Не включает неизвестные часы.');
  s.phase='done';s.stale=stale;s.conflicts=conflicts;
  mtsWorkloadSave_(s);
  mtsWorkloadStatusSafe_(sh,'Обновлено: '+Utilities.formatDate(new Date(),'Europe/Moscow','dd.MM.yyyy HH:mm:ss')+
    '; просмотрено '+s.scanned+'; обновлено '+s.updated+'; отсутствуют в источнике '+stale+'; конфликты '+conflicts+
    '. История организации: '+(s.history?.done?(s.history.coverage?.status||'полнота не проверена')+' ('+s.history.from+' — '+s.history.to+')':'не завершена')+'. '+(s.forecast?.status||'MosRasp пока не импортирован')+'.'+
    (s.dashboard?.error?' Обзор нагрузки НЕ обновлён: '+s.dashboard.error+'.':s.dashboard?.skipped?' Обзор нагрузки не обновлён: '+s.dashboard.skipped+'.':'')+
    (s.pdError?' План ПД не обновлён: '+s.pdError+'.':''),s);
}
function mtsWorkloadContinue(){
  const executionDeadline=Date.now()+270000;
  const lock=typeof mtsTrackedScriptLock_==='function'?mtsTrackedScriptLock_("Единый реестр / импорт"):LockService.getScriptLock();
  if(!lock.tryLock(1000)){
    mtsBulkAllCheckClearTrigger_(MTS_WORKLOAD.handler);
    mtsBulkAllCheckSchedule_(MTS_WORKLOAD.handler);return {deferred:true};
  }
  let sh,s;
  try{
    mtsBulkAllCheckClearTrigger_(MTS_WORKLOAD.handler);
    s=mtsWorkloadState_();
    if(!s||s.phase!=='running')return {skipped:true};
    // Yield to operator-confirmed conversion commands only at durable checkpoints.
    // The manual worker still acquires its own ScriptLock before any MTS write.
    const manualPending=()=>typeof mtsManualConversionPending_==='function'&&mtsManualConversionPending_();
    const yieldManual=()=>{
      if(!manualPending())return false;
      s.waitingForManualConversion=true; mtsWorkloadSave_(s);
      mtsBulkAllCheckClearTrigger_(MTS_WORKLOAD.handler);
      mtsBulkAllCheckSchedule_(MTS_WORKLOAD.handler,60000);
      mtsWorkloadStatusSafe_(sh,'Импорт ожидает ручную конвертацию; продолжится автоматически.',s);
      return true;
    };
    if(yieldManual())return s;
    // Arm watchdog BEFORE the first Spreadsheet service call.
    mtsBulkAllCheckSchedule_(MTS_WORKLOAD.handler,360000);
    if(s.waitingForManualConversion){delete s.waitingForManualConversion;mtsWorkloadSave_(s);}
    const book=SpreadsheetApp.openById(s.bookId);
    sh=mtsWorkloadSheet_(book,!s.sheetId);
    if(!sh||s.sheetId&&String(sh.getSheetId())!==s.sheetId)throw Error('Лист реестра изменён.');
    if(!s.sheetId){s.sheetId=String(sh.getSheetId());s.formatPending=true;mtsWorkloadSave_(s);}
    // A previous-generation cursor did not contain account data. Replay the
    // existing read-only import once after upgrade, rather than silently mixing schemas.
    if(s.history&&s.history.version!==MTS_WORK_HISTORY.version){
      s.source=0;s.next=2;s.scanned=0;s.updated=0;s.generation=Utilities.getUuid();
      for(const k of ['history','recordScan','historySummarized','historyTotals','forecast','forecastPending','pd','pdChecked','pdWeekly'])delete s[k];
      s.summaryRepaired=false;mtsWorkloadSave_(s);
    }
    if(yieldManual())return s;
    if(!s.summaryRepaired){mtsWorkloadSummaryRepair_(book,sh);s.summaryRepaired=true;mtsWorkloadSave_(s);}
    if(yieldManual())return s;
    if(s.forecastPending&&!s.forecast){
      mtsWorkloadStatusSafe_(sh,'MosRasp: получение расписания и сопоставление наблюдавшихся занятий',s);
      s.forecast=mtsWfRun_(sh,s,book);s.forecastPending=false;s.retries=0;mtsWorkloadSave_(s);
    }
    if(yieldManual())return s;
    if(s.source<MTS_WORKLOAD.sources.length){
      const started=Date.now();
      do{mtsWorkloadChunk_(book,sh,s);s.retries=0;mtsWorkloadSave_(s);
        if(yieldManual())return s;}
      while(s.source<MTS_WORKLOAD.sources.length&&Date.now()-started<35000);
      mtsWorkloadStatusSafe_(sh,'Импорт: '+(MTS_WORKLOAD.sources[s.source]||'подведение итогов')+
        '; следующая строка '+s.next+'; просмотрено '+s.scanned+'; обновлено '+s.updated,s);
    }
    if(s.source>=MTS_WORKLOAD.sources.length){
      if(!s.history?.done){
        const h=mtsWorkHistoryInit_(s);
        mtsWorkloadSave_(s);
        mtsWorkloadStatusSafe_(sh,'История МТС: '+h.from+' — '+h.to+'; страница '+h.page+'; получено '+h.seen,s);
        const began=Date.now(),accounts=mtsWorkHistoryAccounts_(book,sh);
        if(yieldManual())return s;
        do{mtsWorkHistoryPage_(sh,s,book,accounts);s.retries=0;mtsWorkloadSave_(s);
          if(yieldManual())return s;}
        while(!h.done&&Date.now()-began<25000);
        mtsWorkloadStatusSafe_(sh,'История МТС: '+h.from+' — '+h.to+'; '+(h.done?'завершена':'страница '+h.page)+'; получено '+h.seen,s);
      }
      if(s.history?.done&&!s.recordScan?.done&&Date.now()<executionDeadline-10000){
        const accounts=mtsWorkHistoryAccounts_(book,sh);
        mtsWorkloadStatusSafe_(sh,'Онлайн-записи МТС: '+s.history.from+' — '+s.history.to+'; получено '+(s.recordScan?.seen||0),s);
        if(yieldManual())return s;
        // A 500-record page can itself take minutes. Probe no more often
        // than every five seconds; write the consumed part before yielding.
        let nextProbe=0;
        const shouldYield=()=>{
          if(Date.now()<nextProbe)return false;
          nextProbe=Date.now()+5000;return manualPending();
        };
        do{mtsWrPage_(sh,s,accounts,executionDeadline-10000,shouldYield);s.retries=0;mtsWorkloadSave_(s);
          if(yieldManual())return s;
          mtsWorkloadStatusSafe_(sh,'Онлайн-записи МТС: '+s.history.from+' — '+s.history.to+'; получено '+s.recordScan.seen,s);}
        while(!s.recordScan.done&&Date.now()<executionDeadline-10000);
      }
      if(s.history?.done&&s.recordScan?.done&&Date.now()<executionDeadline-45000){
        if(yieldManual())return s;
        if(!s.historySummarized){mtsWorkHistorySummary_(sh,s,book);s.historySummarized=true;mtsWorkloadSave_(s);}
        if(yieldManual())return s;
        // Give the schedule fetch/parse a separate execution budget.
        // Existing local and history data are already checkpointed.
        if(!s.forecast){
          s.forecastPending=true;mtsWorkloadSave_(s);
          mtsWorkloadStatusSafe_(sh,'История и онлайн-записи собраны; следующий этап — расписание MosRasp',s);
        }else{
          mtsWfSummary_(sh,s.forecast);
          if(!s.pdChecked){
            mtsWorkloadStatusSafe_(sh,'Чтение актуального плана ПД',s);
            try{s.pd=mtsWfPdPlan_(book);}catch(e){s.pd=null;s.pdError=String(e.message||e).replace(/https?:\/\/\S+/g,'[URL]').slice(0,200);}
            s.pdChecked=true;mtsWorkloadSave_(s);
          }
          if(yieldManual())return s;
          mtsWorkloadStatusSafe_(sh,'Итоговые расчёты нагрузки и обновление обзора',s);
          mtsWfPdSummary_(sh,s.pd);
          s.pdWeekly=mtsWfPdWeeklySummary_(book,sh,s.pd);
          if(yieldManual())return s;
          if(s.formatPending){mtsWorkloadFormat_(sh);s.formatPending=false;mtsWorkloadSave_(s);}
          if(yieldManual())return s;
          // Dashboard refresh is a secondary read-only reporting step; do not
          // fail an otherwise complete registry import if dashboard is edited.
          try{s.dashboard=mtsWorkloadDashboardRefresh_(book,sh,s);}
          catch(e){s.dashboard={error:String(e.message||e).replace(/https?:\/\/\S+/g,'[URL]').slice(0,200)};
            try{const dash=book.getSheetByName('МТС Нагрузка');if(dash&&dash.getRange(1,1).getDisplayValue()===MTS_WD.marker)
              dash.getRange(2,1).setValue('Не удалось обновить снимок; проверьте прежние данные: '+s.dashboard.error);}catch(_){}}
          mtsWorkloadDisplayHeaders_(sh);
          mtsWorkloadCompactRows_(sh,MTS_WORKLOAD.headerRow+1,Math.max(0,sh.getLastRow()-MTS_WORKLOAD.headerRow));
          mtsWorkloadFinish_(sh,s);
        }
      }
    }
    mtsBulkAllCheckClearTrigger_(MTS_WORKLOAD.handler);
    if(s.phase==='running')mtsBulkAllCheckSchedule_(MTS_WORKLOAD.handler,60000);
    return s;
  }catch(e){
    if(!s)throw e;
    const note=mtsWorkloadText_(String(e.message||e).replace(/https?:\/\/\S+/g,'[URL]').slice(0,250));
    // Reload last checkpoint, not a cursor partially advanced in memory.
    s=mtsWorkloadState_()||s;
    s.error=note;
    const attempts=(Number(s.retries)||0)+1;
    s.retries=attempts;
    if(mtsWorkloadTransient_(e)&&attempts<=6){
      s.phase='running';mtsWorkloadSave_(s);
      mtsBulkAllCheckClearTrigger_(MTS_WORKLOAD.handler);
      mtsBulkAllCheckSchedule_(MTS_WORKLOAD.handler,Math.min(600000,60000*Math.pow(2,attempts-1)));
      mtsWorkloadStatusSafe_(sh,'Временная ошибка: '+note+'; автоматический повтор '+attempts+'/6.',s);
      return s;
    }
    if(s.forecastPending&&!s.forecast){
      s.forecast={status:'MosRasp: прогноз не получен',error:note,own:null,external:null};s.forecastPending=false;s.retries=0;
      mtsWorkloadSave_(s);mtsBulkAllCheckClearTrigger_(MTS_WORKLOAD.handler);mtsBulkAllCheckSchedule_(MTS_WORKLOAD.handler,60000);
      mtsWorkloadStatusSafe_(sh,'MosRasp: '+note+'; сохранены данные реестра, прогноз не подтверждён.',s);return s;
    }
    s.phase='error';mtsWorkloadSave_(s);
    mtsBulkAllCheckClearTrigger_(MTS_WORKLOAD.handler);
    mtsWorkloadStatusSafe_(sh,'Импорт прерван: '+note+'; повторите команду обновления.',s);
    return s;
  }finally{lock.releaseLock();}
}
/** Explicit refresh uses today's Moscow history window. Only a genuinely
 * active job for that same day may be continued. A failed, finished, legacy
 * or outdated job must not silently return an old reporting period.
 * The import is an upsert; a fresh generation does not clear registry rows
 * or editable assumptions. Automatic retries still use their checkpoint.
 */
function mtsWorkloadRefreshState_(prior,bookId,today,newGeneration){
  if(prior?.phase==='running'&&prior.bookId===bookId&&prior.requestedDay===today&&
     (!prior.history||prior.history.to===today))return prior;
  return {bookId,sheetId:'',source:0,next:2,
    generation:newGeneration(),requestedDay:today,phase:'running',scanned:0,updated:0,retries:0};
}
function mtsWorkloadFromMenu(){
  const book=SpreadsheetApp.getActiveSpreadsheet(),bookId=book.getId(),lock=typeof mtsTrackedScriptLock_==='function'?mtsTrackedScriptLock_("Прогноз нагрузки / запуск"):LockService.getScriptLock();
  if(!lock.tryLock(1000))throw Error('Другая операция выполняется. Запрос обновления прогноза не принят; повторите команду.');
  try{
    const today=Utilities.formatDate(new Date(),'Europe/Moscow','yyyy-MM-dd');
    const s=mtsWorkloadRefreshState_(mtsWorkloadState_(),bookId,today,()=>Utilities.getUuid());
    // Commit request and continuation before any sheet creation or formatting.
    mtsWorkloadSave_(s);
    mtsBulkAllCheckSchedule_(MTS_WORKLOAD.handler,60000);
  }finally{lock.releaseLock();}
  return mtsWorkloadContinue();
}
