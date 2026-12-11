/** Read-only import of commissioned defense schedules from explicitly listed
 * Google spreadsheets. No student roster is copied. A durable per-tab cursor
 * and exact canonical meeting link make repeated imports safe.
 */
const MTS_COM_SCHEDULE=Object.freeze({
  source:'Комиссионные 2026-2027',target:'Комиссионные записи',
  key:'MTS_COM_SCHEDULE_JOB_V1',handler:'mtsCommissionScheduleContinue',
  paused:'MTS_COM_SCHEDULE_PAUSED_V1',package:'Комиссионные 2026-2027',
  fields:['Комиссия: источник графика','Комиссия: плановая дата','Комиссия: начало','Комиссия: окончание',
    'Комиссия: длительность, с','Комиссия: запрос обработки','Комиссия: следующая проверка UTC',
    'Комиссия: попыток поиска','Пакет записей','Инициатор поручения'],
  batch:100
});
function mtsComScheduleUrl_(raw){
  let s=String(raw||'').trim();
  // Some pasted VK chat links are wrapped in a redirect. Decode its explicit
  // destination locally; never follow the redirect or accept other hosts.
  const wrap=/^https:\/\/(?:vk\.ru|vk\.com)\/away\.php\?([^#]+)$/i.exec(s);
  if(wrap){const m=/(?:^|&)to=([^&]+)/.exec(wrap[1]);if(!m)return '';try{s=decodeURIComponent(m[1]);}catch(_){return '';}}
  return s;
}
function mtsComScheduleCellUrls_(display,rich,formula){
  const values=[String(display||'')];
  if(rich){const url=rich.getLinkUrl();if(url)values.push(url);
    for(const run of rich.getRuns()){const l=run.getLinkUrl();if(l)values.push(l);}}
  const fm=/^=HYPERLINK\(\s*"([^"]+)"\s*[,;]/i.exec(String(formula||''));
  if(fm)values.push(fm[1]);
  return [...new Set(values.flatMap(value=>{
    const tokens=String(value).match(/https:\/\/[^\s<>"']+/gi)||[];
    return tokens.map(x=>mtsComScheduleUrl_(x.replace(/[),.;]+$/,''))).filter(Boolean);
  }))];
}
function mtsComScheduleDocs_(sh){
  if(!sh||sh.getLastRow()<1)throw Error('Нет списка графиков «'+MTS_COM_SCHEDULE.source+'».');
  const range=sh.getRange(1,1,sh.getLastRow(),1),
    text=range.getDisplayValues(),rich=range.getRichTextValues(),formula=range.getFormulas(),ids=new Set();
  for(let i=0;i<text.length;i++)for(const u of mtsComScheduleCellUrls_(text[i][0],rich[i][0],formula[i][0])){
    const m=/^https:\/\/docs\.google\.com\/spreadsheets\/d\/([\w-]+)(?:\/|$)/i.exec(u);
    if(m)ids.add(m[1]);
  }
  if(!ids.size)throw Error('В столбце A нет ссылок на Google-таблицы.');
  return [...ids];
}
function mtsComScheduleMeeting_(raw){
  const m=/^https:\/\/(?:my\.mts-link\.ru|events\.webinar\.ru)\/(?:j\/)?([\w.-]+)\/([1-9]\d*)(?:\/session\/([1-9]\d*))?\/?(?:[?#][^\s]*)?$/i.exec(String(raw||''));
  return m?'https://'+(String(raw).toLowerCase().includes('events.webinar.ru/')?'events.webinar.ru':'my.mts-link.ru')+'/j/'+m[1]+'/'+m[2]+(m[3]?'/session/'+m[3]:''):'';
}
function mtsComScheduleDay_(v){
  const m=/^(\d{1,2})\.(\d{1,2})\.(20\d{2})$/.exec(String(v||'').trim());
  if(!m)return '';
  const day=m[3]+'-'+m[2].padStart(2,'0')+'-'+m[1].padStart(2,'0'),ms=Date.parse(day+'T00:00:00Z');
  return Number.isFinite(ms)&&new Date(ms).toISOString().slice(0,10)===day?day:'';
}
function mtsComScheduleSlot_(label){
  const n=/^\s*Ссылка\s+на\s+итоговую\s+аттестацию[\s\S]*?(\d{1,2})[:.](\d{2})\s*(?:до|[-–—])\s*(\d{1,2})[:.](\d{2})/i.exec(String(label||''));
  if(!n)return null;
  const [a,b,c,d]=n.slice(1).map(Number),start=a*60+b,end=c*60+d;
  if(a>23||c>23||b>59||d>59||end<=start)return null;
  return {start:String(a).padStart(2,'0')+':'+n[2],end:String(c).padStart(2,'0')+':'+n[4],seconds:(end-start)*60};
}
function mtsComScheduleRows_(values,urls,dates,base,loc){
  const found=[],issues=[];
  for(let i=0;i<values.length;i++){
    const row=values[i];
    for(let j=0;j<row.length;j++){
      if(!/^\s*ссылка\s+на\s+итоговую\s+аттестацию/i.test(String(row[j]||'')))continue;
      const slot=mtsComScheduleSlot_(row[j]),day=mtsComScheduleDay_(dates[j]);
      // Each commission block begins at its date/label column. The next
      // block's label is a hard boundary; never collect a neighbour's link.
      let end=Math.min(row.length,j+5);
      for(let k=j+1;k<end;k++)if(/^\s*ссылка\s+на\s+итоговую\s+аттестацию/i.test(String(row[k]||''))){end=k;break;}
      const links=new Set();
      for(let k=j;k<end;k++)for(const u of urls[i][k]||[]){const x=mtsComScheduleMeeting_(u);if(x)links.add(x);}
      if(!links.size)continue;
      if(!slot||!day||links.size!==1){issues.push(loc+'!'+(base+i)+': неоднозначные дата, время или ссылка.');continue;}
      found.push({link:[...links][0],day,...slot,source:loc+'&range='+mtsRoomsColLetter_(j+1)+(base+i)});
    }
  }
  return {found,issues};
}
function mtsComScheduleColumns_(sh){
  let cols=mtsRecColumns_(sh);
  for(const name of MTS_COM_SCHEDULE.fields){
    if(cols[mtsRoomsNormalize_(name)])continue;
    mtsRoomsAddColumn_(sh,name);
    sh.getRange(1,sh.getLastColumn()).setFontWeight('bold');
    cols=mtsRecColumns_(sh);
  }
  if(!cols[mtsRoomsNormalize_('МТС: исходная ссылка')])throw Error('Нет исходных ссылок на комиссионном листе.');
  return cols;
}
function mtsComScheduleAppend_(sh,items,cols,s){
  const width=sh.getLastColumn(),linkCol=cols[mtsRoomsNormalize_('МТС: исходная ссылка')],existing=new Map();
  if(sh.getLastRow()>1){
    const data=sh.getRange(2,linkCol,sh.getLastRow()-1,1).getDisplayValues();
    for(let i=0;i<data.length;i++){const key=mtsCommissionLinkKey_(data[i][0]);if(key)existing.set(key,existing.has(key)?0:i+2);}
  }
  const append=[];
  for(const item of items){
    const key=mtsCommissionLinkKey_(item.link);
    if(!key)continue;
    if(existing.has(key)){
      const row=existing.get(key);s.duplicates++;
      // A repeated source link is not a new job. Do not overwrite any old
      // assignment or automatically adopt a different scheduled interval.
      if(row&&row>0){
        const c=mtsRecContext_(sh,row);
        const date=mtsRecRetryOptional_(c,'Комиссия: плановая дата'),start=mtsRecRetryOptional_(c,'Комиссия: начало'),end=mtsRecRetryOptional_(c,'Комиссия: окончание');
        if(date&&(date!==item.day||start!==item.start||end!==item.end)){
          c.set('Комиссия: запрос обработки','');s.conflicts++;
          c.set('Статус поиска записи','Требует проверки: одна ссылка в разных интервалах');
        }
      }
      continue;
    }
    const row=Array(width).fill(''),put=(name,value)=>{const i=cols[mtsRoomsNormalize_(name)];if(i)row[i-1]=value;};
    put('МТС: исходная ссылка',item.link);put('Комиссия: источник графика',item.source);
    put('Комиссия: плановая дата',item.day);put('Комиссия: начало',item.start);put('Комиссия: окончание',item.end);
    put('Комиссия: длительность, с',item.seconds);put('Комиссия: запрос обработки',item.link);
    put('Пакет записей',MTS_COM_SCHEDULE.package);put('Инициатор поручения','Екатерина Сергеевна');
    put('Статус поиска записи','Ожидается поиск записи');
    // No fabricated recording title, teacher, factual timestamp or MP4.
    append.push(row);existing.set(key,-1);
  }
  if(append.length){
    const first=sh.getLastRow()+1,end=first+append.length-1;
    if(end>sh.getMaxRows())sh.insertRowsAfter(sh.getMaxRows(),end-sh.getMaxRows());
    const range=sh.getRange(first,1,append.length,width);
    range.setNumberFormat('@');range.setValues(append);SpreadsheetApp.flush();
  }
  s.added+=append.length;
}
function mtsComScheduleSave_(s){PropertiesService.getScriptProperties().setProperty(MTS_COM_SCHEDULE.key,JSON.stringify(s));}
function mtsComScheduleState_(){return JSON.parse(PropertiesService.getScriptProperties().getProperty(MTS_COM_SCHEDULE.key)||'null');}
function mtsComScheduleImportStep_(book,s){
  const source=book.getSheetByName(MTS_COM_SCHEDULE.source),target=book.getSheetByName(MTS_COM_SCHEDULE.target);
  if(!source||!target||String(source.getSheetId())!==s.sourceId||String(target.getSheetId())!==s.targetId)throw Error('Исходный или целевой лист изменился.');
  const ids=mtsComScheduleDocs_(source);
  if(JSON.stringify(ids)!==JSON.stringify(s.ids))throw Error('Список графиков изменился; начните новый импорт.');
  if(s.doc>=ids.length){s.phase='done';return;}
  const doc=SpreadsheetApp.openById(ids[s.doc]),tabs=doc.getSheets();
  if(s.tab>=tabs.length){s.doc++;s.tab=0;s.next=1;s.tabId='';return;}
  const tab=tabs[s.tab],tabId=String(tab.getSheetId());
  if(s.tabId&&s.tabId!==tabId)throw Error('Вкладки графика изменились; повторите импорт.');
  s.tabId=tabId;
  const last=tab.getLastRow(),width=tab.getLastColumn();
  if(s.next>last||!width){s.tabs++;s.tab++;s.next=1;s.tabId='';return;}
  const count=Math.min(MTS_COM_SCHEDULE.batch,last-s.next+1),range=tab.getRange(s.next,1,count,width),
    values=range.getDisplayValues(),rich=range.getRichTextValues(),formulas=range.getFormulas();
  const dates=tab.getRange(2,1,1,width).getDisplayValues()[0];
  const urls=values.map((row,i)=>row.map((v,j)=>mtsComScheduleCellUrls_(v,rich[i][j],formulas[i][j])));
  const loc='https://docs.google.com/spreadsheets/d/'+ids[s.doc]+'/edit#gid='+tabId;
  const result=mtsComScheduleRows_(values,urls,dates,s.next,loc);
  const cols=mtsComScheduleColumns_(target);
  // Detect same-link conflicting intervals before append in this batch.
  const unique=new Map(),conflicts=new Set();
  for(const item of result.found){const key=mtsCommissionLinkKey_(item.link),old=unique.get(key);
    if(old){s.duplicates++;if(old.day!==item.day||old.start!==item.start||old.end!==item.end)conflicts.add(key);}
    else unique.set(key,item);}
  s.conflicts+=conflicts.size;
  mtsComScheduleAppend_(target,[...unique].filter(([k])=>!conflicts.has(k)).map(([,v])=>v),cols,s);
  s.issues+=result.issues.length;s.next+=count;
}
function mtsCommissionScheduleContinue(){
  const lock=typeof mtsTrackedScriptLock_==='function'?mtsTrackedScriptLock_("Импорт графика комиссий / продолжение"):LockService.getScriptLock();
  if(!lock.tryLock(1000)){mtsBulkAllCheckClearTrigger_(MTS_COM_SCHEDULE.handler);mtsBulkAllCheckSchedule_(MTS_COM_SCHEDULE.handler);return {deferred:true};}
  try{
    mtsBulkAllCheckClearTrigger_(MTS_COM_SCHEDULE.handler);
    const s=mtsComScheduleState_();if(!s||s.phase!=='running')return {skipped:true};
    mtsBulkAllCheckSchedule_(MTS_COM_SCHEDULE.handler,360000);
    const started=Date.now(),book=SpreadsheetApp.openById(s.bookId);
    try{
      do{mtsComScheduleImportStep_(book,s);mtsComScheduleSave_(s);}
      while(s.phase==='running'&&Date.now()-started<35000);
    }catch(e){s.phase='error';s.error=mtsArchiveMetaError_(e);mtsComScheduleSave_(s);}
    mtsBulkAllCheckClearTrigger_(MTS_COM_SCHEDULE.handler);
    if(s.phase==='running')mtsBulkAllCheckSchedule_(MTS_COM_SCHEDULE.handler);
    if(typeof mtsAuditWrite_==='function')mtsAuditWrite_(new Date(),'commission-schedules','Импорт графиков',s.phase,
      'Документов '+s.doc+'/'+s.ids.length+'; вкладок '+s.tabs+'; добавлено '+s.added+'; повторы '+s.duplicates+'; конфликты '+s.conflicts+'; неоднозначные '+s.issues+(s.error?'; '+s.error:''),
      'Комиссионные записи','','','Графики 2026-2027');
    return s;
  }finally{lock.releaseLock();}
}
function mtsCommissionScheduleFromMenu(){
  const book=SpreadsheetApp.getActiveSpreadsheet(),ui=SpreadsheetApp.getUi(),
    source=book.getSheetByName(MTS_COM_SCHEDULE.source),target=book.getSheetByName(MTS_COM_SCHEDULE.target),ids=mtsComScheduleDocs_(source);
  if(!target)throw Error('Нет листа «Комиссионные записи».');
  if(ui.alert('Импорт графиков комиссий',
    'Таблиц: '+ids.length+'. Добавить уникальные ссылки, даты и интервалы в существующий комиссионный лист? После завершения защиты разрешить поиск и конвертацию найденной записи. Исходные графики не изменяются; выгрузка на Яндекс требует отдельного запроса.',
    ui.ButtonSet.YES_NO)!==ui.Button.YES)return {aborted:true};
  const lock=typeof mtsTrackedScriptLock_==='function'?mtsTrackedScriptLock_("Импорт графика комиссий / запуск"):LockService.getScriptLock();
  if(!lock.tryLock(1000))throw Error('Общая операция занята; импорт ещё не зарегистрирован.');
  try{
    let s=mtsComScheduleState_();
    if(s&&['running','error'].includes(s.phase)&&s.bookId===book.getId()&&JSON.stringify(s.ids)===JSON.stringify(ids)){
      s.phase='running';delete s.error;
    }else s={bookId:book.getId(),sourceId:String(source.getSheetId()),targetId:String(target.getSheetId()),ids,
      doc:0,tab:0,tabId:'',next:1,tabs:0,added:0,duplicates:0,conflicts:0,issues:0,phase:'running'};
    mtsComScheduleSave_(s);
    PropertiesService.getScriptProperties().deleteProperty(MTS_COM_SCHEDULE.paused);
    mtsBulkAllCheckSchedule_(MTS_COM_SCHEDULE.handler);
  }finally{lock.releaseLock();}
  book.setActiveSheet(target);
  return mtsCommissionScheduleContinue();
}
function mtsComScheduleEndMs_(get){
  const date=get('Комиссия: плановая дата'),end=get('Комиссия: окончание');
  if(!/^\d{4}-\d{2}-\d{2}$/.test(date)||!/^\d{2}:\d{2}$/.test(end))return NaN;
  return Date.parse(date+'T'+end+':00+03:00')+30*60000;
}
function mtsComSchedulePeriod_(c){
  const day=mtsRecRetryOptional_(c,'Комиссия: плановая дата');
  if(!/^\d{4}-\d{2}-\d{2}$/.test(day))return null;
  const ms=Date.parse(day+'T00:00:00Z');
  if(!Number.isFinite(ms)||new Date(ms).toISOString().slice(0,10)!==day)return null;
  return {from:new Date(ms-86400000).toISOString().slice(0,10),to:new Date(ms+86400000).toISOString().slice(0,10)};
}
function mtsComScheduleDue_(get,now){
  const link=get('МТС: исходная ссылка'),approved=get('Комиссия: запрос обработки');
  if(!approved||approved!==link||!mtsComScheduleMeeting_(link))return false;
  const due=mtsComScheduleEndMs_(get);
  if(!Number.isFinite(due)||now<due)return false;
  const state=get('Статус конвертации').toLowerCase(),id=get('ID конвертации');
  if(mtsCommissionTerminal_(state)||/^ошибка запуска|^запрос отправлен/i.test(state)&&!id)return false;
  const next=Date.parse(get('Комиссия: следующая проверка UTC'));
  if(Number.isFinite(next)&&now<next)return false;
  return true;
}
function mtsComSchedulePendingRows_(book){
  if(PropertiesService.getScriptProperties().getProperty(MTS_COM_SCHEDULE.paused)==='true')return [];
  const job=mtsComScheduleState_();if(job&&job.phase!=='done')return [];
  const sh=book.getSheetByName(MTS_COM_SCHEDULE.target);if(!sh||sh.getLastRow()<2)return [];
  const cols=mtsRecColumns_(sh),at=name=>(cols[mtsRoomsNormalize_(name)]||0)-1;
  if(at('Комиссия: запрос обработки')<0)return [];
  const data=sh.getRange(2,1,sh.getLastRow()-1,sh.getLastColumn()).getDisplayValues(),now=Date.now(),rows=[];
  for(let i=0;i<data.length;i++){
    const get=name=>String(data[i][at(name)]||'').trim();
    if(mtsComScheduleDue_(get,now))rows.push({row:i+2,link:get('МТС: исходная ссылка'),active:!!get('ID конвертации'),found:!!get('ID записи'),next:Date.parse(get('Комиссия: следующая проверка UTC'))||0});
  }
  return rows.sort((a,b)=>a.next-b.next||Number(b.active)-Number(a.active)||Number(b.found)-Number(a.found)||a.row-b.row);
}
function mtsComSchedulePoll_(book,deadline){
  if(typeof mtsPriorityActive_==='function'&&mtsPriorityActive_())return {skipped:true};
  if(Date.now()>deadline-60000)return {skipped:true};
  const state=mtsComScheduleState_();
  if(state&&state.phase!=='done')return {skipped:true}; // finish extraction, including conflict checks, before processing
  const rows=mtsComSchedulePendingRows_(book),sh=book.getSheetByName(MTS_COM_SCHEDULE.target);
  if(!rows.length)return {skipped:true};
  // Existing guarded conversion path, a short slice of the existing poll.
  // Never register hundreds of source links in one ScriptProperty.
  const row=rows[0],c=mtsRecContext_(sh,row.row);
  if(!mtsComScheduleDue_(name=>mtsRecRetryOptional_(c,name),Date.now()))return {skipped:true};
  const result=mtsCommissionPass_(book,sh,[row],'convert');
  const after=mtsRecContext_(sh,row.row),id=after.get('ID конвертации');
  let attempts=Number(mtsRecRetryOptional_(after,'Комиссия: попыток поиска'))||0;
  if(!id&&result.errors.length){attempts++;after.set('Комиссия: попыток поиска',attempts);}
  const delay=id?10*60000:result.errors.length?Math.min(24*60,60*Math.pow(2,Math.min(5,attempts-1)))*60000:10*60000;
  after.set('Комиссия: следующая проверка UTC',new Date(Date.now()+delay).toISOString());
  return result.stats;
}
