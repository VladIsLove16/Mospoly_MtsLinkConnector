/** Read a partner's DOCX report, preserve date-level yellow markup, compare
 * with existing registers and optionally GET /records. Never start conversion. */
const MTS_REPORT_DOCX=Object.freeze({limit:500,maxPages:20,maxMs:90000,maxBytes:2000000,maxExpanded:12000000,
  sources:[['МТС Записи',1],['МТС Архив записей',1],['Комиссионные записи',1],['МТС Единый реестр записей',9]],
  exact:'Совпадение по реквизитам',candidate:'Кандидат — проверить',missing:'Не найдено в проверенных источниках'});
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
  let s='',marks=[];for(const r of runs){s+=r.text;for(let i=0;i<r.text.length;i++)marks.push(r.yellow);}
  return Array.from(s.matchAll(/\d{2}\.\d{2}\.\d{4}/g),m=>({date:mtsReportDate_(m[0]),yellow:marks.slice(m.index,m.index+m[0].length).some(Boolean)}));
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
    const visit=(x,yellow)=>{
      const name=x.getName();
      if(name==='r'){const h=x.getChild('rPr',ns)?.getChild('highlight',ns);yellow=h?.getAttribute('val',ns)?.getValue()==='yellow';}
      if(name==='t'){out.push({text:x.getText(),yellow});return;}
      if(['br','cr','tab'].includes(name)){out.push({text:name==='tab'?' ':'\n',yellow});return;}
      if(name==='rPr'||name==='pPr'||name==='tcPr')return;
      for(const child of x.getChildren())visit(child,yellow);
      if(name==='p')out.push({text:'\n',yellow:false});
    };
    visit(e,false);return out;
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
function mtsReportMatch_(p,records,sessions){
  const out=[],summary=[],exactIds=new Set();let exact=0,candidate=0,missing=0,yellow=0;
  for(const r of p.rows){
    let a=0,b=0,c=0,y=0;
    for(const d of r.dates){
      const same=records.filter(x=>x.day===d.date),eq=x=>mtsReportNorm_(x.teacher)===mtsReportNorm_(r.teacher)&&mtsReportNorm_(x.subject)===mtsReportNorm_(r.subject);
      const matches=same.filter(x=>eq(x)&&!x.sessionOnly&&/^https?:\/\//i.test(x.link));
      const possible=same.filter(x=>!matches.includes(x)&&(eq(x)||mtsReportNorm_(x.teacher)===mtsReportNorm_(r.teacher)||sessions.get(x.sid)?.some(eq)));
      let selected=matches.length?matches:possible,result;
      if(matches.length){a++;exact++;matches.forEach(x=>exactIds.add(x.id));result=MTS_REPORT_DOCX.exact;}
      else if(possible.length){b++;candidate++;result=MTS_REPORT_DOCX.candidate;}
      else{c++;missing++;result=MTS_REPORT_DOCX.missing;selected=[{}];}
      if(d.yellow){y++;yellow++;}
      for(const x of selected)out.push([r.n,r.teacher,r.subject,d.date,result,d.yellow?'Да':'Нет',x.id||'',x.link||'',x.teacher||'',x.subject||'',x.date||'',x.duration||'',x.status||'',x.yd||'',x.source||'',r.note]);
    }
    summary.push([r.n,r.teacher,r.subject,r.hours,r.dates.length,a,b,c,y,r.note]);
  }
  return {out,summary,exact,candidate,missing,yellow,ids:exactIds.size};
}
function mtsReportSessions_(book){
  const sh=book.getSheetByName('ППС и расписание'),map=new Map(),names=new Set();
  if(!sh||sh.getLastRow()<2)return {map,names};
  const h=sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0].map(mtsReportNorm_),ix=k=>h.indexOf(k);
  if(['преподаватель','дисциплина','ссылка'].some(k=>ix(k)<0)||(ix('партнер')<0&&ix('партнёр')<0))throw Error('Не найдены поля ППС.');
  for(const r of sh.getRange(2,1,sh.getLastRow()-1,h.length).getDisplayValues()){
    if(mtsReportNorm_(r[ix('партнер')]||r[ix('партнёр')])!=='ртк ит')continue;
    const teacher=r[ix('преподаватель')],subject=r[ix('дисциплина')],sid=/\/session\/(\d+)/.exec(r[ix('ссылка')]||'')?.[1];
    if(teacher&&teacher!=='-')names.add(mtsReportNorm_(teacher));
    if(sid){const a=map.get(sid)||[];a.push({teacher,subject});map.set(sid,a);}
  }return {map,names};
}
function mtsReportApi_(p,records,sessions){
  const deadline=Date.now()+MTS_REPORT_DOCX.maxMs;let added=0,previous='';
  for(let page=0;page<MTS_REPORT_DOCX.maxPages&&Date.now()<deadline;page++){
    const items=mtsRoomsItems_(mtsRoomsApi_('get','records?from='+encodeURIComponent(p.from+' 00:00:00')+'&to='+encodeURIComponent(p.to+' 23:59:59')+'&limit='+MTS_REPORT_DOCX.limit+'&offset='+(page*MTS_REPORT_DOCX.limit),undefined,{retry429:false}));
    if(items.length>MTS_REPORT_DOCX.limit)throw Error('API превышает размер страницы.');
    const finger=items.map(x=>String(x.id||'')).join(',');
    if(items.length&&finger===previous)throw Error('API повторил страницу; полнота не подтверждена.');
    previous=finger;
    for(const x of items){
      const id=String(x.id||''),sid=String(x.eventSession?.id||''),date=String(x.createAt||x.createdAt||''),day=mtsWorkHistoryLocalDay_(date),m=sessions.get(sid);
      if(!/^\d+$/.test(id)||!day||day<p.from||day>p.to||!m?.length)continue;
      const link=mtsRecSpecificViewerUrl_(x),existing=records.get(id);
      // API record is attributed only through a registered unambiguous meeting.
      if(m.length!==1)continue;
      const z=m[0],source={id,sid,day,date,teacher:z.teacher,subject:z.subject,link,duration:x.duration?mtsRecDurationText_(x.duration):'',status:'Не проверено',sessionOnly:true,source:'МТС API · ID сессии '+sid};
      if(existing){if(!existing.link&&link)existing.link=link;continue;}
      records.set(id,source);added++;
    }
    if(items.length<MTS_REPORT_DOCX.limit)return {complete:true,added};
  }
  return {complete:false,added};
}
function mtsReportWrite_(book,p,m,fileName,coverage,master){
  const name='РТК ИТ — сверка '+p.from.slice(0,7)+' '+Utilities.formatDate(new Date(),'Europe/Moscow','MMdd-HHmmss')+' '+Utilities.getUuid().slice(0,5);
  const rows=[['Сверка отчёта РТК ИТ',fileName,p.from+' — '+p.to],
    ['Преподавателей',new Set(p.rows.map(r=>mtsReportNorm_(r.teacher))).size,'Строк',p.rows.length,'Акад. часов',p.hours,'Дат',p.dateCount],
    ['Совпало',m.exact,'Кандидаты',m.candidate,'Не найдено',m.missing,'Жёлтых дат',m.yellow,'Уникальных ID',m.ids],
    ['Проверка API',coverage,'Совпадение не подтверждает полноту видеозаписи или воспроизведение.'],
    ['№','ФИО по справке','Дисциплина по справке','Дата занятия','Результат сверки','Жёлтым в DOCX','ID записи','Ссылка на запись МТС','ФИО в источнике','Дисциплина в источнике','Дата записи','Длительность видео','Статус MP4','Яндекс','Источник','Примечание'],...m.out];
  const sh=book.insertSheet(name),width=16,n=rows.length;
  if(sh.getMaxColumns()<width)sh.insertColumnsAfter(sh.getMaxColumns(),width-sh.getMaxColumns());
  if(sh.getMaxRows()<n)sh.insertRowsAfter(sh.getMaxRows(),n-sh.getMaxRows());
  const safe=v=>typeof v==='string'&&/^[=+\-@]/.test(v)?"'"+v:v;
  sh.getRange(1,1,n,width).setNumberFormat('@').setValues(rows.map(r=>Array.from({length:width},(_,i)=>safe(r[i]??'')))).setWrap(true);
  sh.getRange(5,1,1,width).setFontWeight('bold').setBackground('#e4ebf3');sh.setFrozenRows(5);
  sh.getRange(5,1,n-4,width).createFilter();
  const widths=[65,210,310,110,220,110,125,350,210,260,150,110,130,130,180,200];
  widths.forEach((w,i)=>sh.setColumnWidth(i+1,w));
  const colors=m.out.map(r=>[r[5]==='Да'?'#fff176':'#ffffff']);if(colors.length)sh.getRange(6,6,colors.length,1).setBackgrounds(colors);
  const ss=[['Сводка по дисциплинам'],['№','ФИО','Дисциплина','Ак. ч','Дат','Совпало','Кандидаты','Не найдено','Жёлтых дат','Примечание'],...m.summary];
  if(sh.getMaxColumns()<27)sh.insertColumnsAfter(sh.getMaxColumns(),27-sh.getMaxColumns());
  sh.getRange(5,18,ss.length,10).setNumberFormat('@').setValues(ss.map(r=>Array.from({length:10},(_,i)=>safe(r[i]??'')))).setWrap(true);
  sh.getRange(6,18,1,10).setFontWeight('bold').setBackground('#e4ebf3');
  const absent=[...new Set(p.rows.filter(r=>!master.names.has(mtsReportNorm_(r.teacher))).map(r=>r.teacher))];
  sh.getRange(3,12).setValue('Нет точного ФИО в ППС: '+absent.length).setNote(absent.join('\n'));
  book.setActiveSheet(sh);return {name,exact:m.exact,candidate:m.candidate,missing:m.missing,yellow:m.yellow,coverage};
}
function mtsReportDocxUpload(form){
  const p=mtsReportDocxParse_(form?.report),book=SpreadsheetApp.getActiveSpreadsheet(),master=mtsReportSessions_(book),records=mtsReportRead_(book,p);
  let coverage='Только локальные реестры';
  if(form.api){try{const a=mtsReportApi_(p,records,master.map);coverage=(a.complete?'Обход API завершён в пределах доступных токену данных':'Обход API частичный')+'; новых ID '+a.added;}catch(e){coverage='Обход API прерван; результаты неполные: '+String(e.message||e).slice(0,150);}}
  const m=mtsReportMatch_(p,[...records.values()],master.map);
  return mtsReportWrite_(book,p,m,form.report.getName(),coverage,master);
}
function mtsReportDocxDialog_(){
  const html=HtmlService.createHtmlOutput('<div style="font:14px Arial;padding:16px"><p>Загрузите справку DOCX. Будет создан отдельный лист сверки. Записи и конвертации не изменяются.</p><form id="f"><input type="file" name="report" accept=".docx" required><p><label><input type="checkbox" name="api" checked> Дополнительно искать записи через API МТС</label></p><button id="b">Сверить</button></form><p id="s"></p></div><script>document.getElementById("f").onsubmit=function(e){e.preventDefault();var b=document.getElementById("b"),s=document.getElementById("s");b.disabled=true;s.textContent="Сверка...";google.script.run.withSuccessHandler(function(r){s.textContent="Создан лист: "+r.name+". Совпало: "+r.exact+", кандидаты: "+r.candidate+", не найдено: "+r.missing+". "+r.coverage;b.disabled=false;}).withFailureHandler(function(e){s.textContent=e.message;b.disabled=false;}).mtsReportDocxUpload(this);};</script>').setWidth(540).setHeight(270);
  SpreadsheetApp.getUi().showModalDialog(html,'Сверка отчёта DOCX');
}
