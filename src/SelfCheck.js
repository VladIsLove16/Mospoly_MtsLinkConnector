/** Read-only production acceptance checks. Only the dedicated report sheet
 * is written. Never invoke POST, recovery worker, exception append, partner
 * sync apply, trigger install or Drive replacement from this command.
 * Pure code checks and live evidence are deliberately separate. */
const MTS_SELFCHECK=Object.freeze({
 sheet:'МТС Самопроверка',marker:'МТС — приёмочная проверка на реальных данных',
 header:['Проверка','Контекст','Статус проверки','Доказательство / причина','Фактическое действие','Время МСК'],
 maxMs:230000
});
function mtsSelfCheckResult_(status,detail,effect){return {status,detail,effect:effect||'Не требуется'};}
function mtsSelfCheckAssert_(condition,message){if(!condition)throw Error(message);}
function mtsSelfCheckCase_(fn){
  try{
    const x=fn();
    if(!x||!['Проверено','Не пройдено','Нет данных','Не проверено','Ограничено'].includes(x.status))
      throw Error('Проверка не вернула подтверждённый результат.');
    return x;
  }catch(e){return mtsSelfCheckResult_('Не пройдено',mtsMonitorSafe_(e.message||e,320),'Не выполнялось');}
}
function mtsSelfCheckRows_(sh){
  if(!sh)throw Error('Не найден реестр.');
  const cols=mtsRecColumns_(sh);
  if(sh.getLastRow()<2)return [];
  const data=sh.getRange(2,1,sh.getLastRow()-1,sh.getLastColumn()).getDisplayValues();
  return data.map((v,i)=>({sh,row:i+2,get:name=>String(v[(cols[mtsRoomsNormalize_(name)]||0)-1]||'').trim()}));
}
function mtsSelfCheckRecovery_(book,rows,history,kind){
  const chosen=rows.filter(c=>{
    const s=c.get('Статус конвертации').toLowerCase();
    return kind==='cancel'?/^(canceled|cancelled)$/.test(s):/^ошибка запуска|^запрос отправлен/.test(s);
  });
  if(!chosen.length)return mtsSelfCheckResult_('Нет данных','В основном реестре сейчас нет таких строк.','Не проверен реальный повтор');
  let ready=0,held=0,manual=0,checked=0;const details=[];
  for(const sample of chosen.slice(0,3)){
    const c=mtsRecContext_(sample.sh,sample.row),id=c.get('ID записи'),sid=c.get('ID сессии'),cv=c.get('ID конвертации'),status=c.get('Статус конвертации'),note=c.get('Комментарий');
    try{
      const state=mtsRecoveryMonitor_(book,id,status,c.get('МТС: диагностика'),note,cv,sid);
      mtsSelfCheckAssert_(state&&state.action,'Нет однозначного указания действия.');
      const s=mtsRecoveryState_(book,id);
      if(mtsRecoveryIntentional_(note)||s?.phase==='manual'||s?.uncertain){held++;checked++;continue;}
      mtsRecoveryGuardLocal_(book,c,id,sid,cv);
      mtsRecRetryVerifySource_(c,id,sid);
      const exact=history.filter(x=>String(x.recordFile?.id||'')===id);
      mtsSelfCheckAssert_(!exact.some(x=>String(x.recordFile?.eventSession?.id||'')!==sid),'Неоднозначная сессия в истории.');
      const live=exact.filter(x=>!/^(failed|error|canceled|cancelled)$/i.test(String(x.state||'')));
      mtsSelfCheckAssert_(live.length<=1,'Несколько действующих конвертаций.');
      if(live.length){held++;checked++;continue;}
      if(cv){
        const prior=mtsRoomsApi_('get','records/conversions/'+cv);
        mtsSelfCheckAssert_(/^(canceled|cancelled|error|failed)$/i.test(String(prior.state||'')),'Старое задание не подтверждено как ошибочное.');
        ready++;
      }else if(mtsRecoveryNotReady_(note))ready++;
      else held++;
      checked++;
    }catch(e){manual++;details.push('строка '+sample.row+': '+mtsMonitorSafe_(e.message||e,120));}
  }
  return mtsSelfCheckResult_(manual?'Не пройдено':chosen.length>3?'Ограничено':'Проверено',
    'Найдено '+chosen.length+'; проверено '+checked+' из '+Math.min(3,chosen.length)+'; кандидатов на повтор '+ready+'; остановлены защитой / сверкой '+held+'; ошибок '+manual+'. '+details.join('; '),
    'POST не выполнялся; успешный повтор подтверждается только после нового ID и статуса МТС');
}
function mtsSelfCheckTiming_(book){
  let checked=0,missing=0,bad=0,old=0;
  for(const name of ['МТС Записи','МТС Архив записей','Комиссионные записи']){
    const sh=book.getSheetByName(name);if(!sh){missing++;continue;}
    const heads=sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0];
    if(!heads.includes('Время запроса, МСК')){if(heads.includes('Конвертация: начало МСК'))old++;else bad++;}
    for(const c of mtsSelfCheckRows_(sh)){
      if(c.get('Статус конвертации').toLowerCase()!=='completed')continue;
      const start=mtsRecTimingIso_(c.get(MTS_REC_TIMING.start)),end=mtsRecTimingIso_(c.get(MTS_REC_TIMING.end)),value=c.get(MTS_REC_TIMING.display);
      if(!start||!end||!value){missing++;continue;}
      checked++;
      if(mtsRecTimingText_(Date.parse(end)-Date.parse(start))!==value)bad++;
    }
  }
  return mtsSelfCheckResult_(bad?'Не пройдено':!checked?'Нет данных':old||missing?'Ограничено':'Проверено',
    'Проверено завершённых '+checked+'; несовпадений '+bad+'; без полных меток/листов '+missing+'; старые заголовки '+old+'. Формула: завершение минус запрос.',
    old?'Переименование ещё не подтверждено в таблице':'Сверка сохранённых значений; источник времени может быть приблизительным');
}
function mtsSelfCheckExcel_(book){
  const refs=mtsPartnerEntries_(book).filter(x=>/национальн.*каталог/i.test(x.partnerName));
  if(refs.length!==1)return mtsSelfCheckResult_('Нет данных','Не найдена единственная запись партнёра «Национальный каталог».','Не проверено');
  const ref=refs[0],source=mtsPartnerSource_(ref);
  const target=source.rows.filter(r=>[6,7,8].includes(r.row));
  if(target.length!==3)return mtsSelfCheckResult_('Нет данных','Исходные строки 6–8 отсутствуют.','Не проверено');
  const ids=target.map(r=>mtsPartnerMtsSession_(r.linkMismatch?.visible||mtsPartnerGet_(r,source.h,'ссылка')));
  mtsSelfCheckAssert_(ids.every(Boolean)&&new Set(ids).size===3,'Три видимые ссылки не имеют разных подтверждаемых ID сессий.');
  const problems=target.filter(r=>r.linkMismatch);
  if(!problems.length)return mtsSelfCheckResult_('Проверено','Строки 6–8: три разных ID, текст и фактические адреса согласованы.','Исправление ранее подтверждено чтением');
  for(const row of problems){
    const plan=mtsPartnerFixExcelLinkPlan_(book,ref.partnerName,row.row);
    mtsSelfCheckAssert_(!!plan,'Не удалось подготовить безопасную замену.');
    const file=DriveApp.getFileById(plan.fileId);
    mtsSelfCheckAssert_(file.getSize()<=MTS_XLSM_WRITE.maxBytes,'Excel превышает допустимый размер.');
    const archive=Utilities.unzip(file.getBlob().setContentType('application/zip'));
    const output=mtsXlsmRewriteLink_(archive,plan.sheetName,plan.row,plan.col,plan.oldLink,plan.newLink,true);
    mtsSelfCheckAssert_(!!output,'Не сформирован исправленный Excel.');
  }
  return mtsSelfCheckResult_('Проверено','Несовпадений '+problems.length+'; для каждого выполнена реальная подготовка исправленного ZIP в памяти и проверка результата.',
    'Не исправлено в Drive: не создавалась копия и не выполнялась загрузка. Нажмите «Исправить» для записи.');
}
function mtsSelfCheckExceptions_(book,summary){
  const candidates=summary.rows.filter(r=>mtsExceptionPermanentEligible_(r));
  const latest=mtsExceptionLatest_(book),filtered=mtsExceptionFilter_(book,summary);
  const keys=new Set(filtered.rows.map(mtsExceptionKey_));
  let hidden=0,bad=0;
  for(const r of candidates){
    const key=mtsExceptionKey_(r),entry=latest.get(key);
    if(entry?.status===MTS_EXCEPTIONS.permanent){hidden++;if(keys.has(key))bad++;}
    if(mtsExceptionPermanentEligible_([...r.slice(0,6),String(r[6]).replace(/\[код строки: [a-f0-9]{32}\]/,''),...r.slice(7)]))bad++;
  }
  return mtsSelfCheckResult_(bad?'Не пройдено':candidates.length?'Проверено':'Нет данных',
    'Подходящих замечаний '+candidates.length+'; действующих постоянных исключений '+hidden+'; нарушений '+bad+'. Проверено требование идентификатора строки.',
    hidden?'Фильтрация проверена на существующих исключениях':'Новых исключений не создавали');
}
function mtsSelfCheckArchive_(book,history){
  const sh=book.getSheetByName('МТС Архив записей');
  if(!sh)return mtsSelfCheckResult_('Нет данных','Нет архивного листа.','Не проверено');
  const rows=mtsArchiveQueueRows_(sh),summary=mtsArchiveQueueSummary_(rows,sh.getLastRow()),
    occupied=mtsArchiveQueueCapacity_(rows,history),limit=MTS_ARCHIVE_QUEUE.maxActive,
    state=mtsArchiveQueueState_();
  mtsSelfCheckAssert_(limit===10,'Лимит архива не равен 10.');
  const invalid=rows.filter(x=>x.issue).length,free=Math.max(0,limit-occupied);
  const trigger=ScriptApp.getProjectTriggers().some(t=>t.getHandlerFunction()===MTS_ARCHIVE_QUEUE.handler&&String(t.getUniqueId())===String(state?.triggerUid));
  return mtsSelfCheckResult_(invalid||state?.status==='running'&&!trigger?'Ограничено':'Проверено',
    'Строк '+summary.total+'; локально ожидают '+summary.pending+'; занято '+occupied+'/10; разрешено новых не более '+Math.min(free,summary.pending)+'; некорректных строк '+invalid+'; очередь '+(state?.status||'не запущена')+'; триггер '+(trigger?'есть':'нет')+'.',
    'Не отправляли POST. Автопополнение реально подтверждается последовательными запусками; при превышении лимита новые задания не планируются');
}
function mtsSelfCheck(){
  const book=SpreadsheetApp.getActiveSpreadsheet(),lock=LockService.getScriptLock();
  if(!lock.tryLock(1000))throw Error('Другая операция выполняется. Повторите самопроверку позже.');
  const began=Date.now(),deadline=began+MTS_SELFCHECK.maxMs;
  let sh;
  try{
    sh=book.getSheetByName(MTS_SELFCHECK.sheet)||book.insertSheet(MTS_SELFCHECK.sheet);
    if(sh.getLastRow()&&sh.getRange(1,1).getDisplayValue()!==MTS_SELFCHECK.marker)throw Error('Одноимённый лист содержит посторонние данные.');
    let history=null,summary=null,rows=null;
    const remote=()=>history||(history=mtsArchiveExpRemote_(true));
    const control=()=>summary||(summary=mtsMonitorCollect_(book));
    const main=()=>rows||(rows=mtsSelfCheckRows_(book.getSheetByName('МТС Записи')));
    const checks=[
      ['Счётчики постоянных встреч','МТС Аккаунты и свежий GET /eventsessions/endless',()=>{
        if(!book.getSheetByName('МТС Аккаунты'))return mtsSelfCheckResult_('Нет данных','Лист аккаунтов отсутствует.');
        const {rows}=mtsAccountsRead_(),members=mtsAccountsMembers_(mtsRoomsListAll_('organization/members'));
        const counts=mtsAccountsCount_(mtsRoomsListAll_('eventsessions/endless'));
        let verified=0,total=0;const mismatches=[],unknown=[];
        for(const r of rows){
          const m=members.byEmail.get(r.email);
          if(!m||String(m.id)!==r.id){unknown.push('строка '+r.row);continue;}
          const actual=counts.get(r.id)||0;verified++;total+=actual;
          if(String(r.raw[4]??'').trim()!==String(actual))mismatches.push(r.email+': '+(r.raw[4]||'пусто')+' → '+actual);
        }
        const detail='Проверено '+verified+' из '+rows.length+'; встреч '+total+'; расхождений '+mismatches.length+'; не подтверждено аккаунтов '+unknown.length+'. '+mismatches.slice(0,5).join('; ');
        return mtsSelfCheckResult_(mismatches.length?'Не пройдено':unknown.length?'Ограничено':verified?'Проверено':'Нет данных',detail,'Только чтение. Для исправления — Настройки → Аккаунты и комнаты → Обновить аккаунты из МТС Линк.');
      }],
      ['Сверка очереди всех реестров','Свежая очередь МТС и локальные ID',()=>{
        const snapshot=new Map();
        // Use the canonical queue renderer for stable identity fields.
        const model=mtsOrgQueueModel_(mtsArchiveExpRemote_()),grid=mtsOrgQueueGrid_(model,new Date().toISOString(),model.processing,'проверка');
        const id=MTS_ORG_QUEUE.headers.indexOf('ID конвертации'),rid=MTS_ORG_QUEUE.headers.indexOf('ID записи'),sid=MTS_ORG_QUEUE.headers.indexOf('ID сессии');
        mtsSelfCheckAssert_([id,rid,sid].every(x=>x>=0),'Нет ID в заголовках очереди.');
        snapshot.clear();for(const r of grid.slice(6))if(r[id])snapshot.set(String(r[id]),{rid:String(r[rid]),sid:String(r[sid])});
        const problems=[];let n=0,checked=0;
        for(const name of ['МТС Записи','МТС Архив записей','Комиссионные записи']){
          const sh=book.getSheetByName(name);if(!sh)continue;
          for(const c of mtsSelfCheckRows_(sh)){
            const status=c.get('Статус конвертации'),cv=c.get('ID конвертации');
            if(!/^(waiting|processing|конвертация уже выполняется)$/i.test(status))continue;n++;
            const issue=mtsMonitorQueueMismatch_(snapshot,status,cv,c.get('ID записи'),c.get('ID сессии'));
            if(!issue)continue;
            let evidence='';if(/^\d+$/.test(cv)&&checked<4){checked++;try{const remote=mtsRoomsApi_('get','records/conversions/'+cv);evidence='; адресный GET: '+String(remote?.state||'неизвестно');}catch(e){evidence='; GET: '+mtsMonitorSafe_(e.message||e,100);}}
            problems.push(name+', строка '+c.row+': '+issue+evidence);
          }
        }
        return mtsSelfCheckResult_(problems.length?'Ограничено':n?'Проверено':'Нет данных','Активных строк '+n+'; расхождений '+problems.length+'; адресных GET '+checked+'. '+problems.slice(0,4).join('; '),'Только GET, локальные статусы не изменены; сверка выполняется существующим планировщиком');
      }],
      ['Комиссионные canceled','Подтверждение прежних ID',()=>{
        const sh=book.getSheetByName('Комиссионные записи');if(!sh)return mtsSelfCheckResult_('Нет данных','Лист отсутствует.');
        const rows=mtsSelfCheckRows_(sh).filter(c=>/^cancell?ed$/i.test(c.get('Статус конвертации')));
        let n=0;const details=[];
        for(const c of rows.slice(0,3)){
          const id=c.get('ID конвертации');if(!/^\d+$/.test(id)){details.push('строка '+c.row+': нет ID');continue;}
          try{const x=mtsRoomsApi_('get','records/conversions/'+id);if(/^cancell?ed$/i.test(String(x.state||'')))n++;details.push('строка '+c.row+': '+id+' / '+String(x.state||'неизвестно'));}catch(e){details.push('строка '+c.row+': '+mtsMonitorSafe_(e.message||e,100));}
        }
        return mtsSelfCheckResult_(rows.length?'Ограничено':'Нет данных','Отменённых '+rows.length+'; подтверждено GET '+n+'. '+details.join('; '),'Новый POST не отправлялся; повтор проверяется отдельно по выбранной записи.');
      }],
      ['Права онлайн-записей','Состояние существующего плана',()=>{
        if(!mtsRecAccessPlanState_())return mtsSelfCheckResult_('Нет данных','План не создан.');
        const plan=mtsRecAccessEnsure_(book),s=mtsRecAccessSummary_(plan.rows);
        return mtsSelfCheckResult_('Ограничено','Встреч '+s.sessions+'; PUT приняты '+s.applied+'; неизвестный результат '+s.sent+'; ошибок '+s.blocked+'; без записей '+s.empty+'; отменено '+s.canceled+'; исключено '+s.excluded+'; ожидают '+s.pending+'.','API не возвращает подтверждение viewAccess. Проверить запись из аккаунта сотрудника организации, не участвовавшего во встрече.');
      }],
      ['Автовосстановление canceled','Реальные строки МТС Записи',()=>mtsSelfCheckRecovery_(book,main(),remote(),'cancel')],
      ['Ошибка запуска / неопределённый POST','Реальные строки МТС Записи',()=>mtsSelfCheckRecovery_(book,main(),remote(),'launch')],
      ['Повторная ошибка и ручная проверка','Состояния восстановления в ScriptProperties',()=>{
        const candidates=main().filter(c=>mtsRecoveryProblem_(c.get('Статус конвертации')));
        let n=0,bad=0;
        for(const c of candidates){const id=c.get('ID записи'),sid=c.get('ID сессии');if(!id||!sid)continue;
          const state=mtsRecoveryState_(book,id);if(!state||state.phase!=='manual'&&!(state.phase==='accepted'&&String(state.newId)===c.get('ID конвертации')))continue;
          n++;const x=mtsRecoveryMonitor_(book,id,c.get('Статус конвертации'),' ',c.get('Комментарий'),c.get('ID конвертации'),sid);
          if(x?.type!=='Проблема'||mtsRecoveryDue_(book,id,sid,c.get('Статус конвертации'),c.get('Комментарий'),c.get('ID конвертации'))&&state.phase==='manual')bad++;
        }
        return mtsSelfCheckResult_(bad?'Не пройдено':n?'Проверено':'Нет данных','Случаев исчерпанного восстановления '+n+'; нарушений '+bad+'.','Реальных повторов не было');
      }],
      ['Исправить — выделенные проблемы','Автоматический выбор актуальных строк контроля',()=>{
        const rows=control().rows,targets=rows.filter(r=>['Проблема','В работе'].includes(r[0])&&['Конвертация','Архивирование','Сверка партнёров','Права записей'].includes(r[1]));
        const fake={getLastRow:()=>targets.length+4,getRange:(row)=>({getDisplayValues:()=>[targets[row-5]]})};
        const range={getRow:()=>5,getLastRow:()=>targets.length+4};
        const selected=mtsRecoverySelection_(fake,[range]);
        mtsSelfCheckAssert_(typeof mtsRecoverySelected==='function'&&selected.length===new Set(targets.map(r=>JSON.stringify(r.slice(1,7)))).size,'Не совпал автоматический выбор.');
        return mtsSelfCheckResult_(selected.length?'Проверено':'Нет данных','Выбрано автоматически '+selected.length+' актуальных контекстов.','Диспетчер записи/POST не вызывался; проверен выбор, не исполнение');
      }],
      ['Национальный каталог: гиперссылки','Строки 6–8 оригинального Excel',()=>mtsSelfCheckExcel_(book)],
      ['Постоянные и временные исключения','Текущие замечания и журнал исключений',()=>mtsSelfCheckExceptions_(book,control())],
      ['Различение преподавателя и email','Свежая read-only сверка партнёров',()=>{
        const plan=mtsPartnerPlan_({scope:'all',dryRun:true}),warnings=plan.warnings||[];
        const absent=warnings.filter(x=>/преподаватель не указан/i.test(x)).length,email=warnings.filter(x=>/email преподавателя не найден/i.test(x)).length,links=warnings.filter(x=>/у партнёра нет ссылки/i.test(x)).length;
        const extra=control().rows.filter(x=>x[4]==='Дополнительные замечания'),bad=extra.some(x=>x[0]==='Проблема');
        return mtsSelfCheckResult_(bad?'Не пройдено':plan.scanned!==plan.allCount?'Ограничено':absent+email+links?'Проверено':'Нет данных',
          'Сверено '+plan.scanned+'/'+plan.allCount+'; без преподавателя '+absent+'; без email '+email+'; без ссылки '+links+'; конфликты '+(plan.conflicts||[]).length+'. Дополнительные замечания не являются ошибкой.',
          'Таблицы партнёров не изменялись; поиск отсутствующих email не выполнялся');
      }],
      ['Статус «Повтор конвертации»','Текущий реестр и расписание',()=>{
        const n=main().filter(c=>c.get('Статус конвертации').toLowerCase()==='повтор конвертации').length;
        const policy=mtsRecordingScheduleConfig_(),enabled=MTS_RECORD_SCHEDULE.flags.every(k=>PropertiesService.getScriptProperties().getProperty(k)==='true');
        const trigger=ScriptApp.getProjectTriggers().some(t=>t.getHandlerFunction()==='mtsRecordingSchedulePoll');
        const active=control().rows.filter(r=>r[5]==='Ожидает автоматического повторного запуска').length;
        return mtsSelfCheckResult_(!enabled||!trigger||policy.convert==='off'||n!==active?'Ограничено':n?'Проверено':'Нет данных',
          'Записей в повторе '+n+'; в контроле '+active+'; политика '+policy.convert+'; автоматизация '+enabled+'; триггер '+trigger+'.','Ожидающие заявки не запускались');
      }],
      ['Время от запроса до MP4','Все три реестра',()=>mtsSelfCheckTiming_(book)],
      ['Прошедшее время в общей очереди','Свежие GET данные МТС',()=>{
        const at=new Date().toISOString(),model=mtsOrgQueueModel_(mtsArchiveExpRemote_()),grid=mtsOrgQueueGrid_(model,at,model.processing,'проверка');
        const idx=MTS_ORG_QUEUE.headers.indexOf('Время конвертации');let n=0,bad=0;
        model.rows.forEach((r,i)=>{if(r.started&&['waiting','processing'].includes(r.state)){n++;if(grid[6+i][idx]!==mtsRecTimingText_(Date.parse(at)-Date.parse(r.started)))bad++;}});
        return mtsSelfCheckResult_(bad?'Не пройдено':n?'Проверено':'Нет данных','Незавершённых '+model.total+'; с временем запроса '+n+'; несовпадений '+bad+'.','Лист очереди не перезаписывался');
      }],
      ['Архив: максимум 10 и пополнение','Все строки архива и свежая очередь МТС',()=>mtsSelfCheckArchive_(book,remote())]
    ];
    const header=[MTS_SELFCHECK.marker,'Только чтение рабочих данных; записи только в этом отчёте'],
      out=checks.map(x=>[x[0],x[1],'Не проверено','Проверка ещё не выполнена','Не выполнялось','']);
    const h=MTS_SELFCHECK.header,w=h.length,n=Math.max(sh.getLastRow(),out.length+4);
    if(sh.getMaxRows()<n)sh.insertRowsAfter(sh.getMaxRows(),n-sh.getMaxRows());
    if(sh.getMaxColumns()<w)sh.insertColumnsAfter(sh.getMaxColumns(),w-sh.getMaxColumns());
    const pad=row=>Array.from({length:w},(_,i)=>row[i]??'');
    sh.getRange(1,1,n,w).setValues(Array.from({length:n},(_,i)=>pad(i===0?header:i===1?['Запуск',mtsMonitorTime_(),'Выполняется']:i===2?['Проверка не означает реальный запуск конвертации или исправление файла']:i===3?h:out[i-4]||[])));
    sh.setFrozenRows(4);sh.getRange(4,1,1,w).setFontWeight('bold').setBackground('#d9e5f1');
    [245,260,140,540,410,160].forEach((size,i)=>sh.setColumnWidth(i+1,size));
    sh.getRange(5,1,out.length,w).setWrap(true).setVerticalAlignment('top');
    SpreadsheetApp.flush();
    for(let i=0;i<checks.length;i++){
      if(Date.now()>deadline-15000){out[i][3]='Лимит времени GAS; запустите повторно.';sh.getRange(i+5,1,1,w).setValues([out[i]]);continue;}
      const r=mtsSelfCheckCase_(checks[i][2]);
      out[i]=[checks[i][0],checks[i][1],r.status,mtsMonitorSafe_(r.detail,650),mtsMonitorSafe_(r.effect,400),mtsMonitorTime_()];
      sh.getRange(i+5,1,1,w).setValues([out[i]]);
      sh.getRange(i+5,3).setBackground(r.status==='Проверено'?'#d9ead3':r.status==='Не пройдено'?'#f4cccc':'#fff2cc');
      SpreadsheetApp.flush();
    }
    const counts={};for(const r of out)counts[r[2]]=(counts[r[2]]||0)+1;
    sh.getRange(2,3).setValue('Завершено: '+Object.entries(counts).map(x=>x.join(' — ')).join('; '));
    book.setActiveSheet(sh);return counts;
  }finally{lock.releaseLock();}
}
