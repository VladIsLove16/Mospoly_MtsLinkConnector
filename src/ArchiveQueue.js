/** Explicitly approved, server-limited archive MP4 worker.
 * It never changes ownership or permissions and never uploads to Yandex.
 * All POSTs share the existing ScriptLock and write-ahead protection. */
const MTS_ARCHIVE_QUEUE=Object.freeze({
  key:'MTS_ARCHIVE_QUEUE_V1',cancel:'MTS_ARCHIVE_QUEUE_CANCEL_V1',
  handler:'mtsArchiveQueueTick',runMs:220000,maxCandidates:25,maxPolls:10,maxActive:10
});
function mtsArchiveQueueProps_(){return PropertiesService.getScriptProperties();}
/** Exact POST/adoption binding persists separately per job, not in the
 * 9 KB queue-state property. MTS status GET may contain only state. */
function mtsArchiveQueueBindingKey_(sel){
  return 'MTS_ARCHIVE_CONVERSION_V1:'+sel.bookId+':'+sel.rid;
}
function mtsArchiveQueueBinding_(sel){
  return mtsArchiveQueueProps_().getProperty(mtsArchiveQueueBindingKey_(sel))||'';
}
function mtsArchiveQueueRemember_(sel,id){
  const value=sel.sid+':'+id,previous=mtsArchiveQueueBinding_(sel);
  if(previous&&previous!==value)throw Error('Сохранена другая конвертация записи '+sel.rid+'; требуется сверка.');
  if(!previous)mtsArchiveQueueProps_().setProperty(mtsArchiveQueueBindingKey_(sel),value);
}
function mtsArchiveQueueForget_(sel,id){
  if(mtsArchiveQueueBinding_(sel)===sel.sid+':'+id)
    mtsArchiveQueueProps_().deleteProperty(mtsArchiveQueueBindingKey_(sel));
}
function mtsArchiveQueueState_(){
  const raw=mtsArchiveQueueProps_().getProperty(MTS_ARCHIVE_QUEUE.key);
  return raw?JSON.parse(raw):null;
}
function mtsArchiveQueueSave_(s){
  s.updatedAt=new Date().toISOString();
  mtsArchiveQueueProps_().setProperty(MTS_ARCHIVE_QUEUE.key,JSON.stringify(s));
  return s;
}
function mtsArchiveQueueAssertIdle_(){
  const s=mtsArchiveQueueState_();
  if(s&&s.status==='running')throw Error('Работает архивная очередь. Сначала остановите её.');
}
function mtsArchiveQueueCancelled_(s){
  return mtsArchiveQueueProps_().getProperty(MTS_ARCHIVE_QUEUE.cancel)===s.id;
}
function mtsArchiveQueueClean_(uid){
  for(const t of ScriptApp.getProjectTriggers())
    if(t.getHandlerFunction()===MTS_ARCHIVE_QUEUE.handler&&String(t.getUniqueId())===String(uid))
      ScriptApp.deleteTrigger(t);
}
function mtsArchiveQueueFinish_(s,status,reason){
  s.status=status;s.reason=reason||'';mtsArchiveQueueSave_(s);
  try{mtsArchiveQueueClean_(s.triggerUid);}catch(e){Logger.log(mtsArchiveMetaError_(e));}
  return s;
}
function mtsArchiveQueueStatusName_(status){return String(status||'').trim().toLowerCase();}
function mtsArchiveQueuePending_(status){
  return ['','не проверена','новая','найдена','new','ожидает лимита мтс','ожидает api мтс'].includes(mtsArchiveQueueStatusName_(status));
}
function mtsArchiveQueueTerminal_(status){
  return ['completed','failed','error','canceled','cancelled'].includes(mtsArchiveQueueStatusName_(status));
}
function mtsArchiveQueueRows_(sh){
  const cols=mtsRecColumns_(sh),n=sh.getLastRow()-1;
  const at=name=>{const col=cols[mtsRoomsNormalize_(name)];if(!col)throw Error('Нет столбца «'+name+'».');return col-1;};
  const id=at('ID записи'),sid=at('ID сессии'),cv=at('ID конвертации'),status=at('Статус конвертации');
  const rows=n>0?sh.getRange(2,1,n,sh.getLastColumn()).getDisplayValues():[];
  const ids=rows.map(r=>String(r[id]||'').trim()),issues=mtsArchiveRowIdentityIssues_(ids);
  return rows.map((r,i)=>{
    const session=String(r[sid]||'').trim();
    return {row:i+2,rid:ids[i],sid:session,id:String(r[cv]||'').trim(),status:String(r[status]||'').trim(),
      issue:issues[i]||(!mtsArchiveExpId_(session)?'Пустой или некорректный ID сессии':'')};
  });
}
function mtsArchiveQueueSelection_(book,sh,row){
  const sel={book,sh,bookId:book.getId(),row:row.row,c:mtsRecContext_(sh,row.row),rid:row.rid,sid:row.sid};
  mtsArchiveExpFresh_(sel);return sel;
}
function mtsArchiveQueueSummary_(rows,last){
  const r={total:0,pending:0,active:0,completed:0,other:0};
  for(const x of rows.filter(x=>x.row<=last)){
    r.total++;
    if(x.issue){r.other++;continue;}
    if(x.status.toLowerCase()==='completed')r.completed++;
    else if(mtsArchiveQueuePending_(x.status)&&!x.id)r.pending++;
    else if(!mtsArchiveQueueTerminal_(x.status)&&
      (x.id||/waiting|processing|запрос отправлен|ошибка запуска|конвертац/i.test(x.status)))r.active++;
    else r.other++;
  }
  return r;
}
/** Compress selected rows; state stays below the ScriptProperties 9 KB limit. */
function mtsArchiveQueueRanges_(rows,last){
  const ranges=[];
  for(const row of [...new Set(rows)].sort((a,b)=>a-b)){
    if(!Number.isInteger(row)||row<2||row>last)continue;
    const end=ranges[ranges.length-1];
    if(end&&end[1]===row-1)end[1]=row;else ranges.push([row,row]);
  }
  if(!ranges.length)throw Error('Выделите строки записей ниже заголовков.');
  if(JSON.stringify(ranges).length>3000)throw Error('Слишком много несмежных диапазонов; выберите меньший блок.');
  return ranges;
}
function mtsArchiveQueueInScope_(s,row){
  return row.row<=s.last&&(!s.ranges||s.ranges.some(r=>row.row>=r[0]&&row.row<=r[1]));
}
/** Count distinct archive active IDs plus local active IDs not yet
 * visible in the history. Unknown IDs consume a slot conservatively. */
function mtsArchiveQueueCapacity_(rows,history){
  const ids=new Set(),unknown=new Set();
  const archiveIds=new Set(rows.map(row=>row.rid));
  for(const item of history.filter(mtsArchiveExpActive_)){
    if(!archiveIds.has(String(item.recordFile?.id||'')))continue;
    const id=mtsArchiveExpId_(item.id);
    if(!id)throw Error('МТС вернул активную конвертацию без ID; проверка лимита невозможна.');
    ids.add(id);
  }
  for(const row of rows){
    if(mtsArchiveQueueTerminal_(row.status)||mtsArchiveQueuePending_(row.status)&&!row.id)continue;
    if(row.id)ids.add(row.id);
    else if(/запрос отправлен|ошибка запуска|waiting|processing|конвертация уже выполняется/i.test(row.status))unknown.add(row.rid||'row:'+row.row);
  }
  return ids.size+unknown.size;
}
function mtsArchiveQueueProbeObserve_(s){
  if(!s.probe)return;
  const ids=new Set(s.probe.ids||[]);
  const active=mtsArchiveExpRemote_().filter(x=>ids.has(String(x.id))&&mtsArchiveExpActive_(x));
  const distinct=new Set(active.map(x=>String(x.id)));
  s.probe.peak=Math.max(s.probe.peak||0,distinct.size);
  s.probe.processingPeak=Math.max(s.probe.processingPeak||0,new Set(active.filter(x=>String(x.state).toLowerCase()==='processing').map(x=>String(x.id))).size);
}
function mtsArchiveQueueProbeFinish_(s,reason){
  try{mtsArchiveQueueProbeObserve_(s);}catch(e){s.lastError='Не удалось подтвердить пик через МТС: '+mtsArchiveMetaError_(e);}
  return mtsArchiveQueueFinish_(s,'completed',reason+' Уже принятые задания не отменены.');
}
function mtsArchiveQueueReport_(s){
  if(!s)return 'Архивная очередь ещё не запущена.';
  return 'Состояние: '+({running:'Работает',completed:'Проход завершён',stopped:'Остановлена',error:'Требуется проверка'}[s.status]||s.status)+
    '\nНовых запусков: '+s.started+'\nЗавершённых при проверке: '+s.completed+
    '\nПропущено: '+s.skipped+
    (s.warnings&&s.warnings.count?'\nПредупреждения: пропущено строк '+s.warnings.count+'\n'+s.warnings.examples.join('\n'):'')+
    (s.activeCount!=null?'\nАктивных/неопределённых в выбранном диапазоне: '+s.activeCount:'')+
    (s.occupied!=null?'\nАрхив всего: '+s.occupied+' / '+MTS_ARCHIVE_QUEUE.maxActive:'')+
    (s.pendingCount!=null?'\nЛокально ждут отправки: '+s.pendingCount:'')+'\nСледующая строка: '+s.next+' из '+s.last+
    (s.active?'\nПоследний запуск: '+s.active.rid:'')+(s.reason?'\n'+s.reason:'')+
    (s.probe?'\nТест лимита: принятых новых POST '+s.probe.ids.length+' из 10'+
      '\nМаксимум подтверждённых одновременно активных заданий теста: '+s.probe.peak+
      '\nИз них одновременно processing: '+s.probe.processingPeak+
      (s.probe.owner?'\nID проверяемого аккаунта: '+s.probe.owner:''):'')+
    (s.lastError?'\nПоследняя проблема: '+s.lastError:'');
}
/** Identify all possible active archive conversions before any new POST.
 * A manually started conversion must be verified in exact remote history.
 * A job submitted by this queue also has its confirmed ID in durable state. */
function mtsArchiveQueueActive_(rows,history,s){
  const local=new Map(rows.map(r=>[r.rid,r]));
  const candidates=new Map();
  for(const x of history.filter(mtsArchiveExpActive_)){
    const row=local.get(String(x.recordFile?.id||''));
    if(!row)continue;
    if(mtsArchiveQueueTerminal_(row.status)&&row.id===String(x.id))continue;
    if(String(x.recordFile?.eventSession?.id||'')!==row.sid||!mtsArchiveExpId_(x.id))
      throw Error('Неоднозначная принадлежность активной конвертации архивной записи '+row.rid);
    candidates.set(row.rid,row);
  }
  for(const row of rows)
    if(!mtsArchiveQueueTerminal_(row.status)&&(row.id||
      /waiting|processing|запрос отправлен|ошибка запуска|конвертац/i.test(row.status)))
      candidates.set(row.rid,row);
  if(s.active){
    const row=local.get(s.active.rid);
    if(!row||row.sid!==s.active.sid||row.id!==s.active.id)
      throw Error('ID активной конвертации изменился в таблице; новые запросы запрещены.');
    candidates.set(row.rid,row);
  }
  return [...candidates.values()].sort((a,b)=>a.row-b.row);
}
function mtsArchiveQueuePoll_(sel,row,history,s){
  const exact=mtsArchiveExpExact_(history,sel),active=exact.filter(mtsArchiveExpActive_);
  if(active.length>1)throw Error('Найдено несколько активных MP4 одной записи; требуется проверка.');
  const saved=mtsArchiveExpId_(row.id),own=s.active&&s.active.rid===row.rid&&s.active.id===saved;
  let match=saved?exact.find(x=>String(x.id)===saved):
    active[0]||exact.find(x=>String(x.state).toLowerCase()==='completed');
  if(saved&&active.length&&String(active[0].id)!==saved)
    throw Error('Активный ID на сервере отличается от сохранённого.');
  const binding=mtsArchiveQueueBinding_(sel);
  if(binding&&binding!==row.sid+':'+saved)
    throw Error('ID сохранённой конвертации изменился в таблице: '+row.rid);
  const known=!!saved&&(own||binding===row.sid+':'+saved);
  if(!match&&!known){
    if(!saved)throw Error('Нет подтверждённой конвертации записи '+row.rid+' в истории МТС. Не повторяем запрос.');
    // A manually started job may finish before our first check. Look in
    // completed history for an exact pair; a state-only GET is insufficient.
    match=mtsArchiveExpExact_(mtsArchiveExpRemote_(true),sel).find(x=>String(x.id)===saved);
    if(!match)throw Error('API не подтвердил принадлежность сохранённой конвертации записи '+row.rid);
  }
  if(saved)mtsArchiveQueueRemember_(sel,saved);
  let status;
  if(match){
    // Retain original timing when polling the same ID; adoption checks exact binding.
    if(!saved)status=mtsArchiveExpAdopt_(sel,match);
    else status=mtsRecRefresh_(sel.c,new Map([[saved,match]]));
  }else status=mtsRecRefresh_(sel.c);
  const id=sel.c.get('ID конвертации');
  if(mtsArchiveQueueTerminal_(status)){
    mtsArchiveQueueForget_(sel,id);
    if(status==='completed')s.completed++;
    else{s.skipped++;s.lastError='Запись '+row.rid+': '+status;}
    if(s.active&&s.active.rid===row.rid)s.active=null;
    s.reason='Проверена запись '+row.rid+': '+status;
    mtsArchiveQueueSave_(s);
    return true;
  }
  mtsArchiveQueueRemember_(sel,id);
  // All other active jobs remain durable in their own sheet rows.
  s.reason='Активна запись '+row.rid+' ('+status+').';
  mtsArchiveQueueSave_(s);
  return false;
}
function mtsArchiveQueueTick(e){
  const uid=String(e&&e.triggerUid||''),lock=typeof mtsTrackedScriptLock_==='function'?mtsTrackedScriptLock_('Архивная очередь / триггер'):LockService.getScriptLock();
  if(!lock.tryLock(1000))return {busy:true};
  let s;
  try{
    s=mtsArchiveQueueState_();
    if(!s||s.status!=='running'||(uid&&s.triggerUid!==uid)){
      if(uid)mtsArchiveQueueClean_(uid);
      return s||{status:'idle'};
    }
    if(mtsArchiveQueueCancelled_(s))return mtsArchiveQueueFinish_(s,'stopped','Новые конвертации остановлены; активные не отменены.');
    if(typeof mtsPriorityActive_==='function'&&mtsPriorityActive_())return {priorityPaused:true};
    if(typeof mtsManualConversionPending_==='function'&&mtsManualConversionPending_())return {manualPriority:true};
    const began=Date.now(),book=SpreadsheetApp.openById(s.bookId),sh=mtsArchiveSheet_(book,false);
    if(!sh||String(sh.getSheetId())!==s.sheetId)throw Error('Архивный лист отсутствует или заменён.');
    // Ordinary selected/all continuations no longer need a separate trigger
    // when the global dispatcher owns this register. Explicit limit probes
    // retain their original scope; existing remote jobs remain untouched.
    if(uid&&!s.probe&&typeof mtsAutoDispatchOwnsSecondary_==='function'&&mtsAutoDispatchOwnsSecondary_(book,'archive'))
      return mtsArchiveQueueFinish_(s,'stopped','Передано в общую автоочередь; уже запущенные конвертации сохранены.');
    const snapshot=mtsArchiveMetaSnapshot_(sh,s.last);
    if(snapshot.hash!==s.hash||snapshot.last!==s.last)throw Error('Порядок исходных записей изменился. Запустите очередь заново.');
    if(mtsArchiveExpState_())throw Error('Есть незавершённый эксперимент переноса владельца.');
    const rows=mtsArchiveQueueRows_(sh),history=mtsArchiveExpRemote_();
    const scoped=rows.filter(row=>mtsArchiveQueueInScope_(s,row));
    if(s.active&&scoped.some(row=>row.issue&&row.rid===s.active.rid)){
      // Preserve the durable binding; don't write ambiguous rows.
      s.active=null;
    }
    const warnings=scoped.filter(row=>row.issue);
    s.warnings={count:warnings.length,examples:warnings.slice(0,15).map(row=>'Строка '+row.row+': '+row.issue)};
    const active=mtsArchiveQueueActive_(scoped.filter(row=>!row.issue),history,s);
    // Migrate the old single-job state before it can be replaced by a new job.
    if(s.active){
      const row=active.find(x=>x.rid===s.active.rid);
      if(row)mtsArchiveQueueRemember_(mtsArchiveQueueSelection_(book,sh,row),s.active.id);
    }
    const pollFrom=s.pollNext||2;
    const uncertain=active.filter(row=>!row.id);
    const known=active.filter(row=>row.id);
    const order=uncertain.concat(known.filter(row=>row.row>=pollFrom),known.filter(row=>row.row<pollFrom));
    let pollFailure='';
    for(const row of order.slice(0,MTS_ARCHIVE_QUEUE.maxPolls)){
      try{
        const sel=mtsArchiveQueueSelection_(book,sh,row);
        mtsArchiveQueuePoll_(sel,row,history,s);
      }catch(e){
        const code=Number(e?.httpCode)||0;
        s.lastError='Строка '+row.row+': '+mtsArchiveMetaError_(e);
        s.reason='Не удалось проверить одну конвертацию; сохранены ID и статус.';
        if(code===401||code===403)throw e;
        if(code===429||code>=500){mtsArchiveQueueSave_(s);return s;}
        pollFailure=s.lastError;
        // Identity failures stay visible and occupy a conservative capacity
        // slot; continue polling the other verified records.
        try{const current=mtsRecContext_(sh,row.row);if(current.get('ID записи')===row.rid&&current.get('ID сессии')===row.sid&&current.get('ID конвертации')===row.id)current.set('Комментарий',s.lastError);}catch(_){}
      }
      s.pollNext=row.row>=s.last?2:row.row+1;
      mtsArchiveQueueSave_(s);
      if(Date.now()-began>=MTS_ARCHIVE_QUEUE.runMs)return s;
    }
    if(pollFailure)throw Error(pollFailure+'; новые POST запрещены до сверки.');
    // Active jobs do not block dispatch of different records. The row cursor
    // rotates after an explicit server refusal, so another owner can proceed.
    const allCurrent=mtsArchiveQueueRows_(sh);
    const current=allCurrent.filter(row=>mtsArchiveQueueInScope_(s,row)&&!row.issue);
    const pending=current.filter(row=>mtsArchiveQueuePending_(row.status)&&!row.id);
    s.activeCount=mtsArchiveQueueSummary_(current,s.last).active;
    let occupied=mtsArchiveQueueCapacity_(allCurrent,history);
    s.occupied=occupied;s.limit=MTS_ARCHIVE_QUEUE.maxActive;s.pendingCount=pending.length;
    if(s.probe)mtsArchiveQueueProbeObserve_(s);
    if(s.probe&&(s.probe.ids.length>=MTS_ARCHIVE_QUEUE.maxActive||!pending.length))
      return mtsArchiveQueueProbeFinish_(s,'Тест запуска завершён.');
    if(occupied>=MTS_ARCHIVE_QUEUE.maxActive){
      s.reason='Достигнут локальный предел: '+occupied+' активных/неопределённых архивных заданий (максимум 10).';
      return s.probe?mtsArchiveQueueProbeFinish_(s,s.reason):mtsArchiveQueueSave_(s);
    }
    if(!pending.length){
      if(mtsArchiveQueueActive_(current,history,s).some(row=>!mtsArchiveQueueTerminal_(row.status))){
        s.reason='Ожидается завершение активных конвертаций.';return mtsArchiveQueueSave_(s);
      }
      return mtsArchiveQueueFinish_(s,'completed','Все разрешённые записи текущего прохода проверены. Пропущенные требуют отдельной проверки.');
    }
    const candidates=pending.filter(row=>row.row>=s.next).concat(pending.filter(row=>row.row<s.next));
    const blockedOwners=new Set();
    let tried=0;
    for(const row of candidates){
      if(tried>=MTS_ARCHIVE_QUEUE.maxCandidates||occupied>=MTS_ARCHIVE_QUEUE.maxActive||Date.now()-began>=MTS_ARCHIVE_QUEUE.runMs)break;
      if(mtsArchiveQueueCancelled_(s))return mtsArchiveQueueFinish_(s,'stopped','Новые конвертации остановлены.');
      if(row.rid!==snapshot.ids[row.row-2]||row.sid!==snapshot.sessions[row.row-2])
        throw Error('Строка изменилась во время выполнения.');
      s.next=row.row>=s.last?2:row.row+1;
      tried++;
      const sel=mtsArchiveQueueSelection_(book,sh,row);
      let plan;
      try{
        if(!mtsArchiveExpId_(row.sid))throw Error('Отсутствует ID сессии.');
        plan=mtsArchiveExpConvertPlan_(sel,history);
      }catch(err){
        const code=Number(err.httpCode)||0;
        if([401,403].includes(code))throw err;
        if(code===429||code>=500){s.reason='Временная ошибка проверки МТС; повтор GET на следующем запуске.';return mtsArchiveQueueSave_(s);}
        s.skipped++;s.lastError='Строка '+row.row+': '+mtsArchiveMetaError_(err);
        sel.c.set('Комментарий','Архивная очередь: '+s.lastError);
        sel.c.set('Статус конвертации','Архив: требуется проверка');
        mtsArchiveQueueSave_(s);continue;
      }
      if(plan.existing){
        const status=mtsArchiveExpAdopt_(sel,plan.existing);
        if(mtsArchiveQueueTerminal_(status)){
          mtsArchiveQueueForget_(sel,String(plan.existing.id));
          if(status==='completed')s.completed++;else s.skipped++;
        }else{mtsArchiveQueueRemember_(sel,String(plan.existing.id));s.activeCount++;occupied++;s.occupied=occupied;s.pendingCount=Math.max(0,s.pendingCount-1);}
        s.reason='Найдена существующая конвертация записи '+row.rid;
        mtsArchiveQueueSave_(s);continue;
      }
      const owner=plan.p?.owner?.id;
      if(s.probe){
        if(!owner)throw Error('Тест лимита требует подтверждённого ID владельца.');
        if(s.probe.owner&&s.probe.owner!==String(owner))
          return mtsArchiveQueueProbeFinish_(s,'Выбраны записи разных владельцев; тест одного аккаунта остановлен.');
        s.probe.owner=String(owner);
      }
      if(owner&&blockedOwners.has(owner)){mtsArchiveQueueSave_(s);continue;}
      if(mtsArchiveQueueCancelled_(s))return mtsArchiveQueueFinish_(s,'stopped','Новые конвертации остановлены.');
      const result=mtsArchiveExpSubmit_(sel,plan);
      SpreadsheetApp.flush();
      if(result.deferred){
        s.reason=result.reason;s.lastError=result.reason;mtsArchiveQueueSave_(s);
        if(s.probe)return mtsArchiveQueueProbeFinish_(s,result.reason);
        if(result.kind==='rate'||result.kind==='organization')return s;
        if(owner)blockedOwners.add(owner);
        continue;
      }
      mtsArchiveQueueRemember_(sel,result.id);
      if(!result.adopted){
        s.started++;
        if(s.probe)s.probe.ids.push(result.id);
      }
      s.activeCount++;occupied++;s.occupied=occupied;s.pendingCount=Math.max(0,s.pendingCount-1);
      s.active={rid:row.rid,sid:row.sid,id:result.id};
      s.reason=(result.adopted?'Найдена конвертация записи ':'Запущена конвертация записи ')+row.rid;
      mtsArchiveQueueSave_(s);
      if(s.probe&&s.probe.ids.length>=MTS_ARCHIVE_QUEUE.maxActive)
        return mtsArchiveQueueProbeFinish_(s,'Приняты 10 новых заданий; больше не запускаем.');
    
    }
    if(s.probe){
      mtsArchiveQueueProbeObserve_(s);
      if(occupied>=MTS_ARCHIVE_QUEUE.maxActive)return mtsArchiveQueueProbeFinish_(s,'Достигнут локальный предел 10 активных/неопределённых заданий.');
    }
    s.reason=s.reason||'Продолжение проверки следующих строк.';return mtsArchiveQueueSave_(s);
  }catch(err){
    if(s&&s.status==='running'&&(!uid||uid===s.triggerUid)){
      // Transient read failures are not a reason to destroy the worker's
      // trigger. Unknown POST failures still stop and retain their binding.
      if(err?.mtsHttpMethod==='get'&&[408,429,500,502,503,504].includes(Number(err.httpCode))){
        s.lastError=mtsArchiveMetaError_(err);
        s.reason='Временная ошибка чтения МТС; очередь сохранена, повтор GET на следующем запуске.';
        return mtsArchiveQueueSave_(s);
      }
      return mtsArchiveQueueFinish_(s,'error',mtsArchiveMetaError_(err));
    }
    throw err;
  }finally{lock.releaseLock();}
}
function mtsArchiveQueueStart(){return mtsArchiveQueueStartScope_('all',false);}
function mtsArchiveQueueStartSelected(){return mtsArchiveQueueStartScope_('selected',false);}
function mtsArchiveQueueProbeSelected(){return mtsArchiveQueueStartScope_('selected',true);}
function mtsArchiveQueueStartScope_(scope,probe){
  return mtsArchiveExpMenu_(()=>{
    const {book,sh}=mtsArchiveExistingSheet_(),ui=SpreadsheetApp.getUi();
    if(scope==='selected'&&SpreadsheetApp.getActiveSheet().getSheetId()!==sh.getSheetId())
      throw Error('Откройте архив и выделите записи.');
    const ranges=scope==='selected'?mtsArchiveQueueRanges_(mtsBulkRows_(sh,'selected'),sh.getLastRow()):null;
    // Only local reads before confirmation; do not compete for the API lock.
    const pre=(()=>{
      if(typeof mtsPriorityGuard_==='function')mtsPriorityGuard_();
      mtsArchiveQueueAssertIdle_();
      if(mtsArchiveExpState_())throw Error('Сначала завершите эксперимент переноса владельца.');
      const snapshot=mtsArchiveMetaSnapshot_(sh),rows=mtsArchiveQueueRows_(sh);
      const scoped=rows.filter(row=>mtsArchiveQueueInScope_({last:snapshot.last,ranges},row));
      const summary=mtsArchiveQueueSummary_(scoped,snapshot.last);
      return {snapshot,summary,warnings:mtsArchiveRowWarnings_(scoped)};
    })();
    if(!pre.summary.pending&&!pre.summary.active){ui.alert('Нет новых или активных архивных конвертаций.'+mtsArchiveWarningText_(pre.warnings));return {started:false,warnings:pre.warnings};}
    if(probe&&!pre.summary.pending){ui.alert('Для теста выберите ещё не конвертированные записи одного аккаунта.');return {started:false};}
    if(ui.alert(probe?'Проверить лимит — до 10 новых MP4':'Поток архивной конвертации',
      'Новых записей: '+pre.summary.pending+'\nАктивных/неопределённых: '+pre.summary.active+
      mtsArchiveWarningText_(pre.warnings)+
      '\n720p, чат; до 10 одновременно активных заданий по доступным данным МТС. '+
      (probe?'Реальные конвертации, один владелец, остановка при первом отказе лимита. Это расходует квоту. ':
        'Автоматически пополняем до 10 незавершённых (waiting + processing) по мере освобождения мест. ')+
      'Владельцы, права и загрузки не меняются. Запустить '+(scope==='selected'?'выделенные записи':'весь архив')+'?',ui.ButtonSet.YES_NO)!==ui.Button.YES)return {canceled:true};
    const payload={hash:pre.snapshot.hash,last:pre.snapshot.last,ranges,probe:!!probe};
    let s;
    const lock=typeof mtsTrackedScriptLock_==='function'?mtsTrackedScriptLock_('Архивная конвертация / меню'):LockService.getScriptLock();
    if(!lock.tryLock(1000)){
      if(typeof mtsManualConversionEnqueue_==='function'){
        const queued=mtsManualConversionEnqueue_('archive',book,sh,payload,pre.summary.total);
        ui.alert('Конвертация архива',mtsManualConversionNotice_(queued),ui.ButtonSet.OK);return queued;
      }
      throw Error('Другая операция Apps Script выполняется; запрос не отправлен.');
    }
    try{s=mtsArchiveQueueRegisterLocked_(book,sh,payload);}finally{lock.releaseLock();}
    const first=mtsArchiveQueueTick();
    ui.alert(mtsArchiveQueueReport_(first.busy||first.manualPriority||first.priorityPaused?s:first));return first;
  });
}
/** Called under common ScriptLock by menu or confirmed deferred worker. */
function mtsArchiveQueueRegisterLocked_(book,sh,payload){
      if(typeof mtsPriorityGuard_==='function')mtsPriorityGuard_();
      mtsArchiveQueueAssertIdle_();
      if(mtsArchiveExpState_())throw Error('Сначала завершите эксперимент переноса владельца.');
      const snapshot=mtsArchiveMetaSnapshot_(sh);
      if(snapshot.hash!==payload.hash||snapshot.last!==payload.last)
        throw Error('Список записей изменился после подтверждения.');
      const scoped=mtsArchiveQueueRows_(sh).filter(row=>mtsArchiveQueueInScope_({last:payload.last,ranges:payload.ranges},row));
      const summary=mtsArchiveQueueSummary_(scoped,payload.last);
      if(!summary.pending&&!summary.active)throw Error('Нет оставшихся новых или активных архивных конвертаций.');
      if(payload.probe&&!summary.pending)throw Error('Нет неконвертированных записей для теста лимита.');
      mtsArchiveEnsureMoscow_(sh);
      // Do not change values in unrelated rows when starting a selection.
      if(payload.ranges===null)mtsRecTimingMoscowBackfill_(sh);
      const t=ScriptApp.newTrigger(MTS_ARCHIVE_QUEUE.handler).timeBased().everyMinutes(1).create();
      try{
        return mtsArchiveQueueSave_({version:1,id:Utilities.getUuid(),bookId:book.getId(),
          sheetId:String(sh.getSheetId()),hash:snapshot.hash,last:snapshot.last,next:2,ranges:payload.ranges,
          probe:payload.probe?{owner:'',ids:[],peak:0,processingPeak:0}:null,
          triggerUid:String(t.getUniqueId()),status:'running',started:0,completed:0,skipped:0,active:null,activeCount:summary.active,warnings:mtsArchiveRowWarnings_(scoped),reason:''});
      }catch(err){ScriptApp.deleteTrigger(t);throw err;}

}

function mtsArchiveQueueStatus(){
  const s=mtsArchiveQueueState_(),ui=SpreadsheetApp.getUi();
  ui.alert(mtsArchiveQueueReport_(s));return s;
}
function mtsArchiveQueueStop(){
  const s=mtsArchiveQueueState_(),ui=SpreadsheetApp.getUi();
  const pending=typeof mtsManualConversionJobs_==='function'&&mtsManualConversionJobs_().some(j=>j.kind==='archive'&&j.status==='pending');
  const book=SpreadsheetApp.getActiveSpreadsheet(),autoEnabled=typeof mtsDispatchSecondarySettings_==='function'&&mtsDispatchSecondarySettings_(book).archive;
  if((!s||s.status!=='running')&&!pending&&!autoEnabled){ui.alert('Нет работающей архивной очереди.');return {stopped:false};}
  if(ui.alert('Остановить очередь архива','Новые запуски прекратятся. Уже запущенная конвертация продолжится в МТС.',ui.ButtonSet.YES_NO)!==ui.Button.YES)
    return {canceled:true};
  if(typeof mtsDispatchPauseSecondary_==='function')mtsDispatchPauseSecondary_(book,'Архивные');
  const canceled=typeof mtsManualConversionCancel_==='function'?mtsManualConversionCancel_('archive'):0;
  if(!s||s.status!=='running'){ui.alert('Отменено отложенных архивных запросов: '+canceled);return {stopped:true,canceled};}
  mtsArchiveQueueProps_().setProperty(MTS_ARCHIVE_QUEUE.cancel,s.id);
  const result=mtsArchiveQueueTick();
  ui.alert(result.busy?'Остановка запрошена.':'Архивная очередь остановлена.');return result;
}
