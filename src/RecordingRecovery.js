/** One automatic recovery per failed original-record cycle.
 * State survives redeployment and is tied to exact record + session.
 * Explicit quota refusal is waiting, not a second conversion failure.
 * Unknown POST outcomes are reconciled, never blindly resubmitted.
 */
const MTS_REC_RECOVERY=Object.freeze({prefix:'MTS_REC_RECOVERY_V1:',delay:5*60000,max:3});
function mtsRecoveryKey_(book,id){return MTS_REC_RECOVERY.prefix+book.getId()+':'+id;}
function mtsRecoveryState_(book,id){
  const raw=PropertiesService.getScriptProperties().getProperty(mtsRecoveryKey_(book,id));
  return raw?JSON.parse(raw):null;
}
function mtsRecoverySave_(book,id,s){
  s.updatedAt=Date.now();
  PropertiesService.getScriptProperties().setProperty(mtsRecoveryKey_(book,id),JSON.stringify(s));
}
function mtsRecoveryProblem_(status){
  const s=String(status||'').trim().toLowerCase();
  return /^(canceled|cancelled|failed|error)$/.test(s)||/^ошибка запуска|^запрос отправлен/i.test(s);
}
function mtsRecoveryIntentional_(note){
  return /Отменено оператором через очередь МТС|Повтор отменён пользователем|Восстановление без новых отмен/i.test(String(note||''));
}
function mtsRecoveryNotReady_(note){
  return /HTTP 403 \[records\/\d+\/conversions\]:.*Record File is not ready yet/i.test(String(note||''));
}
function mtsRecoveryNote_(s,note){s.detail=String(note||'').replace(/https?:\/\/\S+/gi,'[адрес скрыт]').slice(0,300);}
function mtsRecoveryAudit_(c,status,note){
  if(typeof mtsRecordingAuditEvent_==='function')try{mtsRecordingAuditEvent_('Восстановление конвертации',c,status,note);}catch(_){}
}
function mtsRecoveryDue_(book,id,sid,status,note,cv){
  if(!/^\d+$/.test(id)||!/^\d+$/.test(sid)||!mtsRecoveryProblem_(status)||mtsRecoveryIntentional_(note))return false;
  const s=mtsRecoveryState_(book,id);
  if(!s)return true;
  if(s.sid!==sid||s.phase==='manual')return false;
  if(s.phase==='accepted'&&String(s.newId)===String(cv))return true;
  return !s.nextAt||s.nextAt<=Date.now();
}
function mtsRecoveryMonitor_(book,id,status,diag,note,cv,sid){
  if(!/^\d+$/.test(id)||!/^\d+$/.test(String(sid||'')))return null;
  const s=mtsRecoveryState_(book,id),failed=mtsRecoveryProblem_(status);
  if(!failed){
    if(s&&s.phase==='accepted'&&String(s.newId)===String(cv)&&status!=='completed'&&['waiting','processing'].includes(status))
      return {type:'В работе',status:'Повтор запущен — '+status,detail:'Первая ошибка: '+s.first+'; новый ID '+s.newId,action:'Автоматическая проверка'};
    return null;
  }
  if(mtsRecoveryIntentional_(note))
    return {type:'Проблема',status:'Отменено оператором',detail:diag||String(note||''),action:'Исправить — выделенные проблемы (по желанию)'};
  if(s&&s.sid===sid&&(s.phase==='manual'||s.phase==='accepted'&&String(s.newId)===String(cv)))
    return {type:'Проблема',status:s.uncertain?'Неизвестен результат запроса — нужна сверка':(s.requestedAt||s.newId?'Повтор не устранил ошибку — ручная проверка':'Повтор не запускался — проверка заблокировала'),detail:'Первая ошибка: '+s.first+'; '+(s.detail||status)+'; текущее состояние: '+status,action:'Исправить — выделенные проблемы'};
  return {type:'В работе',status:s?.phase==='sent'?'Повтор: сверка результата':'Ошибка — ожидает автоматического восстановления',detail:(s?.first||status)+'; '+(s?.detail||diag||String(note||'')),action:'Автоматическая сверка / Исправить — выделенные проблемы'};
}
function mtsRecoveryGuardLocal_(book,c,id,sid,old){
  if(!/^\d+$/.test(id)||!/^\d+$/.test(sid)||old&&!/^\d+$/.test(old))throw Error('Не подтверждены ID.');
  if(c.get('MP4 ссылка')||mtsRecRetryOptional_(c,'Яндекс: путь')||mtsRecRetryOptional_(c,'Яндекс: операция')||mtsRecRetryOptional_(c,'Яндекс: статус')==='Загружено')
    throw Error('Есть MP4 или следы архивирования.');
  mtsRecRetryLocalUnique_(c,id,old||'__нет__');
  for(const name of ['МТС Архив записей','Комиссионные записи']){
    const sh=book.getSheetByName(name);
    if(sh&&mtsRecExistingIds_(sh).has(id))throw Error('Та же запись есть в другом реестре.');
  }
}
function mtsRecoverySync_(c,s,x){
  const id=String(x.id||'');
  if(!/^\d+$/.test(id))throw Error('Не подтверждён ID найденной конвертации.');
  c.set('ID конвертации',id);
  c.set('Статус конвертации',String(x.state).toLowerCase());
  if(s.requestedAt&&id!==s.oldId&&typeof mtsRecTimingStart_==='function')
    mtsRecTimingStart_(c,id,s.requestedAt);
  if(typeof mtsRecTimingFromRemote_==='function')mtsRecTimingFromRemote_(c,x);
  if(typeof mtsRecDiagObserve_==='function')try{mtsRecDiagObserve_(c,null);}catch(_){}
  c.set('Комментарий','Восстановление: '+s.first+'; ID '+id);
  SpreadsheetApp.flush();
}
function mtsRecoveryAccept_(book,c,s,x){
  s.phase='accepted';s.uncertain=false;s.newId=String(x.id);s.newState=String(x.state).toLowerCase();
  mtsRecoveryNote_(s,'МТС подтвердил конвертацию '+s.newId);mtsRecoverySave_(book,c.get('ID записи'),s);
  mtsRecoverySync_(c,s,x);
  mtsRecoveryAudit_(c,'запущено',s.detail);
}
function mtsRecoveryOne_(book,c,ctx,manual,history){
  const id=c.get('ID записи'),sid=c.get('ID сессии'),old=c.get('ID конвертации'),
    status=c.get('Статус конвертации').toLowerCase(),note=c.get('Комментарий');
  if(!mtsRecoveryProblem_(status)||!manual&&mtsRecoveryIntentional_(note))return {skipped:true};
  if(!/^\d+$/.test(id)||!/^\d+$/.test(sid))return {manual:true};
  let s=mtsRecoveryState_(book,id);
  if(s&&s.sid!==sid)throw Error('Изменилась сессия; требуется сверка.');
  if(s?.phase==='accepted'){
    if(String(s.newId)===old){
      s.phase='manual';mtsRecoveryNote_(s,'Повтор завершился состоянием '+status);
      mtsRecoverySave_(book,id,s);
    }else{
      // Crash after acceptance but before writing new ID: recover only
      // the durable accepted ID, do not send a second request.
      const matches=history.filter(x=>String(x.id)===s.newId&&String(x.recordFile?.id)===id&&String(x.recordFile?.eventSession?.id)===sid);
      if(matches.length===1){mtsRecoverySync_(c,s,matches[0]);return {adopted:true};}
      s.phase='sent';mtsRecoverySave_(book,id,s);
    }
  }
  if(s?.phase==='manual'&&!manual)return {manual:true};
  if(!s||manual&&s.phase!=='sent'&&!s.uncertain){
    s={sid,oldId:old,first:status+(note?' — '+note.slice(0,180):''),originalStatus:status,
      knownRejected:/^ошибка запуска/i.test(status)&&mtsRecoveryNotReady_(note),phase:'observed',nextAt:Date.now()+(manual?0:MTS_REC_RECOVERY.delay)};
    mtsRecoverySave_(book,id,s);mtsRecoveryAudit_(c,'ожидает',s.first);
    if(!manual)return {scheduled:true};
  }
  if(!manual&&Date.now()<s.nextAt)return {scheduled:true};
  if(s.phase!=='sent'&&!s.uncertain&&old!==s.oldId)throw Error('Изменился ID конвертации; автоматический повтор остановлен.');
  try{
    mtsRecoveryGuardLocal_(book,c,id,sid,old);
    const owner=[...ctx.index.values()].find(x=>x.sessionId===sid)?.ownerId;
    if(!owner)throw Error('Владелец записи не подтверждён в основном реестре.');
    const same=history.filter(x=>String(x.recordFile?.id||'')===id);
    if(same.some(x=>String(x.recordFile?.eventSession?.id||'')!==sid||!/^\d+$/.test(String(x.id||''))))
      throw Error('Неоднозначная история записи.');
    if(old&&history.some(x=>String(x.id)===old&&(String(x.recordFile?.id)!==id||String(x.recordFile?.eventSession?.id)!==sid)))
      throw Error('Старый ID принадлежит другой записи.');
    const terminal=/^(failed|error|canceled|cancelled)$/i;
    const live=same.filter(x=>!terminal.test(String(x.state||'')));
    if(live.length>1)throw Error('Найдено несколько действующих или готовых конвертаций.');
    if(live.length===1){
      if(!['waiting','processing','completed'].includes(String(live[0].state).toLowerCase()))throw Error('Неизвестный статус МТС.');
      mtsRecoveryAccept_(book,c,s,live[0]);return {adopted:true};
    }
    if(s.phase==='sent'||s.uncertain||!s.knownRejected&&!terminal.test(s.originalStatus)){
      s.phase='manual';s.uncertain=true;mtsRecoveryNote_(s,'В истории нет подтверждённого результата прежнего запроса. Повторный POST без доказательства отказа запрещён.');
      mtsRecoverySave_(book,id,s);return {manual:true};
    }
    mtsRecRetryVerifySource_(c,id,sid);
    const detail=mtsRoomsApi_('get','eventsessions/'+sid);
    if(String(detail?.id||'')!==sid||mtsArchiveExpOwner_(detail)!==String(owner))
      throw Error('МТС не подтвердил владельца сессии.');
    if(old){
      const prior=mtsRoomsApi_('get','records/conversions/'+old);
      if(prior.id!=null&&String(prior.id)!==old||prior.recordFileId!=null&&String(prior.recordFileId)!==id||
         prior.recordFile?.id!=null&&String(prior.recordFile.id)!==id||
         prior.recordFile?.eventSession?.id!=null&&String(prior.recordFile.eventSession.id)!==sid||
         !terminal.test(String(prior.state||'')))throw Error('Старое задание не подтверждено как завершившееся ошибкой.');
    }else if(!s.knownRejected)throw Error('Нет ID старого задания или доказательства отказа МТС.');
    const mp4=mtsRoomsItems_(mtsRoomsApi_('get','eventsessions/'+sid+'/converted-records'));
    if(mp4.some(x=>!terminal.test(String(x.state||''))&&(!x.recordFile?.id||String(x.recordFile.id)===id)))
      throw Error('Есть готовый или неоднозначный MP4; новый запрос запрещён.');
    if(history.some(x=>!terminal.test(String(x.state||''))&&String(x.state).toLowerCase()!=='completed'&&
       (String(x.fileSystem?.user?.id||x.user?.id||'')===String(owner)||
        String([...ctx.index.values()].find(y=>y.sessionId===String(x.recordFile?.eventSession?.id))?.ownerId||'')===String(owner)))){
      s.nextAt=Date.now()+MTS_REC_RECOVERY.delay;mtsRecoveryNote_(s,'Владелец занят, ожидаем освобождения.');
      mtsRecoverySave_(book,id,s);return {deferred:true};
    }
    s.phase='sent';s.uncertain=true;s.requestedAt=new Date().toISOString();
    mtsRecoveryNote_(s,'Повторный запрос подготовлен; результат пока неизвестен.');
    mtsRecoverySave_(book,id,s);
    c.set('Статус конвертации','Запрос отправлен — проверить');SpreadsheetApp.flush();
    let result;
    try{result=mtsRoomsApi_('post','records/'+id+'/conversions',{quality:'720',view:'chat'},{retry429:false});}
    catch(e){
      const rejected=mtsRecPostRejection_(e,id);
      if(rejected.kind==='existing'&&rejected.id!==old&&/^\d+$/.test(String(rejected.id))){
        mtsRecoveryAccept_(book,c,s,{id:rejected.id,state:'waiting'});return {adopted:true};
      }
      if(['busy','organization','rate'].includes(rejected.kind)){
        s.phase='observed';s.uncertain=false;s.nextAt=Date.now()+MTS_REC_RECOVERY.delay;
        c.set('Статус конвертации',s.originalStatus);
        mtsRecoveryNote_(s,mtsRecRejectionNote_(rejected));mtsRecoverySave_(book,id,s);
        return {deferred:true,reason:rejected.kind};
      }
      if(mtsRecoveryNotReady_(e.message)){
        s.phase='manual';s.uncertain=false;c.set('Статус конвертации','Ошибка запуска — проверить вручную');
        c.set('Комментарий',String(e.message).slice(0,300));
        mtsRecoveryNote_(s,'Повторный отказ: Record File is not ready yet.');mtsRecoverySave_(book,id,s);
        mtsRecoveryAudit_(c,'требует проверки',s.detail);return {manual:true};
      }
      s.nextAt=Date.now()+MTS_REC_RECOVERY.delay;mtsRecoveryNote_(s,'Результат повтора неизвестен; требуется сверка.');
      mtsRecoverySave_(book,id,s);return {scheduled:true};
    }
    const next=String(result?.id||'');
    if(!/^\d+$/.test(next)||next===old)throw Error('Новый ID не подтверждён.');
    mtsRecoveryAccept_(book,c,s,{id:next,state:'waiting'});
    c.set('Прогресс конвертации, %','');
    return {started:true};
  }catch(e){
    // For API limits encountered during GET, do not consume a conversion attempt.
    const code=Number(e?.httpCode);
    if(s.phase==='observed'&&(code===429||code>=500)){
      s.nextAt=Date.now()+MTS_REC_RECOVERY.delay;mtsRecoveryNote_(s,'Временная ошибка сверки HTTP '+code);mtsRecoverySave_(book,id,s);
      return {deferred:true,reason:'rate'};
    }
    if(s.phase!=='accepted'&&s.phase!=='sent')s.phase='manual';
    s.nextAt=Date.now()+MTS_REC_RECOVERY.delay;
    mtsRecoveryNote_(s,e.message||e);mtsRecoverySave_(book,id,s);
    mtsRecoveryAudit_(c,'требует проверки',s.detail);
    return {manual:s.phase==='manual',scheduled:s.phase!=='manual'};
  }
}
function mtsRecoveryRun_(sh,ctx){
  const book=SpreadsheetApp.getActiveSpreadsheet();
  if(typeof mtsRecTimingRenameHeaders_==='function')mtsRecTimingRenameHeaders_(book);
  const report={started:0,adopted:0,scheduled:0,manual:0,deferred:0};
  const rows=mtsAutoRecordRows_(sh,c=>
    (ctx.dispatchRank==null||ctx.dispatchRanks.get(mtsDispatchCategory_(ctx.index.get(c.get('ID сессии'))?.partnerName))===ctx.dispatchRank)&&
    mtsRecoveryDue_(book,c.get('ID записи'),c.get('ID сессии'),c.get('Статус конвертации'),c.get('Комментарий'),c.get('ID конвертации')),
    Math.min(MTS_REC_RECOVERY.max,ctx.dispatchLimit??MTS_REC_RECOVERY.max),'MTS_REC_RECOVERY_CURSOR');
  for(const c of rows){
    if(Date.now()>ctx.deadline-15000)break;
    try{
      const history=mtsRecoveryState_(book,c.get('ID записи'))?mtsArchiveExpRemote_(true):[];
      const r=mtsRecoveryOne_(book,c,ctx,false,history);
      for(const k of Object.keys(report))if(r[k])report[k]++;
      if(r.reason==='rate'||r.reason==='organization')break;
    }catch(e){Logger.log('Восстановление: '+String(e.message||e).slice(0,150));break;}
  }
  return report;
}
function mtsRecoverySelection_(sh,ranges){
  const selected=new Map();
  for(const range of ranges)for(let row=Math.max(5,range.getRow());row<=Math.min(sh.getLastRow(),range.getLastRow());row++){
    const v=sh.getRange(row,1,1,MTS_MONITOR.header.length).getDisplayValues()[0];
    if(!['Проблема','В работе'].includes(v[0]))continue;
    selected.set(JSON.stringify(v.slice(1,7)),v);
  }
  return [...selected.values()];
}
/** Supports new explicit mismatch findings and old duplicate diagnostics,
 * but only an independently verified mismatch can change a relationship. */
function mtsRecoveryPartnerRows_(message){
  const s=String(message||'');
  const one=/^Партнёр «([^»]+)», строка (\d+): текст ссылки Excel не совпадает/.exec(s);
  if(one)return {name:one[1],rows:[Number(one[2])]};
  const two=/^Партнёр «([^»]+)»: Одна ссылка указана в строках (\d+) и (\d+)/.exec(s);
  return two?{name:two[1],rows:[Number(two[2]),Number(two[3])]}:null;
}
function mtsRecoverySelected(){
  const book=SpreadsheetApp.getActiveSpreadsheet(),sh=book.getActiveSheet(),ui=SpreadsheetApp.getUi();
  if(sh.getName()!==MTS_MONITOR.sheet)throw Error('Выделите проблемы на листе «МТС Контроль».');
  const list=SpreadsheetApp.getActiveRangeList(),ranges=list?list.getRanges():[SpreadsheetApp.getActiveRange()].filter(Boolean);
  const selected=mtsRecoverySelection_(sh,ranges);
  if(!selected.length||selected.length>30)throw Error('Выберите от 1 до 30 проблем.');
  if(ui.alert('Исправить — выделенные проблемы','Повторить безопасные конвертации и проверки? Подтверждённые несовпадения гиперссылок Excel будут исправлены с резервной копией. Неопределённые POST сначала сверяются. Встречи и права доступа не меняются.',ui.ButtonSet.YES_NO)!==ui.Button.YES)return {aborted:true};
  const lock=LockService.getScriptLock();if(!lock.tryLock(1000))throw Error('Выполняется другой процесс.');
  const report={started:0,adopted:0,scheduled:0,manual:0,deferred:0,checked:0,fixed:0},errors=[];
  let partner=false,ctx=null;
  try{
    const live=mtsMonitorCollect_(book).rows,deadline=Date.now()+150000;
    const main=book.getSheetByName('МТС Записи');
    for(const row of selected){
      if(Date.now()>deadline-15000){errors.push('Не обработано: '+row[3]);continue;}
      if(!live.some(x=>x.slice(1,7).every((v,i)=>String(v)===String(row[i+1])))){
        errors.push('Состояние изменилось: '+row[3]);continue;
      }
      try{
        if(row[1]==='Сверка партнёров'){
          partner=true;
          const p=mtsRecoveryPartnerRows_(row[6]);
          if(p)for(const number of p.rows)if(mtsPartnerFixExcelLink_(book,p.name,number).updated)report.fixed++;
          continue;
        }
        if(row[1]==='Права записей'){
          const match=/^ID сессии (\d+)/.exec(row[3]);
          if(!match)throw Error('Не подтверждён ID сессии.');
          const detail=mtsRoomsApi_('get','eventsessions/'+match[1]);
          if(String(detail?.id)!==match[1])throw Error('МТС не подтвердил сессию.');
          report.checked++;errors.push(row[3]+': фактический владелец '+mtsArchiveExpOwner_(detail)+'; права не изменены, нужен актуальный план.');
          continue;
        }
        if(row[1]!=='Конвертация'&&row[1]!=='Архивирование')throw Error('Для этого типа нужна отдельная проверка исходных данных.');
        const m=/\/ ID (\d+)$/.exec(row[3]);
        if(row[2]!=='МТС Записи'||!m||!main)throw Error('Нет подтверждённого ID исходной строки.');
        const matches=mtsAutoRecordRows_(main,c=>c.get('ID записи')===m[1],2);
        if(matches.length!==1)throw Error('ID записи не уникален.');
        const c=matches[0];
        if(row[1]==='Архивирование'){
          // Existing Yandex retry worker checks the exact failed operation.
          const checked=mtsYdCheck_(c);
          if(checked==='Ошибка загрузки'){
            const previous=mtsYdRetryState_(c);
            mtsYdRetrySave_(c,{...previous,retries:0,nextAt:0});
            const r=mtsYdRetryAutomatically_(c);if(r.submitted)report.started++;else report.checked++;
          }else report.checked++;
          continue;
        }
        if(typeof mtsPriorityGuard_==='function')mtsPriorityGuard_();
        if(!ctx)ctx={index:mtsAutoIndex_(),deadline};
        if(!mtsRecoveryProblem_(c.get('Статус конвертации'))){mtsRecRefresh_(c);report.checked++;continue;}
        const r=mtsRecoveryOne_(book,c,ctx,true,mtsArchiveExpRemote_(true));
        for(const k of Object.keys(report))if(r[k])report[k]++;
        if(r.reason==='rate'||r.reason==='organization'){errors.push('МТС ограничил новые запросы; остальные выберите позднее.');break;}
      }catch(e){errors.push(row[3]+': '+mtsMonitorSafe_(e.message||e,200));}
    }
    mtsMonitorRefreshUnlocked_(book);
  }finally{lock.releaseLock();}
  if(partner){
    try{mtsMonitorPartnerSnapshot_(mtsPartnerRun_({scope:'all',dryRun:true}));report.checked++;mtsMonitorRefresh_();}
    catch(e){errors.push('Сверка партнёров: '+mtsMonitorSafe_(e.message||e,180));}
  }
  ui.alert('Исправление проблем','Новых запросов: '+report.started+'; найдено существующих: '+report.adopted+'; исправлено ссылок: '+report.fixed+
    '; проверено: '+report.checked+'; ожидают: '+(report.scheduled+report.deferred)+'; требуют проверки: '+(report.manual+errors.length)+'\n'+errors.slice(0,10).join('\n'),ui.ButtonSet.OK);
  return {...report,errors};
}
