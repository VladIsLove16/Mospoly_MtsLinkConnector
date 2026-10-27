/**
 * Move permanent meetings away from accounts explicitly marked "Нет".
 * Does not create meetings, access records, or change links in the sheet.
 * The authoritative source is the organisation API, never a title match.
 */
const MTS_OWNER_TRANSFER=Object.freeze({maxBatch:10,verifyAttempts:3});

function mtsTransferEmail_(value){return String(value||'').trim().toLowerCase();}

/** Only explicit "Нет" is a source; a blank flag must not authorize a move. */
function mtsTransferDisabledSources_(members){
  const {rows}=mtsAccountsRead_();
  const disabled=rows.filter(r=>['нет','false','0'].includes(
    mtsRoomsNormalize_(r.raw[3])));
  if(!disabled.length)throw Error('На листе «МТС Аккаунты» нет аккаунтов с «Использовать» = Нет.');
  const {byEmail}=mtsAccountsMembers_(members),sources=new Map();
  for(const r of disabled){
    const email=mtsTransferEmail_(r.email),member=byEmail.get(email);
    if(!email||!r.id||!member||String(member.id)!==String(r.id))
      throw Error('Аккаунт в строке '+r.row+' листа «МТС Аккаунты» не подтверждён. '+
        'Укажите email и выполните «Обновить аккаунты из МТС Линк».');
    sources.set(email,{email,id:String(member.id)});
  }
  return sources;
}

function mtsTransferOwnerPlan_(options){
  const scope=options.scope;
  if(scope!=='selected'&&scope!=='all')throw Error('Неизвестный режим переноса владельца.');

  const sh=mtsMeetingMaster_();
  if(scope==='selected'&&SpreadsheetApp.getActiveSheet().getSheetId()!==sh.getSheetId())
    throw Error('Для выделенных строк откройте основной лист со встречами.');
  const map=mtsRoomsHeaderMap_(sh);
  if(map['ссылка'].length!==1||map['аккаунт'].length!==1)
    throw Error('Нужны ровно по одному столбцу «ссылка» и «аккаунт».');
  const rows=scope==='all'
    ?Array.from({length:Math.max(0,sh.getLastRow()-1)},(_,i)=>i+2)
    :mtsBulkRows_(sh,'selected');
  const members=mtsRoomsListAll_('organization/members');
  const sources=mtsTransferDisabledSources_(members);
  const targets=mtsAccountsSelected_(members,false)
    .filter(m=>m.number!=null&&m.number>=MTS_ROOMS.firstRoom&&
      m.number<=MTS_ROOMS.lastRoom)
    .sort((a,b)=>a.number-b.number);
  if(!targets.length)throw Error('Нет разрешённых комнат '+MTS_ROOMS.firstRoom+
    '–'+MTS_ROOMS.lastRoom+' на листе «МТС Аккаунты».');
  const meetings=mtsRoomsListAll_('eventsessions/endless');
  const index=mtsBulkMeetingIndex_(meetings);
  const counts=mtsAccountsCount_(meetings);
  const capacity=new Map(targets.map(m=>[String(m.id),
    Math.max(0,MTS_ROOMS.standardLimit-(counts.get(String(m.id))||0))]));
  if(![...capacity.values()].some(n=>n>0))
    throw Error('У всех разрешённых рабочих комнат достигнут лимит встреч ('+
      MTS_ROOMS.standardLimit+').');
  const byEvent=new Map();
  meetings.forEach(m=>{
    if(m.eventId==null)return;
    const key=String(m.eventId);
    byEvent.set(key,(byEvent.get(key)||0)+1);
  });
  const seen=new Set(),eligible=[],issues=[];
  let skipped=0;
  for(const row of rows){
    const recorded=mtsTransferEmail_(mtsRoomsCell_(sh,row,map['аккаунт'][0]));
    const source=sources.get(recorded);
    if(!source){skipped++;continue;}
    const cell=sh.getRange(row,map['ссылка'][0]);
    const link=cell.getDisplayValue().trim();
    const matched=mtsBulkMatchMeeting_(link,index);
    const meeting=matched.meeting;
    if(!meeting){issues.push('Строка '+row+': '+matched.reason);continue;}
    const eventId=String(meeting.eventId||''),sessionId=String(meeting.id);
    if(!/^\d+$/.test(eventId)||!/^\d+$/.test(sessionId)){
      issues.push('Строка '+row+': API не вернул числовые ID встречи.');continue;
    }
    if(!mtsBulkCanonicalLink_(meeting.link)){
      issues.push('Строка '+row+': API не вернул проверяемую HTTPS-ссылку.');continue;
    }
    if(seen.has(sessionId)){
      issues.push('Строка '+row+': одна встреча указана в нескольких строках.');continue;
    }
    seen.add(sessionId);
    if((byEvent.get(eventId)||0)!==1){
      issues.push('Строка '+row+': у мероприятия несколько сессий; перенос затронет их все.');continue;
    }
    if(String(meeting.createdByUser&&meeting.createdByUser.id)!==source.id){
      issues.push('Строка '+row+': API показывает другого владельца.');continue;
    }
    const state=mtsRoomsReadState_(cell);
    if(!state||String(state.sessionId)!==sessionId||
       String(state.eventId)!==eventId||String(state.ownerId)!==source.id){
      issues.push('Строка '+row+': нет корректной привязки ссылки к ID/владельцу. '+
        'Сначала выполните «Привязать существующие».');continue;
    }
    eligible.push({row,sourceEmail:source.email,sourceId:source.id,
      eventId,sessionId,link,apiLink:String(meeting.link||'')});
  }
  if(issues.length)throw Error('Перенос отменён: есть сомнительные строки.\n'+
    issues.slice(0,12).join('\n')+(issues.length>12?'\nИ ещё '+(issues.length-12)+' ошибок.':''));
  const candidates=[];
  for(const item of eligible){
    if(candidates.length>=MTS_OWNER_TRANSFER.maxBatch)break;
    const target=targets.find(m=>capacity.get(String(m.id))>0);
    if(!target)break;
    candidates.push({...item,target});
    capacity.set(String(target.id),capacity.get(String(target.id))-1);
  }
  return {scope,disabledOwners:sources.size,
    sh,map,eligible:eligible.length,skipped,candidates};
}

function mtsTransferOwnerApply_(previous){
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(30000))throw Error('Перенос владельца: уже выполняется другая операция.');
  const result={moved:0,attempted:0,remaining:0,error:''};
  try{
    // The dialog happens without a lock. Recheck ownership, capacity and IDs after confirmation.
    const plan=mtsTransferOwnerPlan_({scope:previous.scope});
    if(plan.candidates.map(x=>x.sourceId+':'+x.sessionId+':'+x.target.id).join(',')!==
       previous.candidates.map(x=>x.sourceId+':'+x.sessionId+':'+x.target.id).join(','))
      throw Error('Список встреч изменился после подтверждения. Проверьте его заново.');
    for(const item of plan.candidates){
      result.attempted++;
      try{
        mtsRoomsApi_('put','organization/events/'+encodeURIComponent(item.eventId)+'/move',
          {userId:item.target.id});
        let verified=false,reason='';
        for(let attempt=0;attempt<MTS_OWNER_TRANSFER.verifyAttempts;attempt++){
          const now=mtsRoomsListAll_('eventsessions/endless')
            .find(m=>String(m.id)===item.sessionId);
          if(!now){reason='встреча не найдена в API после переноса';}
          else if(String(now.eventId)!==item.eventId){reason='изменился eventId';break;}
          else if(mtsBulkCanonicalLink_(now.link)!==mtsBulkCanonicalLink_(item.apiLink)){
            reason='API сообщил новую ссылку; сохранение прежней не подтверждено';break;
          }else if(String(now.createdByUser&&now.createdByUser.id)!==String(item.target.id)){
            reason='API пока не подтвердил нового владельца';
          }else{verified=true;break;}
          if(attempt+1<MTS_OWNER_TRANSFER.verifyAttempts)Utilities.sleep(1200);
        }
        if(!verified)throw Error(reason||'не удалось подтвердить перенос');
        const cell=plan.sh.getRange(item.row,plan.map['ссылка'][0]);
        const state=mtsRoomsReadState_(cell);
        if(!state||String(state.sessionId)!==item.sessionId||
           mtsBulkCanonicalLink_(cell.getDisplayValue())!==mtsBulkCanonicalLink_(item.link))
          throw Error('Связь с ячейкой изменилась после API-запроса');
        state.ownerId=String(item.target.id);
        state.ownerEmail=item.target.email;
        state.room=item.target.number;
        mtsRoomsSaveState_(cell,state);
        plan.sh.getRange(item.row,plan.map['аккаунт'][0]).setValue(item.target.email);
        result.moved++;
      }catch(e){
        result.error='Строка '+item.row+': '+String(e.message||e)+
          '. API-запрос мог уже перенести встречу! Проверьте владельца и ссылку вручную.';
        break;
      }
    }
    result.remaining=plan.eligible-result.moved;
    return result;
  }finally{lock.releaseLock();}
}

function mtsTransferOwnerPrompt_(scope){
  const ui=SpreadsheetApp.getUi();
  try{
    const plan=mtsTransferOwnerPlan_({scope});
    if(!plan.candidates.length){
      ui.alert('Встреч аккаунтов с «Использовать» = Нет для переноса не найдено. '+
        'Другие строки не менялись.');return;
    }
    const list=plan.candidates.map(x=>'Строка '+x.row+': '+x.sourceEmail+
      ' / '+x.sessionId+' → Комната '+x.target.number).join('\n');
    const answer=ui.alert('Подтвердите перенос владельца',
      'Источники: аккаунты с «Использовать» = Нет ('+plan.disabledOwners+').\n'+
      'Будут перенесены '+plan.candidates.length+' встреч (из '+plan.eligible+
      ' подходящих, не более '+MTS_OWNER_TRANSFER.maxBatch+' за запуск).\n'+list+
      '\n\nЭто изменит владельца в МТС Линк! При несовпадении ссылки '+
      'операция остановится. Продолжить?',ui.ButtonSet.YES_NO);
    if(answer!==ui.Button.YES)return;
    const result=mtsTransferOwnerApply_(plan);
    ui.alert('Перенесено: '+result.moved+'\nОсталось подходящих: '+result.remaining+
      (result.error?'\nОСТАНОВЛЕНО: '+result.error:'\nПроверка ссылок пройдена.')+
      '\nДля следующих встреч запустите команду ещё раз.');
  }catch(e){ui.alert('Перенос отменён: '+String(e.message||e));throw e;}
}
function mtsTransferOwnerSelected(){return mtsTransferOwnerPrompt_('selected');}
function mtsTransferOwnerAll(){return mtsTransferOwnerPrompt_('all');}
