/**
 * Irreversible deletion of a verified permanent EventSession only.
 * Never delete the parent Event/series or records via this menu.
 */
const MTS_DELETE=Object.freeze({maxBatch:5,verifyAttempts:3,notePrefix:'MTS_DELETED_V1\n'});

function mtsDeleteEmail_(value){return String(value||'').trim().toLowerCase();}

function mtsDeletePlan_(options){
  const scope=options.scope;
  if(scope!=='selected'&&scope!=='all')throw Error('Неизвестный режим удаления встреч.');
  const sourceEmail=mtsDeleteEmail_(options.sourceEmail);
  if(!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(sourceEmail))
    throw Error('Укажите полный email владельца удаляемых встреч.');
  const sh=mtsMeetingMaster_();
  if(scope==='selected'&&SpreadsheetApp.getActiveSheet().getSheetId()!==sh.getSheetId())
    throw Error('Для удаления выделенных строк откройте основной лист.');
  const map=mtsRoomsHeaderMap_(sh);
  if(map['ссылка'].length!==1||map['аккаунт'].length!==1)
    throw Error('Нужны ровно по одному столбцу «ссылка» и «аккаунт».');
  const rows=scope==='all'
    ?Array.from({length:Math.max(0,sh.getLastRow()-1)},(_,i)=>i+2)
    :mtsBulkRows_(sh,'selected');
  const members=mtsRoomsListAll_('organization/members');
  const source=mtsAccountsMembers_(members).byEmail.get(sourceEmail);
  if(!source)throw Error('Владелец '+sourceEmail+' отсутствует среди сотрудников организации.');
  const meetings=mtsRoomsListAll_('eventsessions/endless');
  const index=mtsBulkMeetingIndex_(meetings);
  const eligible=[],issues=[],seen=new Set();
  let skipped=0;
  for(const row of rows){
    if(mtsDeleteEmail_(mtsRoomsCell_(sh,row,map['аккаунт'][0]))!==sourceEmail){
      skipped++;continue;
    }
    const cell=sh.getRange(row,map['ссылка'][0]);
    const link=cell.getDisplayValue().trim();
    if(!link){skipped++;continue;}
    const match=mtsBulkMatchMeeting_(link,index);
    const meeting=match.meeting;
    if(!meeting){issues.push('Строка '+row+': '+match.reason);continue;}
    const sessionId=String(meeting.id||''),eventId=String(meeting.eventId||'');
    if(!/^\d+$/.test(sessionId)||!/^\d+$/.test(eventId)){
      issues.push('Строка '+row+': неверные ID в ответе API.');continue;
    }
    if(seen.has(sessionId)){
      issues.push('Строка '+row+': повторная ссылка на sessionId '+sessionId);continue;
    }
    seen.add(sessionId);
    if(String(meeting.createdByUser&&meeting.createdByUser.id)!==String(source.id)){
      issues.push('Строка '+row+': API сообщил другого владельца.');continue;
    }
    if(['START','ACTIVE','RUNNING'].includes(String(meeting.status||'').toUpperCase())){
      issues.push('Строка '+row+': встреча сейчас активна.');continue;
    }
    const state=mtsRoomsReadState_(cell);
    if(!state||String(state.sessionId)!==sessionId||
       String(state.eventId)!==eventId||String(state.ownerId)!==String(source.id)){
      issues.push('Строка '+row+': нет проверенной привязки ссылки/владельца.');continue;
    }
    eligible.push({row,link,sessionId,eventId,title:state.title});
  }
  if(issues.length)throw Error('Удаление отменено из-за ошибок проверки:\n'+
    issues.slice(0,12).join('\n')+(issues.length>12?'\nИ ещё '+(issues.length-12)+' ошибок.':''));
  return {scope,sourceEmail,sh,map,eligible:eligible.length,skipped,
    candidates:eligible.slice(0,MTS_DELETE.maxBatch)};
}

function mtsDeleteApply_(previous){
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(30000))throw Error('Удаление: другая операция уже выполняется.');
  const report={deleted:0,attempted:0,remaining:0,error:''};
  try{
    const plan=mtsDeletePlan_({scope:previous.scope,sourceEmail:previous.sourceEmail});
    if(plan.candidates.map(x=>x.sessionId).join(',')!==
       previous.candidates.map(x=>x.sessionId).join(','))
      throw Error('Набор встреч изменился после подтверждения. Повторите проверку.');
    const run={id:Utilities.getUuid()};
    for(const item of plan.candidates){
      report.attempted++;
      const detail='Строка '+item.row+', '+plan.sourceEmail+', Event '+item.eventId+
        ', Session '+item.sessionId+', '+item.title+', '+item.link;
      try{
        // Without a durable pre-delete audit record, do not issue DELETE.
        if(!mtsCycleLog_(run,'delete','ПЕРЕД УДАЛЕНИЕМ',detail))
          throw Error('Не удалось записать резервную запись в «МТС Журнал»');
        mtsRoomsApi_('delete','eventsessions/'+encodeURIComponent(item.sessionId)+
          '?sendEmail=false');
        let gone=false;
        for(let attempt=0;attempt<MTS_DELETE.verifyAttempts;attempt++){
          gone=!mtsRoomsListAll_('eventsessions/endless')
            .some(m=>String(m.id)===item.sessionId);
          if(gone)break;
          if(attempt+1<MTS_DELETE.verifyAttempts)Utilities.sleep(1200);
        }
        if(!gone)throw Error('API не подтвердил исчезновение встречи');
        const cell=plan.sh.getRange(item.row,plan.map['ссылка'][0]);
        const current=mtsRoomsReadState_(cell);
        if(!current||String(current.sessionId)!==item.sessionId||
           mtsBulkCanonicalLink_(cell.getDisplayValue())!==mtsBulkCanonicalLink_(item.link))
          throw Error('Ячейка изменилась после удаления в API');
        cell.setNote(MTS_DELETE.notePrefix+JSON.stringify({
          deletedAt:new Date().toISOString(),runId:run.id,
          sourceEmail:plan.sourceEmail,...item
        }));
        cell.clearContent();
        if(typeof mtsEditorClearForRow_==='function'){
          try{mtsEditorClearForRow_(plan.sh,item.row);}
          catch(e){console.warn('Не удалось очистить ссылку редактора, строка '+item.row+': '+String(e));}
        }
        plan.sh.getRange(item.row,plan.map['аккаунт'][0]).clearContent();
        if(plan.map['дата создания']&&plan.map['дата создания'].length===1)
          plan.sh.getRange(item.row,plan.map['дата создания'][0]).clearContent();
        report.deleted++;
        mtsCycleLog_(run,'delete','УДАЛЕНО',detail);
      }catch(e){
        report.error='Строка '+item.row+': '+String(e.message||e)+
          '. Удаление в МТС Линк уже могло произойти. '+
          'Проверьте журнал и API, не повторяйте запрос вслепую.';
        mtsCycleLog_(run,'delete','ОШИБКА',report.error);
        break;
      }
    }
    report.remaining=plan.eligible-report.deleted;
    return report;
  }finally{lock.releaseLock();}
}

function mtsDeletePrompt_(scope){
  const ui=SpreadsheetApp.getUi();
  const email=ui.prompt('Удаление постоянных встреч',
    'Введите email ВЛАДЕЛЬЦА встреч, которые нужно удалить. '+
    'Будут рассмотрены только строки с этим email в столбце «аккаунт».',
    ui.ButtonSet.OK_CANCEL);
  if(email.getSelectedButton()!==ui.Button.OK)return;
  try{
    const plan=mtsDeletePlan_({scope,sourceEmail:email.getResponseText()});
    if(!plan.candidates.length){ui.alert('Нет подходящих встреч для удаления.');return;}
    const list=plan.candidates.map(x=>'Строка '+x.row+': '+x.title+
      ' (Session '+x.sessionId+')').join('\n');
    if(ui.alert('БЕЗВОЗВРАТНОЕ УДАЛЕНИЕ',
      'Будут удалены '+plan.candidates.length+' постоянных встреч из МТС Линк:\n'+list+
      '\n\nВосстановить их невозможно. Ссылки перестанут работать. '+
      'Это может повлиять на историю мероприятия и связанные записи.\nПродолжить?',
      ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
    const expected='УДАЛИТЬ '+plan.candidates.length;
    const typed=ui.prompt('Последнее подтверждение',
      'Для выполнения введите ТОЧНО: '+expected,ui.ButtonSet.OK_CANCEL);
    if(typed.getSelectedButton()!==ui.Button.OK||
       typed.getResponseText().trim()!==expected){
      ui.alert('Отменено: подтверждение не совпало.');return;
    }
    const result=mtsDeleteApply_(plan);
    ui.alert('Удалено: '+result.deleted+'\nОсталось подходящих: '+result.remaining+
      (result.error?'\nОСТАНОВЛЕНО: '+result.error:'\nРезультат записан в «МТС Журнал».'));
  }catch(e){ui.alert('Удаление не выполнено: '+String(e.message||e));throw e;}
}
function mtsDeleteSelected(){return mtsDeletePrompt_('selected');}
function mtsDeleteAll(){return mtsDeletePrompt_('all');}
