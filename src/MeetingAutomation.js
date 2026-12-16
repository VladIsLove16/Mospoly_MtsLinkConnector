/**
 * MeetingAutomation.js — optional daily master reconciliation.
 * NEVER runs unless MTS_AUTO_ENABLED and individual feature flag are both true.
 * Flags: MTS_AUTO_PARTNERS=true, MTS_AUTO_CREATE_MEETINGS=true,
 * MTS_AUTO_UPDATE_MEETINGS=true.
 */
function mtsAutoPartnerDaily(){
  const p=PropertiesService.getScriptProperties();
  if(p.getProperty('MTS_AUTO_ENABLED')!=='true'||p.getProperty('MTS_AUTO_PARTNERS')!=='true')return;
  const r=mtsPartnerRun_({dryRun:false,scope:'all'});
  Logger.log('Partners: '+JSON.stringify(r));
  if(r.conflicts.length)throw Error('Партнёрская синхронизация остановлена: '+r.conflicts.slice(0,5).join('; '));
}
function mtsAutoCreateMeetingsBatch_(options={}){
  const deadline=Math.min(Date.now()+180000,Number.isFinite(options.deadline)?options.deadline-25000:Infinity);
  const audit=(sh,row,status,reason)=>{
    if(typeof mtsMeetingCreateAudit_==='function')
      mtsMeetingCreateAudit_(sh,row,status,reason,'Полный цикл / автоматическое создание');
  };
  const sh=mtsAutoMaster_(),map=mtsRoomsHeaderMap_(sh);
  const required=['дисциплина','преподаватель','почта преподавателя',
    'ссылка','дата создания','аккаунт'];
  for(const col of required)if(!map[col].length)throw Error('Нужен столбец '+col+' в основной таблице.');
  const count=Math.max(0,sh.getLastRow()-1);
  const maxScan=Math.min(count,Number.isSafeInteger(options.maxScan)?Math.max(0,options.maxScan):count);
  if(!count)return {created:0,scanned:0};
  const all=new Set(),duplicated=new Set();
  // mtsRoomsHeaderMap_ contains only MTS_ROOMS.columns, so the partner
  // column must also be looked up in the sheet's actual headings.
  let partnerCol=map['партнер']&&map['партнер'][0];
  if(!partnerCol){
    try{
      const headings=sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0];
      partnerCol=headings.findIndex(h=>mtsRoomsNormalize_(h)==='партнер')+1;
    }catch(_){partnerCol=0;}
  }
  // Production reads one bounded spreadsheet snapshot for the duplicate scan.
  const values=typeof sh.getLastColumn==='function'?sh.getRange(2,1,count,sh.getLastColumn()).getDisplayValues():null;
  const identity=row=>{
    const v=values&&values[row-2],d=mtsRoomsRow_(sh,row,map,v);
    const partner=partnerCol?(v?String(v[partnerCol-1]||''):sh.getRange(row,partnerCol).getDisplayValue()):'';
    return mtsRoomsNormalize_(partner)+'|'+
      mtsRoomsNormalize_(d.description)+'|'+mtsRoomsNormalize_(d.title);
  };
  for(let row=2;row<=sh.getLastRow();row++){
    const d=mtsRoomsRow_(sh,row,map,values&&values[row-2]);
    if(!d.title||!d.description)continue;
    const k=identity(row);
    if(all.has(k))duplicated.add(k);else all.add(k);
  }
  const lock=typeof mtsTrackedScriptLock_==='function'?mtsTrackedScriptLock_("Автоматическое создание встреч"):LockService.getScriptLock();
  if(!lock.tryLock(options.partnerName==null?30000:1000))throw Error('Создание встреч: другой запуск ещё работает.');
  try{
    const props=PropertiesService.getScriptProperties();
    const key='MTS_AUTO_CREATE_CURSOR';
    const start=Math.max(2,Math.min(sh.getLastRow(),Number(options.startRow??(props.getProperty(key)||2))));
    const excluded=new Set((options.excludePartners||[]).map(value=>mtsRoomsNormalize_(value)));
    const target=options.partnerName==null?null:mtsRoomsNormalize_(options.partnerName);
    let snapshot=null;
    let visited=0,created=0,skipped=0;
    const issues=[],warnings=[];
    while(visited<maxScan&&Date.now()<deadline){
      const row=2+((start-2+visited)%count);visited++;
      if(target!==null||excluded.size){
        const owner=partnerCol?mtsRoomsNormalize_(sh.getRange(row,partnerCol).getDisplayValue()):'';
        if(target!==null&&owner!==target||excluded.has(owner)){skipped++;continue;}
      }
      const d=mtsRoomsRow_(sh,row,map);
      if(d.link){skipped++;continue;}
      if(!d.title){
        if(d.description||d.teacherEmails.length||d.managerEmails.length){
          const reason='отсутствует дисциплина; встреча не создана.';
          warnings.push('Строка '+row+': '+reason);
          audit(sh,row,'пропущено',reason);
        }
        skipped++;continue;
      }
      const k=identity(row);
      if(duplicated.has(k)){
        const reason='неоднозначное сочетание партнёра, преподавателя и дисциплины.';
        warnings.push('Строка '+row+': '+reason);
        audit(sh,row,'пропущено',reason);
        skipped++;continue;
      }
      if(!d.description||!d.teacherEmails.length){
        const reason='отсутствует '+[
          !d.description?'ФИО преподавателя':null,
          !d.teacherEmails.length?'почта преподавателя':null
        ].filter(Boolean).join(', ')+'; встреча не создана.';
        warnings.push('Строка '+row+': '+reason);
        audit(sh,row,'пропущено',reason);
        skipped++;continue;
      }
      const cell=sh.getRange(row,map['ссылка'][0]);
      const existing=mtsRoomsReadState_(cell);
      let room;
      try{if(!snapshot)snapshot=mtsRoomsSnapshot_({allowNew:true});room=mtsRoomsChooseOwner_(snapshot,d,existing);}
      catch(e){
        const reason=String(e.message||e);
        issues.push('Строка '+row+': '+reason);
        audit(sh,row,'ошибка',reason);
        visited--;break;
      }
      try{
        const added=mtsRoomsCreateRow_(sh,d,map,room,existing);
        if(added)snapshot.counts.set(String(room.id),(snapshot.counts.get(String(room.id))||0)+1);
        created++;
        audit(sh,row,'создано','постоянная ссылка сохранена');
      }catch(e){
        const reason=String(e.message||e);
        issues.push('Строка '+row+': '+reason);
        audit(sh,row,'ошибка',reason);
        // Retry the SAME row: its saved note protects against duplicate API posts.
        visited--;break;
      }
    }
    const next=2+((start-2+visited)%count);
    if(options.startRow==null)props.setProperty(key,String(next));
    return {created,skipped,scanned:visited,issues,warnings,nextRow:next};
  }finally{lock.releaseLock();}
}
function mtsAutoMeetingDaily(){
  const p=PropertiesService.getScriptProperties();
  if(p.getProperty('MTS_AUTO_ENABLED')!=='true')return;
  if(p.getProperty('MTS_AUTO_CREATE_MEETINGS')==='true'){
    const created=mtsAutoCreateMeetingsBatch_();
    Logger.log('Auto meetings create: '+JSON.stringify(created));
  }
  if(p.getProperty('MTS_AUTO_UPDATE_MEETINGS')==='true'){
    // Compatibility with manually installed legacy triggers: never let an
    // old general flag implicitly authorize two classes of writes.
    for(const [task,key] of [
      ['details','MTS_AUTO_MEETING_DETAILS'],
      ['participants','MTS_AUTO_MEETING_PARTICIPANTS']]){
      if(p.getProperty(key)!=='true')continue;
      const updated=mtsMeetingBulk_({dryRun:false,scope:'all',limit:8,task});
      Logger.log('Auto meetings '+task+': '+JSON.stringify(updated));
    }
  }
}
