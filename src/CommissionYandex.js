/** Commission uploads use the existing server-side Yandex transfer.
 * The request cell contains the exact approved original meeting URL, so
 * edits/reordering cannot silently authorize a different recording.
 * No global switch, no new permanent trigger, no automatic publication.
 */
const MTS_COMMISSION_YD=Object.freeze({
  sheet:'Комиссионные записи',request:'Яндекс: запрос загрузки',folder:'Комиссионные записи'
});
function mtsCommissionYdFolder_(){
  const configured=PropertiesService.getScriptProperties().getProperty('MTS_YANDEX_FOLDER');
  if(!configured||!configured.trim())throw Error('Основная папка Яндекса не настроена: MTS_YANDEX_FOLDER.');
  return mtsYdFolder_()+'/'+MTS_COMMISSION_YD.folder;
}
function mtsCommissionYdRows_(book){
  const sh=book.getSheetByName(MTS_COMMISSION_YD.sheet);
  if(!sh||sh.getLastRow()<2)return [];
  const cols=mtsRecColumns_(sh),at=name=>(cols[mtsRoomsNormalize_(name)]||0)-1;
  if(at(MTS_COMMISSION_YD.request)<0)return [];
  const values=sh.getRange(2,1,sh.getLastRow()-1,sh.getLastColumn()).getDisplayValues();
  return values.flatMap((v,i)=>{
    const get=name=>String(v[at(name)]||'').trim();
    const approved=get(MTS_COMMISSION_YD.request),source=get('МТС: исходная ссылка');
    if(!approved||approved!==source)return [];
    return [{sh,row:i+2,get,source}];
  });
}
function mtsCommissionYdEligible_(c){
  if(c.get('Статус конвертации').toLowerCase()!=='completed')return false;
  const status=c.get('Яндекс: статус');
  if(status==='Загружено')return false;
  if(status==='Ошибка загрузки')return typeof mtsYdRetryReady_==='function'&&mtsYdRetryReady_(c);
  return true;
}
function mtsCommissionYdPending_(book){
  return mtsCommissionYdRows_(book).some(mtsCommissionYdEligible_);
}
function mtsCommissionYdEnsure_(sh){
  mtsYdEnsureColumns_(sh);
  const cols=mtsRecColumns_(sh);
  // Keep the legacy Mail fields intact; the newly used Yandex fields are visible.
  for(const name of ['Яндекс: открыть файл','Яндекс: статус','Яндекс: размер, МБ','Яндекс: ошибка']){
    const col=cols[mtsRoomsNormalize_(name)];
    if(col&&typeof sh.showColumns==='function')sh.showColumns(col);
  }
  if(!cols[mtsRoomsNormalize_(MTS_COMMISSION_YD.request)]){
    const col=sh.getLastColumn()+1;
    if(col>sh.getMaxColumns())sh.insertColumnAfter(sh.getMaxColumns());
    sh.getRange(1,col).setValue(MTS_COMMISSION_YD.request).setFontWeight('bold');
    if(typeof sh.hideColumns==='function')sh.hideColumns(col);
  }
}
function mtsCommissionYdVerify_(book,c,history){
  const rid=c.get('ID записи'),sid=c.get('ID сессии'),cv=c.get('ID конвертации');
  if(![rid,sid,cv].every(mtsCommissionId_))throw Error('Не подтверждены ID записи, сессии и MP4.');
  mtsRecRetryLocalUnique_(c,rid,cv);
  const binding=mtsCommissionBinding_(book,rid);
  if(binding&&binding!==sid+':'+cv)throw Error('Сохранённая привязка MP4 отличается.');
  if(binding!==sid+':'+cv){
    const exact=mtsCommissionHistory_(history(),rid,sid);
    const item=exact.rows.find(x=>String(x.id)===cv&&String(x.state).toLowerCase()==='completed');
    if(!item||exact.active.length)throw Error('История МТС не подтвердила принадлежность готового MP4.');
    mtsCommissionRemember_(book,rid,sid,cv);
  }
}
function mtsCommissionYdRun_(book,deadline,options={}){
  const report={submitted:0,confirmed:0,errors:0,checked:0};
  const sh=book.getSheetByName(MTS_COMMISSION_YD.sheet);
  if(!sh)return report;
  let rows=mtsCommissionYdRows_(book);
  if(options.selected)rows=rows.filter(x=>options.selected.has(x.row));
  if(!rows.length)return report;
  mtsCommissionYdEnsure_(sh);
  let history=null;
  const remote=()=>history||(history=mtsArchiveExpRemote_(true));
  const stop=Math.min(deadline,Date.now()+65000);
  // Confirm pending transfers before submitting fresh ones.
  rows.sort((a,b)=>Number(!!b.get('Яндекс: статус'))-Number(!!a.get('Яндекс: статус')));
  // Rotate within each run so one slow or unavailable old record cannot starve the rest.
  const props=PropertiesService.getScriptProperties(),cursorKey='MTS_COMMISSION_YD_CURSOR_V1';
  const cursor=Math.max(0,Number(props.getProperty(cursorKey))||0)%rows.length;
  if(!options.selected)rows=rows.slice(cursor).concat(rows.slice(0,cursor));
  let visited=0;
  for(const entry of rows){
    if(Date.now()>stop-10000)break;
    visited++;
    if(!options.selected)props.setProperty(cursorKey,String((cursor+visited)%rows.length));
    const c=mtsRecContext_(sh,entry.row);
    if(c.get(MTS_COMMISSION_YD.request)!==entry.source||c.get('МТС: исходная ссылка')!==entry.source)continue;
    if(c.get('Статус конвертации').toLowerCase()!=='completed')continue;
    const status=c.get('Яндекс: статус'),path=c.get('Яндекс: путь');
    if(status==='Загружено')continue;
    if(options.checkOnly&&!path)continue;
    if(!options.checkOnly&&!mtsCommissionYdEligible_(c))continue;
    try{
      mtsCommissionSource_(c);
      mtsCommissionYdVerify_(book,c,remote);
      if(path)mtsYdAssertContextPath_(c,path);
      if(status==='Ошибка загрузки'&&!options.checkOnly){
        const result=mtsYdRetryAutomatically_(c);
        if(result.submitted)report.submitted++;
        if(result.confirmed)report.confirmed++;
      }else if(status||c.get('Яндекс: операция')||options.checkOnly){
        if(!path)throw Error('Нет пути существующей операции.');
        report.checked++;
        if(mtsYdCheck_(c)==='Загружено')report.confirmed++;
      }else{
        if(c.get('Яндекс: ссылка'))throw Error('Есть существующая публичная ссылка; нужна сверка.');
        mtsYdSubmit_(c,true);
        if(c.get('Яндекс: статус')==='Загружено')report.confirmed++;
        else report.submitted++;
      }
    }catch(e){
      report.errors++;
      const detail=mtsYdSafeFailureText_(e.message||e);
      c.set('Яндекс: ошибка',detail);
      if(typeof mtsRecordingAuditEvent_==='function')mtsRecordingAuditEvent_('Загрузка комиссионных на Яндекс',c,'ошибка',detail);
      if([401,403,429].includes(Number(e?.httpCode))||Number(e?.httpCode)>=500)break;
    }
  }
  return report;
}
function mtsCommissionYdMenu_(sh,scope,action){
  const book=SpreadsheetApp.getActiveSpreadsheet(),ui=SpreadsheetApp.getUi();
  const selected=new Set(mtsBulkRows_(sh,scope));
  const plan=[...selected].map(row=>({row,link:mtsRecContext_(sh,row).get('МТС: исходная ссылка')})).filter(x=>x.link);
  if(action==='upload'&&ui.alert('Комиссионные записи — Яндекс Диск',
    'Папка: '+mtsCommissionYdFolder_()+'\nЗаписей: '+plan.length+
    '\nГотовые MP4 будут загружены, остальные — после готовности. Файлы не публикуются.',
    ui.ButtonSet.YES_NO)!==ui.Button.YES)return {aborted:true};
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(1000))throw Error('Общая операция занята. Повторите команду; уже сохранённые запросы продолжатся автоматически.');
  let report;
  try{
    mtsCommissionYdEnsure_(sh);
    if(action==='upload'){
      for(const x of plan){
        const c=mtsRecContext_(sh,x.row);
        if(mtsCommissionSource_(c)!==x.link)throw Error('Исходная ссылка изменилась.');
      }
      for(const x of plan)mtsRecContext_(sh,x.row).set(MTS_COMMISSION_YD.request,x.link);
      SpreadsheetApp.flush();
    }
    report=mtsCommissionYdRun_(book,Date.now()+100000,{selected,checkOnly:action!=='upload'});
  }finally{lock.releaseLock();}
  ui.alert('Отправлено: '+report.submitted+'\nПодтверждено: '+report.confirmed+'\nОшибок: '+report.errors+
    '\nЗапросы сохранены; продолжение — в действующей автоматической проверке.');
  return report;
}
