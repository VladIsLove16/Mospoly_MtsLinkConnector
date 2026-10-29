const MTS_REC_RECONCILE_LIMIT=10;
/**
 * Safe, missing-only reconciliation of MTS recordings with the existing journal.
 * Never changes sharing, starts conversion/upload, or overwrites non-empty fields.
 */
function mtsRecLookupOnline_(c) {
  const id=c.get('ID записи'),session=c.get('ID сессии');
  const date=/^(\d{4}-\d{2}-\d{2})/.exec(c.get('Дата записи'));
  if(!/^\d+$/.test(id)||!/^\d+$/.test(session)||!date)
    throw Error('Для поиска ссылки нужны ID записи, ID сессии и дата записи.');
  const uri='records?from='+encodeURIComponent(date[1]+' 00:00:00')+
    '&id='+encodeURIComponent(id)+'&limit=10';
  const items=mtsRoomsItems_(mtsRoomsApi_('get',uri));
  return items.find(x=>String(x.id||'')===id&&
    String(x.eventSession&&x.eventSession.id||'')===session)||null;
}
function mtsRecReconcileOne_(c) {
  const result={filled:0,missing:[],errors:[]};
  function fill(name,value){
    if(value===null||value===undefined||value==='')return;
    if(!c.get(name)){c.set(name,value);result.filled++;}
  }
  const state=c.get('Статус конвертации').toLowerCase();
  const deleted=c.get('МТС: просмотр записи')==='Удалена'||
    !!c.get('МТС: удаление');
  if(state==='completed')fill('Прогресс конвертации, %',100);
  for(const [bytes,mb] of MTS_REC_MB_PAIRS) {
    const current=c.get(bytes);
    if(current&&!c.get(mb)){
      const n=Number(current.replace(/\s/g,'').replace(',','.'));
      if(Number.isFinite(n)&&n>0)fill(mb,n/1000000);
    }
  }
  if(!deleted&&(!c.get('МТС: просмотр записи')||
      !c.get('Длительность записи, с')||
      !c.get('Размер исходной записи, байт')||
      !c.get('Название записи'))) {
    try{
      const record=mtsRecLookupOnline_(c);
      if(!record)result.missing.push('МТС: запись не найдена по ID и сессии');
      else{
        const fields=mtsRecSourceFields_(record);
        fill('МТС: просмотр записи',fields['МТС: просмотр записи']);
        fill('Длительность записи, с',fields['Длительность записи, с']);
        fill('Размер исходной записи, байт',fields['Размер исходной записи, байт']);
        fill('Название записи',String(record.name||''));
        if(!c.get('МТС: просмотр записи'))result.missing.push('МТС: API не вернул ссылку просмотра');
      }
    }catch(e){result.errors.push('МТС: '+String(e.message||e).slice(0,110));}
  }
  if(state==='completed'&&/^\d+$/.test(c.get('ID конвертации'))&&
     (!c.get('Размер MP4, байт')||!c.get('MP4 ссылка'))){
    try{
      const file=mtsRoomsApi_('get','fileSystem/file/'+encodeURIComponent(c.get('ID конвертации')));
      if(Number(file.size)>0)fill('Размер MP4, байт',Number(file.size));
      if(file.downloadUrl&&/^https:\/\//.test(String(file.downloadUrl)))
        fill('MP4 ссылка',file.downloadUrl);
    }catch(e){result.errors.push('MP4: '+String(e.message||e).slice(0,110));}
  }
  const ystate=c.get('Яндекс: статус'),ypath=c.get('Яндекс: путь');
  if(ystate==='Загружено'&&ypath) {
    fill('Яндекс: открыть файл',mtsYdPrivateLink_(ypath));
    if(!c.get('Яндекс: размер, байт')){
      try{
        const resource=mtsYdGetResource_(ypath);
        const expected=Number(c.get('Размер MP4, байт'));
        if(!resource||resource.type!=='file'||!Number.isSafeInteger(expected)||
           expected<=0||Number(resource.size)!==expected)
          throw Error('Не удалось повторно подтвердить файл и размер.');
        mtsYdConfirmFile_(c,resource);
        result.filled++;
      }catch(e){result.errors.push('Яндекс: '+String(e.message||e).slice(0,110));}
    }
  }
  // Recheck an already-saved import if the terminal status is missing.
  // This cannot re-submit MP4 and never makes the file public.
  if(ypath&&ystate!=='Загружено'&&ystate!=='Ошибка загрузки'){
    try{
      if(mtsYdCheck_(c)==='Загружено')result.filled++;
    }catch(e){result.errors.push('Яндекс: '+String(e.message||e).slice(0,110));}
  }else if(state==='completed'&&!ypath&&
           !c.get('Яндекс: операция')&&!c.get('Яндекс: ссылка')&&
           (!ystate||ystate==='Загружено')) {
    // Recover a lost journal path only after live Yandex GET and exact size check.
    try{
      const dest=mtsYdDestination_(c);
      const resource=mtsYdGetResource_(dest);
      if(resource){
        const expected=Number(c.get('Размер MP4, байт'));
        if(!Number.isSafeInteger(expected)||expected<=0)
          throw Error('Нельзя сверить файл без точного размера MP4.');
        if(resource.type!=='file'||Number(resource.size)!==expected)
          throw Error('Обнаруженный файл Яндекса не совпадает с MP4 по размеру.');
        fill('Яндекс: путь',dest);
        mtsYdConfirmFile_(c,resource);
        result.filled+=2;
      }
    }catch(e){result.errors.push('Яндекс: '+String(e.message||e).slice(0,110));}
  }else if(ystate==='Загружено'&&!ypath){
    result.missing.push('Яндекс: отсутствует путь к подтверждённому файлу');
  }
  return result;
}
