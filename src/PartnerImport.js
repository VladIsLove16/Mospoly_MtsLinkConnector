/**
 * Import new partner rows to the master before separately creating meetings.
 * No MTS Link API calls. Partner sheets and Excel files are never modified.
 * Duplicated teacher+subject+email rows are interchangeable; import only the
 * missing multiplicity. Existing meeting links always take precedence.
 */
const MTS_PARTNER_IMPORT=Object.freeze({batch:120});

function mtsPartnerImportPlan_(opts){
  opts=opts||{};
  const book=SpreadsheetApp.getActiveSpreadsheet();
  const mainName=PropertiesService.getScriptProperties().getProperty('MTS_MASTER_SHEET');
  const main=mainName&&book.getSheetByName(mainName);
  if(!main)throw Error('Не найден основной лист MTS_MASTER_SHEET.');
  const mh=mtsPartnerHeader_(main);
  for(const key of ['дисциплина','преподаватель','почта преподавателя','ссылка',
    mtsPartnerNorm_(MTS_PARTNERS.partnerName)])
    if(!mh[key])throw Error('На основном листе отсутствует столбец «'+key+'».');
  const masters=mtsPartnerRows_(main,mh),warnings=[],conflicts=[],candidates=[];
  const diagnostics={sourcesRead:0,sourceFailures:0,sourceRows:0,
    rowsWithData:0,missingColumns:0,existingMasterRows:0,mergedValuesExpanded:0,
    skippedIncomplete:0,sourcesSkipped:0,deliverySources:0};
  const entries=mtsPartnerEntries_(book).filter(ref=>!opts.partnerId||ref.partnerId===opts.partnerId);
  if(opts.partnerId&&!entries.length)throw Error('Партнёр не найден или отключён в реестре.');
  const selectedNames=new Set(entries.map(ref=>mtsPartnerNorm_(ref.partnerName)));
  const byLink=new Map(),unassignedLinks=new Set(),claimedMaster=new Set();
  for(const m of masters){
    const text=mtsPartnerGet_(m,mh,'ссылка');
    // Approval notes and other free text in this column are not URL errors.
    if(!text||!/^https?:\/\//i.test(text))continue;
    try{
      const link=mtsPartnerLink_(text);
      const owner=mtsPartnerGet_(m,mh,MTS_PARTNERS.partnerName);
      if(!owner){unassignedLinks.add(link);continue;}
      const key=mtsPartnerScopedLink_(owner,link);
      if(byLink.has(key)){
        if(!opts.partnerId||selectedNames.has(mtsPartnerNorm_(owner)))
          conflicts.push('Повтор ссылки у партнёра '+owner+' на основном листе: '+link);
      }else byLink.set(key,m);
    }catch(e){warnings.push('Основная строка '+m.row+': '+String(e.message||e));}
  }
  const linksSeen=new Set();
  if(opts.partnerId){
    const ref=entries[0];
    diagnostics.existingMasterRows=masters.filter(m=>
      mtsPartnerNorm_(mtsPartnerGet_(m,mh,MTS_PARTNERS.partnerName))===
      mtsPartnerNorm_(ref.partnerName)).length;
  }
  for(const ref of entries){
    if(!ref.tableId){
      diagnostics.sourcesSkipped++;
      if(ref.sourceNote)warnings.push(ref.partnerName+': '+ref.sourceNote);
      continue; // No external source: create meetings from existing master rows.
    }
    let source;
    try{source=mtsPartnerSource_(ref);}
    catch(e){diagnostics.sourceFailures++;
      warnings.push(ref.partnerName+': не удалось прочитать источник: '+String(e.message||e));continue;}
    diagnostics.sourcesRead++;
    diagnostics.sourceRows+=source.rows.length;
    diagnostics.mergedValuesExpanded+=Number(source.mergedValuesExpanded||0);
    warnings.push(...source.warnings);
    const h=source.h;
    if(h['ссылка']&&source.columnMap&&source.columnMap['ссылка'])diagnostics.deliverySources++;
    if(!h['дисциплина']||!h['преподаватель']){
      diagnostics.missingColumns++;
      warnings.push(ref.partnerName+': часть данных для создания встреч не сопоставлена; неполные строки будут пропущены.');
    }
    // Missing link column is valid for importing new rows. Link delivery is
    // a separate optional operation; never invent a destination column.
    const unmatched=new Map();
    for(const p of source.rows){
      const title=mtsPartnerGet_(p,h,'дисциплина');
      const teacher=mtsPartnerGet_(p,h,'преподаватель');
      const rawLink=mtsPartnerGet_(p,h,'ссылка');
      if(!title&&!teacher&&!rawLink)continue;
      diagnostics.rowsWithData++;
      const signature=mtsPartnerSignature_(p,h);
      const fields={};
      for(const field of Object.keys(h)){
        if(!mh[field]){
          if(ref.mapping&&ref.mapping[field])warnings.push(ref.partnerName+
            ': у нас нет необязательного столбца «'+field+'».');
          continue;
        }
        if(['аккаунт','дата создания'].includes(field))continue;
        const raw=mtsPartnerGet_(p,h,field);
        const value=field==='почта преподавателя'?
          ((p.contactEmails&&p.contactEmails[0])||mtsPartnerEmails_(raw)[0]||''):raw;
        if(value)fields[field]=value;
        // Empty source fields do not need a value and are not imported.
      }
      fields[mtsPartnerNorm_(MTS_PARTNERS.partnerName)]=ref.partnerName;
      let link='';
      if(rawLink){
        try{link=mtsPartnerLink_(rawLink);}catch(e){
          warnings.push(ref.partnerName+', строка '+p.row+': '+String(e.message||e));continue;
        }
        const scopeKey=mtsPartnerScopedLink_(ref.partnerName,link);
        if(linksSeen.has(scopeKey)){
          conflicts.push('Повтор ссылки в листе партнёра '+ref.partnerName+': '+link);continue;
        }
        linksSeen.add(scopeKey);
        const existing=byLink.get(scopeKey);
        if(!existing&&unassignedLinks.has(link)){
          conflicts.push('Ссылка '+link+' присутствует в основном листе без партнёра; сначала укажите партнёра.');
          continue;
        }
        if(existing){
          claimedMaster.add(existing.row);
          const owner=mtsPartnerNorm_(mtsPartnerGet_(existing,mh,MTS_PARTNERS.partnerName));
          if(owner&&owner!==mtsPartnerNorm_(ref.partnerName))
            conflicts.push('Ссылка '+link+' относится к другому партнёру в нашем листе.');
          continue;
        }
        if(!title){diagnostics.skippedIncomplete++;
          warnings.push(ref.partnerName+', строка '+p.row+
          ': нет дисциплины, импорт пропущен.');continue;}
        candidates.push({ref,partnerRow:p.row,fields,link:rawLink});
        continue;
      }
      if(!signature){
        diagnostics.skippedIncomplete++;
        warnings.push(ref.partnerName+', строка '+p.row+
          ': для импорта без ссылки нужны преподаватель и дисциплина.');
        continue;
      }
      if(!unmatched.has(signature))unmatched.set(signature,[]);
      unmatched.get(signature).push({ref,partnerRow:p.row,fields,link:''});
    }
    for(const [signature,rows] of unmatched){
      const available=masters.filter(m=>!claimedMaster.has(m.row)&&
        mtsPartnerNorm_(mtsPartnerGet_(m,mh,MTS_PARTNERS.partnerName))===
          mtsPartnerNorm_(ref.partnerName)&&
        mtsPartnerSignature_(m,mh)===signature);
      for(let i=available.length;i<rows.length;i++)candidates.push(rows[i]);
      if(rows.length>1)warnings.push(ref.partnerName+': '+rows.length+
        ' одинаковых записей без ссылок (преподаватель + дисциплина + почты).');
    }
  }
  return {main,mh,candidates:candidates.slice(0,MTS_PARTNER_IMPORT.batch),
    remaining:Math.max(0,candidates.length-MTS_PARTNER_IMPORT.batch),
    warnings,conflicts,diagnostics,masterLastRow:main.getLastRow()};
}

function mtsPartnerImportApply_(previous,opts){
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(30000))throw Error('Импорт: другая операция выполняется.');
  try{
    const plan=mtsPartnerImportPlan_(opts);
    const fingerprint=p=>JSON.stringify(p.candidates.map(x=>
      [x.ref.partnerId,x.partnerRow,x.fields,x.link]));
    if(plan.masterLastRow!==previous.masterLastRow||
       fingerprint(plan)!==fingerprint(previous))
      throw Error('Данные изменились после предварительной проверки. Повторите импорт.');
    if(plan.conflicts.length)throw Error('Найдены конфликтующие ссылки: '+
      plan.conflicts.slice(0,5).join('; '));
    let imported=0;
    for(const item of plan.candidates){
      const row=Array(plan.main.getLastColumn()).fill('');
      for(const [key,value] of Object.entries(item.fields)){
        const column=plan.mh[mtsPartnerNorm_(key)];
        if(column)row[column-1]=value;
      }
      plan.main.appendRow(row);
      imported++;
    }
    return {imported,remaining:plan.remaining,warnings:plan.warnings,conflicts:[]};
  }finally{lock.releaseLock();}
}

function mtsPartnerImportPreview(){
  const ui=SpreadsheetApp.getUi(),plan=mtsPartnerImportPlan_();
  const examples=plan.candidates.slice(0,15).map(item=>
    item.ref.partnerName+', строка '+item.partnerRow+': '+
    (item.fields['дисциплина']||'без дисциплины')+' / '+
    (item.fields['преподаватель']||'без преподавателя')+' / '+
    (item.fields['почта преподавателя']||'без email'));
  const message='К импорту: '+plan.candidates.length+'\nОсталось после порции: '+
    plan.remaining+'\nКонфликтов: '+plan.conflicts.length+
    '\nПредупреждений: '+plan.warnings.length+'\nКандидаты:\n'+
    examples.join('\n')+'\n'+
    plan.conflicts.concat(plan.warnings).slice(0,12).join('\n');
  Logger.log(JSON.stringify({planned:plan.candidates.length,remaining:plan.remaining,
    warnings:plan.warnings,conflicts:plan.conflicts}));
  ui.alert(message.slice(0,12000));
}
function mtsPartnerImportFromMenu(){
  const ui=SpreadsheetApp.getUi(),plan=mtsPartnerImportPlan_();
  if(plan.conflicts.length){ui.alert('Импорт остановлен: '+plan.conflicts.join('\n'));return;}
  if(!plan.candidates.length){ui.alert('Новых записей для импорта не найдено.');return;}
  if(ui.alert('Импорт партнёров',
    'Добавить '+plan.candidates.length+' новых строк на основной лист?\n'+
    'Встречи в МТС Линк НЕ создаются. Пустые поля останутся пустыми.\n'+
    'Примеры: '+plan.candidates.slice(0,8).map(item=>
      item.ref.partnerName+' / '+(item.fields['дисциплина']||'?')+' / '+
      (item.fields['преподаватель']||'?')).join('; ').slice(0,1800)+'\n'+
    'Предупреждений: '+plan.warnings.length+'.',ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
  const result=mtsPartnerImportApply_(plan);
  ui.alert('Импортировано строк: '+result.imported+'\nОсталось: '+result.remaining+
    '\nПредупреждений: '+result.warnings.length+'\n'+
    result.warnings.slice(0,10).join('\n'));
}
