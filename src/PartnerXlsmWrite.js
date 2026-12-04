/**
 * PartnerXlsmWrite.js — narrowly scoped OOXML link-cell updates.
 * Changes exactly one worksheet cell and its external hyperlink relationship.
 * Preserves every other ZIP part byte-for-byte (including VBA), refuses signed
 * packages and formulas, backs up the original before Drive media replacement.
 */
const MTS_XLSM_WRITE=Object.freeze({
  maxBytes:8*1024*1024,
  xlsx:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  xlsm:'application/vnd.ms-excel.sheet.macroEnabled.12',
  rel:'http://schemas.openxmlformats.org/package/2006/relationships',
  hyperlink:'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink'
});

function mtsXlsmCellRef_(col,row){
  if(!Number.isInteger(col)||col<1||col>251||!Number.isInteger(row)||row<2||row>MTS_XLSM.maxRows)
    throw Error('Недопустимая строка или колонка ссылки Excel.');
  let name='',n=col;
  while(n>0){n--;name=String.fromCharCode(65+n%26)+name;n=Math.floor(n/26);}
  return name+row;
}
function mtsXlsmZipMap_(blobs){
  const files=new Map();let bytes=0;
  for(const blob of blobs){
    const name=blob.getName().replace(/\\/g,'/').replace(/^\//,'');
    if(files.has(name))throw Error('Повтор элемента в Excel: '+name);
    bytes+=blob.getBytes().length;
    if(bytes>MTS_XLSM.maxUnpacked)throw Error('Excel слишком большой после распаковки.');
    if(/(^|\/)_xmlsignatures\//i.test(name)||/vbaProjectSignature/i.test(name))
      throw Error('Excel подписан электронной подписью; автоматическая запись запрещена.');
    files.set(name,blob);
  }
  return files;
}
function mtsXlsmXmlBlob_(doc,name){
  return Utilities.newBlob(XmlService.getRawFormat().format(doc),'application/xml',name);
}
/** Build a new ZIP in memory; no Drive writes occur here. */
function mtsXlsmRewriteLink_(archive,sheetName,row,col,oldLink,newLink,repairOnly){
  const targetRef=mtsXlsmCellRef_(col,row);
  const files=mtsXlsmZipMap_(archive);
  const before=mtsXlsmMatrix_(archive,sheetName);
  const source=before.find(x=>x.row===row);
  if(!source)throw Error('В Excel не найдена строка '+row+'.');
  const existing=String(source.values[col-1]||'').trim();
  if(existing!==oldLink)
    throw Error('Ссылка в Excel изменилась: '+targetRef+'. Повторите проверку.');
  if(oldLink===newLink)return null;
  if(repairOnly){
    const mismatch=mtsXlsmMismatch_(source.linkMeta?.[col-1]);
    if(!mismatch||mismatch.formula||mismatch.visible!==newLink||mismatch.target!==oldLink)
      throw Error('Видимый текст и прежняя гиперссылка Excel не подтвердились: '+targetRef);
  }
  const path=mtsXlsmSheetPath_(files,sheetName);
  const doc=XmlService.parse(files.get(path).getDataAsString('UTF-8'));
  const root=doc.getRootElement(),ns=root.getNamespace();
  const data=root.getChild('sheetData',ns);
  const line=data&&data.getChildren('row',ns).find(x=>mtsXlsmAttr_(x,'r')===String(row));
  if(!line)throw Error('Строка '+row+' отсутствует в XML листа Excel.');
  let cell=line.getChildren('c',ns).find(x=>mtsXlsmAttr_(x,'r')===targetRef);
  if(cell&&cell.getChild('f',ns))throw Error('В ячейке '+targetRef+' находится формула; нельзя перезаписать.');
  if(!cell){
    cell=XmlService.createElement('c',ns).setAttribute('r',targetRef);
    const children=line.getContent(),after=children.findIndex(x=>typeof x.getName==='function'&&
      x.getName()==='c'&&mtsXlsmColumn_(mtsXlsmAttr_(x,'r'))>col-1);
    if(after<0)line.addContent(cell);else line.addContent(after,cell);
  }
  if(!repairOnly){
    cell.removeContent();
    cell.setAttribute('t','inlineStr');
    cell.addContent(XmlService.createElement('is',ns)
      .addContent(XmlService.createElement('t',ns).setText(newLink)));
  }
  const relationNs=XmlService.getNamespace('r',
    'http://schemas.openxmlformats.org/officeDocument/2006/relationships');
  let links=root.getChild('hyperlinks',ns);
  const hyperlink=links&&links.getChildren('hyperlink',ns).find(x=>
    mtsXlsmAttr_(x,'ref')===targetRef);
  const relPath=path.replace(/^(.*\/)([^/]+)$/, '$1_rels/$2.rels');
  const relDoc=files.has(relPath)?
    XmlService.parse(files.get(relPath).getDataAsString('UTF-8')):
    XmlService.createDocument(XmlService.createElement('Relationships',
      XmlService.getNamespace(MTS_XLSM_WRITE.rel)));
  const relRoot=relDoc.getRootElement(),relNs=relRoot.getNamespace();
  let relation,changedSheet=false;
  if(hyperlink){
    const relId=mtsXlsmAttr_(hyperlink,'id',relationNs);
    if(!relId||mtsXlsmAttr_(hyperlink,'location'))
      throw Error('Неподдерживаемая внутренняя гиперссылка Excel: '+targetRef);
    const all=links.getChildren('hyperlink',ns).filter(x=>
      mtsXlsmAttr_(x,'id',relationNs)===relId);
    if(all.length!==1&&!repairOnly)throw Error('Гиперссылка используется несколькими ячейками.');
    relation=relRoot.getChildren('Relationship',relNs).find(x=>
      mtsXlsmAttr_(x,'Id')===relId);
    if(!relation||mtsXlsmAttr_(relation,'TargetMode')!=='External'||
       mtsXlsmAttr_(relation,'Type')!==MTS_XLSM_WRITE.hyperlink)
      throw Error('Не подтверждена внешняя гиперссылка '+targetRef);
    if(all.length!==1){
      const used=new Set(relRoot.getChildren('Relationship',relNs).map(x=>mtsXlsmAttr_(x,'Id')));
      let number=1;while(used.has('rId'+number))number++;
      const newId='rId'+number;
      relation=XmlService.createElement('Relationship',relNs).setAttribute('Id',newId)
        .setAttribute('Type',MTS_XLSM_WRITE.hyperlink).setAttribute('TargetMode','External');
      relRoot.addContent(relation);hyperlink.setAttribute('id',newId,relationNs);changedSheet=true;
    }
  }else{
    if(repairOnly)throw Error('Не найдена прежняя гиперссылка для исправления.');
    const used=new Set(relRoot.getChildren('Relationship',relNs).map(x=>mtsXlsmAttr_(x,'Id')));
    let number=1;while(used.has('rId'+number))number++;
    const relId='rId'+number;
    relation=XmlService.createElement('Relationship',relNs)
      .setAttribute('Id',relId).setAttribute('Type',MTS_XLSM_WRITE.hyperlink)
      .setAttribute('TargetMode','External');
    relRoot.addContent(relation);
    if(!links){
      links=XmlService.createElement('hyperlinks',ns);
      const after=new Set(['printOptions','pageMargins','pageSetup','headerFooter',
        'rowBreaks','colBreaks','customProperties','cellWatches','ignoredErrors',
        'smartTags','drawing','legacyDrawing','legacyDrawingHF','picture',
        'oleObjects','controls','webPublishItems','tableParts','extLst']);
      const index=root.getContent().findIndex(x=>typeof x.getName==='function'&&after.has(x.getName()));
      if(index<0)root.addContent(links);else root.addContent(index,links);
    }
    links.addContent(XmlService.createElement('hyperlink',ns).setAttribute('ref',targetRef)
      .setAttribute('id',relId,relationNs));
  }
  relation.setAttribute('Target',newLink);
  if(!repairOnly||changedSheet)files.set(path,mtsXlsmXmlBlob_(doc,path));
  files.set(relPath,mtsXlsmXmlBlob_(relDoc,relPath));
  const changed=[...files.values()];
  const check=mtsXlsmMatrix_(changed,sheetName).find(x=>x.row===row);
  if(!check||String(check.values[col-1]||'')!==newLink||
    repairOnly&&(check.linkMeta?.[col-1]?.text!==source.linkMeta[col-1].text||mtsXlsmMismatch_(check.linkMeta[col-1])))
    throw Error('Проверка нового Excel перед загрузкой не пройдена.');
  const zipped=Utilities.zip(changed,'partner-link-update.zip');
  if(zipped.getBytes().length>MTS_XLSM_WRITE.maxBytes)
    throw Error('Excel после изменения превышает безопасный лимит 8 МБ.');
  // Ensure ZIP roundtrip still contains every original part.
  const unpacked=mtsXlsmZipMap_(Utilities.unzip(zipped.setContentType('application/zip')));
  if(unpacked.size!==files.size||[...files.keys()].some(x=>!unpacked.has(x)))
    throw Error('После упаковки Excel потерял служебные файлы.');
  return zipped;
}

/** Replaces precisely one old link in the ORIGINAL Excel Drive file. */
function mtsPartnerXlsmUpdateLink_(fileId,sheetName,row,col,oldLink,newLink,repairOnly){
  if(!mtsPartnerLink_(newLink)||(oldLink&&!mtsPartnerLink_(oldLink)))
    throw Error('Некорректная ссылка для обновления Excel.');
  const file=DriveApp.getFileById(fileId),name=file.getName();
  const ext=/\.xls(m|x)$/i.exec(name);
  if(!ext)throw Error('Поддерживаются только Excel .xlsx и .xlsm.');
  const mime=ext[1].toLowerCase()==='m'?MTS_XLSM_WRITE.xlsm:MTS_XLSM_WRITE.xlsx;
  if(file.getMimeType()!==mime)throw Error('Фактический MIME-тип Excel не совпадает с расширением.');
  if(file.getSize()>MTS_XLSM_WRITE.maxBytes)throw Error('Excel больше 8 МБ.');
  const lastUpdated=file.getLastUpdated().getTime();
  const archive=Utilities.unzip(file.getBlob().setContentType('application/zip'));
  const changed=mtsXlsmRewriteLink_(archive,sheetName,row,col,oldLink,newLink,repairOnly);
  if(!changed)return {updated:false,backup:''};
  if(DriveApp.getFileById(fileId).getLastUpdated().getTime()!==lastUpdated)
    throw Error('Партнёр изменил Excel во время подготовки. Повторите операцию.');
  // A restorable original copy is required before any replacement of shared Excel bytes.
  const backupName=name.replace(/\.(xlsm|xlsx)$/i,
    '.MTS-backup-'+Utilities.formatDate(new Date(),
      Session.getScriptTimeZone(),'yyyyMMdd-HHmmss')+'.$1');
  const backup=file.makeCopy(backupName);
  const backupUrl=backup.getUrl();
  if(DriveApp.getFileById(fileId).getLastUpdated().getTime()!==lastUpdated)
    throw Error('Excel изменён перед загрузкой; оригинал сохранён: '+backupUrl);
  const response=UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files/'+
    encodeURIComponent(fileId)+'?uploadType=media&supportsAllDrives=true',{
      method:'patch',contentType:mime,payload:changed.getBytes(),
      headers:{Authorization:'Bearer '+ScriptApp.getOAuthToken()},
      muteHttpExceptions:true
    });
  if(response.getResponseCode()!==200)
    throw Error('Не удалось записать Excel: HTTP '+response.getResponseCode()+
      '. Оригинал: '+backupUrl);
  const rows=mtsPartnerXlsmMatrixRows_(fileId,sheetName);
  const verified=rows.find(x=>x.row===row);
  if(!verified||String(verified.values[col-1]||'')!==newLink||
    repairOnly&&mtsXlsmMismatch_(verified.linkMeta?.[col-1]))
    throw Error('Excel записан, но новая ссылка не подтверждена. Резервная копия: '+backupUrl);
  return {updated:true,backup:backupUrl};
}
