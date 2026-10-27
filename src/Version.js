/** Version embedded by the test uploader or release workflow. */
function mtsVersionInfo_(){
  if(typeof MTS_BUILD_INFO==='undefined')return null;
  const data=MTS_BUILD_INFO;
  if(!data||!['test','production'].includes(data.environment)||
    !/^(?:[a-f0-9]{40}|local-upload)$/i.test(String(data.revision||'')))return null;
  return data;
}
function mtsVersionFromMenu(){
  const info=mtsVersionInfo_();
  const message=info
    ?'Среда: '+(info.environment==='test'?'Тестовая':'Рабочая')+'\n'+
      'Ревизия: '+info.revision+'\n'+
      'Загружена: '+info.builtAt+' (UTC)\n\n'+
      (info.revision==='local-upload'
        ?'Локальная загрузка из папки без Git: точный коммит неизвестен.'
        :'Этот коммит записан в загруженный исходный код.')
    :'Версия не определена: файлы могли быть перенесены вручную или загрузка устарела.';
  SpreadsheetApp.getUi().alert('Версия МТС Линк',message,SpreadsheetApp.getUi().ButtonSet.OK);
}
