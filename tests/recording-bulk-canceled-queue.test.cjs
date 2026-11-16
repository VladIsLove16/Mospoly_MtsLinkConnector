'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict');
const fs=require('node:fs'),vm=require('node:vm'),path=require('node:path');
const source=fs.readFileSync(path.join(__dirname,'../src/RecordingRetryCanceledBulk.js'),'utf8');
function fixture({statuses=['canceled','cancelled','canceled','canceled'],
  decline=false,duplicate=false,withArtifacts=false,legacy=false}={}){
  const rows=statuses.map((status,i)=>({
    'ID записи':String(100+i),'ID конвертации':String(900+i),
    'ID сессии':String(700+i),'Статус конвертации':status,
    'MP4 ссылка':withArtifacts&&i===1?'https://download.invalid/mp4':'',
    'Яндекс: путь':'','Комментарий':''
  }));
  if(duplicate&&rows.length>=2)rows[1]['ID записи']=rows[0]['ID записи'];
  const columns=['ID записи','Статус конвертации','ID конвертации','ID сессии',
    'MP4 ссылка','Яндекс: путь','Комментарий'];
  const props=new Map(),calls=[],audits=[],triggers=[],alerts=[],log=[];
  if(legacy){
    props.set('MTS_REC_RETRY_CANCELED_ALL_V1','{"legacy":true}');
    triggers.push({getHandlerFunction:()=> 'mtsRecRetryCanceledAllContinue'});
  }
  let locks=0;
  const sh={
    getLastRow:()=>rows.length+1,getLastColumn:()=>columns.length,
    getRange:(r,c,n,w=1)=>{
      assert.equal(r,2);assert.equal(n,rows.length);
      return {getDisplayValues:()=>rows.map(row=>columns.slice(c-1,c-1+w).map(name=>row[name]||''))};
    }
  };
  const ui={
    Button:{YES:'YES',NO:'NO'},ButtonSet:{YES_NO:'YES_NO',OK:'OK'},
    alert:(...args)=>{alerts.push(args);return args.at(-1)==='YES_NO'?
      decline?'NO':'YES':'OK';}
  };
  const ctx=vm.createContext({
    PropertiesService:{getScriptProperties:()=>({
      getProperty:k=>props.get(k)||'',setProperty:(k,v)=>props.set(k,String(v)),
      deleteProperty:k=>props.delete(k)
    })},
    mtsRecSheet_:()=>sh,mtsRecColumns_:()=>Object.fromEntries(columns.map((c,i)=>[c.toLowerCase(),i+1])),
    mtsRoomsNormalize_:s=>String(s).toLowerCase(),
    mtsRecContext_:(_sh,row)=>({
      row,sh,get:name=>String(rows[row-2][name]||''),
      set:(name,v)=>{rows[row-2][name]=String(v);}
    }),
    mtsRecRetryStatus_:s=>String(s||'').trim().toLowerCase(),
    mtsRecRetryPending_:s=>String(s||'').trim().toLowerCase()==='повтор конвертации',
    mtsRecRetryMark_:c=>{
      calls.push(['mark',c.row]);
      if(c.get('MP4 ссылка'))throw Error('У записи уже есть MP4');
      c.set('Комментарий','Предыдущий ID '+c.get('ID конвертации')+' был canceled');
      c.set('Статус конвертации','Повтор конвертации');
    },
    mtsRecDiagObserve_:()=>{},
    mtsAuditWrite_:(...args)=>audits.push(args),
    LockService:{getScriptLock:()=>({tryLock:()=>{locks++;return true;},releaseLock(){}})},
    ScriptApp:{getProjectTriggers:()=>triggers.slice(),
      deleteTrigger:t=>triggers.splice(triggers.indexOf(t),1)},
    Utilities:{getUuid:()=>String(locks)},
    SpreadsheetApp:{getUi:()=>ui,flush:()=>calls.push(['flush'])},
    Logger:{log:x=>log.push(x)},mtsRoomsError_:e=>{throw e;}
  });
  vm.runInContext(source,ctx);
  return {ctx,rows,props,calls,triggers,alerts,audits};
}
test('single approval marks all canceled, preserving old IDs; no network POST or trigger',()=>{
 const f=fixture(),r=f.ctx.mtsRecRetryCanceledAll();
 assert.equal(r.marked,4);
 assert.equal(f.calls.filter(x=>x[0]==='mark').length,4);
 assert.ok(f.rows.every(x=>x['Статус конвертации']==='Повтор конвертации'));
 assert.deepEqual(f.rows.map(x=>x['ID конвертации']),['900','901','902','903']);
 assert.equal(f.triggers.length,0);
 assert.equal(f.props.size,0);
 assert.equal(f.alerts.filter(x=>x.at(-1)==='YES_NO').length,1);
});
test('old canceled queue is retired and its triggers cannot POST after migration',()=>{
 const f=fixture({legacy:true});
 f.ctx.mtsRecRetryCanceledAll();
 assert.equal(f.props.has('MTS_REC_RETRY_CANCELED_ALL_V1'),false);
 assert.equal(f.triggers.length,0);
 assert.equal(f.ctx.mtsRecRetryCanceledAllContinue().skipped,true);
});
test('unverified rows remain canceled, successful ones still enter regular worker',()=>{
 const f=fixture({withArtifacts:true}),r=f.ctx.mtsRecRetryCanceledAll();
 assert.equal(r.marked,3);assert.equal(r.blocked,1);
 assert.equal(f.rows[1]['Статус конвертации'],'cancelled');
 assert.equal(f.rows[1]['ID конвертации'],'901');
 assert.ok(f.audits.some(x=>x[3]==='требует внимания'));
});
test('duplicate record IDs are never marked for retry',()=>{
 const f=fixture({statuses:['canceled','canceled','canceled'],duplicate:true});
 const r=f.ctx.mtsRecRetryCanceledAll();
 assert.equal(r.marked,1);assert.equal(r.blocked,2);
 assert.equal(f.rows[0]['Статус конвертации'],'canceled');
});
test('declined approval does nothing, including legacy cleanup',()=>{
 const f=fixture({decline:true,legacy:true});
 assert.equal(f.ctx.mtsRecRetryCanceledAll(),undefined);
 assert.equal(f.rows[0]['Статус конвертации'],'canceled');
 assert.equal(f.triggers.length,1);
});
test('repeat invocation does not mark previously approved rows twice',()=>{
 const f=fixture();
 f.ctx.mtsRecRetryCanceledAll();
 assert.equal(f.ctx.mtsRecRetryCanceledAll(),undefined);
 assert.equal(f.calls.filter(x=>x[0]==='mark').length,4);
});
test('stop returns only pending retries to canceled without touching active MP4',()=>{
 const f=fixture({statuses:['Повтор конвертации','waiting','canceled']});
 const r=f.ctx.mtsRecRetryCanceledAllStop();
 assert.equal(r.changed,1);
 assert.equal(f.rows[0]['Статус конвертации'],'canceled');
 assert.equal(f.rows[1]['Статус конвертации'],'waiting');
 assert.equal(f.rows[2]['Статус конвертации'],'canceled');
});
