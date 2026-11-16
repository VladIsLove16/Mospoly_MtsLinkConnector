'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict');
const fs=require('node:fs'),vm=require('node:vm'),path=require('node:path'),crypto=require('node:crypto');
const source=fs.readFileSync(path.join(__dirname,'../src/RecordingViewerAudit.js'),'utf8');
const COLS=['ID записи','ID сессии','Дата записи','МТС: просмотр записи'];
const REC_PREFIX='https://my.mts-link.ru/j/57009065/27121321464/record-new/';
const wrong=REC_PREFIX+'26662411563';
function item(id,link=wrong,session='27121321464',date='2026-10-23 14:32:06'){
  return {'ID записи':String(id),'ID сессии':String(session),
    'Дата записи':date,'МТС: просмотр записи':link};
}
class Sheet{
  constructor(name,headers,records=[],id=22){
    this.name=name;this.rows=[headers.slice(),...records.map(r=>headers.map(h=>r[h]||''))];
    this.id=id;this.writes=[];this.formula=new Map();
  }
  getSheetId(){return this.id;}
  getName(){return this.name;}
  getLastRow(){return this.rows.length;}
  getLastColumn(){return this.rows[0].length;}
  setFrozenRows(){}
  clear(){this.rows=[];}
  getRange(row,col,n=1,width=1){
    const sh=this;
    return {
      getDisplayValues:()=>Array.from({length:n},(_,i)=>
        Array.from({length:width},(_,j)=>String(sh.rows[row+i-1]?.[col+j-1]??''))),
      getDisplayValue:()=>String(sh.rows[row-1]?.[col-1]??''),
      getFormula:()=>sh.formula.get(row+':'+col)||'',
      setValue:value=>{
        sh.rows[row-1][col-1]=String(value);
        sh.writes.push({row,col,value:String(value)});
        return this;
      },
      setValues:values=>{
        for(let i=0;i<values.length;i++){
          while(sh.rows.length<row+i)sh.rows.push([]);
          for(let j=0;j<values[i].length;j++)
            sh.rows[row+i-1][col+j-1]=values[i][j];
        }
        sh.writes.push({row,col,height:values.length,width});
        return this;
      }
    };
  }
}
function fixture({rows=[item('2134432087'),item('2134645031'),
  item('2134844103'),item('2147017301'),item('2147624903'),
  item('2158814691')],apiLinks=null,blockedId='',failRecordId='',
  existingIds=true}={}){
  const sheet=new Sheet('МТС Записи',COLS,rows,23);
  const shMap=new Map([['МТС Записи',sheet]]);
  const links=apiLinks||new Map(rows.map((r,i)=>[r['ID записи'],REC_PREFIX+(3000+i)]));
  const props=new Map(),calls=[],alerts=[],journal=[],triggers=[],events=[];
  let nextSheetId=24,nonce=0;
  const ui={Button:{YES:'YES',NO:'NO'},ButtonSet:{YES_NO:'YES_NO',OK:'OK'},
    response:'YES',alert:(...args)=>{alerts.push(args);return ui.response;}};
  const book={
    getSheetByName:n=>shMap.get(n)||null,
    insertSheet:n=>{
      const sh=new Sheet(n,[''],[],nextSheetId++);shMap.set(n,sh);return sh;
    }
  };
  const ctx=vm.createContext({
    mtsRoomsNormalize_:v=>String(v).trim().toLowerCase(),
    mtsRecColumns_:sh=>Object.fromEntries(sh.rows[0].map((h,i)=>
      [String(h).toLowerCase(),i+1])),
    mtsRecSheet_:()=>sheet,
    mtsRoomsItems_:v=>v,
    mtsRecViewLink_:link=>/^https:\/\/my\.mts-link\.ru\/\S+$/.test(link)?link:'',
    mtsRoomsApi_:(_method,uri)=>{
      calls.push(uri);
      assert.match(uri,/^records\?from=/);
      assert.match(uri,/&id=\d+&limit=10$/);
      const id=/&id=(\d+)/.exec(uri)?.[1];
      if(id===blockedId){const e=Error('Forbidden');e.httpCode=403;throw e;}
      if(id===failRecordId)throw Error('Temporary API error');
      if(!links.has(id))return [];
      const row=rows.find(x=>x['ID записи']===id);
      return [{id:Number(id),eventSession:{id:Number(row['ID сессии'])},
        link:links.get(id)}];
    },
    SpreadsheetApp:{getActiveSpreadsheet:()=>book,getUi:()=>ui},
    Utilities:{
      DigestAlgorithm:{SHA_256:'SHA_256'},
      computeDigest:(_alg,s)=>[...crypto.createHash('sha256').update(s).digest()],
      base64EncodeWebSafe:arr=>Buffer.from(arr).toString('base64url'),
      getUuid:()=>String(++nonce)
    },
    PropertiesService:{getScriptProperties:()=>({
      getProperty:k=>props.get(k)||'',setProperty:(k,v)=>props.set(k,String(v)),
      deleteProperty:k=>props.delete(k)
    })},
    ScriptApp:{
      getProjectTriggers:()=>triggers.slice(),
      deleteTrigger:t=>{const i=triggers.indexOf(t);if(i>=0)triggers.splice(i,1);},
      newTrigger:handler=>({
        timeBased(){return this;},
        after(ms){assert.equal(ms,60000);return this;},
        create(){triggers.push({getHandlerFunction:()=>handler});return this;}
      })
    },
    LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock(){}})},
    mtsAuditWrite_:(...args)=>{
      events.push(['audit',args[3],args[4]]);journal.push(args);return true;
    },
    Logger:{log:()=>{}}
  });
  // Load the actual canonical URL helper without overriding the Sheet fixture
  // and its API client with the rest of Recordings.js.
  const recording=fs.readFileSync(path.join(__dirname,'../src/Recordings.js'),'utf8');
  const start=recording.indexOf('function mtsRecSpecificViewerUrl_(record){');
  const end=recording.indexOf('/** Source metadata',start);
  assert.ok(start>0&&end>start);
  vm.runInContext(recording.slice(start,end),ctx,{filename:'RecordViewerHelper.js'});
  vm.runInContext(source,ctx,{filename:'RecordingViewerAudit.js'});
  return {ctx,sheet,shMap,links,props,calls,alerts,ui,journal,triggers,events,
    get report(){return shMap.get('МТС Проверка ссылок')},
    scanKey:'MTS_REC_VIEW_SCAN_V1',reportKey:'MTS_REC_VIEW_REPORT_V1'};
}

test('six DevOps IDs with one saved URL: audit detects duplicates, unique API links',()=>{
  const f=fixture(),initial=JSON.stringify(f.sheet.rows);
  const r=f.ctx.mtsRecViewerAuditFromMenu();
  assert.equal(r.complete,true);
  assert.equal(r.stats.scanned,6);
  assert.equal(r.stats.duplicateSaved,6);
  assert.equal(r.stats.duplicateApi,0);
  assert.equal(r.stats.replace,6);
  assert.equal(JSON.stringify(f.sheet.rows),initial,'read-only scan cannot modify records');
  assert.equal(f.calls.length,6,'exact ID queries only');
  assert.equal(f.report.rows.length,7);
  assert.equal(f.report.rows[1][6],'ОБНОВИТЬ');
  assert.equal(f.props.has(f.scanKey),false);
  assert.equal(f.triggers.length,0);
});

test('apply repairs only unique reverified links, journals original URL before changes',()=>{
  const f=fixture();
  f.ctx.mtsRecViewerAuditFromMenu();
  const result=f.ctx.mtsRecViewerApplyFromMenu();
  assert.equal(result.complete,true);
  assert.equal(result.stats.changed,6);
  assert.deepEqual(f.sheet.rows.slice(1).map(r=>r[3]),
    f.sheet.rows.slice(1).map((r,i)=>
      'https://my.mts-link.ru/57009065/27121321464/record-new/'+
      (3000+i)+'/record-file/'+r[0]));
  assert.equal(f.sheet.writes.length,6);
  assert.equal(f.journal.filter(r=>r[3]==='подготовлено').length,6);
  assert.equal(f.journal.filter(r=>r[3]==='применено').length,6);
  const idx=f.events.findIndex(x=>x[1]==='подготовлено');
  assert.ok(idx>=0);
  assert.ok(f.journal.some(r=>r[4].includes(wrong)&&
    r[4].includes('/record-new/3000/record-file/2134432087')));
  // Existing sheet is never touched by scanner before explicit approval.
  assert.equal(f.props.has('MTS_REC_VIEW_APPLY_V1'),false);
});

test('shared record-new landing link becomes DISTINCT per-file links after exact ID checks',()=>{
  const rows=[item('2134432087'),item('2134645031'),item('2147017301')];
  const links=new Map(rows.map(r=>[r['ID записи'],wrong]));
  const f=fixture({rows,apiLinks:links});
  const r=f.ctx.mtsRecViewerAuditFromMenu();
  assert.equal(r.stats.duplicateApi,0);
  assert.equal(r.stats.replace,3);
  assert.equal(f.report.rows[1][6],'ОБНОВИТЬ');
  const apply=f.ctx.mtsRecViewerApplyFromMenu();
  assert.equal(apply.stats.changed,3);
  assert.equal(new Set(f.sheet.rows.slice(1).map(r=>r[3])).size,3);
  assert.ok(f.sheet.rows.slice(1).every(r=>r[3].endsWith('/record-file/'+r[0])));
});

test('API response is scoped by BOTH record ID and session; rejects foreign session',()=>{
  const rows=[item('1234567',wrong,'1001')];
  const f=fixture({rows});
  f.ctx.mtsRoomsApi_=()=>[{id:1234567,eventSession:{id:1002},
    link:REC_PREFIX+'4321'}];
  const r=f.ctx.mtsRecViewerAuditFromMenu();
  assert.equal(r.stats.notfound,1);
  assert.equal(r.stats.replace,0);
});

test('already-correct current link stays unchanged on repair',()=>{
  const rows=[item('1001','https://my.mts-link.ru/57009065/27121321464/record-new/3000/record-file/1001')];
  const f=fixture({rows});
  const r=f.ctx.mtsRecViewerAuditFromMenu();
  assert.equal(r.stats.matched,1);
  const done=f.ctx.mtsRecViewerApplyFromMenu();
  assert.equal(done.stats.changed,0);
  assert.equal(f.sheet.writes.length,0);
});

test('stale report edits block approval rather than trusting changed audit cells',()=>{
  const f=fixture();f.ctx.mtsRecViewerAuditFromMenu();
  f.report.rows[1][5]='https://evil.example.org/record-new/1';
  const result=f.ctx.mtsRecViewerApplyFromMenu();
  assert.equal(result.error,true);
  assert.equal(f.sheet.writes.length,0);
});

test('a newly edited source row is never overwritten on repair',()=>{
  const f=fixture();f.ctx.mtsRecViewerAuditFromMenu();
  f.sheet.rows[1][3]='https://my.mts-link.ru/manual-override';
  const r=f.ctx.mtsRecViewerApplyFromMenu();
  assert.equal(r.stats.changed,5);
  assert.equal(r.stats.errors,1);
  assert.equal(f.sheet.rows[1][3],'https://my.mts-link.ru/manual-override');
});

test('API HTTP 403 aborts on row without modifying records or scheduling retries',()=>{
  const f=fixture({blockedId:'2134432087'});
  const r=f.ctx.mtsRecViewerAuditFromMenu();
  assert.equal(r.blocked,true);
  assert.equal(f.sheet.writes.length,0);
  assert.equal(f.triggers.length,0);
  assert.equal(f.props.has(f.scanKey),true);
});

test('one bad API response does not stop rest of full-sheet audit',()=>{
  const f=fixture({failRecordId:'2134645031'});
  const r=f.ctx.mtsRecViewerAuditFromMenu();
  assert.equal(r.complete,true);
  assert.equal(r.stats.error,1);
  assert.equal(r.stats.replace,5);
  assert.equal(f.calls.length,6);
});

test('dates in ISO and Russian format are accepted; invalid leap date rejected',()=>{
  const f=fixture();
  assert.equal(f.ctx.mtsRecViewerIsoDate_('2026-10-23 14:32:06'),'2026-10-23');
  assert.equal(f.ctx.mtsRecViewerIsoDate_('23.10.2026 14:32:06'),'2026-10-23');
  assert.equal(f.ctx.mtsRecViewerIsoDate_('31.02.2026'),'');
});

test('cancelling scan does not issue any GET or create a report',()=>{
  const f=fixture();f.ui.response='NO';
  assert.equal(f.ctx.mtsRecViewerAuditFromMenu(),undefined);
  assert.equal(f.calls.length,0);
  assert.equal(f.report,undefined);
});

test('time-budget scan resumes with single trigger and checks every record',()=>{
  const rows=Array.from({length:25},(_,i)=>item(String(2000+i)));
  const f=fixture({rows});
  let now=0;f.ctx.clock=()=>{now+=14000;return now;};
  vm.runInContext('Date.now=clock',f.ctx);
  let r=f.ctx.mtsRecViewerAuditFromMenu(),runs=0;
  assert.equal(r.complete,false);
  assert.equal(f.triggers.length,1);
  while(!r.complete&&runs++<20)r=f.ctx.mtsRecViewerAuditContinue();
  assert.equal(r.complete,true);
  assert.equal(f.calls.length,25);
  assert.equal(f.triggers.length,0);
});

test('applying updated URLs is safe on repeated invocation',()=>{
  const f=fixture();
  f.ctx.mtsRecViewerAuditFromMenu();f.ctx.mtsRecViewerApplyFromMenu();
  const count=f.sheet.writes.length;
  const r=f.ctx.mtsRecViewerApplyFromMenu();
  assert.equal(r.complete,true);
  assert.equal(f.sheet.writes.length,count);
});

test('mismatched record-file suffix from API is rejected, never silently repaired',()=>{
  const id='2134432087';
  const rows=[item(id)];
  const full=REC_PREFIX+'3000/record-file/9999999999';
  const f=fixture({rows,apiLinks:new Map([[id,full]])});
  const report=f.ctx.mtsRecViewerAuditFromMenu();
  assert.equal(report.stats.invalidUrl,1);
  assert.equal(report.stats.noUrl,0);
  assert.equal(report.stats.replace,0);
  assert.equal(f.report.rows[1][6],'ССЫЛКА API ОТКЛОНЕНА');
  assert.match(f.report.rows[1][7],/ID записи/);
  assert.equal(f.ctx.mtsRecViewerApplyFromMenu().stats.changed,0);
});
test('record-new landing can only gain a file suffix after exact API session match',()=>{
  const rows=[item('2134432087',wrong,'27121321464')];
  const f=fixture({rows});
  f.ctx.mtsRoomsApi_=()=>[{id:2134432087,eventSession:{id:1002},
    link:REC_PREFIX+'3000'}];
  const scan=f.ctx.mtsRecViewerAuditFromMenu();
  assert.equal(scan.stats.notfound,1);
  assert.equal(scan.stats.replace,0);
});

test('verified API eventSession may differ from routing ID in my.mts-link.ru URL',()=>{
  const id='2134432087';
  const f=fixture({rows:[item(id)],apiLinks:new Map([
    [id,'https://my.mts-link.ru/j/57009065/12345678999/record-new/3000?tracking=1']
  ])});
  const report=f.ctx.mtsRecViewerAuditFromMenu();
  assert.equal(report.complete,true);
  assert.equal(report.stats.replace,1);
  assert.equal(report.stats.noUrl,0);
  assert.equal(report.stats.invalidUrl,0);
  assert.equal(f.report.rows[1][5],
    'https://my.mts-link.ru/57009065/12345678999/record-new/3000/record-file/'+id);
  assert.equal(f.ctx.mtsRecViewerApplyFromMenu().stats.changed,1);
});

test('invalid URL and missing API link have different detailed statuses',()=>{
  const id='2134432087';
  const f=fixture({rows:[item(id)],apiLinks:new Map([[id,
    'https://my.mts-link.ru/some/unexpected/url']])});
  let r=f.ctx.mtsRecViewerAuditFromMenu();
  assert.equal(r.stats.invalidUrl,1);
  assert.equal(r.stats.noUrl,0);
  assert.equal(f.report.rows[1][6],'ССЫЛКА API ОТКЛОНЕНА');
  assert.match(f.report.rows[1][7],/путь не распознан/);
  f.links.set(id,'');
  r=f.ctx.mtsRecViewerAuditFromMenu();
  assert.equal(r.stats.invalidUrl,0);
  assert.equal(r.stats.noUrl,1);
  assert.equal(f.report.rows[1][6],'НЕТ ССЫЛКИ API');
  assert.match(f.report.rows[1][7],/не вернул ссылку/);
});
