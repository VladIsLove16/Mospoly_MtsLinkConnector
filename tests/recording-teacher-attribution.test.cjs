'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict');
const fs=require('node:fs'),vm=require('node:vm'),path=require('node:path'),crypto=require('node:crypto');
const source=fs.readFileSync(path.join(__dirname,'../src/RecordingTeacher.js'),'utf8');
const META=['Дисциплина','Преподаватель','ссылка'];
const REC=['ID записи','ID сессии','Преподаватель'];
const PREFIX='MTS_ROOMS_STATE_V1\n';
const meeting=(id,teacher,title='Математика')=>({
  title,teacher,link:'https://my.mts-link.ru/meetings/'+id,
  note:PREFIX+JSON.stringify({sessionId:String(id),eventId:String(50000+Number(id)),
    title,ownerId:'101',link:'https://my.mts-link.ru/meetings/'+id})
});
const recording=(id,session,teacher='',formula='')=>({
  'ID записи':String(id),'ID сессии':String(session),'Преподаватель':teacher,
  formula
});
function fixture({meetings=[
  meeting(1001,'Иванов И.И.'),meeting(1002,'Петров П.П.'),
  meeting(1003,'Иванов И.И.; Петров П.П.'),meeting(1004,''),
  meeting(1005,'Сидоров С.С.'),meeting(1005,'Иванов И.И.')
],records=[
  recording(1,1001),recording(2,1002),recording(3,1003),
  recording(4,1004),recording(5,1005),recording(6,1999),
  recording(7,1001,'Ручной преподаватель'),recording(8,1001,'','=FORMULA()')
]}={}){
  const props=new Map(),audit=[],alerts=[],writes=[],triggers=[];
  const master={
    getLastRow:()=>meetings.length+1,getLastColumn:()=>META.length,
    getRange:(start,col,n=1,width=1)=>({
      getNotes:()=>Array.from({length:n},(_,i)=>[meetings[start+i-2]?.note||'']),
      getDisplayValues:()=>Array.from({length:n},(_,i)=>Array.from({length:width},(_,j)=>{
        const v=meetings[start+i-2],field=META[col+j-1];
        return field==='Дисциплина'?v.title:field==='Преподаватель'?v.teacher:v.link;
      }))
    })
  };
  const sheet={
    getSheetId:()=>23,getLastRow:()=>records.length+1,getLastColumn:()=>REC.length,
    getRange:(row,col,n=1,width=1)=>({
      getDisplayValues:()=>Array.from({length:n},(_,i)=>Array.from({length:width},(_,j)=>
        String(records[row+i-2][REC[col+j-1]]||''))),
      getDisplayValue:()=>String(records[row-2][REC[col-1]]||''),
      getFormula:()=>records[row-2].formula||'',
      setValue:value=>{
        writes.push({row,col,name:REC[col-1],value});
        records[row-2][REC[col-1]]=String(value);
      }
    })
  };
  const ui={
    Button:{YES:'YES',NO:'NO'},ButtonSet:{YES_NO:'YES_NO',OK:'OK'},
    response:'YES',alert:(...args)=>{alerts.push(args);return ui.response;}
  };
  const sandbox={
    MTS_ROOMS:{statePrefix:PREFIX},
    mtsAutoMaster_:()=>master,
    mtsRoomsHeaderMap_:()=>({'ссылка':[3],'преподаватель':[2]}),
    mtsRecSheet_:()=>sheet,
    mtsRecColumns_:()=>Object.fromEntries(REC.map((x,i)=>[x.toLowerCase(),i+1])),
    mtsRoomsNormalize_:name=>String(name).toLowerCase(),
    Logger:{log:()=>{}},
    Utilities:{
      DigestAlgorithm:{SHA_256:'SHA_256'},
      computeDigest:(_alg,value)=>[...crypto.createHash('sha256').update(value).digest()],
      base64EncodeWebSafe:value=>Buffer.from(value).toString('base64url'),
      getUuid:()=> 'uuid'
    },
    PropertiesService:{getScriptProperties:()=>({
      getProperty:key=>props.get(key)||'',
      setProperty:(key,value)=>props.set(key,String(value)),
      deleteProperty:key=>props.delete(key)
    })},
    LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock:()=>{}})},
    ScriptApp:{
      getProjectTriggers:()=>triggers.slice(),
      deleteTrigger:t=>{const i=triggers.indexOf(t);if(i>=0)triggers.splice(i,1);},
      newTrigger:handler=>({
        timeBased(){return this;},
        after(ms){assert.equal(ms,60000);return this;},
        create(){triggers.push({getHandlerFunction:()=>handler});}
      })
    },
    SpreadsheetApp:{getUi:()=>ui},
    mtsAuditWrite_:(...args)=>{audit.push(args);return true;}
  };
  const ctx=vm.createContext(sandbox);
  vm.runInContext(source,ctx,{filename:'RecordingTeacher.js'});
  return {ctx,meetings,records,props,audit,alerts,writes,triggers,ui,
    key:'MTS_RECORD_TEACHER_BACKFILL_V1'};
}

test('teacher list is copied as provided, with multiple people in the same cell',()=>{
  const f=fixture(),fn=f.ctx.mtsRecTeacherValue_;
  assert.equal(fn(['Иванов И.И.']),'Иванов И.И.');
  assert.equal(fn([' Иванов И.И. ','иванов и.и.']),'Иванов И.И.');
  assert.equal(fn(['Иванов И.И.','Петров П.П.']),'Иванов И.И.\nПетров П.П.');
  assert.equal(fn(['Иванов И.И.; Петров П.П.']),'Иванов И.И.; Петров П.П.');
  assert.equal(fn(['Иванов И.И.\nПетров П.П.']),'Иванов И.И.\nПетров П.П.');
  assert.equal(fn(['Иванов И.И. и Петров П.П.']),'Иванов И.И. и Петров П.П.');
  assert.equal(fn(['Иванов И.И. / Петров П.П.']),'Иванов И.И. / Петров П.П.');
  assert.equal(fn([]),'');
});

test('index is based on permanent meeting sessionId, never discipline or room owner',()=>{
  const f=fixture(),index=f.ctx.mtsRecTeacherIndex_();
  assert.equal(index.get('1001').value,'Иванов И.И.');
  assert.equal(index.get('1002').value,'Петров П.П.');
  assert.equal(index.get('1003').kind,'sourced');
  assert.equal(index.get('1003').value,'Иванов И.И.; Петров П.П.');
  assert.equal(index.get('1004').kind,'missing');
  assert.equal(index.get('1005').kind,'ambiguous');
  assert.equal(index.has('1999'),false);
});

test('existing records: preserve teacher list, unknown and duplicate-session conflicts stay blank, manual values/formulas retained',()=>{
  const f=fixture();
  const res=f.ctx.mtsRecTeacherBackfillFromMenu();
  assert.equal(res.complete,true);
  assert.equal(res.totals.scanned,8);
  assert.equal(res.totals.filled,3);
  assert.equal(res.totals.ambiguous,1);
  assert.equal(res.totals.missing,1);
  assert.equal(res.totals.unmatched,1);
  assert.equal(res.totals.existing,2);
  assert.deepEqual(f.writes.map(w=>w.row),[2,3,4]);
  assert.deepEqual(f.records.map(x=>x['Преподаватель']),[
    'Иванов И.И.','Петров П.П.','Иванов И.И.; Петров П.П.','','','','Ручной преподаватель',''
  ]);
  assert.equal(f.records[7].formula,'=FORMULA()');
  assert.equal(f.props.has(f.key),false);
  assert.equal(f.triggers.length,0);
  assert.ok(f.audit.some(x=>x[5]==='Преподаватели записей'));
});

test('idempotent rerun does not overwrite confirmed historical teachers',()=>{
  const f=fixture();
  f.ctx.mtsRecTeacherBackfillFromMenu();
  const n=f.writes.length;
  const second=f.ctx.mtsRecTeacherBackfillFromMenu();
  assert.equal(second.complete,true);
  assert.equal(second.totals.filled,0);
  assert.equal(f.writes.length,n);
});

test('cancel makes no changes and starts no scheduled job',()=>{
  const f=fixture();f.ui.response='NO';
  assert.equal(f.ctx.mtsRecTeacherBackfillFromMenu(),undefined);
  assert.equal(f.writes.length,0);
  assert.equal(f.props.has(f.key),false);
  assert.equal(f.triggers.length,0);
});

test('time-based backfill resumes in dedicated one-shot triggers across entire sheet',()=>{
  const records=Array.from({length:34},(_,i)=>recording(100+i,1001));
  const f=fixture({meetings:[meeting(1001,'Иванов И.И.')],records});
  let t=0;f.ctx.mockClock=()=>{t+=14000;return t;};
  vm.runInContext('Date.now=mockClock',f.ctx);
  let result=f.ctx.mtsRecTeacherBackfillFromMenu(),tries=0;
  assert.equal(result.complete,false);
  assert.ok(result.totals.scanned>0&&result.totals.scanned<34);
  assert.equal(f.triggers.length,1);
  while(!result.complete&&tries++<20)
    result=f.ctx.mtsRecTeacherBackfillContinue();
  assert.equal(result.complete,true);
  assert.equal(result.totals.filled,34);
  assert.equal(f.writes.length,34);
  assert.equal(f.triggers.length,0);
  assert.equal(f.props.has(f.key),false);
});

test('changed source teacher blocks unsafe continuation without overwrites',()=>{
  const records=Array.from({length:25},(_,i)=>recording(100+i,1001));
  const meetings=[meeting(1001,'Иванов И.И.')];
  const f=fixture({meetings,records});
  let clock=0;f.ctx.mockClock=()=>{clock+=17000;return clock;};
  vm.runInContext('Date.now=mockClock',f.ctx);
  const first=f.ctx.mtsRecTeacherBackfillFromMenu();
  assert.equal(first.complete,false);
  const writes=f.writes.length;
  meetings[0].teacher='Петров П.П.';
  assert.throws(()=>f.ctx.mtsRecTeacherBackfillContinue(),/изменился/);
  assert.equal(f.writes.length,writes);
  assert.equal(f.triggers.length,0);
});

test('original discovery paths all set teacher on newly appended records',()=>{
  const files=['src/Recordings.js','src/BulkOperations.js',
    'src/RecordingAutomation.js','src/RecordingOwners.js'];
  for(const file of files){
    const s=fs.readFileSync(path.join(__dirname,'..',file),'utf8');
    assert.match(s,/'Преподаватель':/,'New record path missing field: '+file);
  }
});

test('stale meeting link cannot attribute an old teacher to current session',()=>{
  const meetingRow=meeting(1001,'Иванов И.И.');
  meetingRow.note=PREFIX+JSON.stringify({sessionId:'1001',eventId:'51001',
    title:'Математика',ownerId:'101',link:'https://stale.invalid/meeting'});
  const f=fixture({meetings:[meetingRow],records:[recording(1,1001)]});
  assert.equal(f.ctx.mtsRecTeacherIndex_().has('1001'),false);
  const r=f.ctx.mtsRecTeacherBackfillFromMenu();
  assert.equal(r.totals.unmatched,1);
  assert.equal(f.writes.length,0);
});

test('two teachers from separate master columns are both kept for the same session',()=>{
  const f=fixture({meetings:[meeting(1001,'Иванов И.И.')],records:[recording(1,1001)]});
  const entry=f.ctx.mtsRecTeacherCandidates_(['Иванов И.И.','Петров П.П.']);
  assert.equal(entry.kind,'sourced');
  assert.equal(entry.value,'Иванов И.И.\nПетров П.П.');
});
