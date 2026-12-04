'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');
const source=fs.readFileSync(path.join(__dirname,'../src/ArchiveQueue.js'),'utf8');
function fixture({initial=['Не проверена','Не проверена'],history=[],busy=false,submitFails=false,skipFirst=false,echoAccepted=false}={}){
 const rows=initial.map((status,i)=>({row:i+2,rid:String(100+i),sid:String(500+i),id:status==='waiting'?String(900+i):'',status}));
 let remote=history,seq=0,held=false,blocked=busy,fail=submitFails,changedHash=false;
 const accepted=new Map();
 const props=new Map(),triggers=[],calls=[],comments=[];
 const sh={getSheetId:()=>7};
 const book={getId:()=> 'book'};
 const state=()=>({version:1,id:'job',bookId:'book',sheetId:'7',hash:'snapshot',last:rows.length+1,next:2,
   status:'running',triggerUid:'trigger',started:0,completed:0,skipped:0,active:null,reason:''});
 const ctx=vm.createContext({
   PropertiesService:{getScriptProperties:()=>({getProperty:k=>props.get(k)||null,setProperty:(k,v)=>props.set(k,v),deleteProperty:k=>props.delete(k)})},
   LockService:{getScriptLock:()=>({tryLock:()=>{if(held)return false;held=true;return true;},releaseLock:()=>{held=false;}})},
   ScriptApp:{getProjectTriggers:()=>triggers.slice(),deleteTrigger:t=>{triggers.splice(triggers.indexOf(t),1);}},
   SpreadsheetApp:{openById:id=>{assert.equal(id,'book');return book;},flush:()=>{}},
   mtsArchiveSheet_:()=>sh,
   mtsArchiveMetaSnapshot_:(sh,last)=>({hash:changedHash?'changed':'snapshot',last,ids:rows.map(r=>r.rid),sessions:rows.map(r=>r.sid)}),
   mtsArchiveExpState_:()=>null,
   mtsArchiveExpRemote_:()=>remote.slice(),
   mtsArchiveExpId_:v=>/^[1-9]\d*$/.test(String(v||''))?String(v):'',
   mtsArchiveExpActive_:x=>!['completed','failed','error','canceled','cancelled'].includes(x.state),
   mtsArchiveExpExact_:(items,sel)=>items.filter(x=>String(x.recordFile.id)===sel.rid&&String(x.recordFile.eventSession.id)===sel.sid),
   mtsArchiveExpFresh_:sel=>{assert.equal(sel.rid,sel.c.get('ID записи'));assert.equal(sel.sid,sel.c.get('ID сессии'));},
   mtsRecContext_:(sh,n)=>{
     const r=rows[n-2];
     return {get:name=>({'ID записи':r.rid,'ID сессии':r.sid,'ID конвертации':r.id,'Статус конвертации':r.status})[name]||'',
       set:(name,value)=>{if(name==='ID конвертации')r.id=String(value);if(name==='Статус конвертации')r.status=value;if(name==='Комментарий')comments.push(value);}};
   },
   mtsArchiveExpConvertPlan_:sel=>{assert.ok(held);calls.push('plan:'+sel.rid);
     if(skipFirst&&sel.rid==='100')throw Error('invalid metadata');
     return {p:{owner:{id:'42'}},existing:null};},
   mtsArchiveExpSubmit_:(sel,plan)=>{assert.ok(held);calls.push('post:'+sel.rid);
     sel.c.set('Статус конвертации','Запрос отправлен — проверить');
     if(fail)throw Error('ambiguous POST');
     if(blocked){sel.c.set('Статус конвертации','Ожидает лимита МТС');return {deferred:true,kind:blocked===true?'busy':blocked,reason:'busy'};}
     const id=String(++seq+1000);sel.c.set('ID конвертации',id);sel.c.set('Статус конвертации','waiting');
     accepted.set(id,sel.rid);
     if(echoAccepted)remote=remote.concat({id,state:'processing',recordFile:{id:sel.rid,eventSession:{id:sel.sid}}});
     return {id,status:'waiting'};},
   mtsRoomsApi_:(method,route)=>{const id=route.split('/').pop();return {id,recordFileId:accepted.get(id)};},
   mtsRecRefresh_:(c,map)=>{assert.ok(held);const id=c.get('ID конвертации');calls.push('check:'+id);
     const match=map&&map.get(id);const status=match?match.state:'completed';c.set('Статус конвертации',status);return status;},
   mtsArchiveExpAdopt_:(sel,x)=>{sel.c.set('ID конвертации',String(x.id));sel.c.set('Статус конвертации',x.state);return x.state;},
   mtsArchiveMetaError_:e=>String(e.message||e),Logger:{log:()=>{}}
 });
 vm.runInContext(source,ctx);
 ctx.mtsArchiveQueueRows_=()=>rows.map(r=>({...r}));
 ctx.mtsArchiveQueueSave_(state());
 triggers.push({getHandlerFunction:()=> 'mtsArchiveQueueTick',getUniqueId:()=> 'trigger'});
 return {ctx,rows,calls,comments,props,triggers,run:()=>ctx.mtsArchiveQueueTick({triggerUid:'trigger'}),state:()=>ctx.mtsArchiveQueueState_(),
   setBusy:v=>{blocked=v;},setRemote:v=>{remote=v;},setChanged:()=>{changedHash=true;}};
}
test('queue starts multiple MP4s in one tick without waiting',()=>{
 const f=fixture();
 assert.equal(f.run().status,'running');
 assert.deepEqual(f.calls,['plan:100','post:100','plan:101','post:101']);
 assert.equal(f.state().active.rid,'101');
 assert.equal(f.run().status,'completed');
 assert.deepEqual(f.calls,['plan:100','post:100','plan:101','post:101','check:1001','check:1002']);
 assert.equal(f.rows[0].status,'completed');
 assert.equal(f.state().started,2);
 assert.equal(f.state().completed,2);
 assert.equal(f.triggers.length,0);
});
test('existing manually launched MP4 is checked but does not block another POST',()=>{
 const existing={id:900,state:'waiting',recordFile:{id:100,eventSession:{id:500}}};
 const f=fixture({initial:['waiting','Не проверена'],history:[existing]});
 assert.equal(f.run().status,'running');assert.deepEqual(f.calls,['check:900','plan:101','post:101']);
 assert.equal(f.rows[0].status,'waiting');assert.equal(f.rows[1].status,'waiting');
 f.setRemote([{...existing,state:'completed'}]);f.run();
 assert.deepEqual(f.calls,['check:900','plan:101','post:101','check:1001','check:900']);
});
test('owner busy defers row, ambiguous POST stops and cancellation never calls POST',()=>{
 const f=fixture({busy:true});
 f.run();assert.deepEqual(f.calls,['plan:100','post:100','plan:101']);assert.equal(f.rows[0].status,'Ожидает лимита МТС');
 f.setBusy(false);f.run();assert.equal(f.state().started,2);
 const a=fixture({submitFails:true});
 assert.equal(a.run().status,'error');assert.equal(a.rows[0].status,'Запрос отправлен — проверить');
 assert.equal(a.run().status,'error');assert.equal(a.calls.filter(c=>c.startsWith('post:')).length,1);
 const b=fixture();b.props.set('MTS_ARCHIVE_QUEUE_CANCEL_V1','job');
 assert.equal(b.run().status,'stopped');assert.equal(b.calls.length,0);
});
test('unverified existing job blocks dispatch; changed snapshot and row errors are safe',()=>{
 const a=fixture({initial:['waiting','Не проверена']});
 assert.equal(a.run().status,'error');assert.equal(a.calls.length,0);
 const b=fixture();b.setChanged();assert.equal(b.run().status,'error');assert.equal(b.calls.length,0);
 const c=fixture({skipFirst:true});c.run();
 assert.equal(c.rows[0].status,'Архив: требуется проверка');
 assert.equal(c.state().skipped,1);assert.deepEqual(c.calls,['plan:100','plan:101','post:101']);
});

test('server accepts another MP4 on the same owner while the previous job remains active',()=>{
 const f=fixture();f.run();
 assert.equal(f.rows[0].status,'waiting');
 assert.equal(f.rows[1].status,'waiting');
 assert.equal(f.state().started,2);
});

test('multiple accepted IDs remain trustworthy after disappearing from active history',()=>{
 const f=fixture();f.run();assert.equal(f.state().started,2);
 f.setRemote([]);
 assert.equal(f.run().status,'completed');
 assert.equal(f.state().completed,2);
 assert.equal(f.rows.every(r=>r.status==='completed'),true);
 assert.equal([...f.props.keys()].filter(k=>k.startsWith('MTS_ARCHIVE_CONVERSION_V1:')).length,0);
});

test('organization quota and API rate limit stop further POSTs in this tick, then retry',()=>{
 for(const kind of ['organization','rate']){
   const f=fixture({busy:kind});f.run();
   assert.deepEqual(f.calls,['plan:100','post:100']);
   assert.equal(f.state().status,'running');
   f.setBusy(false);f.run();
   assert.equal(f.state().started,2);
 }
});

test('selected scope sends only selected rows, including disjoint selections',()=>{
 const f=fixture({initial:Array(6).fill('Не проверена')});
 const s=f.state();s.ranges=[[3,3],[5,6]];f.ctx.mtsArchiveQueueSave_(s);
 f.run();assert.deepEqual(f.calls.filter(x=>x.startsWith('post:')),['post:101','post:103','post:104']);
 assert.equal(f.rows[0].status,'Не проверена');assert.equal(f.rows[2].status,'Не проверена');
});
test('10-job cap allows 10 concurrent submissions, not 11',()=>{
 const f=fixture({initial:Array(30).fill('Не проверена')});
 f.run();assert.equal(f.state().started,10);
 assert.equal(f.rows.filter(r=>r.status==='waiting').length,10);
 assert.equal(f.rows[10].status,'Не проверена');
});
test('existing server conversions outside archive do not consume its local cap',()=>{
 const history=Array.from({length:24},(_,i)=>({id:2000+i,state:'waiting',recordFile:{id:3000+i,eventSession:{id:4000+i}}}));
 const f=fixture({initial:Array(4).fill('Не проверена'),history});
 f.run();assert.equal(f.state().started,4);
});
test('probe stops at first explicit refusal instead of trying additional rows',()=>{
 const f=fixture({initial:Array(25).fill('Не проверена'),busy:true});
 const s=f.state();s.probe={owner:'',ids:[],peak:0,processingPeak:0};f.ctx.mtsArchiveQueueSave_(s);
 assert.equal(f.run().status,'completed');
 assert.equal(f.calls.filter(x=>x.startsWith('post:')).length,1);
});

test('probe confirms peak 10 distinct active IDs from live-history mock',()=>{
 const f=fixture({initial:Array(30).fill('Не проверена'),echoAccepted:true});
 const s=f.state();s.probe={owner:'',ids:[],peak:0,processingPeak:0};f.ctx.mtsArchiveQueueSave_(s);
 assert.equal(f.run().status,'completed');
 assert.equal(f.state().probe.ids.length,10);
 assert.equal(f.state().probe.peak,10);
 assert.equal(f.state().probe.processingPeak,10);
 assert.equal(f.calls.filter(x=>x.startsWith('post:')).length,10);
});

test('bad rows do not block healthy rows and are never submitted',()=>{
 const f=fixture({initial:Array(5).fill('Не проверена')});
 f.rows[0].rid='';f.rows[0].issue='Пустой ID записи';
 f.rows[1].rid='102';f.rows[1].issue='Повторяющийся ID записи 102';
 f.rows[2].issue='Повторяющийся ID записи 102';
 f.rows[3].sid='';f.rows[3].issue='Пустой или некорректный ID сессии';
 f.run();
 assert.deepEqual(f.calls.filter(x=>x.startsWith('post:')),['post:104']);
 assert.equal(f.state().warnings.count,4);
 assert.equal(f.rows[1].status,'Не проверена');
 assert.equal(f.run().status,'completed');
});

test('350 local archive records fill 10 places, then replenish five finished jobs',()=>{
 const f=fixture({initial:Array(350).fill('Не проверена'),echoAccepted:true});
 f.run();assert.equal(f.state().started,10);
 f.setRemote(f.rows.slice(5,10).map(r=>({id:r.id,state:'waiting',recordFile:{id:r.rid,eventSession:{id:r.sid}}})));
 f.run();assert.equal(f.state().started,15);
 assert.equal(f.rows.filter(r=>r.status==='waiting').length,10);
 assert.equal(f.rows.filter(r=>r.status==='completed').length,5);
 assert.equal(f.rows.filter(r=>r.status==='Не проверена').length,335);
});
test('existing over-cap archive queue drains without canceling or submitting',()=>{
 const f=fixture({initial:Array(12).fill('waiting').concat('Не проверена')});
 f.setRemote(f.rows.slice(0,12).map(r=>({id:r.id,state:'waiting',recordFile:{id:r.rid,eventSession:{id:r.sid}}})));
 f.run();assert.equal(f.state().started,0);assert.equal(f.state().occupied,12);
 assert.equal(f.rows[12].status,'Не проверена');
});
