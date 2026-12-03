'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict');
const fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');

function fixture({remote=[],status='waiting',missingColumns=false}={}){
 const names=['ID записи','ID сессии','ID конвертации',
   'Статус конвертации','Время конвертации',
   'Конвертация: начало UTC','Конвертация: завершение UTC',
   'Конвертация: источник времени'];
 const data=[
  {'ID записи':'1001','ID сессии':'7001','ID конвертации':'9001',
    'Статус конвертации':status,'Время конвертации':'',
    'Конвертация: начало UTC':'','Конвертация: завершение UTC':'',
    'Конвертация: источник времени':''}
 ];
 const actions=[],uiAlerts=[],getOps=[];
 const sh={
  getLastRow:()=>data.length+1,
  getLastColumn:()=>names.length,
  getRange:(row,col,number=1,width=1)=>({
    getDisplayValues:()=>Array.from({length:number},(_,i)=>
      Array.from({length:width},(_,j)=>
        String(data[row+i-2]?.[names[col+j-1]]??'')))
  })
 };
 const c={
  sh,row:2,
  get:name=>String(data[0][name]??''),
  set:(name,val)=>{assert.ok(names.includes(name),name);
    data[0][name]=String(val);actions.push([name,String(val)]);}
 };
 const ui={ButtonSet:{YES_NO:'YES_NO',OK:'OK'},Button:{YES:'YES'},
  alert:(...args)=>{uiAlerts.push(args);return 'YES';}};
 let lockHeld=0,mode='get';
 const sandbox={
   mtsRoomsNormalize_:v=>String(v||'').trim().toLowerCase(),
   mtsRecColumns_:()=>Object.fromEntries(
     (missingColumns?names.slice(0,4):names)
       .map((name,i)=>[name.toLowerCase(),i+1])),
   mtsRecSheet_:()=>sh,
   mtsRecContext_:(_sh,row)=>{
      assert.equal(row,2);return c;
   },
   mtsRoomsApi_:(method,url)=>{
     assert.equal(method,'get','legacy recovery must never call mutating API');
     assert.equal(lockHeld,1,'historic MTS GET is protected by shared lock');
     getOps.push([method,url]);
     if(!url.startsWith('converted-records?'))throw Error('wrong route');
     return {data:{items:remote}};
   },
   mtsRoomsItems_:resp=>resp.data.items,
   mtsRoomsError_:err=>{throw err;},
   LockService:{getScriptLock:()=>({
     tryLock:()=>{assert.equal(lockHeld,0);lockHeld++;return true;},
     releaseLock:()=>{assert.equal(lockHeld,1);lockHeld--;}
   })},
   SpreadsheetApp:{getUi:()=>ui},
   Logger:{log:()=>{}}
 };
 const ctx=vm.createContext(sandbox);
 vm.runInContext(fs.readFileSync(path.join(__dirname,
   '../src/RecordingTiming.js'),'utf8'),ctx);
 return {ctx,c,sh,data,actions,uiAlerts,getOps,
   get lockHeld(){return lockHeld;},
   setSheetData:rows=>{data.length=0;data.push(...rows);},
   setSpreadsheet:()=>{sandbox.SpreadsheetApp.getActiveSpreadsheet=()=>({});}
 };
}

const completed={id:9001,state:'completed',
  fileSystem:{createAt:'2026-12-01T10:00:00+03:00'},
  convertedAt:'2026-12-01T11:23:45+03:00',
  recordFile:{id:1001,eventSession:{id:7001}}};

test('exact conversion history returns HH:MM:SS and stores start/end provenance',()=>{
 const f=fixture({status:'completed'});
 assert.equal(f.ctx.mtsRecTimingFromRemote_(f.c,completed),true);
 assert.equal(f.c.get('Время конвертации'),'01:23:45');
 assert.equal(f.c.get('Конвертация: начало UTC'),'2026-12-01T07:00:00.000Z');
 assert.equal(f.c.get('Конвертация: завершение UTC'),'2026-12-01T08:23:45.000Z');
 assert.equal(f.c.get('Конвертация: источник времени'),'МТС API (точно)');
});

test('record and session mismatches or different conversion IDs never write time',()=>{
 for(const bad of [
  {...completed,id:9002},
  {...completed,recordFile:{id:1002,eventSession:{id:7001}}},
  {...completed,recordFile:{id:1001,eventSession:{id:7002}}},
  {...completed,convertedAt:'2026-11-30T11:23:45+03:00'},
  {...completed,convertedAt:'invalid'},
  {...completed,fileSystem:{createAt:'bad-date'}},
  {...completed,recordFile:{}},
  {...completed,recordFile:{id:1001}},
  {...completed,recordFile:{id:1001,eventSession:{}}}
 ]){
  const f=fixture({status:'completed'});
  assert.equal(f.ctx.mtsRecTimingFromRemote_(f.c,bad),false);
  assert.equal(f.c.get('Время конвертации'),'');
 }
});

test('new submitted conversion records start; poll completion uses honest estimate',()=>{
 const f=fixture();
 assert.equal(f.ctx.mtsRecTimingStart_(f.c,'9001',
   new Date(Date.now()-90*60000).toISOString()),true);
 assert.equal(f.ctx.mtsRecTimingCompleted_(f.c,null),true);
 assert.match(f.c.get('Время конвертации'),/^01:30:\d\d$/);
 assert.equal(f.c.get('Конвертация: источник времени'),
   'По проверке (приблизительно)');
 const previous=f.c.get('Время конвертации');
 assert.equal(f.ctx.mtsRecTimingCompleted_(f.c,null),false);
 assert.equal(f.c.get('Время конвертации'),previous);
});

test('authoritative server timestamps replace a prior poll estimate',()=>{
 const f=fixture({status:'completed'});
 f.ctx.mtsRecTimingStart_(f.c,'9001',
   new Date(Date.now()-10*60000).toISOString());
 f.ctx.mtsRecTimingCompleted_(f.c,null);
 assert.equal(f.c.get('Конвертация: источник времени'),
   'По проверке (приблизительно)');
 assert.equal(f.ctx.mtsRecTimingCompleted_(f.c,completed),true);
 assert.equal(f.c.get('Конвертация: источник времени'),'МТС API (точно)');
 assert.equal(f.c.get('Время конвертации'),'01:23:45');
});

test('fresh canceled retry resets old conversion timing without guessing',()=>{
 const f=fixture();
 f.c.set('Время конвертации','01:00:00');
 f.c.set('Конвертация: источник времени','МТС API (точно)');
 f.c.set('ID конвертации','9002');
 assert.equal(f.ctx.mtsRecTimingStart_(f.c,'9002',
   '2026-12-01T14:00:00Z'),true);
 assert.equal(f.c.get('Время конвертации'),'');
 assert.equal(f.c.get('Конвертация: завершение UTC'),'');
 assert.equal(f.c.get('Конвертация: источник времени'),'');
 assert.equal(f.c.get('Конвертация: начало UTC'),'2026-12-01T14:00:00.000Z');
 assert.equal(f.ctx.mtsRecTimingStart_(f.c,'9001',
   '2026-12-01T14:00:00Z'),false);
});

test('old completed rows without MTS timestamps remain blank, never invented',()=>{
 const f=fixture({status:'completed'});
 assert.equal(f.ctx.mtsRecTimingCompleted_(f.c,null),false);
 assert.equal(f.c.get('Время конвертации'),'');
 assert.equal(f.ctx.mtsRecTimingFromRemote_(f.c,{
   id:9001,state:'completed',recordFile:{id:1001}
 }),false);
 assert.equal(f.c.get('Время конвертации'),'');
});

test('over-24h server duration stays 25:00:00 instead of wrapping',()=>{
 const f=fixture({status:'completed'});
 const data={...completed,convertedAt:'2026-12-02T11:00:00+03:00'};
 assert.equal(f.ctx.mtsRecTimingFromRemote_(f.c,data),true);
 assert.equal(f.c.get('Время конвертации'),'25:00:00');
});

test('read-only history recovery fills only verified existing completed row',()=>{
 const f=fixture({status:'completed',remote:[completed]});
 // Header and data reads include the same eight names used by context.
 const oldGet=f.sh.getRange;
 f.sh.getRange=(row,col,n=1,w=1)=>{
   if(row===2&&col===1&&n===1&&w===8)
     return {getDisplayValues:()=>[[
       f.c.get('ID записи'),f.c.get('ID сессии'),
       f.c.get('ID конвертации'),f.c.get('Статус конвертации'),
       f.c.get('Время конвертации'),f.c.get('Конвертация: начало UTC'),
       f.c.get('Конвертация: завершение UTC'),f.c.get('Конвертация: источник времени')
     ]]};
   return oldGet(row,col,n,w);
 };
 Object.assign(f.ctx,{
   SpreadsheetApp:{getUi:()=>({
     ButtonSet:{YES_NO:'YES_NO',OK:'OK'},Button:{YES:'YES'},
     alert:(...args)=>{f.uiAlerts.push(args);return 'YES';}
   })},
   mtsRecSheet_:()=>f.sh
 });
 const result=f.ctx.mtsRecTimingBackfillFromMenu();
 assert.equal(result.eligible,1);
 assert.equal(result.restored,1);
 assert.equal(f.getOps.length,1);
 assert.ok(f.getOps[0][1].startsWith('converted-records?from='));
 assert.equal(f.c.get('Время конвертации'),'01:23:45');
 assert.equal(f.lockHeld,0);
});


test('MTS compact timezone offsets are accepted as valid server times',()=>{
 const f=fixture({status:'completed'});
 const info={...completed,
   fileSystem:{createAt:'2026-12-01T10:00:00+0300'},
   convertedAt:'2026-12-01T11:23:45+0300'};
 assert.equal(f.ctx.mtsRecTimingFromRemote_(f.c,info),true);
 assert.equal(f.c.get('Время конвертации'),'01:23:45');
});

test('visible Moscow start is derived from UTC, including midnight rollover',()=>{
 const f=fixture();
 f.ctx.Utilities={formatDate:(date,zone,format)=>{
   assert.equal(zone,'Europe/Moscow');assert.equal(format,'dd.MM.yyyy HH:mm:ss');
   const d=new Date(date.getTime()+3*3600000);
   return d.toISOString().slice(0,19);
 }};
 assert.equal(f.ctx.mtsRecTimingMoscow_('2026-12-03T22:30:45Z'),'2026-12-04T01:30:45');
 assert.equal(f.ctx.mtsRecTimingMoscow_('2026-12-03 22:30:45'),'');
});
