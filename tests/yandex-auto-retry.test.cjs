'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const vm=require('node:vm'),fs=require('node:fs'),path=require('node:path');

function fixture(initial={}){
  const values={
    'ID записи':'2132598915','Статус конвертации':'completed',
    'Яндекс: статус':'Ошибка загрузки',
    'Яндекс: путь':'disk:/MTS-Link-Recordings/test_2132598915.mp4',
    'Яндекс: операция':'https://cloud-api.yandex.net/v1/disk/operations/failed1',
    'Яндекс: ошибка':'Операция Яндекс Диска завершилась с ошибкой.',
    ...initial
  };
  const properties=new Map(),audit=[],posts=[],checks=[];
  let file=null,submit=()=>{};
  const c={get:name=>String(values[name]??''),set:(name,val)=>{values[name]=String(val);}};
  const sandbox={
    PropertiesService:{getScriptProperties:()=>({
      getProperty:key=>properties.get(key)||'',
      setProperty:(key,val)=>properties.set(key,String(val)),
      deleteProperty:key=>properties.delete(key)
    })},
    SpreadsheetApp:{flush:()=>{}},
    Logger:{log:()=>{}},
    mtsRecordingAuditEvent_:(...args)=>audit.push(args),
    mtsYdCheck_:()=>{
      checks.push(values['Яндекс: операция']);
      return values['Яндекс: статус'];
    },
    mtsYdGetResource_:()=>file,
    mtsYdConfirmFile_:()=>{
      values['Яндекс: статус']='Загружено';
      sandbox.mtsYdRetryClear_(c);
    },
    mtsYdSubmit_:()=>{
      posts.push('post');
      submit(c);
    },
    mtsYdSafeFailureText_:s=>String(s).replace(/https?:\/\/\S+/g,'[URL скрыт]')
  };
  const ctx=vm.createContext(sandbox);
  vm.runInContext(fs.readFileSync(path.join(__dirname,'../src/YandexRetry.js'),'utf8'),ctx);
  return {c,ctx,values,properties,audit,posts,checks,
    setFile:x=>file=x,setSubmit:fn=>submit=fn,
    retryKey:'MTS_YD_RETRY_V1_2132598915'};
}

test('confirmed failure schedules one durable delayed attempt, never duplicate scheduling',()=>{
  const f=fixture();
  assert.equal(f.ctx.mtsYdRetryFailed_(f.c),true);
  const saved=JSON.parse(f.properties.get(f.retryKey));
  assert.equal(saved.retries,0);
  assert.ok(saved.nextAt>Date.now()+9*60000);
  assert.equal(saved.failedOperation,f.values['Яндекс: операция']);
  assert.equal(f.ctx.mtsYdRetryReady_(f.c),false);
  assert.equal(f.ctx.mtsYdRetryFailed_(f.c),false);
  assert.equal(f.audit.length,1);
  assert.match(f.audit[0][3],/Попытка 1 из 3 не раньше/);
});

test('due retry revalidates failed operation and absence of file before a new send',()=>{
  const f=fixture();
  f.ctx.mtsYdRetryFailed_(f.c);
  const state=JSON.parse(f.properties.get(f.retryKey));
  state.nextAt=Date.now()-1;
  f.properties.set(f.retryKey,JSON.stringify(state));
  f.setSubmit(c=>{
    assert.equal(c.get('Яндекс: операция'),'');
    assert.equal(c.get('Яндекс: статус'),'');
    c.set('Яндекс: статус','В процессе');
    c.set('Яндекс: операция','https://cloud-api.yandex.net/v1/disk/operations/new1');
  });
  const result=f.ctx.mtsYdRetryAutomatically_(f.c);
  assert.equal(result.submitted,true);
  assert.equal(result.attempt,1);
  assert.equal(f.checks.length,1);
  assert.equal(f.posts.length,1);
  const persisted=JSON.parse(f.properties.get(f.retryKey));
  assert.equal(persisted.retries,1);
  assert.equal(persisted.nextAt,0);
  assert.equal(f.ctx.mtsYdRetryReady_(f.c),false);
  assert.equal(f.ctx.mtsYdRetryFailed_(f.c),true,
    'second failed operation is a different confirmed remote operation');
  const second=JSON.parse(f.properties.get(f.retryKey));
  assert.ok(second.nextAt>Date.now()+29*60000,'second backoff is 30 minutes');
});

test('existing file stops retry without posting a duplicate',()=>{
  const f=fixture();
  f.setFile({type:'file',size:4000});
  const r=f.ctx.mtsYdRetryAutomatically_(f.c);
  assert.equal(r.confirmed,true);
  assert.equal(f.posts.length,0);
  assert.equal(f.c.get('Яндекс: статус'),'Загружено');
  assert.equal(f.properties.has(f.retryKey),false);
});

test('three retries exhaust the automatic queue',()=>{
  const f=fixture();
  f.properties.set(f.retryKey,JSON.stringify({
    retries:3,nextAt:0,failedOperation:'https://cloud-api.yandex.net/v1/disk/operations/prev'
  }));
  assert.equal(f.ctx.mtsYdRetryReady_(f.c),false);
  assert.equal(f.ctx.mtsYdRetryAutomatically_(f.c).skipped,true);
  assert.equal(f.ctx.mtsYdRetryFailed_(f.c),true);
  const state=JSON.parse(f.properties.get(f.retryKey));
  assert.equal(state.nextAt,0);
  assert.equal(state.retries,3);
  assert.equal(f.posts.length,0);
  assert.equal(f.audit.at(-1)[2],'повторы исчерпаны');
});

test('ambiguous submit leaves unknown-request status and prevents duplicate automatic POST',()=>{
  const f=fixture();
  f.setSubmit(c=>{
    c.set('Яндекс: статус','Запрос отправлен — проверить');
    throw Error('Потерян ответ API после отправки');
  });
  assert.throws(()=>f.ctx.mtsYdRetryAutomatically_(f.c),/Потерян ответ/);
  assert.equal(f.posts.length,1);
  assert.equal(f.values['Яндекс: операция'],'');
  assert.equal(f.values['Яндекс: статус'],'Запрос отправлен — проверить');
  assert.equal(f.ctx.mtsYdRetryReady_(f.c),false);
  assert.equal(JSON.parse(f.properties.get(f.retryKey)).retries,1);
});

test('failure before submit restores failed operation and delays retry safely',()=>{
  const f=fixture();
  f.setSubmit(()=>{throw Error('Не удалось запросить свежую ссылку');});
  const old=f.c.get('Яндекс: операция');
  assert.throws(()=>f.ctx.mtsYdRetryAutomatically_(f.c),/свежую ссылку/);
  assert.equal(f.c.get('Яндекс: операция'),old);
  assert.equal(f.c.get('Яндекс: статус'),'Ошибка загрузки');
  assert.ok(JSON.parse(f.properties.get(f.retryKey)).nextAt>Date.now());
  assert.equal(f.ctx.mtsYdRetryReady_(f.c),false);
  assert.equal(f.posts.length,1);
});

test('retry is forbidden when no verified failed operation, conversion or path exists',()=>{
  const f=fixture();
  for(const [name,value] of [
    ['Яндекс: операция',''],
    ['Яндекс: статус','Запрос отправлен — проверить'],
    ['Статус конвертации','waiting'],
    ['Яндекс: путь','']
  ]){
    const before=f.c.get(name);
    f.c.set(name,value);
    assert.equal(f.ctx.mtsYdRetryReady_(f.c),false);
    f.c.set(name,before);
  }
});

test('wrong-sized file at target path blocks all future automatic retries',()=>{
  const f=fixture();
  f.setFile({type:'file',size:999});
  f.ctx.mtsYdConfirmFile_=()=>{throw Error('Несовпадение размера MP4');};
  assert.throws(()=>f.ctx.mtsYdRetryAutomatically_(f.c),/Несовпадение размера/);
  assert.equal(f.posts.length,0,'never overwrite a conflicting file');
  assert.equal(f.ctx.mtsYdRetryReady_(f.c),false);
  const state=JSON.parse(f.properties.get(f.retryKey));
  assert.equal(state.retries,3,'permanently stop unattended retries');
  assert.equal(f.audit.at(-1)[2],'требует проверки');
});

test('automatic upload worker processes due retry without restarting conversion or discovery',()=>{
  const f=fixture();
  const submissions=[];
  const sh={};
  const c=f.c;
  const globals={
    mtsRecSheet_:()=>sh,mtsYdEnsureColumns_:()=>{},
    mtsAutoRecordRows_:()=>[c],
    mtsYdRetryReady_:()=>true,
    mtsYdRetryAutomatically_:()=>{submissions.push('retry');return {submitted:true};},
    mtsYdSubmit_:()=>{throw Error('fresh upload must not be used on retry');},
    mtsRecordingAuditEvent_:()=>{}
  };
  const ctx=vm.createContext(globals);
  vm.runInContext(fs.readFileSync(path.join(__dirname,'../src/RecordingAutomation.js'),'utf8'),ctx);
  // Rebind VM-scoped helper used by the worker (defined by the module).
  ctx.mtsAutoRecordRows_=()=>[c];
  const result=ctx.mtsAutoUpload_({deadline:Date.now()+60000});
  assert.equal(result.retried,1);
  assert.equal(result.uploaded,1);
  assert.deepEqual(submissions,['retry']);
});
