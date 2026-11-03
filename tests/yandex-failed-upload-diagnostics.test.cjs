'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');

function scenario(initial={}){
  const fields={
    'ID записи':'2132598915','Аккаунт':'room@example.edu',
    'ID конвертации':'1234567','Статус конвертации':'completed',
    'Размер MP4, байт':'4096',
    'Яндекс: статус':'В процессе',
    'Яндекс: путь':'disk:/MTS-Link-Recordings/record_2132598915.mp4',
    'Яндекс: операция':'https://cloud-api.yandex.net/v1/disk/operations/op-101',
    'Яндекс: ошибка':'',
    ...initial
  };
  const events=[],requests=[],fetches=[];
  let operation={status:'failed',error:{code:'DOWNLOAD_FAILED',
    message:'Cannot fetch https://storage.example.org/video.mp4?token=EXPOSEME'}};
  let file=null,headCode=200;
  const ctx=vm.createContext({
    Logger:{log:()=>{}},
    UrlFetchApp:{fetch:(url,opts)=>{
      fetches.push({url,opts});return {getResponseCode:()=>headCode};
    }},
    mtsRoomsApi_:()=>({size:4096,downloadUrl:'https://storage.example.org/video.mp4?token=NEVERPRINT'}),
    mtsRecRequireHttps_:()=>{},
    mtsRecordingAuditEvent_:(...args)=>events.push(args),
    mtsYdPrivateLink_:()=> 'https://disk.yandex.ru/client/disk/private'
  });
  vm.runInContext(fs.readFileSync(path.join(__dirname,'../src/StorageYandex.js'),'utf8'),ctx);
  ctx.mtsYdRequest_=(method,endpoint)=>{requests.push({method,endpoint});return operation;};
  ctx.mtsYdGetResource_=()=>file;
  const c={
    get:name=>String(fields[name]??''),
    set:(name,value)=>{fields[name]=String(value);}
  };
  return {ctx,c,fields,events,requests,fetches,
    setOperation:o=>operation=o,setFile:f=>file=f,setHead:code=>headCode=code};
}
test('failed Yandex operation records API error without leaking signed MTS download URL',()=>{
  const f=scenario();
  assert.equal(f.ctx.mtsYdCheck_(f.c),'Ошибка загрузки');
  assert.equal(f.c.get('Яндекс: статус'),'Ошибка загрузки');
  assert.match(f.c.get('Яндекс: ошибка'),/DOWNLOAD_FAILED/);
  assert.match(f.c.get('Яндекс: ошибка'),/\[URL скрыт\]/);
  assert.doesNotMatch(f.c.get('Яндекс: ошибка'),/EXPOSEME|storage\.example/);
  assert.equal(f.events.length,1);
  assert.equal(f.events[0][2],'ошибка');
  assert.doesNotMatch(JSON.stringify(f.events),/EXPOSEME/);
  f.ctx.mtsYdCheck_(f.c);
  assert.equal(f.events.length,1,'retrying status poll must not duplicate audit event');
});
test('failed operation without details is reported as unknown, never guessed as credential or URL failure',()=>{
  const f=scenario();
  f.setOperation({status:'failed'});
  assert.equal(f.ctx.mtsYdCheck_(f.c),'Ошибка загрузки');
  assert.match(f.c.get('Яндекс: ошибка'),/API не сообщил код и причину/);
  assert.match(f.c.get('Яндекс: ошибка'),/Возможна недоступность/);
});
test('a preexisting fully verified Yandex file overrides stale failed operation',()=>{
  const f=scenario();
  f.setFile({type:'file',size:4096});
  assert.equal(f.ctx.mtsYdCheck_(f.c),'Загружено');
  assert.equal(f.c.get('Яндекс: статус'),'Загружено');
  assert.equal(f.c.get('Яндекс: размер, байт'),'4096');
  assert.equal(f.events.length,1);
  assert.equal(f.events[0][2],'подтверждено');
});
test('a mismatched existing file cannot be confirmed as uploaded after a failed operation',()=>{
  const f=scenario();
  f.setFile({type:'file',size:999});
  assert.equal(f.ctx.mtsYdCheck_(f.c),'Ошибка загрузки');
  assert.match(f.c.get('Яндекс: ошибка'),/Несовпадение размера MP4/);
  assert.equal(f.c.get('Яндекс: размер, байт'),'');
});
test('failed upload probe uses HEAD only and reveals status but never the fresh signed URL',()=>{
  const f=scenario({'Яндекс: статус':'Ошибка загрузки',
    'Яндекс: ошибка':'Операция Яндекс Диска завершилась с ошибкой.'});
  f.setHead(403);
  const detail=f.ctx.mtsYdProbeFailedSource_(f.c);
  assert.match(detail,/HEAD HTTP 403/);
  assert.equal(f.fetches.length,1);
  assert.equal(f.fetches[0].opts.method,'head');
  assert.match(f.fetches[0].url,/NEVERPRINT/);
  assert.doesNotMatch(f.c.get('Яндекс: ошибка'),/NEVERPRINT|storage\.example/);
  assert.equal(f.ctx.mtsYdProbeFailedSource_(f.c).includes('HEAD HTTP 403'),true);
  assert.equal((f.c.get('Яндекс: ошибка').match(/Проверка источника/g)||[]).length,1,
    'repeating selected diagnostics replaces prior HEAD result');
});
