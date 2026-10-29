'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const path=require('node:path');
const vm=require('node:vm');

function fixture({progress=47,state='processing',unavailable=false,sourceSize=12582912}={}){
  const api=[];
  const cells=new Map([['ID конвертации','25'],['ID записи','15'],
    ['Статус конвертации','waiting'],['Прогресс конвертации, %',''],
    ['Размер исходной записи, байт',''],['Длительность записи, с',''],
    ['MP4 ссылка',''],['Размер MP4, байт','']]);
  const c={row:2,sh:{},get:key=>String(cells.get(key)??''),
    set:(key,val)=>{cells.set(key,val);}};
  const sandbox={
    mtsRoomsApi_:(method,route)=>{
      api.push({method,route});
      if(route.startsWith('converted-records?')){
        if(unavailable)throw Error('Forbidden progress listing');
        return {data:{items:[{id:25,state,progress}]}};
      }
      if(route==='records/conversions/25')return {state};
      if(route==='fileSystem/file/15')return {size:sourceSize,record:{duration:3671.25}};
      if(route==='fileSystem/file/25')return {size:33554432,downloadUrl:'https://example.org/video.mp4'};
      throw Error('Unexpected route '+route);
    },
    mtsRoomsItems_:data=>data.data.items
  };
  const ctx=vm.createContext(sandbox);
  vm.runInContext(fs.readFileSync(path.join(__dirname,'../src/Recordings.js'),'utf8'),ctx);
  return {ctx,c,cells,api};
}
test('source size and duration use online recording fields, not MP4 dimensions',()=>{
  const f=fixture();
  const m=f.ctx.mtsRecSourceFields_({size:1048576,duration:85});
  assert.equal(m['Размер исходной записи, байт'],1048576);
  assert.equal(m['Длительность записи, с'],85);
  assert.equal(f.ctx.mtsRecDurationText_(3671),'01:01:11');
  assert.equal(f.ctx.mtsRecSizeText_(1048576),'1.00 МиБ');
});
test('missing source metadata is filled from the original record file before conversion',()=>{
  const f=fixture();
  const result=f.ctx.mtsRecFillSourceInfo_(f.c);
  assert.equal(result.size,12582912);
  assert.equal(result.duration,3671.25);
  assert.equal(f.cells.get('Размер исходной записи, байт'),12582912);
  assert.equal(f.cells.get('Длительность записи, с'),3671.25);
  assert.deepEqual(f.api.map(x=>x.route),['fileSystem/file/15']);
});
test('available progress from converted-records persists in progress column',()=>{
  const f=fixture({progress:47});
  const index=f.ctx.mtsRecProgressIndex_([f.c]);
  assert.equal(f.ctx.mtsRecRefresh_(f.c,index),'processing');
  assert.equal(f.cells.get('Прогресс конвертации, %'),47);
  assert.equal(f.cells.get('Размер MP4, байт'),'');
});
test('waiting status is not converted to a made-up percent when progress listing fails',()=>{
  const f=fixture({unavailable:true,state:'waiting'});
  const index=f.ctx.mtsRecProgressIndex_([f.c]);
  assert.equal(index.size,0);
  assert.equal(f.ctx.mtsRecRefresh_(f.c,index),'waiting');
  assert.equal(f.cells.get('Прогресс конвертации, %'),'');
});
test('real zero progress is recorded; completed conversion is 100 percent',()=>{
  const f=fixture({progress:0});
  f.ctx.mtsRecRefresh_(f.c,f.ctx.mtsRecProgressIndex_([f.c]));
  assert.equal(f.cells.get('Прогресс конвертации, %'),0);
  const g=fixture({state:'completed',progress:95});
  assert.equal(g.ctx.mtsRecRefresh_(g.c,g.ctx.mtsRecProgressIndex_([g.c])),'completed');
  assert.equal(g.cells.get('Прогресс конвертации, %'),100);
  assert.equal(g.cells.get('Размер MP4, байт'),33554432);
  assert.equal(g.cells.get('MP4 ссылка'),'https://example.org/video.mp4');
});
