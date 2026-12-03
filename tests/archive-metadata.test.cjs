'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs'),vm=require('node:vm'),path=require('node:path');
const src=fs.readFileSync(path.join(__dirname,'../src/ArchiveMetadata.js'),'utf8');
test('archive total duration does not wrap at 24 hours',()=>{
 const ctx=vm.createContext({});vm.runInContext(src,ctx);
 assert.equal(ctx.mtsArchiveTotalDuration_(2*86400+3*3600+4*60+59),'2 суток 3 часов 4 минут');
 assert.equal(ctx.mtsArchiveTotalDuration_(0),'0 суток 0 часов 0 минут');
});
test('archive source metadata verifies ID, preserves known values, never sends mutations',()=>{
 const calls=[],v={'ID записи':'123','ID сессии':'456','Длительность записи, с':'60','Размер исходной записи, байт':''};
 let remote={id:123,eventSession:{id:456},duration:99,size:1200};
 const ctx=vm.createContext({mtsRoomsApi_:(method,route)=>{calls.push([method,route]);return remote;},
  mtsRecSourceFields_:r=>({'Длительность записи, с':r.duration,'Размер исходной записи, байт':r.size})});
 vm.runInContext(src,ctx);
 const c={get:n=>String(v[n]??''),set:(n,x)=>{v[n]=x;}};
 assert.equal(ctx.mtsArchiveFillMetadataRow_(c),1);
 assert.equal(v['Длительность записи, с'],'60');
 assert.equal(v['Размер исходной записи, байт'],1200);
 remote={id:124,size:9000};
 assert.throws(()=>ctx.mtsArchiveFillMetadataRow_(c),/идентификатор/);
 assert.equal(v['Размер исходной записи, байт'],1200);
 assert.ok(calls.every(x=>x[0]==='get'&&x[1]==='fileSystem/file/123'));
});

test('archive layout keeps conversion start visible before elapsed duration',()=>{
 const ctx=vm.createContext({});vm.runInContext(src,ctx);
 const visible=vm.runInContext('MTS_ARCHIVE_VISIBLE',ctx);
 assert.equal(visible.indexOf('Конвертация: начало UTC'),visible.indexOf('Время конвертации')-1);
 assert.ok(visible.includes('Конвертация: начало UTC'));
});
