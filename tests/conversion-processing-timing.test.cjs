'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict'),fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');
const c=vm.createContext({Utilities:{formatDate:(d,tz,fmt)=>new Date(d.getTime()+10800000).toISOString().slice(0,19).replace('T',' ')}});
for(const p of ['RecordingTiming.js','ConversionProcessingTiming.js'])vm.runInContext(fs.readFileSync(path.join(__dirname,'../src',p),'utf8'),c);
const t=s=>'2026-12-11T'+s+':00Z',r={id:'1',rid:'2',sid:'3',started:t('08:00')};
const observe=(old,state,at,end)=>c.mtsProcTimingObserve_(old,{...r,state,end},t(at));
test('processing duration excludes queue waiting and uses observed start plus exact completion',()=>{
 const w=observe(null,'waiting','09:00'),w2=observe(w,'waiting','09:05');
 assert.equal(c.mtsProcTimingValues_(w2,t('09:05'))[2],'');
 const p=observe(w2,'processing','09:10'),p2=observe(p,'processing','09:15');
 assert.equal(p2[5],t('09:10'));assert.equal(c.mtsProcTimingValues_(p2,t('09:15'))[2],'00:05:00');
 const done=observe(p2,'completed','10:00',t('09:55'));
 assert.equal(c.mtsProcTimingValues_(done,t('11:00'))[2],'00:45:00');
 assert.match(c.mtsProcTimingNote_(done),/нижняя оценка/);
});
test('historical completion without observed processing never infers processing start from request',()=>{
 const a=observe(null,'completed','10:00',t('09:55'));
 assert.deepEqual(Array.from(c.mtsProcTimingValues_(a,t('10:00'))).slice(1),['','']);
 const b=observe(null,'processing','09:30');
 assert.match(c.mtsProcTimingNote_(b),/предшествующий waiting не наблюдался/);
 assert.equal(c.mtsProcTimingValues_(b,t('09:35'))[2],'00:05:00');
});
test('requeue and conflicting original identity do not reuse processing timing',()=>{
 const a=observe(observe(null,'waiting','09:00'),'processing','09:10');
 const b=observe(a,'waiting','09:15');assert.equal(b[5],'');
 const d=observe(b,'processing','09:20');assert.equal(d[5],t('09:20'));
 assert.throws(()=>c.mtsProcTimingObserve_(d,{...r,rid:'9',state:'processing'},t('09:25')), /конфликт ID/);
});
