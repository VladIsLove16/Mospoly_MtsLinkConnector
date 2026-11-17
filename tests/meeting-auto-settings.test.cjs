'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict');
const fs=require('node:fs'),vm=require('node:vm'),path=require('node:path');
const source=fs.readFileSync(path.resolve(__dirname,'../src/MeetingAutoSettings.js'),'utf8');
function fixture(){
 const props=new Map([['MTS_AUTO_UPDATE_MEETINGS','true'],
  ['MTS_AUTO_ENABLED','true']]);
 const messages=[],audit=[];
 let response='YES';
 const ctx=vm.createContext({
  PropertiesService:{getScriptProperties:()=>({
    getProperty:key=>props.get(key)||'',
    setProperty:(key,value)=>props.set(key,String(value))
  })},
  LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock(){}})},
  SpreadsheetApp:{getUi:()=>({
    Button:{YES:'YES'},ButtonSet:{YES_NO:'YES_NO'},
    alert:(...args)=>{messages.push(args);return response;}
  })},
  mtsAuditWrite_:(...args)=>audit.push(args),
  Utilities:{getUuid:()=>String(audit.length+1)},
  Logger:{log:()=>{}}
 });
 vm.runInContext(source,ctx);
 return {ctx,props,messages,audit,decline(){response='NO';}};
}
test('legacy global enabled flag does not authorize meeting changes',()=>{
 const f=fixture();
 const s=f.ctx.mtsMeetingAutoStatus_();
 assert.equal(s.details,false);
 assert.equal(s.participants,false);
 assert.equal(f.props.get('MTS_AUTO_UPDATE_MEETINGS'),'true');
 assert.equal(f.props.has('MTS_AUTO_MEETING_DETAILS'),false);
 assert.equal(f.props.has('MTS_AUTO_MEETING_PARTICIPANTS'),false);
});
test('two individually approved toggles do not affect one another',()=>{
 const f=fixture();
 assert.equal(f.ctx.mtsMeetingAutoDetailsToggleFromMenu().enabled,true);
 assert.equal(f.props.get('MTS_AUTO_MEETING_DETAILS'),'true');
 assert.equal(f.props.has('MTS_AUTO_MEETING_PARTICIPANTS'),false);
 assert.equal(f.ctx.mtsMeetingAutoParticipantsToggleFromMenu().enabled,true);
 assert.equal(f.props.get('MTS_AUTO_MEETING_PARTICIPANTS'),'true');
 assert.match(f.messages.at(-2).join(' '),/ADMIN/);
 f.ctx.mtsMeetingAutoDetailsToggleFromMenu();
 assert.equal(f.props.get('MTS_AUTO_MEETING_DETAILS'),'false');
 assert.equal(f.props.get('MTS_AUTO_MEETING_PARTICIPANTS'),'true');
 assert.equal(f.audit.length,3);
});
test('declining the ADMIN toggle never changes user permissions',()=>{
 const f=fixture();f.decline();
 const r=f.ctx.mtsMeetingAutoParticipantsToggleFromMenu();
 assert.equal(r.changed,false);
 assert.equal(f.props.has('MTS_AUTO_MEETING_PARTICIPANTS'),false);
 assert.equal(f.audit.length,0);
});
test('read-only status does not modify flags or create audit entries',()=>{
 const f=fixture();
 const s=f.ctx.mtsMeetingAutoStatusFromMenu();
 assert.equal(s.participants,false);
 assert.match(f.messages[0][0],/выключено/);
 assert.equal(f.audit.length,0);
});
