'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict');
const fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');
const schedule=fs.readFileSync(path.join(__dirname,'../src/RecordingSchedule.js'),'utf8');
const settings=fs.readFileSync(path.join(__dirname,'../src/RecordingScheduleSettings.js'),'utf8');
const form=fs.readFileSync(path.join(__dirname,'../src/RecordingScheduleSettings.html'),'utf8');
function fixture(){
  const props=new Map([['MTS_AUTO_ENABLED','true'],['MTS_AUTO_RECORDINGS','true'],
    ['MTS_RECORD_SCHEDULE_ENABLED','true'],['MTS_RECORD_AUTO_UPLOAD','true']]);
  const audit=[],ui=[],readFiles=[];
  const context=vm.createContext({
    PropertiesService:{getScriptProperties:()=>({
      getProperty:k=>props.get(k)||'',setProperty:(k,v)=>props.set(k,v),
      deleteProperty:k=>props.delete(k)
    })},
    LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock:()=>{}})},
    Utilities:{getUuid:()=> '123',formatDate:(_at,_zone,fmt)=>
      fmt==='yyyy-MM-dd'?'2026-11-13':fmt==='H'?'21':'15'},
    mtsAuditWrite_:(...args)=>audit.push(args),Logger:{log:()=>{}},
    HtmlService:{createHtmlOutputFromFile:name=>{
      readFiles.push(name);return {setWidth(){return this;},setHeight(){return this;}};}},
    SpreadsheetApp:{getUi:()=>({showModalDialog:(...args)=>ui.push(args)})}
  });
  vm.runInContext(schedule,context);
  vm.runInContext(settings,context);
  return {context,props,audit,ui,readFiles};
}
test('unconfigured project defaults to daytime writes and overnight checks/uploads',()=>{
  const {context:c}=fixture();
  const cfg=c.mtsRecordingScheduleConfig_();
  assert.equal(cfg.meetings,'work');
  assert.equal(cfg.discover,'work');
  assert.equal(cfg.convert,'work');
  assert.equal(cfg.check,'always');
  assert.equal(cfg.upload,'always');
  assert.equal(cfg.uploadCheck,'always');
  assert.equal(c.mtsRecordingScheduleAllowed_('convert'),false);
  assert.equal(c.mtsRecordingScheduleAllowed_('check'),true);
});
test('settings are validated and saved to exactly one Script Property',()=>{
  const f=fixture(),before=f.context.mtsRecordingScheduleConfig_();
  const next={...before,convert:'always',uploadCheck:'work'};
  const result=f.context.mtsRecordingScheduleSaveSettings(next);
  assert.equal(result.policy.convert,'always');
  assert.equal(result.policy.uploadCheck,'work');
  assert.equal(f.context.mtsRecordingScheduleAllowed_('convert'),true);
  assert.equal(f.context.mtsRecordingScheduleAllowed_('uploadCheck'),false);
  assert.equal(JSON.parse(f.props.get('MTS_RECORD_WORKFLOW_SCHEDULE_V1')).convert,'always');
  assert.equal(f.audit.length,1);
  assert.equal(f.audit[0][5],'Расписание обработки');
  assert.match(f.audit[0][4],/convert: work → always/);
  assert.equal(f.context.mtsRecordingScheduleSaveSettings(next).policy.convert,'always');
  assert.equal(f.audit.length,1,'identical value is not a new configuration change');
});
test('unsupported 24h discovery and meetings modes are rejected',()=>{
  const f=fixture(),cfg=f.context.mtsRecordingScheduleConfig_();
  for(const bad of [{...cfg,discover:'always'},{...cfg,meetings:'always'},
      {...cfg,upload:'unknown'},{...cfg,additional:'malicious'}]){
    assert.throws(()=>f.context.mtsRecordingScheduleSaveSettings(bad),/формат|режим/);
  }
  assert.equal(f.props.has('MTS_RECORD_WORKFLOW_SCHEDULE_V1'),false);
});
test('invalid persisted JSON fails closed instead of silently enabling new work',()=>{
  const f=fixture();
  f.props.set('MTS_RECORD_WORKFLOW_SCHEDULE_V1','{malformed');
  assert.throws(()=>f.context.mtsRecordingScheduleConfig_(),/Повреждены/);
  assert.throws(()=>f.context.mtsRecordingScheduleAllowed_('upload'),/Повреждены/);
});
test('opening settings dialog reads only the public HTML form',()=>{
  const f=fixture();
  f.context.mtsRecordingScheduleSettingsFromMenu();
  assert.deepEqual(f.readFiles,['RecordingScheduleSettings']);
  assert.equal(f.ui.length,1);
  assert.equal(f.audit.length,0);
});
test('client form saves via Apps Script and has choices for all operations',()=>{
  for(const key of ['meetings','discover','convert','check','upload','uploadCheck'])
    assert.match(form,new RegExp('id="'+key+'"'));
  assert.match(form,/mtsRecordingScheduleGetSettings/);
  assert.match(form,/mtsRecordingScheduleSaveSettings/);
  assert.match(form,/Круглосуточно/);
  assert.doesNotMatch(form,/MTS_TOKEN|MTS_YANDEX_TOKEN/);
});
