'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict');
const fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');
const schedule=fs.readFileSync(path.join(__dirname,'../src/RecordingSchedule.js'),'utf8');
const settings=fs.readFileSync(path.join(__dirname,'../src/RecordingScheduleSettings.js'),'utf8');
const form=fs.readFileSync(path.join(__dirname,'../src/RecordingScheduleDialog.html'),'utf8');
function fixture(){
  const props=new Map([['MTS_AUTO_ENABLED','true'],['MTS_AUTO_RECORDINGS','true'],
    ['MTS_RECORD_SCHEDULE_ENABLED','true'],['MTS_RECORD_AUTO_UPLOAD','true']]);
  const audit=[],ui=[],readFiles=[],alerts=[];let approve=true,promptText='09:15,16:15,21:15';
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
    SpreadsheetApp:{getUi:()=>({
      showModalDialog:(...args)=>ui.push(args),
      ButtonSet:{OK:'OK',YES_NO:'YES_NO',OK_CANCEL:'OK_CANCEL'},Button:{YES:'YES',OK:'OK'},
      prompt:()=>({getSelectedButton:()=>approve?'OK':'CANCEL',getResponseText:()=>promptText}),
      alert:(...args)=>{alerts.push(args);return approve?'YES':'NO';}
    })}
  });
  vm.runInContext(schedule,context);
  vm.runInContext(settings,context);
  return {context,props,audit,ui,readFiles,alerts,setApprove:v=>{approve=v;},setPrompt:v=>{promptText=v;}};
}
test('unconfigured project starts new MP4 jobs and checks round the clock',()=>{
  const {context:c}=fixture();
  const cfg=c.mtsRecordingScheduleConfig_();
  assert.equal(cfg.meetings,'work');
  assert.equal(cfg.discover,'work');
  assert.equal(cfg.convert,'always');
  assert.equal(cfg.check,'always');
  assert.equal(cfg.upload,'always');
  assert.equal(cfg.uploadCheck,'always');
  assert.equal(c.mtsRecordingScheduleAllowed_('convert'),true);
  assert.equal(c.mtsRecordingScheduleAllowed_('check'),true);
});
test('settings are validated and saved to exactly one Script Property',()=>{
  const f=fixture(),before=f.context.mtsRecordingScheduleConfig_();
  const next={...before,convert:'work',uploadCheck:'work'};
  const result=f.context.mtsRecordingScheduleSaveSettings(next);
  assert.equal(result.policy.convert,'work');
  assert.equal(result.policy.uploadCheck,'work');
  assert.equal(f.context.mtsRecordingScheduleAllowed_('convert'),false);
  assert.equal(f.context.mtsRecordingScheduleAllowed_('uploadCheck'),false);
  assert.equal(JSON.parse(f.props.get('MTS_RECORD_WORKFLOW_SCHEDULE_V1')).convert,'work');
  assert.equal(f.audit.length,1);
  assert.equal(f.audit[0][5],'Расписание обработки');
  assert.match(f.audit[0][4],/convert: always → work/);
  assert.equal(f.context.mtsRecordingScheduleSaveSettings(next).policy.convert,'work');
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
  assert.deepEqual(f.readFiles,['RecordingScheduleDialog']);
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


test('native text-only status shows saved policy and never renders HTML',()=>{
 const f=fixture();
 f.context.mtsRecordingScheduleSaveSettings({
   ...f.context.mtsRecordingScheduleConfig_(),convert:'work',check:'off'
 });
 f.audit.length=0;
 const original=f.props.get('MTS_RECORD_WORKFLOW_SCHEDULE_V1');
 const result=f.context.mtsRecordingScheduleStatusNativeFromMenu();
 assert.equal(result.policy.convert,'work');
 const message=f.alerts.at(-1)[1];
 assert.match(message,/Запуск новых MP4: Будни 09:00–18:00 МСК/);
 assert.match(message,/Проверка конвертаций: Выключено/);
 assert.match(message,/Общая автоматизация записей: включена/);
 assert.equal(f.props.get('MTS_RECORD_WORKFLOW_SCHEDULE_V1'),original);
 assert.equal(f.audit.length,0);
 assert.equal(f.readFiles.length,0);
});

test('native 24/7 command updates only MP4 policy after explicit consent',()=>{
 const f=fixture(),c=f.context;
 c.mtsRecordingScheduleSaveSettings({...c.mtsRecordingScheduleConfig_(),
   convert:'work',upload:'off',check:'work'});
 f.audit.length=0;
 f.setApprove(false);
 const prior=f.props.get('MTS_RECORD_WORKFLOW_SCHEDULE_V1');
 c.mtsRecordingScheduleConvert247NativeFromMenu();
 assert.equal(f.props.get('MTS_RECORD_WORKFLOW_SCHEDULE_V1'),prior);
 assert.equal(f.audit.length,0);
 f.setApprove(true);
 const result=c.mtsRecordingScheduleConvert247NativeFromMenu();
 assert.equal(result.policy.convert,'always');
 assert.equal(result.policy.upload,'off');
 assert.equal(result.policy.check,'work');
 assert.equal(result.policy.discover,'work');
 assert.equal(result.policy.meetings,'work');
 assert.equal(f.audit.length,1);
 assert.match(f.audit[0][4],/convert: work → always/);
 assert.equal(f.readFiles.length,0);
 assert.equal(c.mtsRecordingScheduleConvert247NativeFromMenu().policy.convert,'always');
 assert.equal(f.audit.length,1);
});

test('native 24/7 setting never implicitly enables disabled automation',()=>{
 const f=fixture(),c=f.context;
 c.mtsRecordingScheduleSaveSettings({...c.mtsRecordingScheduleConfig_(),convert:'off'});
 f.props.set('MTS_RECORD_SCHEDULE_ENABLED','false');
 const result=c.mtsRecordingScheduleConvert247NativeFromMenu();
 assert.equal(result.policy.convert,'always');
 assert.equal(result.automationEnabled,false);
 assert.equal(f.props.get('MTS_RECORD_SCHEDULE_ENABLED'),'false');
 assert.match(f.alerts.at(-1)[0],/Автоматизация записей выключена/);
});

test('native discovery time editor only writes times property, without altering saved policy or flags',()=>{
 const f=fixture(),c=f.context,before=new Map(f.props);
 f.setApprove(false);assert.equal(c.mtsRecordingDiscoveryTimesFromMenu().canceled,true);
 assert.deepEqual(f.props,before);
 f.setApprove(true);f.setPrompt('09:30, 17:00, 21:15');
 const r=c.mtsRecordingDiscoveryTimesFromMenu();
 assert.deepEqual(Array.from(r.times),['09:30','17:00','21:15']);
 assert.equal(f.props.get('MTS_RECORD_DISCOVERY_TIMES'),'09:30,17:00,21:15');
 for(const [k,v] of before)assert.equal(f.props.get(k),v);
 f.setPrompt('25:00');assert.throws(()=>c.mtsRecordingDiscoveryTimesFromMenu(),/MTS_RECORD_DISCOVERY_TIMES/);
 assert.equal(f.props.get('MTS_RECORD_DISCOVERY_TIMES'),'09:30,17:00,21:15');
});
