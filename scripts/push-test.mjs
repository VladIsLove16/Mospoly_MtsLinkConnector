/**
 * Upload this branch's complete src/ folder to a NEW container-bound
 * TEST Apps Script. Never writes .clasp.json into the repository.
 *
 * Prerequisites: Node 20+, npm install -g @google/clasp, clasp login.
 * Usage: node scripts/push-test.mjs YOUR_TEST_SCRIPT_ID
 */
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import {spawnSync} from 'node:child_process';
import {fileURLToPath} from 'node:url';
import {createInterface} from 'node:readline/promises';
import {buildInfoSource} from './stamp-build.mjs';

const productionId='1GRz6BYEum8kef5m-SX4wM0cFNwPGUWJE9w1KnFzAp7RCXGuJjtvEiekc';
const testId=String(process.argv[2]||'').trim();
if(!/^[A-Za-z0-9_-]{25,}$/.test(testId)){
  console.error('Укажите Script ID НОВОГО тестового Apps Script (не ID таблицы).');
  console.error('Пример: node scripts/push-test.mjs SCRIPT_ID_ИЗ_НАСТРОЕК');
  process.exit(2);
}
if(testId===productionId){
  console.error('ОСТАНОВЛЕНО: указан Script ID рабочего проекта!');
  process.exit(2);
}
const repo=path.resolve(path.dirname(fileURLToPath(import.meta.url)),'..');
const source=path.join(repo,'src');
const required=['appsscript.json','Menu.js','TestSetup.js','Accounts.js','Version.js','CycleAutomation.js',
  'Meetings.js','RecordingAutomation.js'];
for(const name of required)if(!fs.existsSync(path.join(source,name)))
  throw Error('В распакованной ветке отсутствует src/'+name+'. Скачайте актуальную ветку PR №4.');

const answer=createInterface({input:process.stdin,output:process.stdout});
try{
  console.log('Будут ПОЛНОСТЬЮ заменены файлы в тестовом Apps Script: '+testId);
  console.log('Рабочий Apps Script при этом не затрагивается.');
  const check=await answer.question('Для подтверждения введите последние 6 символов Script ID: ');
  if(check.trim()!==testId.slice(-6)){
    console.error('Отменено: проверка Script ID не прошла.');
    process.exit(2);
  }
}finally{answer.close();}

const temp=fs.mkdtempSync(path.join(os.tmpdir(),'mts-link-test-'));
try{
  const tmpSource=path.join(temp,'src');
  fs.mkdirSync(tmpSource);
  for(const file of fs.readdirSync(source)){
    if(file==='appsscript.json'||/\.(?:js|gs|html)$/.test(file))
      fs.copyFileSync(path.join(source,file),path.join(tmpSource,file));
  }
  const rev=spawnSync('git',['rev-parse','--verify','HEAD'],{
    cwd:repo,encoding:'utf8',windowsHide:true
  });
  const revision=rev.status===0&&/^[a-f0-9]{40}$/i.test(rev.stdout.trim())
    ?rev.stdout.trim():'local-upload';
  fs.writeFileSync(path.join(tmpSource,'BuildInfo.generated.js'),
    buildInfoSource({environment:'test',revision}),'utf8');
  fs.writeFileSync(path.join(temp,'.clasp.json'),
    JSON.stringify({scriptId:testId,rootDir:'src'},null,2)+'\n','utf8');
  const command=process.platform==='win32'?'clasp.cmd':'clasp';
  const result=spawnSync(command,['push','--force'],{
    cwd:temp,stdio:'inherit',shell:process.platform==='win32'
  });
  if(result.error)throw result.error;
  if(result.status!==0)throw Error('clasp push завершился с кодом '+result.status+
    '. Проверьте вход через clasp login и включение Apps Script API.');
  console.log('Готово: код отправлен только в тестовый Apps Script '+testId);
  console.log('Обновите тестовую таблицу и выберите МТС Линк → Проверка и настройки → Создать листы тестовой таблицы.');
}finally{
  // Only the exact new, privately created temporary project is removed.
  fs.rmSync(temp,{recursive:true,force:true});
}
