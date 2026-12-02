'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const path=require('node:path');
const vm=require('node:vm');

const root=path.resolve(__dirname,'..');
const read=p=>fs.readFileSync(path.join(root,p),'utf8');

test('release metadata is stamped only with safe fields and known environment',async()=>{
  const {buildInfoSource}=await import('../scripts/stamp-build.mjs');
  const commit='a'.repeat(40);
  const code=buildInfoSource({environment:'test',revision:commit,builtAt:'2026-10-27T10:00:00Z'});
  const value=vm.runInNewContext(code+'\nMTS_BUILD_INFO;');
  assert.equal(value.environment,'test');
  assert.equal(value.revision,commit);
  assert.equal(value.builtAt,'2026-10-27T10:00:00Z');
  assert.throws(()=>buildInfoSource({environment:'production',revision:'main'}),/exact Git commit/);
  assert.throws(()=>buildInfoSource({environment:'prod',revision:commit}),/environment/);
});

test('version dialog shows the actual uploaded revision',()=>{
  let message='';
  const source=read('src/Version.js');
  const ctx={MTS_BUILD_INFO:{environment:'test',revision:'b'.repeat(40),builtAt:'2026-10-27T12:00:00Z'},
    SpreadsheetApp:{getUi:()=>({ButtonSet:{OK:'OK'},alert:(_title,body)=>{message=body;}})}};
  vm.createContext(ctx);
  vm.runInContext(source,ctx);
  ctx.mtsVersionFromMenu();
  assert.match(message,/Тестовая/);
  assert.match(message,/b{40}/);
  assert.match(read('src/Menu.js'),/\.addItem\('Версия программы', 'mtsLogged_mtsVersionFromMenu'\)/);
});

test('staging is the only automated test target and production script ID is denied',()=>{
  const flow=read('.github/workflows/deploy-test.yml');
  assert.match(flow,/branches: \[staging\]/);
  assert.match(flow,/environment: test/);
  assert.match(flow,/node --test tests\/\*\.test\.cjs/);
  assert.match(flow,/CLASP_TEST_SCRIPT_ID/);
  assert.match(flow,/CLASPRC_TEST_JSON/);
  assert.match(flow,/Refusing to replace production from test workflow/);
  assert.match(flow,/test-apps-script-before/);
});

test('production cannot deploy on git push and supports SHA-verified rollback',()=>{
  const flow=read('.github/workflows/deploy.yml');
  assert.match(flow,/workflow_dispatch:/);
  assert.doesNotMatch(flow,/^  push:/m);
  assert.match(flow,/environment: production/);
  assert.match(flow,/CLASP_DEPLOY_ENABLED/);
  assert.match(flow,/git merge-base --is-ancestor/);
  assert.match(flow,/approved_sha/);
  assert.match(flow,/live-apps-script-before/);
  assert.match(flow,/steps\.release\.outputs\.mode == 'publish' \|\| steps\.release\.outputs\.mode == 'rollback'/);
});

test('manual test upload stamps version without access to production',()=>{
  const script=read('scripts/push-test.mjs');
  assert.match(script,/buildInfoSource\(\{environment:'test',revision\}\)/);
  assert.match(script,/testId===productionId/);
});

test('issue release is explicit, owner-only, exact-main and test-deployment gated',()=>{
  const flow=read('.github/workflows/deploy.yml');
  assert.match(flow,/issues:\s*\n\s*types: \[opened\]/);
  assert.match(flow,/github\.event\.issue\.title == 'MTS production release'/);
  assert.match(flow,/github\.event\.sender\.id == github\.event\.repository\.owner\.id/);
  assert.match(flow,/github\.event\.issue\.user\.id == github\.event\.repository\.owner\.id/);
  assert.match(flow,/github\.event\.issue\.author_association == 'OWNER'/);
  assert.match(flow,/REQUEST_BODY: \$\{\{ github\.event\.issue\.body \}\}/);
  assert.doesNotMatch(flow,/run:[\s\S]*\$\{\{ github\.event\.issue\.body \}\}/);
  assert.match(flow,/BASH_REMATCH\[1\]/);
  assert.match(flow,/git ls-remote origin refs\/heads\/main/);
  assert.match(flow,/test "\$APPROVED_SHA" = "\$sha"/);
  assert.match(flow,/deploy-test\.yml\/runs\?head_sha=\$sha&status=success/);
  assert.match(flow,/CLASP_DEPLOY_ENABLED/);
  assert.match(flow,/environment: production/);
});

test('test issue release is owner-only and pinned to the current main revision',()=>{
  const flow=read('.github/workflows/deploy-test.yml');
  assert.match(flow,/github\.event\.issue\.title == 'MTS test release'/);
  assert.match(flow,/github\.event\.sender\.id == github\.event\.repository\.owner\.id/);
  assert.match(flow,/github\.event\.issue\.user\.id == github\.event\.repository\.owner\.id/);
  assert.match(flow,/REQUEST_BODY: \$\{\{ github\.event\.issue\.body \}\}/);
  assert.match(flow,/test "\$\{BASH_REMATCH\[1\]\}" = "\$GITHUB_SHA"/);
  assert.match(flow,/git ls-remote origin refs\/heads\/main/);
  assert.match(flow,/environment: test/);
  assert.match(flow,/Refusing to replace production from test workflow/);
});
