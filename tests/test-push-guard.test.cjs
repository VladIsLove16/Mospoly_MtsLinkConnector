'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const path=require('node:path');
const script=path.resolve(__dirname,'../scripts/push-test.mjs');
const source=fs.readFileSync(script,'utf8');
test('test-only uploader has a production ID guard before any push',()=>{
  assert.match(source,/const productionId='1GRz6BYEum8kef5m-SX4wM0cFNwPGUWJE9w1KnFzAp7RCXGuJjtvEiekc'/);
  assert.ok(source.indexOf('if(testId===productionId)')>=0);
  assert.ok(source.indexOf('if(testId===productionId)')<source.indexOf('spawnSync('));
});
test('test-only uploader requires a valid ID, explicit confirmation and temporary config',()=>{
  assert.match(source,/\^\[A-Za-z0-9_-\]\{25,\}\$/);
  assert.match(source,/testId\.slice\(-6\)/);
  assert.match(source,/mkdtempSync/);
  assert.match(source,/JSON\.stringify\(\{scriptId:testId,rootDir:'src'\}/);
  assert.match(source,/\['push','--force'\]/);
});
