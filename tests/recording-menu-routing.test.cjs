'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');
const source=fs.readFileSync(path.join(__dirname,'../src/RecordingMenuRouting.js'),'utf8');
test('common conversion menu dispatches by active sheet, never switches from commission or archive to main',()=>{
 let name='МТС Записи';const calls=[];
 const fn=x=>()=>{calls.push(x);return x;};
 const ctx=vm.createContext({
 SpreadsheetApp:{getActiveSheet:()=>({getName:()=>name})},
 mtsCommissionMenu_:(action,scope)=>{calls.push('commission:'+action+':'+scope);return 'commission:'+action+':'+scope;},
 mtsBulkConvertSelected:fn('main:selected'),mtsBulkConvertAll:fn('main:all'),
 mtsBulkCheckSelected:fn('main:check:selected'),mtsBulkCheckAll:fn('main:check:all'),
 mtsBulkUploadSelected:fn('main:upload:selected'),mtsBulkUploadAll:fn('main:upload:all'),
 mtsBulkCheckYandexSelected:fn('main:storage:selected'),mtsBulkCheckYandexAll:fn('main:storage:all'),
 mtsArchiveQueueStartSelected:fn('archive:selected'),mtsArchiveQueueStart:fn('archive:all'),
 mtsRecArchiveStorageScope_:(sh,scope,action)=>{calls.push('archive:'+action+':'+scope);return 'archive:'+action+':'+scope;}
 });
 vm.runInContext(source,ctx);
 assert.equal(ctx.mtsRecMenuDispatch_('convert','selected'),'main:selected');
 name='МТС Архив записей';
 assert.equal(ctx.mtsRecMenuDispatch_('convert','selected'),'archive:selected');
 assert.equal(ctx.mtsRecMenuDispatch_('convert','all'),'archive:all');
 ctx.mtsRecArchiveStorageScope_=(sh,scope,action)=>{calls.push('archive:'+action+':'+scope);return 'archive:'+action+':'+scope;};
 assert.equal(ctx.mtsRecMenuDispatch_('upload','all'),'archive:upload:all');
 name='Комиссионные записи';
 assert.equal(ctx.mtsRecMenuDispatch_('convert','selected'),'commission:convert:selected');
 assert.equal(ctx.mtsRecMenuDispatch_('check','all'),'commission:check:all');
 ctx.mtsCommissionYdMenu_=(sh,scope,action)=>{calls.push('commission:'+action+':'+scope);return 'commission:'+action+':'+scope;};
 assert.equal(ctx.mtsRecMenuDispatch_('upload','selected'),'commission:upload:selected');
 assert.equal(ctx.mtsRecMenuDispatch_('storageCheck','all'),'commission:storageCheck:all');
 assert.deepEqual(calls,['main:selected','archive:selected','archive:all','archive:upload:all','commission:convert:selected','commission:check:all','commission:upload:selected','commission:storageCheck:all']);
});
