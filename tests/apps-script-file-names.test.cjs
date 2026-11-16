'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const path=require('node:path');

const dir=path.resolve(__dirname,'../src');
const names=fs.readdirSync(dir).filter(name=>/\.(js|gs|html)$/i.test(name));
test('Apps Script source basenames are unique across script and HTML files',()=>{
  // Google Apps Script stores files by name + type. clasp push rejects
  // distinct local extensions with the same Apps Script file name.
  const baseNames=new Map(),duplicates=[];
  for(const name of names){
    const basename=name.replace(/\.(js|gs|html)$/i,'').toLowerCase();
    if(baseNames.has(basename))duplicates.push([baseNames.get(basename),name]);
    else baseNames.set(basename,name);
  }
  assert.deepEqual(duplicates,[],
    'Rename one file: clasp cannot push duplicate Apps Script basenames');
});
test('static HtmlService templates refer to existing uniquely named HTML files',()=>{
  const scripts=names.filter(name=>/\.(js|gs)$/i.test(name));
  const missing=[];
  const pattern=/\bHtmlService\s*\.\s*createHtmlOutputFromFile\s*\(\s*(['"])([^'"]+)\1\s*\)/g;
  for(const script of scripts){
    const source=fs.readFileSync(path.join(dir,script),'utf8');
    for(const match of source.matchAll(pattern)){
      const target=match[2]+'.html';
      if(!fs.existsSync(path.join(dir,target)))missing.push({script,target});
    }
  }
  assert.deepEqual(missing,[],
    'HtmlService.createHtmlOutputFromFile must reference an existing HTML template');
});
