/**
 * Embed the exact uploaded code revision in Apps Script itself.
 * This file generates only non-secret deployment metadata.
 */
import fs from 'node:fs';
import path from 'node:path';
import {fileURLToPath} from 'node:url';

export function buildInfoSource({environment,revision,builtAt=new Date().toISOString()}){
  if(!['test','production'].includes(environment))
    throw Error('Expected deployment environment: test or production');
  if(!(/^[a-f0-9]{40}$/i.test(revision)||revision==='local-upload'))
    throw Error('Expected exact Git commit SHA or local-upload');
  if(!Number.isFinite(Date.parse(builtAt)))throw Error('Invalid build timestamp');
  const info={environment,revision,builtAt};
  return '/** Generated at deployment time. Do not edit in Apps Script. */\n'+
    'const MTS_BUILD_INFO = Object.freeze('+JSON.stringify(info)+');\n';
}

if(process.argv[1]&&path.resolve(process.argv[1])===fileURLToPath(import.meta.url)){
  const [environment,revision,destination]=process.argv.slice(2);
  if(!destination||path.basename(destination)!=='BuildInfo.generated.js')
    throw Error('Usage: node scripts/stamp-build.mjs test|production COMMIT_SHA PATH/BuildInfo.generated.js');
  fs.writeFileSync(destination,buildInfoSource({environment,revision}),'utf8');
  console.log('Generated Apps Script version marker: '+environment+' @ '+revision);
}
