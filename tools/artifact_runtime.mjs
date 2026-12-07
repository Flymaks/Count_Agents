import {createRequire} from 'node:module';
import {pathToFileURL,fileURLToPath} from 'node:url';
import path from 'node:path';
import os from 'node:os';

export async function loadArtifact(moduleRoot) {
  const repo=path.resolve(path.dirname(fileURLToPath(import.meta.url)),'..');
  const roots=[moduleRoot,path.join(repo,'node_modules'),path.join(os.homedir(),'.cache','codex-runtimes','codex-primary-runtime','dependencies','node','node_modules')].filter(Boolean);
  for(const root of roots){
    try {
      const require=createRequire(path.join(path.dirname(path.resolve(root)),'__asu_loader__.cjs'));
      const entry=require.resolve('@oai/artifact-tool');
      return await import(pathToFileURL(entry).href);
    } catch(error) {
      if(error.code!=='MODULE_NOT_FOUND' && error.code!=='ERR_MODULE_NOT_FOUND') throw error;
    }
  }
  throw new Error('Artifact Tool is unavailable. Enable Spreadsheets in your Codex environment or pass --module-root <node_modules>. No library is downloaded automatically.');
}
if(process.argv.includes('--probe')){
  const i=process.argv.indexOf('--module-root');
  try{const api=await loadArtifact(i>=0?process.argv[i+1]:undefined);if(!api.SpreadsheetFile)throw new Error('SpreadsheetFile export missing');console.log('Artifact Tool: available');}
  catch(error){console.error(error.message);process.exitCode=2;}
}
