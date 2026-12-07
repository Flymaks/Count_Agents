import fs from 'node:fs/promises';
import {fileURLToPath} from 'node:url';
import {loadArtifact} from '../artifact_runtime.mjs';
const moduleIndex=process.argv.indexOf('--module-root');
const {FileBlob,SpreadsheetFile}=await loadArtifact(moduleIndex>=0?process.argv[moduleIndex+1]:undefined);
const root=new URL('../../',import.meta.url);
await fs.mkdir(new URL('.runtime/reproduction/',root),{recursive:true});
const source=fileURLToPath(new URL('cases/snezhnaya/source/Расчёт затрат Снежная - эталон сотрудника.xlsx',root));
const wb=await SpreadsheetFile.importXlsx(await FileBlob.load(source));
console.log('Employee workbook imported');
if(process.argv.includes('--preview-only')){
 const img=await wb.render({sheetName:'Оборудование',range:'A39:F55',scale:1.25,format:'png'});
 await fs.writeFile(new URL('.runtime/reproduction/source-preview.png',root),new Uint8Array(await img.arrayBuffer()));
 console.log('Source preview saved');process.exit(0);
}
const d=JSON.parse(await fs.readFile(new URL('cases/snezhnaya/input.json',root),'utf8'));
const eq=wb.worksheets.getItem('Оборудование');
eq.getRange('A1:F111').clear({applyTo:'contents'});
for(const r of d.rows){eq.getRange('A'+r.n+':F'+r.n).values=[r.values];for(const [col,formula]of Object.entries(r.formulas))eq.getRange(col+r.n).formulas=[['='+formula]];}
// Verify the live formulas on a disposable workbook, then restore the original inputs.
const originalPrice=eq.getRange('E41').values[0][0];
const originalQty=eq.getRange('D41').values[0][0];
eq.getRange('E41').values=[[originalPrice+1]];wb.recalculate();
if(Math.abs(eq.getRange('F92').values[0][0]-(d.expected_hardware+8))>.005)throw Error('Price change did not reach equipment total');
if(Math.abs(eq.getRange('F45').values[0][0]-1558000)>.005)throw Error('Independent cabinet changed');
eq.getRange('E41').values=[[originalPrice]];
eq.getRange('D41').values=[[0]];wb.recalculate();
if(Math.abs(eq.getRange('F92').values[0][0]-(d.expected_hardware-5280000))>.005)throw Error('Zero quantity propagation failed');
eq.getRange('D41').values=[[originalQty]];
wb.recalculate();
const hardware=eq.getRange('F92').values[0][0];
if(Math.abs(hardware-d.expected_hardware)>.005)throw Error('Equipment sum mismatch '+hardware);
const errors=await wb.inspect({kind:'match',searchTerm:'#REF!|#DIV/0!|#VALUE!|#NAME\\?|#NUM!|#NULL!',options:{useRegex:true,maxResults:30},maxChars:1500});
await fs.writeFile(new URL('.runtime/reproduction/calculation-check.json',root),JSON.stringify({hardware,software:12762405.44,combined:hardware+12762405.44,formula_scan:errors.ndjson},null,2));
const x=await SpreadsheetFile.exportXlsx(wb);await x.save(fileURLToPath(new URL('.runtime/reproduction/stage.xlsx',root)));
console.log(JSON.stringify({hardware,software:12762405.44,combined:hardware+12762405.44}));
process.exit(0);
