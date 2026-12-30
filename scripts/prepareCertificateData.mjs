#!/usr/bin/env node
import fs from 'node:fs/promises';
import path from 'node:path';
import {createRequire} from 'node:module';
import {pathToFileURL, fileURLToPath} from 'node:url';
import {execFileSync} from 'node:child_process';
import {prepareCertificateData} from './certificateData.mjs';

const args = process.argv.slice(2);
if (args.includes('--help')) {
  console.log('Usage: node scripts/prepareCertificateData.mjs --input responses.xlsx --output certificate-data-review.xlsx --school "School name" [--preview-dir directory]');
  console.log('Creates a separate DRAFT workbook; does not publish CSVs, modify the source, or generate certificates.');
  process.exit(0);
}
const options = {};
for (let i = 0; i < args.length; i += 2) {
  if (!['--input', '--output', '--school', '--preview-dir'].includes(args[i]) || !args[i + 1] || args[i + 1].startsWith('--')) throw new Error(`Invalid argument: ${args[i]}`);
  options[args[i].slice(2)] = args[i + 1];
}
for (const option of ['input', 'output', 'school']) if (!options[option]) throw new Error(`Missing --${option}; use --help.`);
const inputPath = path.resolve(options.input);
const outputPath = path.resolve(options.output);
if (inputPath === outputPath || await fs.realpath(inputPath) === await fs.realpath(outputPath).catch(() => outputPath)) throw new Error('Output must differ from input.');
// Avoid accidental overwrites, including reviewed workbooks from an earlier run.
try { await fs.access(outputPath); throw new Error('Output already exists; choose a new filename.'); } catch (error) { if (error.code !== 'ENOENT') throw error; }
const runtimeModules = process.env.CODEX_NODE_MODULES || path.join(process.env.HOME, '.cache/codex-runtimes/codex-primary-runtime/dependencies/node/node_modules');
const bundledRequire = createRequire(path.join(runtimeModules, '__pta_loader.cjs'));
let artifactPath;
try { artifactPath = bundledRequire.resolve('@oai/artifact-tool'); } catch { throw new Error('Bundled artifact-tool unavailable. Set CODEX_NODE_MODULES to the bundled runtime node_modules directory.'); }
const {FileBlob, SpreadsheetFile, Workbook} = await import(pathToFileURL(artifactPath));
const source = await SpreadsheetFile.importXlsx(await FileBlob.load(inputPath));
const sourceNames = [];
for (let i = 0; i < source.worksheets.items.length; i++) sourceNames.push(source.worksheets.getItemAt(i).name);
for (const name of ['Form Responses 1', 'Sheet1']) if (!sourceNames.includes(name)) throw new Error(`Missing worksheet: ${name}`);
// Read visibility from OOXML: the artifact value grid also contains hidden rows.
const bundledPython = path.resolve(runtimeModules, '../../python/bin/python3');
const visibilityHelper = fileURLToPath(new URL('./readXlsxRowVisibility.py', import.meta.url));
const hidden = JSON.parse(execFileSync(bundledPython, [visibilityHelper, inputPath], {encoding:'utf8'}));
const data = prepareCertificateData(source.worksheets.getItem('Form Responses 1').getUsedRange().values, source.worksheets.getItem('Sheet1').getUsedRange().values, options.school, {hiddenResponseRows:hidden['Form Responses 1'] ?? [], hiddenAwardRows:hidden.Sheet1 ?? []});
const wb = Workbook.create();
const headers = ['Name', 'Grade', 'Award', 'Category', 'School', 'Review', 'Source rows', 'Award cells'];
const font = {name: 'Arial', size: 10, color: '#17212B'};
function styleGrid(sheet, headerRow, rows, cols) {
  sheet.showGridLines = false;
  const last = String.fromCharCode(64 + cols);
  const all = sheet.getRange(`A${headerRow}:${last}${headerRow + rows}`);
  all.format.font = font;
  all.format.verticalAlignment = 'center';
  all.format.rowHeight = 25;
  const header = sheet.getRange(`A${headerRow}:${last}${headerRow}`);
  header.format.fill = '#243B53';
  header.format.font = {...font, bold: true, color: '#FFFFFF'};
  header.format.horizontalAlignment = 'center';
  header.format.rowHeight = 30;
  sheet.freezePanes.freezeRows(headerRow);
}
for (const [name, rows] of [['Winners', data.winners], ['Participants', data.participants]]) {
  const sheet = wb.worksheets.add(name);
  sheet.getRange(`A1:H${rows.length + 1}`).values = [headers, ...rows];
  styleGrid(sheet, 1, rows.length, 8);
  sheet.getRange(`B2:B${Math.max(2, rows.length + 1)}`).setNumberFormat('0');
  sheet.getRange(`B2:B${Math.max(2, rows.length + 1)}`).format.horizontalAlignment='center';
  const widths = [30, 9, 24, 24, 48, 44, 15, 30];
  widths.forEach((w, i) => { sheet.getRange(`${String.fromCharCode(65+i)}:${String.fromCharCode(65+i)}`).format.columnWidth = w; });
  if (rows.length) sheet.getRange(`F2:F${rows.length + 1}`).conditionalFormats.addCustom('AND(F2<>"Pending roster approval",F2<>"")', {fill:'#FFF1CC',font:{color:'#7C4A03',bold:true}});
  const table=sheet.tables.add(`A1:H${rows.length + 1}`, true, `${name}Draft`);
  table.style='TableStyleMedium2';
}
const review = wb.worksheets.add('Review');
review.showGridLines = false;
review.getRange('A1').values = [['2026–27 certificate data review']];
review.getRange('A1').format.font = {name:'Arial',size:14,bold:true,color:'#17212B'};
review.getRange('A3:B11').values = [
 ['Status', 'Draft: resolve exceptions and approve roster before publishing'],
 ['Source workbook', inputPath],
 ['Raw submissions', data.counts.raw],
 ['Visible submissions included', data.counts.included],
 ['Hidden submissions excluded', data.counts.hidden],
 ['Draft certificate rows', data.winners.length + data.participants.length],
 ['Winners / Participants', `${data.winners.length} / ${data.participants.length}`],
 ['Summary roster total', data.counts.summary ?? 'Unavailable'],
 ['Review method', 'Hidden rows excluded and recorded. Response grades retained; visible repeated entries flagged.']
];
review.getRange('A3:B11').format.font = font;
review.getRange('B3').format.font = {...font,bold:true,color:'#9C3905'};
review.getRange('B4:B11').format.wrapText = true;
review.getRange('A3:B11').format.rowHeight = 28;
review.getRange('B4').format.rowHeight = 58;
review.getRange('B11').format.rowHeight = 42;
const issueHeaders = ['Issue', 'Name', 'Category', 'Source', 'Observed', 'Action required', 'Review decision'];
review.getRange(`A14:G${14 + data.issues.length}`).values = [issueHeaders, ...data.issues.map(issue => [...issue, null])];
styleGrid(review,14,data.issues.length,7);
const widths = [25,32,25,38,55,62,42];
widths.forEach((w,i) => {review.getRange(`${String.fromCharCode(65+i)}:${String.fromCharCode(65+i)}`).format.columnWidth=w;});
review.getRange(`A15:G${14+data.issues.length}`).format.wrapText=true;
review.getRange(`G15:G${14+data.issues.length}`).format.fill="#FFF1CC";
review.getRange(`A15:G${14+data.issues.length}`).format.rowHeight=84;
review.getRange('B3:B11').format.columnWidth=46;
wb.recalculate();
const errors=await wb.inspect({kind:'match',searchTerm:'#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A|#NUM!|#NULL!',options:{useRegex:true,maxResults:20},maxChars:2000});
// Inspect error scan is recorded for verification without dumping student records.
if (/#REF!|#DIV\/0!|#VALUE!|#NAME\?|#NUM!|#NULL!/.test(errors.ndjson)) throw new Error(`Workbook contains spreadsheet errors: ${errors.ndjson}`);
if (options['preview-dir']) {
  await fs.mkdir(options['preview-dir'],{recursive:true});
  for (const [sheetName,range] of [['Winners','A1:H8'],['Participants','A1:H8'],['Review',`A1:G${14+data.issues.length}`]]) {
    const preview=await wb.render({sheetName,range,scale:1.3,format:'png'});
    await fs.writeFile(path.join(options['preview-dir'],`${sheetName.toLowerCase()}.png`),new Uint8Array(await preview.arrayBuffer()));
  }
}
await fs.mkdir(path.dirname(outputPath),{recursive:true});
const output=await SpreadsheetFile.exportXlsx(wb);
// Reserve the destination before saving so concurrent runs do not overwrite an existing review.
const handle=await fs.open(outputPath,'wx'); await handle.close();
try {await output.save(outputPath);} catch(error) {await fs.unlink(outputPath).catch(()=>{});throw error;}
console.log(JSON.stringify({output:outputPath,rawSubmissions:data.counts.raw,visibleSubmissions:data.counts.included,hiddenExcluded:data.counts.hidden,winners:data.winners.length,participants:data.participants.length,summaryTotal:data.counts.summary,reviewItems:data.issues.length,status:'draft'},null,2));
