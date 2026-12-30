const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');
const path = require('node:path');
const code = fs.readFileSync(path.join(__dirname, 'formatCertificateSheets.gs'), 'utf8');
function api(extra={}) {
  const context=vm.createContext(extra);
  vm.runInContext(code,context);
  return context;
}
const record=(changes={})=>({name:'Ada Example',grade:'PK',category:'Visual Arts - Artes Visuales',award:'Award of Excellence ',sourceRow:1,...changes});
function mockSheet(name, rows, columns=46) {
 return {getName:()=>name,isRowHiddenByUser:()=>false,getLastRow:()=>rows.length,getMaxColumns:()=>columns,getRange:(r,c,n,w)=>({getValues:()=>Array.from({length:n},(_,i)=>Array.from({length:w},(_,j)=>rows[r-1+i]?.[c-1+j]??''))})};
}
test('uses maintained grades and awards; participant award blank; whitespace/category cleaned',()=>{
 const a=api();const winners=a.buildPtaCertificateRows_([record()],true,'School','Winners');
 assert.deepEqual(JSON.parse(JSON.stringify(winners)),[['Ada Example','PK','Award of Excellence','Visual Arts','School']]);
 const participants=a.buildPtaCertificateRows_([record({grade:4,name:'  Ada   Example '})],false,'School','Participants');
 assert.equal(participants[0][0],'Ada Example');assert.equal(participants[0][1],4);assert.equal(participants[0][2],'');
});
test('reads raw source rows from A:C/S/AT without retaining contact columns',()=>{
 const a=api();const row=Array(46).fill('');row[0]='Ada';row[1]='Example';row[2]='TK';row[18]='Visual Arts - Artes Visuales';row[45]='Honorable Mention';
 const records=a.readPtaRoster_(mockSheet('Winners',[row]),true);
 assert.equal(records.length,1);assert.equal(records[0].grade,'TK');assert.equal(records[0].award,'Honorable Mention');assert.equal(records[0].sourceRow,1);
});
test('accepts certificate headers and validates reordered/shifted layouts instead of guessing',()=>{
 const a=api();const sheet=mockSheet('Winners',[['Name','Grade','Award','Category','School'],['Ada Example',2,'Award of Merit','Literature','Source School']],5);
 const records=a.readPtaRoster_(sheet,true);const rows=a.buildPtaCertificateRows_(records,true,'Other School','Winners');
 assert.equal(rows[0][4],'Source School');assert.equal(records[0].sourceRow,2);
 assert.throws(()=>a.readPtaRoster_(mockSheet('Winners',[['Bad header']],5),true),/expected raw roster/);
});
test('rejects incomplete, duplicate, invalid, and unexpectedly empty inputs',()=>{
 const a=api();
 assert.throws(()=>a.buildPtaCertificateRows_([record({name:''})],true,'School','Winners'),/missing name/);
 assert.throws(()=>a.buildPtaCertificateRows_([record(),record()],true,'School','Winners'),/repeated student/);
 assert.throws(()=>a.buildPtaCertificateRows_([record({award:'Unknown'})],true,'School','Winners'),/unrecognized award/);
 assert.throws(()=>a.buildPtaCertificateRows_([record({category:'Other'})],true,'School','Winners'),/unsupported category/);
 assert.throws(()=>a.readPtaRoster_(mockSheet('Winners',[]),true),/empty/);
 assert.throws(()=>a.readPtaRoster_(mockSheet('Winners',[['Ada','',3,...Array(15).fill(''),'Visual Arts']]),true),/missing first or last/);
});
test('checks both sources before any destination write',()=>{
 let writes=0;
 const a=api({LockService:{getDocumentLock:()=>({tryLock:()=>true,releaseLock:()=>{}})}});
 const spreadsheet={getId:()=> '13sAk95eO2rEZQWgt-qCq9_LgJRV04Am-ArPlYxbA7XA',getSheetByName:name=>name==='Winners'?mockSheet(name,[['Name','Grade','Award','Category','School'],['Ada Example',2,'Award of Merit','Literature','School']],5):null,insertSheet:()=>{writes++;}};
 assert.throws(()=>a.refreshPtaCertificateSheets_(spreadsheet),/Missing source tab: Participants/);assert.equal(writes,0);
});
test('edit handler reacts only to maintained sources in the configured workbook',()=>{
 const a=api();let refreshes=0;a.refreshPtaCertificateSheets_=()=>{refreshes++;};
 const event=name=>({source:{getId:()=> '13sAk95eO2rEZQWgt-qCq9_LgJRV04Am-ArPlYxbA7XA'},range:{getSheet:()=>({getName:()=>name})}});
 a.handlePtaCertificateEdit(event('Winners'));a.handlePtaCertificateEdit(event('Participants'));a.handlePtaCertificateEdit(event('Formatted Winners'));
 a.handlePtaCertificateEdit({source:{getId:()=> 'different'},range:{getSheet:()=>({getName:()=> 'Winners'})}});
 assert.equal(refreshes,2);
});

test('excludes manually hidden roster rows without excluding ordinary filter views',()=>{
 const a=api();const sheet=mockSheet('Winners',[['Name','Grade','Award','Category','School'],['Ada Example',2,'Award of Merit','Literature','School'],['Ada Example',2,'Award of Merit','Literature','School']],5);
 sheet.isRowHiddenByUser=row=>row===3;
 assert.equal(a.readPtaRoster_(sheet,true).length,1);
});
function mockOutput(name, initial) {
 const sheet={rows:initial.map(r=>r.slice()),filter:null,getName:()=>name,getMaxRows:()=>100,getMaxColumns:()=>5,getFilter:()=>sheet.filter,
  getLastRow:()=>{let n=sheet.rows.length;while(n&&!(sheet.rows[n-1]||[]).some(v=>v!==''&&v!=null))n--;return n;},setFrozenRows:()=>{},setRowHeights:()=>{},setColumnWidth:()=>{}};
 sheet.getRange=(r,c,n,w)=>{
  const range={getValues:()=>Array.from({length:n},(_,i)=>Array.from({length:w},(_,j)=>sheet.rows[r+i-1]?.[c+j-1]??'')),
   setValues:values=>{values.forEach((row,i)=>row.forEach((value,j)=>{(sheet.rows[r+i-1]??=[])[c+j-1]=value;}));return range;},
   clearContent:()=>{for(let i=0;i<n;i++)for(let j=0;j<w;j++)(sheet.rows[r+i-1]??=[])[c+j-1]='';return range;},
   createFilter:()=>{sheet.filter={remove:()=>{sheet.filter=null;}};return sheet.filter;}};
  for(const method of ['setFontFamily','setFontSize','setFontColor','setBackground','setVerticalAlignment','setWrap','setFontWeight','setHorizontalAlignment','setNumberFormat'])range[method]=()=>range;
  return range;
 };
 return sheet;
}
function mockWorkbook() {
 const headings=['Name','Grade','Award','Category','School'];
 const sheets=new Map([
  ['Winners',mockSheet('Winners',[headings,['Ada Example','PK','Award of Excellence','Visual Arts','School']],5)],
  ['Participants',mockSheet('Participants',[headings,['Bo Example',4,'','Photography','School']],5)],
  ['Formatted Winners',mockOutput('Formatted Winners',[headings,['Stale',1,'','Visual Arts','School'],['Removed',2,'','Literature','School']])],
  ['Formatted Participants',mockOutput('Formatted Participants',[headings,['Stale',3,'','Visual Arts','School'],['Removed',2,'','Literature','School']])]
 ]);
 const book={getId:()=> '13sAk95eO2rEZQWgt-qCq9_LgJRV04Am-ArPlYxbA7XA',getSheetByName:name=>sheets.get(name),insertSheet:name=>{const out=mockOutput(name,[]);sheets.set(name,out);return out;},toast:()=>{}};
 return {book,sheets};
}
test('refresh is repeatable, clears removed output rows, and verifies written values',()=>{
 const {book,sheets}=mockWorkbook();let releases=0;
 const a=api({SpreadsheetApp:{flush:()=>{}},LockService:{getDocumentLock:()=>({tryLock:()=>true,releaseLock:()=>{releases++;}})}});
 a.refreshPtaCertificateSheets_(book);
 const before=JSON.stringify([...sheets].filter(([name])=>name.startsWith('Formatted')).map(([name,s])=>[name,s.rows]));
 a.refreshPtaCertificateSheets_(book);
 assert.equal(JSON.stringify([...sheets].filter(([name])=>name.startsWith('Formatted')).map(([name,s])=>[name,s.rows])),before);
 assert.equal(sheets.get('Formatted Winners').getLastRow(),2);assert.equal(sheets.get('Formatted Participants').getLastRow(),2);
 assert.equal(sheets.get('Formatted Winners').rows[1][1],'PK');assert.equal(releases,2);
});
test('trigger setup is idempotent and disabling preserves unrelated triggers',()=>{
 const {book}=mockWorkbook();let triggers=[{getHandlerFunction:()=> 'unrelated',getTriggerSourceId:()=>book.getId()}];
 const a=api({SpreadsheetApp:{getActiveSpreadsheet:()=>book},ScriptApp:{
  getProjectTriggers:()=>triggers.slice(),deleteTrigger:t=>{triggers=triggers.filter(x=>x!==t);},
  newTrigger:handler=>{const builder={forSpreadsheet:()=>builder,onEdit:()=>builder,onChange:()=>builder,create:()=>{triggers.push({getHandlerFunction:()=>handler,getTriggerSourceId:()=>book.getId()});}};return builder;}
 }});
 a.refreshPtaCertificateSheets_=()=>[];
 a.enablePtaCertificateAutoRefresh();a.enablePtaCertificateAutoRefresh();assert.equal(triggers.length,3);
 a.disablePtaCertificateAutoRefresh();assert.equal(triggers.length,1);assert.equal(triggers[0].getHandlerFunction(),'unrelated');
});
