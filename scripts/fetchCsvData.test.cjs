const test = require('node:test');
const assert = require('node:assert/strict');
const { fetchCsvData, parseCsvData, csvColumnIndex } = require('./fetchCsvData');
const headers = ['S.no:', 'Name', 'Grade', 'Award', 'Category', 'School'];
const fields = ['1', 'Ada Example', '3', 'Award of Merit', 'Literature', 'Example School'];
const expected = {fullName:'Ada Example',grade:'3',awardType:'Award of Merit',artCategory:'Literature',school:'Example School'};
const csvText = rows => rows.map(row=>row.map(v=>/[",\n]/.test(String(v))?'"'+String(v).replace(/"/g,'""')+'"':String(v)).join(',')).join('\n');

test('legacy A block including serial column still works', async()=>{
 assert.deepEqual(await parseCsvData(csvText([headers,fields]),'A'),[expected]);
});
test('AV block is isolated from earlier raw and duplicate header columns',async()=>{
 const prefixHeaders=Array(47).fill('Name');const prefixValues=Array(47).fill('Ignore raw values');
 const content=csvText([[...prefixHeaders,...headers],[...prefixValues,...fields]]);
 assert.deepEqual(await parseCsvData(content,'AV'),[expected]);
 assert.deepEqual(await parseCsvData(content,'48'),[expected]);
 assert.deepEqual(await parseCsvData(content,'AW'),[expected]);
});
test('five-column prepared CSV without a serial column works',async()=>{
 assert.deepEqual(await parseCsvData(csvText([headers.slice(1),fields.slice(1)]),'A'),[expected]);
});
test('wrong columns, missing headers, empty input and incomplete records fail clearly',async()=>{
 await assert.rejects(parseCsvData(csvText([headers,fields]),'AV'),/Certificate headers not found/);
 await assert.rejects(parseCsvData(csvText([['Raw first name','Raw last name'],['Ada','Example']]),'A'),/Certificate headers not found/);
 await assert.rejects(parseCsvData('','A'),/No certificate data/);
 const missing=fields.slice();missing[4]='';
 await assert.rejects(parseCsvData(csvText([headers,missing]),'A'),/row 2.*Category/);
});
test('skips empty certificate blocks even when raw cells contain data',async()=>{
 const prefix=Array(47).fill('Raw');
 const content=csvText([[...prefix,...headers],[...prefix,...fields],[...prefix,...Array(6).fill('')]]);
 assert.equal((await parseCsvData(content,'AV')).length,1);
});
test('handles quoted values, BOM headers and legacy participation labels',async()=>{
 const h=headers.slice();h[0]='\uFEFFS.no:';
 const r=fields.slice();r[1]='Example, Ada';r[3]='Participating in ';
 const result=await parseCsvData(csvText([h,r]),'A');assert.equal(result[0].fullName,'Example, Ada');assert.equal(result[0].awardType,'');
});
test('column conversion is 1-based and rejects invalid offsets',()=>{
 assert.equal(csvColumnIndex('A'),0);assert.equal(csvColumnIndex('AV'),47);assert.equal(csvColumnIndex('av'),47);assert.equal(csvColumnIndex('BA'),52);
 for(const value of ['0','-1','A1','1.5',''])assert.throws(()=>csvColumnIndex(value),/CSV_START_COLUMN/);
});
test('resolves after all CSV records have been parsed',async()=>{
 const rows=[headers,...Array.from({length:5000},(_,i)=>[String(i+1),'Student '+i,'3','','Literature','Example School'])];
 assert.equal((await parseCsvData(csvText(rows),'A')).length,5000);
});

test('fetches Winners at AV and Participants at U independently',async()=>{
 const axios=require('axios');const previous=axios.get;const shared=process.env.CSV_START_COLUMN;
 const create=(offset,row)=>csvText([[...Array(offset).fill('Raw'),...headers],[...Array(offset).fill('Ignored'),...row]]);
 axios.get=async url=>({data:url==='winners'?create(47,fields):create(20,['1','Bo Example','4','','Photography','Example School'])});
 process.env.CSV_START_COLUMN='A';
 try{
  assert.deepEqual(await fetchCsvData('winners','AV'),[expected]);
  const participants=await fetchCsvData('participants','U');
  assert.equal(participants[0].fullName,'Bo Example');assert.equal(participants[0].artCategory,'Photography');assert.equal(participants[0].awardType,'');
 }finally{axios.get=previous;if(shared===undefined)delete process.env.CSV_START_COLUMN;else process.env.CSV_START_COLUMN=shared;}
});
