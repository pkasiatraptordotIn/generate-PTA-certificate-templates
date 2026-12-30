const test=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');
const code=fs.readFileSync(path.join(__dirname,'populateTemplates.js'),'utf8');
const record=(values={})=>({fullName:'Alex Example',grade:'2',awardType:'',artCategory:'Literature',school:'Example School',...values});
async function simulate(participants,winners,grouped=false,fetchError=null){
 const warnings=[],writes=[],logs=[],errors=[];
 class Doc{render(data){this.data=data;}getZip(){return{generate:()=>Buffer.from(JSON.stringify(this.data))};}}
 const fakeFs={existsSync:()=>true,readFileSync:()=>Buffer.from('template'),writeFileSync:(file,buffer)=>writes.push({file,data:JSON.parse(buffer)})};
 const outputRoot=path.resolve(__dirname,'../certificates/2026-27');
 const processStub={env:{SHEET_URL_PARTICIPANTS:'p',SHEET_URL_WINNERS:'w',CERTIFICATE_YEAR:'2026-27',GROUP_CERTIFICATE_OF_PARTICIPATION_INTO_ONE:String(grouped)}};
 await vm.runInNewContext(code,{__dirname,Buffer,process:processStub,console:{log:(...args)=>logs.push(args),warn:(...args)=>warnings.push(args),error:(...args)=>errors.push(args)},require:name=>name==='dotenv'?{config:()=>{}}:name==='./fetchCsvData'?{fetchCsvData:async url=>{if(fetchError)throw fetchError;return url==='p'?participants:winners;}}:name==='fs'?fakeFs:name==='path'?path:name==='pizzip'?class Zip{}:name==='docxtemplater'?Doc:require(name)});
 if (!fetchError) assert.equal(errors.length,0);
 return{warnings,writes,logs,errors,outputRoot,exitCode:processStub.exitCode};
}
test('warns about same-name students without altering existing grouping',async()=>{
 const result=await simulate([record(),record({grade:'4',school:'Other School',artCategory:'Photography'})],[],true);
 assert.ok(result.warnings.some(w=>w[0].includes('different grade or school')));
 assert.equal(result.writes.length,2);assert.equal(result.writes[0].file,result.writes[1].file);
 assert.equal(result.writes[1].data.grade,'Grade 4');
 assert.equal(result.writes[1].data.artcategoryandaward,'Certificate of Participation in Literature and Photography');
});
test('warns about filename reuse without blocking or renaming certificates',async()=>{
 const result=await simulate([],[record({awardType:'Award of Merit'}),record({awardType:'Award of Excellence'})]);
 assert.ok(result.warnings.some(w=>/Record 2 will overwrite.*record 1/.test(w[0])));
 assert.equal(result.writes.length,2);assert.equal(result.writes[0].file,result.writes[1].file);
 assert.equal(path.basename(result.writes[0].file),'Alex-Example-Literature.docx');
});
test('warns about path separators but does not change filenames or source data',async()=>{
 const result=await simulate([record({fullName:'../Outside'})],[]);
 assert.ok(result.warnings.some(w=>w[0].includes('path separator')));
 assert.equal(result.writes[0].data.name,'../Outside');
 assert.notEqual(path.dirname(result.writes[0].file),result.outputRoot);
});
test('normal grouped participation updates do not emit collision warnings',async()=>{
 const result=await simulate([record(),record({artCategory:'Photography'})],[],true);
 assert.equal(result.warnings.length,0);assert.equal(result.writes.length,2);
});
test('normal generation retains numbering starting at one and produces no warnings',async()=>{
 const result=await simulate([record(),record({fullName:'Bo Example',artCategory:'Photography'})],[]);
 assert.equal(result.warnings.length,0);
 assert.deepEqual(result.logs.filter(log=>log[1]==='Document generated successfully at:').map(log=>log[0]),[1,2]);
});

test('errors redact URLs and never dump raw request configuration',async()=>{
 const url='https://example.invalid/private.csv?secret=synthetic-test';
 const error=new Error('Request failed for '+url);error.config={url,headers:{Authorization:'synthetic-private-header'}};
 const result=await simulate([],[],false,error);const logged=JSON.stringify(result.errors);
 assert.match(logged,/\[redacted URL\]/);assert.ok(!logged.includes(url));assert.ok(!logged.includes('synthetic-private-header'));
 assert.equal(result.exitCode,1);assert.equal(result.writes.length,0);
});
