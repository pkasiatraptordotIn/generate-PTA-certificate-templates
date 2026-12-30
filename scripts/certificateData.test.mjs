import test from 'node:test';
import assert from 'node:assert/strict';
import {prepareCertificateData, normalizeGrade} from './certificateData.mjs';
const rawHeaders=['Student First Name','Student Last Name','Grade','Arts Category','Title of Work'];
const summary=[['','Primary','Intermediate','Total','Award of excellence','Award of merit','Honorable mention'],['','', '',3,2,0,0],[],['Category','Primary','Intermediate','Award'],['Visual Arts','Ada Example (TK)','Bo Example (Grade 4) & Cy Example (Grade 5)','Award of Excellence']];
test('maps split awards, flags duplicates and grade mismatch, preserves source grade',()=>{
 const raw=[rawHeaders,['Ada','Example','PK','Visual Arts - Artes Visuales','First'],['Ada','Example','PK','Visual Arts - Artes Visuales','Second'],['Bo','Example',4,'Visual Arts','Work'],['Cy','Example',5,'Visual Arts','Work'],['Dee','Example',3,'Photography','Photo']];
 const result=prepareCertificateData(raw,summary,'Example School');
 assert.equal(result.winners.length,3);assert.equal(result.participants.length,1);
 assert.equal(result.winners[0][1],'PK');assert.equal(result.winners[0][6],'2, 3');
 assert.ok(result.issues.some(i=>i[0]==='Grade differs'));
 assert.ok(result.issues.some(i=>i[0]==='Repeated entry'));
 assert.ok(result.issues.some(i=>i[0]==='Roster total differs'));
 assert.ok(result.issues.some(i=>i[0]==='Award total differs'));
 assert.equal(result.participants[0][2],'');
});
test('does not guess when award name/category matches two grades',()=>{
 const result=prepareCertificateData([rawHeaders,['Ada','Example','PK','Visual Arts','A'],['Ada','Example','K','Visual Arts','B']],summary,'Example School');
 assert.equal(result.winners.length,0);
 assert.ok(result.issues.some(i=>i[0]==='Award match'&&i[4].startsWith('2 ')));
});
test('requires schema and school; normalizes grades without conflating PK and TK',()=>{
 assert.throws(()=>prepareCertificateData([['Name']],summary,'Example School'),/Missing required/);
 assert.throws(()=>prepareCertificateData([rawHeaders],summary,''),/school/);
 assert.equal(normalizeGrade('4.0'),'4');assert.equal(normalizeGrade('Grade 4'),'4');
 assert.equal(normalizeGrade('Kindergarten'),'K');assert.notEqual(normalizeGrade('PK'),normalizeGrade('TK'));
});
test('excludes hidden responses before grouping/matching and records every exclusion',()=>{
 const raw=[rawHeaders,['Ada','Example','PK','Visual Arts','First'],['Ada','Example','PK','Visual Arts','Second'],['Bo','Example',4,'Visual Arts','Work'],['Cy','Example',5,'Visual Arts','Work'],['Dee','Example',3,'Photography','Photo']];
 const result=prepareCertificateData(raw,summary,'Example School',{hiddenResponseRows:[3,6]});
 assert.deepEqual([result.counts.raw,result.counts.included,result.counts.hidden],[5,3,2]);
 assert.equal(result.winners.length,3);assert.equal(result.participants.length,0);
 assert.deepEqual(result.winners.map(row=>row[6]),['2','4','5']);
 assert.equal(result.issues.filter(i=>i[0]==='Hidden response excluded').length,2);
 assert.ok(!result.issues.some(i=>['Repeated entry','Roster total differs'].includes(i[0])));
});
test('does not assign awards from hidden named-award rows',()=>{
 const result=prepareCertificateData([rawHeaders,['Ada','Example','PK','Visual Arts','A']],summary,'Example School',{hiddenAwardRows:[5]});
 assert.equal(result.winners.length,0);assert.equal(result.participants.length,1);
 assert.ok(result.issues.some(i=>i[0]==='Hidden award row excluded'));
});
