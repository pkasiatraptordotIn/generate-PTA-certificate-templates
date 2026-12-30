const text = value => String(value ?? '').replace(/\s+/g, ' ').trim();
const key = value => text(value).toLocaleLowerCase('en-US');
export function normalizeGrade(value) {
  const valueText = text(value).replace(/^grade\s+/i, '');
  const aliases = { kindergarten: 'K', 'transitional kindergarten': 'TK', 'pre-kindergarten': 'PK' };
  if (aliases[key(valueText)]) return aliases[key(valueText)];
  if (/^\d+(?:\.0+)?$/.test(valueText)) return String(Number(valueText));
  return valueText.toUpperCase();
}
const categoryText = value => text(value).split(/\s+-\s+/)[0];
const categories = ['Dance Choreography', 'Film Production', 'Literature', 'Music Composition', 'Photography', 'Visual Arts'];
const categoryMap = new Map(categories.map(c => [key(c), c]));
const category = value => categoryMap.get(key(categoryText(value))) ?? categoryText(value);
const awardMap = new Map(['Award of Excellence', 'Award of Merit', 'Honorable Mention'].map(a => [key(a), a]));
function requiredColumn(headers, predicate, label) {
  const index = headers.findIndex(h => predicate(text(h)));
  if (index < 0) throw new Error(`Missing required source column: ${label}`);
  return index;
}
const cell = (column, row) => { let c = column + 1, label = ''; while (c) { label = String.fromCharCode(65 + (c - 1) % 26) + label; c = Math.floor((c - 1) / 26); } return label + row; };
export function prepareCertificateData(rawGrid, awardGrid, school, {hiddenResponseRows = [], hiddenAwardRows = []} = {}) {
  const hiddenResponses = new Set(hiddenResponseRows);
  const hiddenAwards = new Set(hiddenAwardRows);
  if (!text(school)) throw new Error('A confirmed --school value is required.');
  const headers = rawGrid[0] ?? [];
  const cols = {
    first: requiredColumn(headers, h => /^Student First Name\b/i.test(h), 'Student First Name'),
    last: requiredColumn(headers, h => /^Student Last Name\b/i.test(h), 'Student Last Name'),
    grade: requiredColumn(headers, h => /^Grade\s*-/i.test(h) || h === 'Grade', 'Grade'),
    category: requiredColumn(headers, h => /^Arts Category\b/i.test(h), 'Arts Category'),
    title: headers.findIndex(h => /^Title of Work\b/i.test(text(h)))
  };
  const issues = [];
  const addIssue = (type, name, cat, source, observed, action) => issues.push([type, name, cat, source, observed, action]);
  const groups = new Map();
  let rawCount = 0;
  let hiddenCount = 0;
  for (let i = 1; i < rawGrid.length; i++) {
    const row = rawGrid[i] ?? [];
    if (!row.some(v => text(v))) continue;
    rawCount++;
    const name = text(`${text(row[cols.first])} ${text(row[cols.last])}`);
    const grade = normalizeGrade(row[cols.grade]);
    const cat = category(row[cols.category]);
    if (hiddenResponses.has(i + 1)) {
      hiddenCount++;
      addIssue('Hidden response excluded', name, cat, `Form Responses 1!${i + 1}:${i + 1}`, `Hidden source row; grade ${grade}. Not included in Winners or Participants.`, 'Recorded exclusion based on source visibility. Unhide the row in the source and rerun only if it should be included.');
      continue;
    }
    const identity = [key(name), grade, key(cat)].join('\u001f');
    if (!groups.has(identity)) groups.set(identity, {name, grade, category: cat, rows: [], titles: [], flags: new Set(), awards: []});
    const group = groups.get(identity);
    group.rows.push(i + 1);
    group.titles.push(cols.title < 0 ? '' : text(row[cols.title]));
    if (!text(row[cols.first]) || !text(row[cols.last]) || !grade || !cat) {
      group.flags.add('Missing required data');
      addIssue('Missing required data', name, cat, `Form Responses 1!${i + 1}:${i + 1}`, 'Name, grade, or category missing', 'Complete source data before use.');
    }
    if (!/^(?:\d+|K|PK|TK)$/.test(grade) || !categoryMap.has(key(cat))) {
      group.flags.add('Unsupported grade/category');
      addIssue('Unsupported grade/category', name, cat, `Response row ${i + 1}`, `Grade: ${grade}; category: ${cat}`, 'Confirm the intended certificate values.');
    }
  }
  for (const g of groups.values()) if (g.rows.length > 1) {
    g.flags.add('Repeated entry');
    const sameTitle = new Set(g.titles.map(key)).size === 1;
    addIssue('Repeated entry', g.name, g.category, `Response rows ${g.rows.join(', ')}`, `${g.rows.length} submissions; ${sameTitle ? 'same title' : 'different titles'}. One draft certificate row groups these submissions.`, 'Confirm replacement vs distinct artworks and intended certificates. Source rows are preserved; none are deleted.');
  }
  const awardHeaderRow = awardGrid.findIndex(r => key(r[0]) === 'category' && r.some(v => key(v) === 'award'));
  if (awardHeaderRow < 0) throw new Error('Could not find the Category / Primary / Intermediate / Award table.');
  const awardHeaders = awardGrid[awardHeaderRow];
  const awardColumn = requiredColumn(awardHeaders, h => key(h) === 'award', 'Award');
  const recipientColumns = ['primary', 'intermediate'].map(label => requiredColumn(awardHeaders, h => key(h) === label, label));
  let currentCategory = '';
  const assignments = [];
  for (let i = awardHeaderRow + 1; i < awardGrid.length; i++) {
    const row = awardGrid[i] ?? [];
    if (text(row[0])) currentCategory = category(row[0]);
    if (hiddenAwards.has(i + 1)) {
      addIssue('Hidden award row excluded', '', currentCategory, `Sheet1!${i + 1}:${i + 1}`, 'Hidden named-award row omitted.', 'Confirm source visibility reflects the intended final award roster.');
      continue;
    }
    const award = awardMap.get(key(row[awardColumn]));
    for (const column of recipientColumns) {
      const recipients = text(row[column]);
      if (!recipients || /^[-–—]+$/.test(recipients)) continue;
      if (!award || !categoryMap.has(key(currentCategory))) throw new Error(`Unrecognized award/category at Sheet1!${cell(column, i + 1)}`);
      for (const recipient of recipients.split(/\s+&\s+/)) {
        const match = recipient.match(/^(.+?)\s*\(([^()]+)\)\s*$/);
        if (!match) throw new Error(`Unrecognized recipient format at Sheet1!${cell(column, i + 1)}`);
        const assignment = {name: text(match[1]), grade: normalizeGrade(match[2]), category: currentCategory, award, source: `Sheet1!${cell(column, i + 1)}`};
        assignments.push(assignment);
        const candidates = [...groups.values()].filter(g => key(g.name) === key(assignment.name) && key(g.category) === key(assignment.category));
        if (candidates.length !== 1) {
          for (const g of candidates) g.flags.add('Ambiguous award match');
          addIssue('Award match', assignment.name, assignment.category, assignment.source, `${candidates.length} matching student/grade/category groups`, 'Resolve the match; this award has not been assigned to a draft certificate.');
          continue;
        }
        const g = candidates[0];
        g.awards.push(assignment);
        if (g.grade !== assignment.grade) {
          g.flags.add('Grade differs');
          addIssue('Grade differs', g.name, g.category, `${assignment.source}; response rows ${g.rows.join(', ')}`, `Responses: ${g.grade}; award table: ${assignment.grade}. Draft retains response grade.`, 'Confirm the grade to print; no automatic PK/TK conversion.');
        }
      }
    }
  }
  const result = {winners: [], participants: [], issues, counts: {raw: rawCount, included: rawCount - hiddenCount, hidden: hiddenCount, groups: groups.size, namedAwards: assignments.length}, awards: assignments};
  for (const g of groups.values()) {
    const awardLabels = [...new Set(g.awards.map(a => a.award))];
    if (g.awards.length > 1) {
      g.flags.add('Multiple award listings');
      addIssue('Multiple award listings', g.name, g.category, g.awards.map(a => a.source).join('; '), awardLabels.join('; '), 'Resolve duplicate or competing awards; draft emits each listing for review.');
    }
    const status = g.flags.size ? [...g.flags].join('; ') : 'Pending roster approval';
    const gradeValue = /^\d+$/.test(g.grade) ? Number(g.grade) : g.grade;
    const makeRow = award => [g.name, gradeValue, award, g.category, text(school), status, g.rows.join(', '), g.awards.map(a => a.source).join('; ')];
    if (g.awards.length) for (const a of g.awards) result.winners.push(makeRow(a.award));
    else result.participants.push(makeRow(''));
  }
  const topHeaders = awardGrid[0] ?? [];
  const totalCol = topHeaders.findIndex(v => key(v) === 'total');
  const summaryTotals = [];
  if (totalCol >= 0) {
    for (let i = 1; i < awardHeaderRow; i++) {
      const row = awardGrid[i] ?? [];
      if (!text(row[0]) && text(row[totalCol]) && Number.isFinite(Number(row[totalCol]))) summaryTotals.push({row: i + 1, value: Number(row[totalCol])});
    }
  }
  if (summaryTotals.length !== 1) {
    addIssue('Summary total', '', '', 'Sheet1', 'No unique summary total found', 'Confirm included roster and summary before use.');
  } else {
    result.counts.summary = summaryTotals[0].value;
    const summaryRef = `Sheet1!${cell(totalCol, summaryTotals[0].row)}`;
    if (result.winners.length + result.participants.length !== summaryTotals[0].value) addIssue('Roster total differs', '', '', summaryRef, `${rawCount} submissions (${hiddenCount} hidden excluded); ${groups.size} student/grade/category groups; ${result.winners.length + result.participants.length} draft certificate rows; summary ${summaryTotals[0].value}`, 'Identify excluded or added entries; do not remove a student solely to force totals to match.');
    for (const [header, label] of [['award of excellence', 'Award of Excellence'], ['award of merit', 'Award of Merit'], ['honorable mention', 'Honorable Mention']]) {
      const col = topHeaders.findIndex(v => key(v) === header);
      const expected = col < 0 ? NaN : Number(awardGrid[summaryTotals[0].row - 1][col]);
      const actual = assignments.filter(a => a.award === label).length;
      if (!Number.isFinite(expected) || actual !== expected) addIssue('Award total differs', '', '', 'Sheet1', `${label}: named ${actual}; summary ${Number.isFinite(expected) ? expected : 'missing'}`, 'Confirm the approved named award roster.');
    }
  }
  addIssue('Roster approval', '', '', 'Sheet1 named awards and Form Responses 1', 'Draft uses visible source rows and the named award table; unawarded groups become draft participants.', 'Confirm the award table is final, resolve listed exceptions, and approve the included roster before publishing.');
  return result;
}
