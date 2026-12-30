/**
 * Bound Google Apps Script: Extensions > Apps Script, paste this file, save,
 * then run refreshPtaCertificateSheets once. See README for optional triggers.
 * Derived outputs own A:E only; source rosters are never modified.
 * @OnlyCurrentDoc
 */
const PTA_FORMAT_CONFIG = Object.freeze({
  spreadsheetId: '13sAk95eO2rEZQWgt-qCq9_LgJRV04Am-ArPlYxbA7XA',
  schoolName: 'Garden Gate Elementary School, Cupertino',
  sources: [
    {name: 'Winners', output: 'Formatted Winners', winner: true},
    {name: 'Participants', output: 'Formatted Participants', winner: false}
  ]
});

function onOpen() {
  SpreadsheetApp.getUi().createMenu('PTA Certificates')
    .addItem('Refresh formatted tabs', 'refreshPtaCertificateSheets')
    .addSeparator()
    .addItem('Enable automatic refresh', 'enablePtaCertificateAutoRefresh')
    .addItem('Disable automatic refresh', 'disablePtaCertificateAutoRefresh')
    .addToUi();
}

function ptaText_(value) {
  return String(value == null ? '' : value).replace(/\s+/g, ' ').trim();
}

/** Pure transformation; tested independently without Google credentials. */
function buildPtaCertificateRows_(records, winner, defaultSchool, label) {
  const allowedCategories = ['Dance Choreography', 'Film Production', 'Literature', 'Music Composition', 'Photography', 'Visual Arts'];
  const allowedAwards = ['Award of Excellence', 'Award of Merit', 'Honorable Mention'];
  const result = [];
  const seen = new Set();
  records.forEach(function(record) {
    const name = ptaText_(record.name);
    const category = ptaText_(ptaText_(record.category).split(' - ')[0]);
    const rawGrade = ptaText_(record.grade);
    const award = winner ? ptaText_(record.award) : '';
    const school = ptaText_(record.school || defaultSchool);
    if (!name && !category && !rawGrade && !ptaText_(record.award)) return;
    const location = label + ' row ' + record.sourceRow;
    if (!name || !rawGrade || !category || !school) throw new Error(location + ': missing name, grade, category, or school.');
    if (!/^(?:\d+(?:\.0+)?|K|Kindergarten|PK|TK)$/.test(rawGrade)) throw new Error(location + ': unsupported grade ' + rawGrade);
    if (allowedCategories.indexOf(category) < 0) throw new Error(location + ': unsupported category ' + category);
    if (winner && allowedAwards.indexOf(award) < 0) throw new Error(location + ': missing or unrecognized award.');
    const grade = /^\d+(?:\.0+)?$/.test(rawGrade) ? Number(rawGrade) : rawGrade;
    const identity = [name.toLowerCase(), grade, category].join('\u001f');
    if (seen.has(identity)) throw new Error(location + ': repeated student/grade/category. Resolve source roster first.');
    seen.add(identity);
    result.push([name, grade, award, category, school]);
  });
  return result;
}

/** Accepts the current headerless raw rosters or a headed five-column roster. */
function readPtaRoster_(sheet, winner) {
  const count = sheet.getLastRow();
  if (!count) throw new Error(sheet.getName() + ': source roster is empty; refusing to erase the output.');
  const first = sheet.getRange(1, 1, 1, 5).getValues()[0].map(ptaText_);
  const headers = ['Name', 'Grade', 'Award', 'Category', 'School'];
  const headed = headers.every(function(h, i) {return first[i].toLowerCase() === h.toLowerCase();});
  const records = [];
  if (headed) {
    if (count === 1) throw new Error(sheet.getName() + ': source has headers but no records.');
    sheet.getRange(2, 1, count - 1, 5).getValues().forEach(function(row, i) {
      if (sheet.isRowHiddenByUser(i + 2)) return;
      records.push({name: row[0], grade: row[1], award: row[2], category: row[3], school: row[4], sourceRow: i + 2});
    });
  } else {
    // Current downloaded source: A/B first/last name, C grade, S category, AT award.
    if (sheet.getMaxColumns() < (winner ? 46 : 19)) throw new Error(sheet.getName() + ': expected raw roster columns A:C, S' + (winner ? ', AT.' : '.'));
    const people = sheet.getRange(1, 1, count, 3).getValues();
    const categories = sheet.getRange(1, 19, count, 1).getValues();
    const awards = winner ? sheet.getRange(1, 46, count, 1).getValues() : null;
    people.forEach(function(row, i) {
      if (sheet.isRowHiddenByUser(i + 1)) return;
      const firstName = ptaText_(row[0]), lastName = ptaText_(row[1]);
      if ((firstName || lastName) && (!firstName || !lastName)) throw new Error(sheet.getName() + ' row ' + (i + 1) + ': missing first or last name.');
      records.push({name: firstName + ' ' + lastName, grade: row[2], category: categories[i][0], award: awards ? awards[i][0] : '', sourceRow: i + 1});
    });
  }
  return records;
}

function getPtaSpreadsheet_() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  if (!spreadsheet || spreadsheet.getId() !== PTA_FORMAT_CONFIG.spreadsheetId) {
    throw new Error('Bind this script to the intended spreadsheet, or deliberately update PTA_FORMAT_CONFIG.spreadsheetId for a new workbook.');
  }
  return spreadsheet;
}

function refreshPtaCertificateSheets() {
  const spreadsheet = getPtaSpreadsheet_();
  const result = refreshPtaCertificateSheets_(spreadsheet);
  spreadsheet.toast(result.map(function(r) {return r.output + ': ' + r.records;}).join('; '), 'PTA Certificates', 6);
  return result;
}

function refreshPtaCertificateSheets_(spreadsheet) {
  if (spreadsheet.getId() !== PTA_FORMAT_CONFIG.spreadsheetId) throw new Error('Unexpected spreadsheet.');
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(20000)) throw new Error('Another refresh is running. Try again after it finishes.');
  try {
    // Validate BOTH sources before creating/clearing any derived output.
    const plan = PTA_FORMAT_CONFIG.sources.map(function(config) {
      const source = spreadsheet.getSheetByName(config.name);
      if (!source) throw new Error('Missing source tab: ' + config.name);
      const rows = buildPtaCertificateRows_(readPtaRoster_(source, config.winner), config.winner, PTA_FORMAT_CONFIG.schoolName, config.name);
      if (!rows.length) throw new Error(config.name + ': no valid records; refusing to erase output.');
      return {config: config, rows: rows};
    });
    const awarded = new Set(plan[0].rows.map(function(r) {return [r[0].toLowerCase(), r[1], r[3]].join('\u001f');}));
    if (plan[1].rows.some(function(r) {return awarded.has([r[0].toLowerCase(), r[1], r[3]].join('\u001f'));})) {
      throw new Error('A student/grade/category appears in both rosters. Resolve before refreshing.');
    }
    const headers = ['Name', 'Grade', 'Award', 'Category', 'School'];
    const widths = [240, 80, 210, 220, 330];
    plan.forEach(function(item) {
      const config = item.config;
      const output = spreadsheet.getSheetByName(config.output) || spreadsheet.insertSheet(config.output);
      const values = [headers].concat(item.rows);
      if (output.getMaxRows() < values.length) output.insertRowsAfter(output.getMaxRows(), values.length - output.getMaxRows());
      if (output.getMaxColumns() < 5) output.insertColumnsAfter(output.getMaxColumns(), 5 - output.getMaxColumns());
      const previousRows = output.getLastRow();
      const filter = output.getFilter();
      if (filter) filter.remove();
      // Escape formula-like source text so certificate names remain literal text.
      const literal = values.map(function(row) {return row.map(function(v) {return typeof v === 'string' && v.charAt(0) === '=' ? "'" + v : v;});});
      const range = output.getRange(1, 1, values.length, 5);
      range.setValues(literal).setFontFamily('Arial').setFontSize(10).setFontColor('#000000')
        .setBackground('#ffffff').setVerticalAlignment('middle').setWrap(false).setFontWeight('normal');
      if (previousRows > values.length) output.getRange(values.length + 1, 1, previousRows - values.length, 5).clearContent();
      output.getRange(1, 1, 1, 5).setBackground('#ededed').setFontWeight('bold').setHorizontalAlignment('center');
      output.getRange(2, 2, item.rows.length, 1).setNumberFormat('0').setHorizontalAlignment('center');
      output.setFrozenRows(1);
      output.setRowHeights(1, values.length, 28);
      widths.forEach(function(width, i) {output.setColumnWidth(i + 1, width);});
      range.createFilter();
    });
    SpreadsheetApp.flush();
    plan.forEach(function(item) {
      const saved = spreadsheet.getSheetByName(item.config.output).getRange(2, 1, item.rows.length, 5).getValues();
      if (JSON.stringify(saved) !== JSON.stringify(item.rows)) throw new Error('Readback mismatch: ' + item.config.output + '. Check the output before using it.');
    });
    return plan.map(function(item) {return {output: item.config.output, records: item.rows.length};});
  } finally {
    lock.releaseLock();
  }
}

/** Install once via the menu; repeated calls do not duplicate these triggers. */
function enablePtaCertificateAutoRefresh() {
  const spreadsheet = getPtaSpreadsheet_();
  refreshPtaCertificateSheets_(spreadsheet);
  const triggers = ScriptApp.getProjectTriggers();
  [['handlePtaCertificateEdit', 'onEdit'], ['handlePtaCertificateStructureChange', 'onChange']].forEach(function(pair) {
    const exists = triggers.some(function(t) {return t.getHandlerFunction() === pair[0] && t.getTriggerSourceId() === spreadsheet.getId();});
    if (!exists) ScriptApp.newTrigger(pair[0]).forSpreadsheet(spreadsheet)[pair[1]]().create();
  });
  spreadsheet.toast('Automatic refresh enabled for roster edits and structural changes.', 'PTA Certificates', 6);
}

function disablePtaCertificateAutoRefresh() {
  const spreadsheet = getPtaSpreadsheet_();
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (['handlePtaCertificateEdit', 'handlePtaCertificateStructureChange'].indexOf(t.getHandlerFunction()) >= 0 && t.getTriggerSourceId() === spreadsheet.getId()) ScriptApp.deleteTrigger(t);
  });
  spreadsheet.toast('Automatic refresh disabled. Manual refresh is still available.', 'PTA Certificates', 6);
}

function handlePtaCertificateEdit(event) {
  if (!event || !event.source || !event.range || event.source.getId() !== PTA_FORMAT_CONFIG.spreadsheetId) return;
  const name = event.range.getSheet().getName();
  if (PTA_FORMAT_CONFIG.sources.some(function(s) {return s.name === name;})) refreshPtaCertificateSheets_(event.source);
}

function handlePtaCertificateStructureChange(event) {
  if (!event || !event.source || event.source.getId() !== PTA_FORMAT_CONFIG.spreadsheetId) return;
  if (['INSERT_ROW', 'REMOVE_ROW', 'INSERT_COLUMN', 'REMOVE_COLUMN', 'INSERT_GRID', 'REMOVE_GRID', 'OTHER'].indexOf(event.changeType) >= 0) refreshPtaCertificateSheets_(event.source);
}
