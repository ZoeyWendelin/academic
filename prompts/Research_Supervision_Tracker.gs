/** @OnlyCurrentDoc */
// ZIWEN_ChatGPT
// Research Supervision Tracker | Google Sheets bound Apps Script
// Open a new blank spreadsheet, choose Extensions > Apps Script,
// paste this entire file into Code.gs, save and run setupResearchTracker.
// Return to Sheets to choose your team labels. Reopen it to see the menu.
// No Gmail, Drive, Calendar, external network, or installable triggers.
const RST = {
  log: 'Research Log',
  time: 'Research Timeline',
  logRow: 7,
  timeRow: 9,
  logCols: 16,
  timelineRows: 500,
  periods: 26,
  people: [
    { name: 'Supervisor A', light: '#E9D9FA', dark: '#7745A5' },
    { name: 'Supervisor B', light: '#D8EAFB', dark: '#2866A4' },
    { name: 'Supervisor C', light: '#FFE5CC', dark: '#B86B24' },
    { name: 'Researcher', light: '#D7EEE2', dark: '#277B56' },
  ],
  sources: ['Email', 'Supervision Meeting', 'Seminar', 'Conference', 'Independent Research', 'Other'],
  types: [
    'Unavailable',
    'Supervision Meeting',
    'Seminar',
    'Conference',
    'Research Task',
    'Reading',
    'Milestone',
    'Other',
  ],
  states: ['Planned', 'In progress', 'Done', 'Tentative', 'Cancelled'],
  ink: '#29263D',
  navy: '#40375E',
  pale: '#F2EFF8',
  line: '#E3E1E9',
};

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Research tracker')
    .addItem('New log entry at top', 'newLogEntry')
    .addItem('Sort log: newest first', 'sortResearchLog')
    .addItem('Fit log row heights', 'fitLogRows')
    .addSeparator()
    .addItem('Create personal filter views (optional)', 'createResearchFilterViews')
    .addItem('Set up blank tracker', 'setupResearchTracker')
    .addToUi();
}

// The timeline legend stores the four labels in this spreadsheet only.
// Blank slots keep the standard role. Team members may use initials or aliases.
function parseTeam_(input) {
  const defaults = ['Supervisor A', 'Supervisor B', 'Supervisor C', 'Researcher'];
  const slots = input.trim() ? input.split(/[,，]/) : defaults;
  if (slots.length !== 4) return null;
  const labels = slots.map((s, i) => s.trim().replace(/\s+/g, ' ') || defaults[i]);
  if (new Set(labels.map((s) => s.toLowerCase())).size !== 4) return null;
  if (
    labels.some(
      (s) => s.length > 40 || /^all$/i.test(s) || /^[=+\-@'<>]/.test(s) || /["*?~\x00-\x1F]/.test(s)
    )
  )
    return null;
  return labels;
}

function setTeam_(labels) {
  RST.people.forEach((p, i) => {
    p.name = labels[i];
  });
}

function readTeam_(ss) {
  const sheet = ss.getSheetByName(RST.time);
  if (!sheet) throw new Error('Missing Research Timeline. Check the sheet name.');
  const stored = sheet.getRange('H2:K2').getDisplayValues()[0];
  const labels = parseTeam_(stored.join(','));
  if (!labels || labels.some((item, i) => item !== stored[i])) {
    throw new Error('Check the four original labels in Research Timeline H2:K2.');
  }
  setTeam_(labels);
}

function blankTrackerFile_(ss) {
  const sheets = ss.getSheets();
  return (
    sheets.length === 1 &&
    sheets[0].getLastRow() === 0 &&
    sheets[0].getLastColumn() === 0 &&
    !ss.getSheetByName(RST.log) &&
    !ss.getSheetByName(RST.time)
  );
}

function setupResearchTracker() {
  const ss = SpreadsheetApp.getActiveSpreadsheet(),
    ui = SpreadsheetApp.getUi();
  const warning = 'Use a new spreadsheet with one blank tab. Nothing was changed.';
  if (!blankTrackerFile_(ss)) {
    ui.alert(warning);
    return;
  }
  const answer = ui.prompt(
    'Research tracker',
    'Optional team labels, in order: Supervisor A, Supervisor B, Supervisor C, Researcher.\n' +
      'Separate the four labels with commas. Leave any slot blank to keep its role.\n' +
      'Leave the entire box blank and click OK for all defaults. Cancel makes no changes.\n' +
      'Labels are visible to anyone with access to this spreadsheet.',
    ui.ButtonSet.OK_CANCEL
  );
  if (answer.getSelectedButton() !== ui.Button.OK) return;
  const labels = parseTeam_(answer.getResponseText());
  if (!labels) {
    ui.alert(
      'Use four different short labels separated by commas. Avoid special characters and the reserved word All. Nothing was changed.'
    );
    return;
  }
  // Dialogs suspend Apps Script. Acquire the document lock afterwards and recheck.
  const lock = LockService.getDocumentLock();
  lock.waitLock(10000);
  try {
    if (!blankTrackerFile_(ss)) {
      ss.toast(warning, 'Research tracker', 7);
      return;
    }
    setTeam_(labels);
    const log = ss.getSheets()[0];
    log.setName(RST.log);
    const time = ss.insertSheet(RST.time);
    buildLog_(log);
    buildTimeline_(time);
    ss.setActiveSheet(log);
    log.setActiveRange(log.getRange('A7'));
    SpreadsheetApp.flush();
    onOpen();
    ss.toast('Two sheets created. No email connection.', 'Research tracker', 7);
  } finally {
    lock.releaseLock();
  }
}

function ensureGrid_(s, rows, cols) {
  if (s.getMaxRows() < rows) s.insertRowsAfter(s.getMaxRows(), rows - s.getMaxRows());
  if (s.getMaxColumns() < cols) s.insertColumnsAfter(s.getMaxColumns(), cols - s.getMaxColumns());
}
function block_(s, a1, value, bg, fg, size) {
  return s
    .getRange(a1)
    .merge()
    .setValue(value)
    .setBackground(bg)
    .setFontColor(fg)
    .setFontSize(size || 11)
    .setFontWeight('bold')
    .setVerticalAlignment('middle')
    .setWrap(true);
}
function listRule_(items, strict = true) {
  return SpreadsheetApp.newDataValidation().requireValueInList(items, true).setAllowInvalid(!strict).build();
}
function dateRule_() {
  return SpreadsheetApp.newDataValidation().requireDate().setAllowInvalid(false).build();
}
function header_(r) {
  r.setBackground(RST.navy)
    .setFontColor('#FFFFFF')
    .setFontWeight('bold')
    .setVerticalAlignment('middle')
    .setWrap(true);
}
function colLetter_(n) {
  let x = '';
  while (n) {
    n--;
    x = String.fromCharCode(65 + (n % 26)) + x;
    n = Math.floor(n / 26);
  }
  return x;
}
function styleBase_(s, rows, cols) {
  s.setHiddenGridlines(true);
  s.getRange(1, 1, rows, cols)
    .setFontFamily('Arial')
    .setFontSize(10)
    .setFontColor(RST.ink)
    .setVerticalAlignment('top');
}
function names_() {
  return RST.people.map((p) => p.name);
}
function today_() {
  const tz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
  return Utilities.parseDate(Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd'), tz, 'yyyy-MM-dd');
}

function buildLog_(s) {
  ensureGrid_(s, 1000, RST.logCols);
  const rows = s.getMaxRows(),
    n = rows - RST.logRow + 1;
  styleBase_(s, rows, RST.logCols);
  s.setTabColor('#7745A5');
  s.setFrozenRows(6);
  s.setFrozenColumns(4);
  [108, 108, 155, 205, 102, 102, 102, 355, 320, 300, 340, 350, 245, 140, 95, 200].forEach((w, i) =>
    s.setColumnWidth(i + 1, w)
  );
  block_(s, 'A1:D1', 'RESEARCH & SUPERVISION LOG', RST.navy, '#FFFFFF', 15);
  block_(
    s,
    'E1:P1',
    'Shared reference • maintained by ' + RST.people[3].name + ' • review is optional',
    RST.navy,
    '#FFFFFF',
    13
  );
  block_(s, 'A2:D2', 'Supervisor key  |  enter 0 / 1 / 9 / 5', RST.pale, RST.ink, 11);
  RST.people.slice(0, 3).forEach((p, i) =>
    s
      .getRange(2, 5 + i)
      .setValue(p.name)
      .setBackground(p.light)
      .setFontColor(p.dark)
      .setFontWeight('bold')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle')
      .setWrap(true)
  );
  block_(
    s,
    'H2:P2',
    '0 = not involved (blank)   •   1 = participated (light)   •   9 = review requested (dark)   •   5 = reviewed (light + ✓)',
    RST.pale,
    RST.ink,
    11
  );
  block_(s, 'A3:D3', 'RECENT HIGHLIGHT  |  latest marked entry', '#EAE5F5', RST.navy, 11);
  block_(s, 'E3:P3', '', '#F9F7FC', RST.ink, 11);
  s.getRange('E3').setFormula(
    '=IFERROR(LET(x,SORT(FILTER({A:A,D:D,H:H,K:K},O:O="Yes",ISNUMBER(A:A)),1,FALSE),TEXT(INDEX(x,1,1),"dd mmm yyyy")&" | "&INDEX(x,1,2)&" — "&LEFT(INDEX(x,1,3)&" / "&INDEX(x,1,4),240)),"No highlights marked yet")'
  );
  block_(s, 'A4:D4', 'One row = one meeting, email or related email thread.', '#FFFFFF', RST.ink, 10);
  block_(
    s,
    'E4:P4',
    'Use Research tracker → New log entry / Sort log. Use filter views for individual browsing. Multiple links and paragraphs are welcome.',
    '#FFFFFF',
    RST.ink,
    10
  );
  [
    ['A5:D5', 'CONTEXT'],
    ['E5:G5', 'SUPERVISORS'],
    ['H5:K5', 'RESEARCH NOTES'],
    ['L5:M5', 'REFERENCES'],
    ['N5:P5', 'FOLLOW-UP'],
  ].forEach((x) => block_(s, x[0], x[1], '#DCD4ED', RST.navy, 10));
  const headers = [
    'Date',
    'Meeting / Ref.',
    'Source type',
    'Topic',
    ...names_().slice(0, 3),
    'Main points / feedback',
    'My learning / reflections',
    'Questions for discussion',
    'Decisions / next steps',
    'Resources / links',
    'Original reference',
    'Action owner',
    'Highlight?',
    'Participants (optional)',
  ];
  s.getRange(6, 1, 1, headers.length).setValues([headers]);
  header_(s.getRange(6, 1, 1, headers.length));
  RST.people.slice(0, 3).forEach((p, i) =>
    s
      .getRange(6, 5 + i)
      .setBackground(p.dark)
      .setHorizontalAlignment('center')
  );
  [35, 39, 42, 32, 24, 42].forEach((h, i) => s.setRowHeight(i + 1, h));
  formatLogBody_(s, RST.logRow, n);
  s.setRowHeights(RST.logRow, n, 48);
  s.autoResizeRows(2, 1);
  s.autoResizeRows(6, 1);
  const rules = [];
  RST.people.slice(0, 3).forEach((p, i) => {
    const c = colLetter_(5 + i),
      range = s.getRange(c + ':' + c);
    [1, 5, 9].forEach((code) =>
      rules.push(
        SpreadsheetApp.newConditionalFormatRule()
          .whenFormulaSatisfied('=AND(ROW()>=7,ISNUMBER(' + c + '1),' + c + '1=' + code + ')')
          .setBackground(code === 9 ? p.dark : p.light)
          .setFontColor(code === 9 ? '#FFFFFF' : p.dark)
          .setBold(true)
          .setRanges([range])
          .build()
      )
    );
  });
  rules.push(
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=AND(ROW()>=7,$O1="Yes")')
      .setBackground('#FFF0C9')
      .setFontColor('#75551B')
      .setRanges([s.getRange('O:O')])
      .build()
  );
  s.setConditionalFormatRules(rules);
  s.getRange('A6').setNote(
    'Use the most recent date for a grouped email thread; note any earlier dates in its text. Dates are the only log values automatically shown on the timeline.'
  );
  s.getRange('B6').setNote('Enter a stable reference, e.g. M-001, E-001 or a thread label.');
  s.getRange('E6:G6').setNote(
    'Type 0, 1, 9 or 5. 0 = blank, 1 = participated, 9 = review requested, 5 = reviewed. Changing a code replaces its previous meaning; use Participants if you want a permanent attendance note.'
  );
  s.getRange('L6').setNote(
    'Enter titles and URLs on separate lines, or use Insert → Link for selected text. No extraction from email.'
  );
  s.getRange('N6').setNote(
    'Choose one name, All, or type multiple names separated by commas. This is separate from a review request.'
  );
  s.getRange('O6').setNote('Mark Yes to include the latest important entry in the summary above.');
}

function formatLogBody_(s, start, n) {
  s.getRange(start, 1, n, RST.logCols)
    .setWrap(true)
    .setVerticalAlignment('top')
    .setFontFamily('Arial')
    .setFontSize(10)
    .setFontColor(RST.ink);
  s.getRange(start, 1, n, 1).setNumberFormat('yyyy-mm-dd').setDataValidation(dateRule_());
  s.getRange(start, 3, n, 1).setDataValidation(listRule_(RST.sources));
  s.getRange(start, 5, n, 3)
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setFontSize(14)
    .setNumberFormat('[=5]"✓";[=0]"";""');
  for (let k = 5; k <= 7; k++) {
    const ref = colLetter_(k) + start;
    const formula =
      '=OR(' +
      ref +
      '="",AND(ISNUMBER(' +
      ref +
      '),OR(' +
      ref +
      '=0,' +
      ref +
      '=1,' +
      ref +
      '=9,' +
      ref +
      '=5)))';
    s.getRange(start, k, n, 1).setDataValidation(
      SpreadsheetApp.newDataValidation()
        .requireFormulaSatisfied(formula)
        .setAllowInvalid(false)
        .setHelpText('Type 0, 1, 9 or 5.')
        .build()
    );
  }
  s.getRange(start, 14, n, 1).setDataValidation(listRule_(names_().concat(['All']), false));
  s.getRange(start, 15, n, 1).setDataValidation(listRule_(['Yes']));
}

function getLog_() {
  const s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(RST.log);
  if (!s) throw new Error('Run setupResearchTracker first.');
  return s;
}
function newLogEntry() {
  const ss = SpreadsheetApp.getActiveSpreadsheet(),
    s = getLog_(),
    r = RST.logRow;
  readTeam_(ss);
  const lock = LockService.getDocumentLock();
  lock.waitLock(10000);
  try {
    if (
      s
        .getRange(r, 1, 1, RST.logCols)
        .getValues()[0]
        .some((v) => v !== '')
    )
      s.insertRowsBefore(r, 1);
    formatLogBody_(s, r, 1);
    s.setRowHeight(r, 58);
    s.getRange(r, 1).setValue(today_()).setNumberFormat('yyyy-mm-dd');
    s.getRange(r, 5, 1, 3).setValues([[0, 0, 0]]);
    ss.setActiveSheet(s);
    s.setActiveRange(s.getRange(r, 3));
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
}
function sortResearchLog() {
  const s = getLog_(),
    r = RST.logRow,
    last = s.getLastRow();
  if (last < r) return;
  const lock = LockService.getDocumentLock();
  lock.waitLock(10000);
  try {
    const rows = s.getRange(r, 1, last - r + 1, RST.logCols).getValues();
    const undated = rows.filter((x) => x.some((v) => v !== '') && !(x[0] instanceof Date));
    if (undated.length) {
      SpreadsheetApp.getUi().alert(
        'Please give every non-empty log entry a valid date before sorting. No rows were moved.'
      );
      return;
    }
    s.getRange(r, 1, last - r + 1, RST.logCols).sort({ column: 1, ascending: false });
    s.autoResizeRows(r, last - r + 1);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
}
function fitLogRows() {
  const s = getLog_(),
    n = s.getLastRow() - RST.logRow + 1;
  if (n > 0) s.autoResizeRows(RST.logRow, n);
}
function onEdit(e) {
  if (!e || !e.range) return;
  const s = e.range.getSheet();
  if (
    s.getName() === RST.log &&
    e.range.getLastRow() >= RST.logRow &&
    e.range.getLastColumn() >= 4 &&
    e.range.getColumn() <= 13
  ) {
    const first = Math.max(RST.logRow, e.range.getRow());
    const n = e.range.getLastRow() - first + 1;
    // Large pastes can be fitted explicitly from the menu; do not stall shared editing.
    if (n <= 50) s.autoResizeRows(first, n);
  }
}

function buildTimeline_(s) {
  const first = RST.timeRow,
    n = RST.timelineRows,
    last = first + n - 1,
    firstPeriod = 8,
    cols = firstPeriod + RST.periods - 1;
  ensureGrid_(s, last, cols);
  styleBase_(s, last, cols);
  s.setTabColor('#2866A4');
  s.setFrozenRows(8);
  s.setFrozenColumns(3);
  [155, 155, 265, 110, 110, 110, 195].forEach((w, i) => s.setColumnWidth(i + 1, w));
  s.setColumnWidths(firstPeriod, RST.periods, 104);
  block_(s, 'A1:C1', 'RESEARCH TIMELINE & AVAILABILITY', RST.navy, '#FFFFFF', 14);
  block_(s, 'D1:G1', 'Manual plans + automatic log dates', RST.navy, '#FFFFFF', 12);
  block_(s, 'H1:AG1', 'TEAM COORDINATION  |  no mandatory updates for supervisors', RST.navy, '#FFFFFF', 12);
  block_(s, 'A2:C2', 'Unavailable: one row per person per date range.', RST.pale, RST.ink, 10);
  block_(s, 'D2:G2', 'Blank end = one day. End dates are inclusive.', RST.pale, RST.ink, 10);
  RST.people.forEach((p, i) =>
    s
      .getRange(2, 8 + i)
      .setValue(p.name)
      .setBackground(p.light)
      .setFontColor(p.dark)
      .setWrap(true)
      .setVerticalAlignment('middle')
      .setHorizontalAlignment('center')
  );
  block_(
    s,
    'L2:AG2',
    'Blue: academic events   •   Green: research tasks   •   Gold: reading / milestones   •   Gold header: today',
    RST.pale,
    RST.ink,
    10
  );
  s.getRange('A3').setValue('Window start').setFontWeight('bold').setVerticalAlignment('middle');
  const start = today_();
  start.setDate(start.getDate() - 28);
  s.getRange('B3')
    .setValue(start)
    .setNumberFormat('yyyy-mm-dd')
    .setDataValidation(dateRule_())
    .setBackground('#FFF0C9');
  s.getRange('C3').setValue('Scale →').setFontWeight('bold').setHorizontalAlignment('right');
  s.getRange('D3')
    .setValue('Week')
    .setDataValidation(listRule_(['Week', 'Month']))
    .setBackground('#FFF0C9');
  block_(s, 'E3:G3', '26 periods • edit start / scale to navigate', RST.pale, RST.ink, 10);
  block_(
    s,
    'H3:AG3',
    'Logged dates update automatically. Add your own tasks, events and availability below; do not type in the chart cells.',
    '#FFFFFF',
    RST.ink,
    10
  );
  block_(s, 'A4:C4', 'Meeting participants: names or All.', '#FFFFFF', RST.ink, 10);
  block_(s, 'D4:G4', 'Meeting overlap checks only stated participants.', '#FFFFFF', RST.ink, 10);
  block_(
    s,
    'H4:AG4',
    'Separate meeting participants with commas. For unavailable rows, select one person only.',
    '#FFFFFF',
    RST.ink,
    10
  );
  block_(s, 'A5:C5', '01  |  AVAILABILITY / EVENTS / PLAN', '#DCD4ED', RST.navy, 10);
  block_(s, 'D5:G5', '02  |  SCHEDULE & STATUS', '#DCD4ED', RST.navy, 10);
  block_(s, 'H5:AG5', '03  |  AUTOMATIC GANTT VIEW', '#DCD4ED', RST.navy, 10);
  block_(s, 'A6:C6', 'First four rows are optional availability starters.', '#FFFFFF', RST.ink, 10);
  block_(s, 'D6:G6', 'Up to 500 manual schedule rows in V1.', '#FFFFFF', RST.ink, 10);
  block_(
    s,
    'H6:AG6',
    'Change the window to see older or future dates. Add a separate row for each interval.',
    '#FFFFFF',
    RST.ink,
    10
  );
  s.getRange(7, 1, 1, 7).setValues([
    ['Type', 'Person(s)', 'Activity / task', 'Start', 'End', 'Status', 'Check (auto)'],
  ]);
  header_(s.getRange(7, 1, 1, cols));
  s.getRange(7, firstPeriod).setFormula(
    '=IF(ISNUMBER($B$3),IF($D$3="Month",EOMONTH($B$3,-1)+1,$B$3-WEEKDAY($B$3,2)+1),"")'
  );
  const headings = [];
  for (let i = 1; i < RST.periods; i++) {
    const prev = colLetter_(firstPeriod + i - 1);
    headings.push('=IF(ISNUMBER(' + prev + '7),IF($D$3="Month",EDATE(' + prev + '7,1),' + prev + '7+7),"")');
  }
  s.getRange(7, firstPeriod + 1, 1, headings.length).setFormulas([headings]);
  s.getRange(7, firstPeriod, 1, RST.periods).setNumberFormat('dd mmm yy').setHorizontalAlignment('center');
  block_(s, 'A8:C8', 'AUTO  |  Dates recorded in Research Log', '#E9E1F6', RST.navy, 10);
  block_(s, 'D8:G8', 'Distinct dates only • no content copied', '#E9E1F6', RST.navy, 10);
  const dates = "'" + RST.log + "'!A:A",
    dateFormulas = [];
  for (let i = 0; i < RST.periods; i++) {
    const c = colLetter_(firstPeriod + i),
      p = c + '$7',
      end = 'IF($D$3="Month",EDATE(' + p + ',1),' + p + '+7)';
    dateFormulas.push(
      '=IF(NOT(ISNUMBER(' +
        p +
        ')), "",IFERROR(TEXTJOIN(CHAR(10),TRUE,ARRAYFORMULA(TEXT(SORT(UNIQUE(ARRAYFORMULA(INT(FILTER(' +
        dates +
        ',ISNUMBER(' +
        dates +
        '),' +
        dates +
        '>=' +
        p +
        ',' +
        dates +
        '<' +
        end +
        ')))),1,TRUE),"dd mmm"))),""))'
    );
  }
  s.getRange(8, firstPeriod, 1, RST.periods)
    .setFormulas([dateFormulas])
    .setWrap(true)
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setBackground('#F7F2FC')
    .setFontColor('#603F87');
  [36, 42, 32, 31, 25, 31, 42, 96].forEach((h, i) => s.setRowHeight(i + 1, h));
  s.autoResizeRows(2, 1);
  s.getRange(first, 1, n, 7).setWrap(true).setVerticalAlignment('middle');
  s.setRowHeights(first, n, 37);
  s.getRange(first, 1, n, 1).setDataValidation(listRule_(RST.types));
  s.getRange(first, 2, n, 1).setDataValidation(listRule_(names_().concat(['All']), false));
  s.getRange(first, 4, n, 2).setDataValidation(dateRule_()).setNumberFormat('yyyy-mm-dd');
  s.getRange(first, 6, n, 1).setDataValidation(listRule_(RST.states));
  s.getRange(first, 1, 4, 3).setValues(RST.people.map((p) => ['Unavailable', p.name, '']));
  s.getRange('H2:K2').setNote('These four labels are used for lookups. Keep them in their original order.');
  const check = [];
  for (let r = first; r <= last; r++) check.push([checkFormula_(r, first, last)]);
  s.getRange(first, 7, n, 1).setFormulas(check).setBackground('#F5F3F8');
  const bars = s.getRange(first, firstPeriod, n, RST.periods),
    rules = [];
  const period = 'H$7',
    endPeriod = 'IF($D$3="Month",EDATE(' + period + ',1),' + period + '+7)';
  const overlaps =
    'ISNUMBER(' +
    period +
    '),ISNUMBER($D9),$D9<' +
    endPeriod +
    ',IF(ISNUMBER($E9),$E9,$D9)>=' +
    period +
    ',IF(ISNUMBER($E9),$E9,$D9)>=$D9,$F9<>"Cancelled"';
  const rule = (condition, color) =>
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=AND(' + overlaps + ',' + condition + ')')
      .setBackground(color)
      .setRanges([bars])
      .build();
  RST.people.forEach((p, i) =>
    rules.push(rule('$A9="Unavailable",$B9=$' + colLetter_(8 + i) + '$2', p.light))
  );
  rules.push(rule('$A9="Unavailable"', '#DFDAE8'));
  rules.push(rule('$F9="Done",$A9<>"Unavailable"', '#9DCEB4'));
  rules.push(rule('OR($A9="Supervision Meeting",$A9="Seminar",$A9="Conference")', '#B7D8F1'));
  rules.push(rule('$A9="Research Task"', '#C7E6D4'));
  rules.push(rule('OR($A9="Reading",$A9="Milestone")', '#F6DFA6'));
  rules.push(rule('$A9="Other"', '#DED5ED'));
  rules.push(
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=AND(ISNUMBER(H7),TODAY()>=H7,TODAY()<IF($D$3="Month",EDATE(H7,1),H7+7))')
      .setBackground('#C49738')
      .setFontColor('#FFFFFF')
      .setBold(true)
      .setRanges([s.getRange(7, firstPeriod, 1, RST.periods)])
      .build()
  );
  rules.push(
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=LEN(H8)>0')
      .setBackground('#E8D7FA')
      .setRanges([s.getRange(8, firstPeriod, 1, RST.periods)])
      .build()
  );
  rules.push(
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=LEN($G9)>0')
      .setBackground('#FCE1DE')
      .setFontColor('#9B302F')
      .setRanges([s.getRange(first, 7, n, 1)])
      .build()
  );
  s.setConditionalFormatRules(rules);
  s.getRange('B7').setNote(
    'For Unavailable: select one person. For a meeting: select one, All, or type a comma-separated list with these exact names.'
  );
  s.getRange('G7').setNote(
    'Automatic: warns of invalid date order, missing meeting participants, or a meeting overlapping a listed participant’s unavailable interval. It does not send reminders.'
  );
  s.getRange('H8').setNote(
    'Dates are synced from Research Log without copying content. In dense months, expand row 8 to see every date.'
  );
}

// Match complete comma-separated labels. Refer to H2:K2, keeping names out of formulas.
function checkFormula_(r, first, last) {
  const range = (col) => '$' + col + '$' + first + ':$' + col + '$' + last;
  const a = range('A'),
    b = range('B'),
    d = range('D'),
    e = range('E'),
    f = range('F');
  const start = '$D' + r,
    person = '$B' + r;
  const end = `IF(ISNUMBER($E${r}),$E${r},${start})`;
  const refs = RST.people.map((_, i) => '$' + colLetter_(8 + i) + '$2');
  const list = `SUBSTITUTE(SUBSTITUTE(TRIM(${person}),"，",","),", ",",")`;
  const match = (ref) => `OR(${person}="All",ISNUMBER(SEARCH(","&${ref}&",",","&${list}&",")))`;
  const counts = refs.map((ref) => {
    const base = `${a},"Unavailable",${b},${ref},${f},"<>Cancelled",${d},">0",${d},"<="&${end}`;
    const interval = `COUNTIFS(${base},${e},">="&${start})`;
    const singleDay = `COUNTIFS(${base},${d},">="&${start},${e},"")`;
    return `IF(${match(ref)},${interval}+${singleDay},0)`;
  });
  const known = refs.map((ref) => person + '=' + ref).join(',');
  const overlap = `IF(SUM(${counts.join(',')})>0,"Availability overlap","")`;
  const meeting = `IF(${person}="","Add participants",IF(OR(${refs.map(match).join(',')}),${overlap},"Check participant names"))`;
  const check = `IF($A${r}="Unavailable",IF(OR(${known}),"","Select one person"),IF($A${r}="Supervision Meeting",${meeting},""))`;
  return `=IF(OR($A${r}="",NOT(ISNUMBER(${start})),$F${r}="Cancelled"),"",IF(${end}<${start},"End before start",${check}))`;
}

// Optional: enables independent saved filter views, not a shared global filter.
// In Apps Script > Services (+), add Google Sheets API (identifier: Sheets).
function createResearchFilterViews() {
  const ui = SpreadsheetApp.getUi(),
    ss = SpreadsheetApp.getActiveSpreadsheet(),
    s = getLog_();
  if (typeof Sheets === 'undefined') {
    ui.alert(
      'Optional: in Apps Script, Services (+) → Google Sheets API → Add. Then run createResearchFilterViews again. Alternatively use Data → Create filter view in Sheets.'
    );
    return;
  }
  readTeam_(ss);
  const current = Sheets.Spreadsheets.get(ss.getId(), {
    fields: 'sheets(properties(sheetId),filterViews(filterViewId,title))',
  });
  const existing = new Set(
    ((current.sheets || []).find((x) => x.properties.sheetId === s.getSheetId())?.filterViews || []).map(
      (x) => x.title
    )
  );
  const requests = [];
  function add(title, index, formula) {
    if (existing.has(title)) return;
    const dateSpec = {
      columnIndex: 0,
      filterCriteria: {
        condition: { type: 'CUSTOM_FORMULA', values: [{ userEnteredValue: '=ISNUMBER($A7)' }] },
      },
    };
    const specs = [dateSpec];
    if (index !== null)
      specs.push({
        columnIndex: index,
        filterCriteria: { condition: { type: 'CUSTOM_FORMULA', values: [{ userEnteredValue: formula }] } },
      });
    requests.push({
      addFilterView: {
        filter: {
          title,
          range: {
            sheetId: s.getSheetId(),
            startRowIndex: 5,
            startColumnIndex: 0,
            endColumnIndex: RST.logCols,
          },
          sortSpecs: [{ dimensionIndex: 0, sortOrder: 'DESCENDING' }],
          filterSpecs: specs,
        },
      },
    });
  }
  add('All records – newest first', null, null);
  RST.sources.forEach((t) => add(t, 2, '=$C7="' + t + '"'));
  [
    ['Resources / reading', 11, '$L7'],
    ['Questions', 9, '$J7'],
    ['Next steps', 10, '$K7'],
    ['My learning / reflections', 8, '$I7'],
  ].forEach((x) => add(x[0], x[1], '=LEN(' + x[2] + ')>0'));
  add('Highlights', 14, '=$O7="Yes"');
  RST.people.slice(0, 3).forEach((p, i) => {
    const c = '$' + colLetter_(i + 5) + '7';
    add(p.name + ' – Review requested', i + 4, '=' + c + '=9');
    add(p.name + ' – Participated (current code)', i + 4, '=' + c + '=1');
    add(p.name + ' – Not involved (current code)', i + 4, '=OR(' + c + '=0,' + c + '="")');
    add(p.name + ' – Reviewed', i + 4, '=' + c + '=5');
    add(
      p.name + ' – Action items',
      13,
      '=AND(LEN($K7)>0,OR($N7="All",ISNUMBER(SEARCH(",' + p.name + ',",","&SUBSTITUTE($N7,", ",",")&","))))'
    );
  });
  if (requests.length) Sheets.Spreadsheets.batchUpdate({ requests }, ss.getId());
  ui.alert(
    requests.length +
      ' new filter views created. Use Data → Change view / Filter views. Existing views were left unchanged.'
  );
}
