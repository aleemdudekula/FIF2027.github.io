/**
 * FIF 2027 – Department Voting
 * RGM International School, Nandyal
 *
 * Google Apps Script backend. Every vote is written as a new row in the
 * "Votes" sheet. The "Results" sheet counts the votes live and shows a chart.
 * Download as Excel: File > Download > Microsoft Excel (.xlsx)
 *
 * Setup: paste this file into Extensions > Apps Script, run setup() once,
 * then Deploy > New deployment > Web app (Execute as: Me, Access: Anyone).
 */

// ---------------- CONFIGURATION ----------------
const CONFIG = {
  EVENT_NAME: 'FIF 2027',
  DEPARTMENTS: [
    'English Department',
    'Telugu Department',
    'Hindi Department',
    'Mathematics Department',
    'Science Department',
    'Social Science Department'
  ],
  CATEGORIES: ['Parent', 'Student', 'Visitor / Guest', 'Staff'],

  // Set to true before the event so votes are only accepted 6–8 Jan 2027 (IST).
  ENFORCE_VOTING_WINDOW: false,
  VOTING_OPENS:  '2027-01-06T08:00:00+05:30',
  VOTING_CLOSES: '2027-01-08T20:00:00+05:30'
};

const VOTES_SHEET = 'Votes';
const RESULTS_SHEET = 'Results';
const HEADERS = ['Reference ID', 'Date & Time (IST)', 'Category', 'Department Voted', 'Device'];

// ---------------- ONE-TIME SETUP ----------------
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.setSpreadsheetTimeZone('Asia/Kolkata');

  // Votes sheet
  let votes = ss.getSheetByName(VOTES_SHEET) || ss.insertSheet(VOTES_SHEET);
  votes.clear();                                         // fresh start: removes old/test rows
  votes.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS])
       .setFontWeight('bold').setFontColor('#ffffff').setBackground('#17386f');
  votes.setFrozenRows(1);
  votes.getRange('B:B').setNumberFormat('dd-mmm-yyyy hh:mm:ss');
  votes.setColumnWidths(1, HEADERS.length, 170);
  votes.setColumnWidth(4, 220);
  votes.setColumnWidth(5, 300);

  // Results sheet
  let res = ss.getSheetByName(RESULTS_SHEET) || ss.insertSheet(RESULTS_SHEET, 0);
  res.clear();
  res.getCharts().forEach(c => res.removeChart(c));
  res.getRange('A1').setValue(CONFIG.EVENT_NAME + ' – Department Voting Results')
     .setFontSize(14).setFontWeight('bold').setFontColor('#17386f');
  res.getRange('A3:D3').setValues([['Rank', 'Department', 'Votes', 'Share']])
     .setFontWeight('bold').setFontColor('#ffffff').setBackground('#17386f');

  const n = CONFIG.DEPARTMENTS.length;
  const first = 4, last = first + n - 1;
  const rows = CONFIG.DEPARTMENTS.map((d, i) => {
    const r = first + i;
    return [
      `=RANK(C${r},$C$${first}:$C$${last})`,
      d,
      `=COUNTIF(${VOTES_SHEET}!D:D,B${r})`,
      `=IF(SUM($C$${first}:$C$${last})=0,0,C${r}/SUM($C$${first}:$C$${last}))`
    ];
  });
  res.getRange(first, 1, n, 4).setValues(rows);
  res.getRange(first, 4, n, 1).setNumberFormat('0.0%');
  res.getRange(last + 1, 2, 1, 3).setValues([['Total votes', `=SUM(C${first}:C${last})`, '']])
     .setFontWeight('bold');
  res.setColumnWidth(1, 60);
  res.setColumnWidth(2, 240);
  res.setColumnWidths(3, 2, 90);

  const chart = res.newChart()
    .setChartType(Charts.ChartType.BAR)
    .addRange(res.getRange(first, 2, n, 2))
    .setPosition(3, 6, 0, 0)
    .setOption('title', 'Votes by Department')
    .setOption('legend', { position: 'none' })
    .setOption('colors', ['#17386f'])
    .setOption('width', 560).setOption('height', 320)
    .build();
  res.insertChart(chart);

  // Remove the default empty sheet if present
  const def = ss.getSheetByName('Sheet1');
  if (def && ss.getSheets().length > 2) ss.deleteSheet(def);
}

// ---------------- WEB APP ----------------
function doGet() {
  return json({ ok: true, service: CONFIG.EVENT_NAME + ' voting', status: 'running' });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
  } catch (err) {
    return json({ ok: false, code: 'BUSY', message: 'Server is busy. Please try again.' });
  }

  try {
    const data = JSON.parse((e && e.postData && e.postData.contents) || '{}');

    // Voting window
    if (CONFIG.ENFORCE_VOTING_WINDOW) {
      const now = new Date();
      if (now < new Date(CONFIG.VOTING_OPENS))
        return json({ ok: false, code: 'NOT_OPEN', message: 'Voting has not opened yet.' });
      if (now > new Date(CONFIG.VOTING_CLOSES))
        return json({ ok: false, code: 'CLOSED', message: 'Voting has closed. Thank you!' });
    }

    // Validation
    const category = String(data.category || '').trim();
    const department = String(data.department || '').trim();
    const device = String(data.device || '').slice(0, 200);

    if (CONFIG.CATEGORIES.indexOf(category) === -1)
      return json({ ok: false, code: 'INVALID', message: 'Please select a category.' });
    if (CONFIG.DEPARTMENTS.indexOf(department) === -1)
      return json({ ok: false, code: 'INVALID', message: 'Please select a department.' });

    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(VOTES_SHEET);
    if (!sheet)
      return json({ ok: false, code: 'SETUP', message: 'Voting sheet not set up. Run setup() first.' });

    const lastRow = sheet.getLastRow();
    const refId = 'FIF27-' + String(lastRow).padStart(4, '0');
    sheet.appendRow([refId, new Date(), category, department, device]);
    SpreadsheetApp.flush();

    return json({ ok: true, id: refId, department: department });
  } catch (err) {
    return json({ ok: false, code: 'ERROR', message: 'Something went wrong. Please try again.' });
  } finally {
    lock.releaseLock();
  }
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
