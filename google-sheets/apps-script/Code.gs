/**
 * Daily Timesheet & Activity Tracker — Google Sheets Add-on Backend (Code.gs)
 *
 * Setup (2 minutes, zero Google Cloud / OAuth project needed):
 * 1. In your Google Sheet, click Extensions → Apps Script.
 * 2. Copy Code.gs into Code.gs, and add Bridge.html (or App.html for self-contained mode).
 * 3. Save and reload your Google Sheet — "⏱ Timesheet Tracker" appears in the top menu bar.
 */

// Live GitHub Pages UI URL (used automatically once /google-sheets/ is published on main).
var LIVE_APP_URL = 'https://jaikrishnan1997.github.io/activity-tracker-addin/google-sheets/index.html';

// Set to false once LIVE_APP_URL is published on GitHub Pages main branch if you want Bridge.html iframe auto-updates.
// When App.html is included in Apps Script, setting true (or automatic fallback) serves the UI directly with zero external fetch.
var PREFER_EMBEDDED_HTML = false;

var MONTHS_SHORT_ = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
var MONTH_MAP_ = {
  jan: 1, january: 1, feb: 2, february: 2, mar: 3, march: 3, apr: 4, april: 4, may: 5,
  jun: 6, june: 6, jul: 7, july: 7, aug: 8, augest: 8, august: 8,
  sep: 9, sept: 9, september: 9, oct: 10, october: 10, nov: 11, november: 11, dec: 12, december: 12
};

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('⏱ Timesheet Tracker')
    .addItem('Open Full-Screen Tracker', 'openFullScreenTracker')
    .addItem('Open Compact Sidebar', 'openSidebarTracker')
    .addSeparator()
    .addItem('Create Current Month Tab (if missing)', 'ensureCurrentMonthMenu')
    .addToUi();
}

function doGet() {
  return buildUiHtml_('webapp')
    .setTitle('Daily Timesheet Tracker')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function openFullScreenTracker() {
  var html = buildUiHtml_('modal').setWidth(1280).setHeight(840);
  SpreadsheetApp.getUi().showModalDialog(html, 'Daily Timesheet & Effort Tracker');
}

function openSidebarTracker() {
  var html = buildUiHtml_('sidebar').setTitle('Timesheet Tracker');
  SpreadsheetApp.getUi().showSidebar(html);
}

function buildUiHtml_(surface) {
  if (!PREFER_EMBEDDED_HTML) {
    try {
      var tpl = HtmlService.createTemplateFromFile('Bridge');
      tpl.liveUrl = LIVE_APP_URL;
      tpl.surface = surface || 'modal';
      tpl.hasEmbeddedFallback = hasHtmlFile_('App');
      return tpl.evaluate();
    } catch (e) { /* fall through to App.html */ }
  }
  return HtmlService.createHtmlOutputFromFile('App');
}

function hasHtmlFile_(name) {
  try { HtmlService.createHtmlOutputFromFile(name); return true; }
  catch (e) { return false; }
}

function ensureCurrentMonthMenu() {
  var now = new Date();
  var ym = Utilities.formatDate(now, SpreadsheetApp.getActive().getSpreadsheetTimeZone() || 'Asia/Calcutta', 'yyyy-MM');
  var res = gsheetsApi({ op: 'ensureMonthTab', payload: { month: ym } });
  SpreadsheetApp.getUi().alert(res.ok ? ('Ready: ' + res.data.sheet_name) : ('Error: ' + res.error));
}

/**
 * Unified RPC endpoint called by Bridge.html or App.html via google.script.run.gsheetsApi({ op, payload })
 */
function gsheetsApi(request) {
  try {
    var op = request && request.op ? String(request.op) : 'read';
    var payload = (request && request.payload) || {};
    if (op === 'read') return { ok: true, data: readWorkbook_() };
    if (op === 'openExpanded') { openFullScreenTracker(); return { ok: true, data: { opened: true } }; }
    if (op === 'loadEmbeddedApp') {
      return { ok: true, data: HtmlService.createHtmlOutputFromFile('App').getContent() };
    }

    var lock = LockService.getDocumentLock();
    lock.waitLock(20000);
    try {
      var out;
      if (op === 'saveEntry') out = saveEntry_(payload);
      else if (op === 'saveBatch') out = saveBatch_(payload);
      else if (op === 'deleteEntry') out = deleteEntry_(payload);
      else if (op === 'ensureMonthTab') out = ensureMonthTabOp_(payload);
      else throw new Error('Unsupported operation: ' + op);
      SpreadsheetApp.flush();
      return { ok: true, data: out };
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return { ok: false, error: String(err && err.message ? err.message : err) };
  }
}

function readWorkbook_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheets = ss.getSheets();
  var out = [];
  for (var i = 0; i < sheets.length; i++) {
    var sh = sheets[i];
    var lastRow = sh.getLastRow(), lastCol = Math.min(14, Math.max(9, sh.getLastColumn()));
    if (lastRow < 1) {
      out.push({ sheetId: sh.getSheetId(), title: sh.getName(), displayValues: [], rawValues: [] });
      continue;
    }
    var range = sh.getRange(1, 1, lastRow, lastCol);
    // Display values avoid Apps Script 1899-12-30 LMT time offsets; raw numbers give exact Effort Hours.
    var disp = range.getDisplayValues();
    var raw = range.getValues();
    var cleanRaw = [];
    for (var r = 0; r < raw.length; r++) {
      var row = [];
      for (var c = 0; c < raw[r].length; c++) {
        var v = raw[r][c];
        row.push(typeof v === 'number' ? v : disp[r][c]);
      }
      cleanRaw.push(row);
    }
    out.push({
      sheetId: sh.getSheetId(),
      title: sh.getName(),
      displayValues: disp,
      rawValues: cleanRaw
    });
  }
  var email = '';
  try { email = Session.getActiveUser().getEmail() || ''; } catch (e) {}
  return {
    spreadsheetTitle: ss.getName(),
    userEmail: email,
    sheets: out
  };
}

function norm_(v) { return String(v == null ? '' : v).trim().toLowerCase(); }
function trim_(v) { return String(v == null ? '' : v).trim(); }
function sig8_(cells) { return JSON.stringify(cells.map(function(c) { return trim_(c); })); }

function detectSheetLayout_(sh) {
  var maxR = Math.min(10, Math.max(5, sh.getLastRow()));
  var maxC = Math.min(12, Math.max(9, sh.getLastColumn()));
  if (maxR < 1 || maxC < 6) return null;
  var disp = sh.getRange(1, 1, maxR, maxC).getDisplayValues();
  for (var r = 0; r < disp.length; r++) {
    for (var c = 0; c <= Math.min(4, disp[r].length - 6); c++) {
      if (norm_(disp[r][c]) === 'date' && norm_(disp[r][c + 1]) === 'project' &&
          norm_(disp[r][c + 2]) === 'description' && norm_(disp[r][c + 3]).indexOf('start') === 0 &&
          norm_(disp[r][c + 4]).indexOf('end') === 0 && norm_(disp[r][c + 5]).indexOf('effort') >= 0) {
        return { headerRow1: r + 1, colStart1: c + 1 };
      }
    }
  }
  return null;
}

function parseTitleMonth_(title) {
  var m = norm_(title).match(/\b(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|jul(?:y)?|aug(?:est|ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)\b[\s\-_.,']*(\d{4}|\d{2})\b/i);
  if (!m) return '';
  var mo = MONTH_MAP_[m[1].toLowerCase()];
  var yr = m[2].length === 2 ? 2000 + Number(m[2]) : Number(m[2]);
  return mo ? (yr + '-' + (mo < 10 ? '0' + mo : mo)) : '';
}

function findOrCreateMonthSheet_(ss, ym) {
  var sheets = ss.getSheets();
  var lastTimesheet = null;
  for (var i = 0; i < sheets.length; i++) {
    var sh = sheets[i];
    var lay = detectSheetLayout_(sh);
    if (!lay) continue;
    lastTimesheet = { sheet: sh, layout: lay };
    var tMonth = parseTitleMonth_(sh.getName());
    if (tMonth === ym) return { sheet: sh, layout: lay, created: false };
    // Check un-suffixed "Timesheet" tab if its rows belong to ym
    if (!tMonth && sh.getLastRow() > lay.headerRow1) {
      var sample = sh.getRange(lay.headerRow1 + 1, lay.colStart1, Math.min(8, sh.getLastRow() - lay.headerRow1), 1).getDisplayValues();
      for (var k = 0; k < sample.length; k++) {
        var s = trim_(sample[k][0]);
        if (s.indexOf(ym) === 0 || s.slice(-7).replace(/[.\-/]/g, '-') === ym.slice(5, 7) + '-' + ym.slice(0, 4)) {
          return { sheet: sh, layout: lay, created: false };
        }
      }
    }
  }
  // Create a new monthly tab cloned from the latest formatted timesheet tab (or build fresh header)
  var parts = ym.split('-');
  var title = 'Timesheet - ' + MONTHS_SHORT_[Number(parts[1]) - 1] + ' ' + parts[0];
  var existingByName = ss.getSheetByName(title);
  if (existingByName) {
    var exLay = detectSheetLayout_(existingByName) || { headerRow1: 5, colStart1: 2 };
    return { sheet: existingByName, layout: exLay, created: false };
  }
  if (lastTimesheet) {
    var copy = lastTimesheet.sheet.copyTo(ss);
    copy.setName(title);
    ss.setActiveSheet(copy);
    ss.moveActiveSheet(sheets.length + 1);
    var lay2 = lastTimesheet.layout;
    var clearCount = Math.max(45, copy.getLastRow() - lay2.headerRow1);
    copy.getRange(lay2.headerRow1 + 1, lay2.colStart1, clearCount, 8).clearContent();
    if (lay2.headerRow1 === 5) {
      copy.getRange(3, lay2.colStart1 + 5).setFormula('=IFERROR(SUM(G6:G500), 0)');
    }
    return { sheet: copy, layout: lay2, created: true };
  }
  var fresh = ss.insertSheet(title);
  fresh.getRange(2, 2).setValue('Daily Timesheet Tracker').setFontWeight('bold').setFontSize(13);
  fresh.getRange(2, 7).setValue('Total Effort Hours').setFontWeight('bold');
  fresh.getRange(3, 7).setFormula('=IFERROR(SUM(G6:G500), 0)').setNumberFormat('0.00').setFontWeight('bold');
  var hdr = [['Date', 'Project', 'Description', 'Start Time', 'End Time', 'Effort Hours', 'Status', 'Remark']];
  fresh.getRange(5, 2, 1, 8).setValues(hdr).setBackground('#356854').setFontColor('#FFFFFF').setFontWeight('bold');
  return { sheet: fresh, layout: { headerRow1: 5, colStart1: 2 }, created: true };
}

function nextAppendRow_(sh, lay) {
  var last = sh.getLastRow();
  if (last <= lay.headerRow1) return lay.headerRow1 + 1;
  var block = sh.getRange(lay.headerRow1 + 1, lay.colStart1, last - lay.headerRow1, 8).getDisplayValues();
  for (var i = block.length - 1; i >= 0; i--) {
    var hasAny = false;
    for (var c = 0; c < 8; c++) { if (trim_(block[i][c]) !== '') { hasAny = true; break; } }
    if (hasAny) return lay.headerRow1 + 2 + i;
  }
  return lay.headerRow1 + 1;
}

function ensureSumRange_(sh, lay, writtenRow1) {
  if (lay.headerRow1 !== 5 || lay.colStart1 !== 2 || writtenRow1 < 48) return;
  var f = sh.getRange(3, 7).getFormula();
  var m = f && f.match(/SUM\(G6:G(\d+)\)/i);
  if (m && Number(m[1]) < writtenRow1 + 50) {
    sh.getRange(3, 7).setFormula('=IFERROR(SUM(G6:G' + Math.max(500, writtenRow1 + 200) + '), 0)');
  }
}

function writeRowCells_(sh, lay, row1, cells8) {
  var r = sh.getRange(row1, lay.colStart1, 1, 8);
  r.setValues([cells8]);
  sh.getRange(row1, lay.colStart1 + 5).setNumberFormat('0.00');
  ensureSumRange_(sh, lay, row1);
}

function verifyRow_(sh, lay, row1, expectedSig) {
  if (!expectedSig) return;
  var live = sh.getRange(row1, lay.colStart1, 1, 8).getDisplayValues()[0];
  if (sig8_(live) !== expectedSig) {
    throw new Error('Row ' + row1 + ' on "' + sh.getName() + '" was modified in Google Sheets. Click Refresh and retry.');
  }
}

function ensureMonthTabOp_(payload) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var res = findOrCreateMonthSheet_(ss, String(payload.month || ''));
  return { sheet_name: res.sheet.getName(), created: res.created, workbook: readWorkbook_() };
}

function saveEntry_(payload) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var cells = payload.cells;
  var month = String(payload.month || '');
  if (!Array.isArray(cells) || cells.length !== 8 || !/^\d{4}-\d{2}$/.test(month)) {
    throw new Error('Invalid timesheet entry payload.');
  }

  // Edit existing row
  if (payload.mode === 'edit' && payload.sheet_name && payload.sheet_row) {
    var srcSheet = ss.getSheetByName(payload.sheet_name);
    if (!srcSheet) throw new Error('Worksheet "' + payload.sheet_name + '" not found.');
    var srcLay = detectSheetLayout_(srcSheet);
    if (!srcLay) throw new Error('Worksheet "' + payload.sheet_name + '" is not a timesheet tab.');
    var row1 = Number(payload.sheet_row);
    verifyRow_(srcSheet, srcLay, row1, payload.signature);

    // Move across monthly tabs only if user explicitly changed month AND requested/confirmed tab move
    var srcMonth = parseTitleMonth_(srcSheet.getName());
    if (payload.move_month !== false && srcMonth && srcMonth !== month) {
      var dst = findOrCreateMonthSheet_(ss, month);
      if (dst.sheet.getName() !== srcSheet.getName()) {
        var dstRow = nextAppendRow_(dst.sheet, dst.layout);
        writeRowCells_(dst.sheet, dst.layout, dstRow, cells);
        removeOrClearRow_(srcSheet, srcLay, row1);
        return { saved_sheet: dst.sheet.getName(), saved_row: dstRow, moved: true, workbook: readWorkbook_() };
      }
    }
    writeRowCells_(srcSheet, srcLay, row1, cells);
    return { saved_sheet: srcSheet.getName(), saved_row: row1, moved: false, workbook: readWorkbook_() };
  }

  // Add new row to matching monthly tab
  var target = payload.target_sheet ? { sheet: ss.getSheetByName(payload.target_sheet) } : null;
  var resolved = (target && target.sheet && detectSheetLayout_(target.sheet))
    ? { sheet: target.sheet, layout: detectSheetLayout_(target.sheet) }
    : findOrCreateMonthSheet_(ss, month);
  var newRow = nextAppendRow_(resolved.sheet, resolved.layout);
  writeRowCells_(resolved.sheet, resolved.layout, newRow, cells);
  return { saved_sheet: resolved.sheet.getName(), saved_row: newRow, workbook: readWorkbook_() };
}

function removeOrClearRow_(sh, lay, row1) {
  // Keep minimum 30 formatted table rows intact so banded table & SUM(G6:G50) never collapse to #REF!
  var dataRows = Math.max(0, sh.getLastRow() - lay.headerRow1);
  if (dataRows > 30) {
    sh.deleteRow(row1);
  } else {
    sh.getRange(row1, lay.colStart1, 1, 8).clearContent();
    // Compact remaining rows upward inside the table block so no blank gap sits in the middle
    var span = Math.max(1, sh.getLastRow() - lay.headerRow1);
    var vals = sh.getRange(lay.headerRow1 + 1, lay.colStart1, span, 8).getValues();
    var nonEmpty = vals.filter(function(r) {
      for (var c = 0; c < 8; c++) { if (trim_(r[c]) !== '') return true; }
      return false;
    });
    while (nonEmpty.length < span) nonEmpty.push(['', '', '', '', '', '', '', '']);
    sh.getRange(lay.headerRow1 + 1, lay.colStart1, span, 8).setValues(nonEmpty);
  }
}

function deleteEntry_(payload) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(String(payload.sheet_name || ''));
  if (!sh) throw new Error('Worksheet not found.');
  var lay = detectSheetLayout_(sh);
  if (!lay) throw new Error('Not a timesheet worksheet.');
  var row1 = Number(payload.sheet_row);
  verifyRow_(sh, lay, row1, payload.signature);
  removeOrClearRow_(sh, lay, row1);
  return { deleted_sheet: sh.getName(), deleted_row: row1, workbook: readWorkbook_() };
}

function saveBatch_(payload) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var edits = Array.isArray(payload.edits) ? payload.edits : [];
  if (!edits.length || edits.length > 200) throw new Error('Batch size must be 1 to 200 rows.');

  // First pass: verify ALL existing row signatures before mutating anything (all-or-nothing check)
  var verified = [];
  for (var i = 0; i < edits.length; i++) {
    var item = edits[i];
    if (item.mode === 'edit') {
      var sh = ss.getSheetByName(item.sheet_name);
      if (!sh) throw new Error('Sheet "' + item.sheet_name + '" not found.');
      var lay = detectSheetLayout_(sh);
      if (!lay) throw new Error('Sheet "' + item.sheet_name + '" is not a timesheet tab.');
      verifyRow_(sh, lay, Number(item.sheet_row), item.signature);
      verified.push({ item: item, sh: sh, lay: lay });
    } else {
      verified.push({ item: item, sh: null, lay: null });
    }
  }

  var saved = 0;
  for (var j = 0; j < verified.length; j++) {
    var v = verified[j], it = v.item;
    if (it.mode === 'edit') {
      writeRowCells_(v.sh, v.lay, Number(it.sheet_row), it.cells);
      saved++;
    } else {
      var dst = findOrCreateMonthSheet_(ss, String(it.month));
      var r1 = nextAppendRow_(dst.sheet, dst.layout);
      writeRowCells_(dst.sheet, dst.layout, r1, it.cells);
      saved++;
    }
  }
  return { saved_count: saved, workbook: readWorkbook_() };
}
