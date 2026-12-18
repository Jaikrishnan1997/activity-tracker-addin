/**
 * @OnlyCurrentDoc
 * Client Ticket & Daily Activity Tracker (V2.0) — Google Sheets Add-on Backend (Code.gs)
 *
 * Architecture:
 *   1. "Daily Entries"   — Single master worksheet holding ALL daily work entries across all months.
 *   2. "Dropdown Values" — Client ticket number ranges (e.g. Ramachandran -> RTC001), Statuses, Modules, Time defaults.
 *
 * Setup (2 minutes, zero Google Cloud / OAuth project needed):
 *   1. In your Google Sheet, click Extensions → Apps Script.
 *   2. Paste this file into Code.gs.
 *   3. Click "+" → HTML → name it "App" (creates App.html) and paste apps-script/App.html.
 *      (Optional: add Bridge.html as "Bridge" if hosting live auto-updates from GitHub Pages.)
 *   4. Save (Ctrl+S) and refresh your Google Sheet — "⏱ Ticket & Activity Tracker" appears in the top menu bar.
 */

var LIVE_APP_URL = 'https://jaikrishnan1997.github.io/activity-tracker-addin/google-sheets/index.html';

// True = instant 0ms launch from embedded App.html inside Apps Script (recommended for UAT & self-contained sheets).
// Set to false after /google-sheets/ is merged to GitHub Pages main if you want live iframe auto-updates via Bridge.html.
var PREFER_EMBEDDED_HTML = true;

var MAIN_SHEET_ = 'Daily Entries';
var CONFIG_SHEET_ = 'Dropdown Values';

var MAIN_HEADERS_ = [
  'Entry ID', 'Date', 'Month', 'Client', 'Ticket Number', 'Ticket Title', 'Module',
  'Work Description', 'From Time', 'To Time', 'Effort Hours', 'Status', 'Remark', 'Updated At'
];

var ROW_FORMATS_ = [['@', '@', '@', '@', '@', '@', '@', '@', '@', '@', '0.00', '@', '@', '@']];

var DEFAULT_CONFIG_ROWS_ = [
  ['Client Name', 'Number Range Start', 'Last Ticket Number', 'Default Client', '', 'Status', 'Module', '', 'Setting', 'Value'],
  ['Ramachandran', 'RTC001', '', 'Yes', '', 'In Progress', 'ABAP', '', 'Default Morning Start', '09:30'],
  ['', '', '', '', '', 'Completed', 'MM', '', 'Default Evening End', '18:00'],
  ['', '', '', '', '', 'UAT', 'SD', '', '', ''],
  ['', '', '', '', '', 'Testing', 'FICO', '', '', ''],
  ['', '', '', '', '', 'On Hold', 'PP', '', '', ''],
  ['', '', '', '', '', 'Pending Client', 'QM', '', '', ''],
  ['', '', '', '', '', 'Moved to PRD', 'UI5 / Fiori', '', '', ''],
  ['', '', '', '', '', 'Cancelled', 'API / OData', '', '', ''],
  ['', '', '', '', '', '', 'Smartform / Adobe', '', '', ''],
  ['', '', '', '', '', '', 'RAP / CDS', '', '', ''],
  ['', '', '', '', '', '', 'Workflow', '', '', '']
];

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('⏱ Ticket & Activity Tracker')
    .addItem('Open Full-Screen Tracker', 'openFullScreenTracker')
    .addItem('Open Compact Sidebar', 'openSidebarTracker')
    .addSeparator()
    .addItem('Initialize Required Sheets (if missing)', 'initSheetsMenu')
    .addToUi();
}

function doGet() {
  return buildUiHtml_('webapp')
    .setTitle('Client Ticket & Activity Tracker')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function openFullScreenTracker() {
  var html = buildUiHtml_('modal').setWidth(1280).setHeight(840);
  SpreadsheetApp.getUi().showModalDialog(html, 'Client Ticket & Daily Activity Tracker');
}

function openSidebarTracker() {
  var html = buildUiHtml_('sidebar').setTitle('Ticket & Activity Tracker');
  SpreadsheetApp.getUi().showSidebar(html);
}

function buildUiHtml_(surface) {
  if (!PREFER_EMBEDDED_HTML && hasHtmlFile_('Bridge')) {
    try {
      var tpl = HtmlService.createTemplateFromFile('Bridge');
      tpl.liveUrl = LIVE_APP_URL;
      tpl.surface = surface || 'modal';
      tpl.hasEmbeddedFallback = hasHtmlFile_('App');
      return tpl.evaluate();
    } catch (e) { /* fall through to App.html */ }
  }
  if (hasHtmlFile_('App')) {
    return HtmlService.createHtmlOutputFromFile('App');
  }
  if (hasHtmlFile_('Bridge')) {
    var fallbackTpl = HtmlService.createTemplateFromFile('Bridge');
    fallbackTpl.liveUrl = LIVE_APP_URL;
    fallbackTpl.surface = surface || 'modal';
    fallbackTpl.hasEmbeddedFallback = false;
    return fallbackTpl.evaluate();
  }
  throw new Error('Missing App.html in Apps Script project. Add App.html and save.');
}

function hasHtmlFile_(name) {
  try { HtmlService.createHtmlOutputFromFile(name); return true; }
  catch (e) { return false; }
}

function initSheetsMenu() {
  var res = gsheetsApi({ op: 'initSheets', payload: {} });
  SpreadsheetApp.getUi().alert(
    res.ok
      ? ('Ready! Sheets verified: "' + MAIN_SHEET_ + '" and "' + CONFIG_SHEET_ + '".')
      : ('Error: ' + res.error)
  );
}

/**
 * Unified RPC endpoint called by App.html or Bridge.html via google.script.run.gsheetsApi({ op, payload })
 */
function gsheetsApi(request) {
  try {
    var op = request && request.op ? String(request.op) : 'read';
    var payload = (request && request.payload) || {};
    if (op === 'openExpanded') { openFullScreenTracker(); return { ok: true, data: { opened: true } }; }
    if (op === 'loadEmbeddedApp') {
      return { ok: true, data: HtmlService.createHtmlOutputFromFile('App').getContent() };
    }
    if (op === 'downloadNotify') {
      SpreadsheetApp.getActiveSpreadsheet().toast('Downloaded ' + (payload.filename || 'report.xlsx'), 'Report Exported', 4);
      return { ok: true, data: { notified: true } };
    }

    var lock = LockService.getDocumentLock();
    lock.waitLock(25000);
    try {
      var ss = SpreadsheetApp.getActiveSpreadsheet();
      ensureSheets_(ss);
      if (op === 'read' || op === 'initSheets') {
        SpreadsheetApp.flush();
        return { ok: true, data: readWorkbook_(ss) };
      }
      var out;
      if (op === 'saveEntry') out = saveEntry_(ss, payload);
      else if (op === 'saveBatch') out = saveBatch_(ss, payload);
      else if (op === 'deleteEntry') out = deleteEntry_(ss, payload);
      else if (op === 'saveConfig') out = saveConfig_(ss, payload);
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

function ensureSheets_(ss) {
  var main = ss.getSheetByName(MAIN_SHEET_);
  var cfg = ss.getSheetByName(CONFIG_SHEET_);
  var created = false;

  if (!cfg) {
    cfg = ss.insertSheet(CONFIG_SHEET_);
    cfg.getRange(1, 1, DEFAULT_CONFIG_ROWS_.length, 10).setValues(DEFAULT_CONFIG_ROWS_);
    cfg.setFrozenRows(1);
    cfg.getRange(1, 1, 1, 10)
      .setBackground('#17365d')
      .setFontColor('#ffffff')
      .setFontWeight('bold');
    created = true;
  }

  if (!main) {
    main = ss.insertSheet(MAIN_SHEET_, 0);
    main.getRange(1, 1, 1, 14).setValues([MAIN_HEADERS_]);
    main.setFrozenRows(1);
    main.getRange(1, 1, 1, 14)
      .setBackground('#103128')
      .setFontColor('#ffffff')
      .setFontWeight('bold');
    var widths = [95, 105, 90, 130, 110, 230, 125, 340, 90, 90, 95, 120, 180, 155];
    for (var w = 0; w < widths.length; w++) main.setColumnWidth(w + 1, widths[w]);
    created = true;
  } else if (main.getLastRow() < 1) {
    main.getRange(1, 1, 1, 14).setValues([MAIN_HEADERS_]);
    main.setFrozenRows(1);
  }

  if (created) applyDropdownValidations_(main, cfg);
  return { main: main, cfg: cfg };
}

function applyDropdownValidations_(main, cfg) {
  try {
    var cfgRows = Math.max(2, cfg.getLastRow());
    var modRule = SpreadsheetApp.newDataValidation()
      .requireValueInRange(cfg.getRange(2, 7, cfgRows, 1), true)
      .setAllowInvalid(true)
      .build();
    var stRule = SpreadsheetApp.newDataValidation()
      .requireValueInRange(cfg.getRange(2, 6, cfgRows, 1), true)
      .setAllowInvalid(true)
      .build();
    var maxValRows = Math.max(1000, main.getMaxRows() - 1);
    main.getRange(2, 7, maxValRows, 1).setDataValidation(modRule);
    main.getRange(2, 12, maxValRows, 1).setDataValidation(stRule);
  } catch (e) { /* non-fatal if validation range is custom */ }
}

function readWorkbook_(ss) {
  var main = ss.getSheetByName(MAIN_SHEET_);
  var cfg = ss.getSheetByName(CONFIG_SHEET_);
  var mRows = main ? main.getLastRow() : 0;
  var dailyDisplay = [], dailyRaw = [];
  if (main && mRows >= 1) {
    var mRange = main.getRange(1, 1, mRows, 14);
    dailyDisplay = mRange.getDisplayValues();
    var rawVals = mRange.getValues();
    dailyRaw = new Array(rawVals.length);
    for (var r = 0; r < rawVals.length; r++) {
      var row = new Array(14);
      for (var c = 0; c < 14; c++) {
        var v = rawVals[r][c];
        row[c] = (typeof v === 'number' && isFinite(v)) ? v : null;
      }
      dailyRaw[r] = row;
    }
  }
  var cRows = cfg ? cfg.getLastRow() : 0;
  var dropdownDisplay = (cfg && cRows >= 1)
    ? cfg.getRange(1, 1, cRows, Math.max(10, Math.min(12, cfg.getLastColumn()))).getDisplayValues()
    : DEFAULT_CONFIG_ROWS_;

  var email = '';
  try { email = Session.getActiveUser().getEmail() || ''; } catch (e) {}

  return {
    spreadsheetTitle: ss.getName(),
    userEmail: email,
    dailyDisplay: dailyDisplay,
    dailyRaw: dailyRaw,
    dropdownDisplay: dropdownDisplay
  };
}

function trim_(v) { return v == null ? '' : String(v).replace(/^\s+|\s+$/g, ''); }
function norm_(v) { return trim_(v).toLowerCase(); }

function rowSignature_(cells) {
  var arr = [];
  for (var i = 0; i < 13; i++) arr.push(trim_(cells[i]));
  return JSON.stringify(arr);
}

function parseSeed_(seedStr) {
  var t = trim_(seedStr).toUpperCase() || 'RTC001';
  var m = t.match(/^([A-Z][A-Z0-9_-]*?)(\d+)$/);
  if (!m) {
    var p = t.replace(/[^A-Z0-9_-]/g, '') || 'TKT';
    return { prefix: p, pad: 3, start: 1, seed: p + '001' };
  }
  return { prefix: m[1], pad: m[2].length, start: Math.max(1, Number(m[2])), seed: t };
}

function formatTicketNo_(prefix, num, pad) {
  var s = String(num);
  while (s.length < pad) s = '0' + s;
  return prefix + s;
}

function pad4_(num) {
  var s = String(num);
  while (s.length < 4) s = '0' + s;
  return s;
}

/**
 * Reads current max Entry ID and Client Ticket numbers inside the document lock
 * so concurrent saves never allocate duplicate ENT-#### or RTC### numbers.
 */
function loadAllocator_(main, cfg) {
  var mRows = main.getLastRow();
  var disp = mRows >= 2 ? main.getRange(2, 1, mRows - 1, 5).getDisplayValues() : [];
  var maxEnt = 0;
  var existingTickets = [];
  for (var i = 0; i < disp.length; i++) {
    var eid = trim_(disp[i][0]);
    var em = eid.match(/^ENT-(\d+)$/i);
    if (em) maxEnt = Math.max(maxEnt, Number(em[1]));
    var tkt = trim_(disp[i][4]);
    if (tkt) existingTickets.push(tkt);
  }

  var cRows = Math.max(1, cfg.getLastRow());
  var cfgDisp = cRows >= 2 ? cfg.getRange(2, 1, cRows - 1, 4).getDisplayValues() : [];
  var clients = [];
  for (var r = 0; r < cfgDisp.length; r++) {
    var name = trim_(cfgDisp[r][0]);
    if (!name) continue;
    clients.push({
      cfgRow: r + 2,
      name: name,
      seed: parseSeed_(cfgDisp[r][1] || 'RTC001'),
      last: trim_(cfgDisp[r][2]),
      dirtyLast: false
    });
  }

  return {
    nextEntryId: function() {
      maxEnt += 1;
      return 'ENT-' + pad4_(maxEnt);
    },
    allocateTicket: function(clientName, requestedTicket, isNewTicket) {
      var cObj = null;
      for (var k = 0; k < clients.length; k++) {
        if (norm_(clients[k].name) === norm_(clientName)) { cObj = clients[k]; break; }
      }
      if (!cObj && clients.length) cObj = clients[0];
      if (!cObj) {
        cObj = { cfgRow: 0, name: clientName || 'Default', seed: parseSeed_('RTC001'), last: '', dirtyLast: false };
        clients.push(cObj);
      }

      var prefix = cObj.seed.prefix, pad = cObj.seed.pad, start = cObj.seed.start;
      var esc = prefix.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      var re = new RegExp('^' + esc + '(\\d+)$', 'i');
      var maxFound = 0;
      if (cObj.last) {
        var lm = cObj.last.match(re);
        if (lm) maxFound = Math.max(maxFound, Number(lm[1]));
      }
      for (var t = 0; t < existingTickets.length; t++) {
        var tm = existingTickets[t].match(re);
        if (tm) maxFound = Math.max(maxFound, Number(tm[1]));
      }

      var finalTicket = trim_(requestedTicket).toUpperCase();
      if (isNewTicket || !finalTicket) {
        var nextNum = maxFound === 0 ? start : Math.max(start, maxFound + 1);
        finalTicket = formatTicketNo_(prefix, nextNum, pad);
        existingTickets.push(finalTicket);
        cObj.last = finalTicket;
        cObj.dirtyLast = true;
      } else {
        var rm = finalTicket.match(re);
        if (rm && Number(rm[1]) > maxFound) {
          existingTickets.push(finalTicket);
          cObj.last = finalTicket;
          cObj.dirtyLast = true;
        }
      }
      return finalTicket;
    },
    flushClients: function() {
      for (var k = 0; k < clients.length; k++) {
        var c = clients[k];
        if (c.dirtyLast && c.cfgRow >= 2) {
          cfg.getRange(c.cfgRow, 3).setNumberFormat('@').setValue(c.last);
        }
      }
    }
  };
}

function verifyExistingRow_(main, row1, expectedEntryId, expectedSig) {
  if (!row1 || row1 < 2 || row1 > main.getLastRow()) {
    throw new Error('Target row ' + row1 + ' no longer exists. Click Refresh and retry.');
  }
  var cur = main.getRange(row1, 1, 1, 14).getDisplayValues()[0];
  if (expectedEntryId && trim_(cur[0]) && trim_(cur[0]) !== trim_(expectedEntryId)) {
    throw new Error('Row ' + row1 + ' changed in Google Sheets (Entry ID mismatch). Click Refresh and retry.');
  }
  if (expectedSig) {
    var actualSig = rowSignature_(cur);
    if (actualSig !== expectedSig) {
      throw new Error('Row ' + row1 + ' was modified directly in Google Sheets. Click Refresh before saving.');
    }
  }
}

function normalizeCells14_(cells, entryId, ticketNo) {
  if (!Array.isArray(cells) || cells.length < 13) throw new Error('Invalid 14-column entry payload.');
  var out = new Array(14);
  for (var i = 0; i < 14; i++) out[i] = cells[i] == null ? '' : cells[i];
  out[0] = entryId;
  out[4] = ticketNo;
  out[10] = Number(out[10]) || 0;
  if (!out[13]) out[13] = new Date().toISOString();
  return out;
}

function nextMainAppendRow_(main) {
  var last = main.getLastRow();
  if (last < 2) return 2;
  var vals = main.getRange(2, 1, last - 1, 5).getDisplayValues();
  for (var i = vals.length - 1; i >= 0; i--) {
    if (trim_(vals[i][0]) || trim_(vals[i][1]) || trim_(vals[i][4])) return i + 3;
  }
  return 2;
}

function propagateTicketMeta_(main, ticketNo, newTitle, newModule) {
  var last = main.getLastRow();
  if (last < 2 || !ticketNo) return;
  var range = main.getRange(2, 5, last - 1, 3); // E: Ticket, F: Title, G: Module
  var vals = range.getDisplayValues();
  var changed = false;
  for (var i = 0; i < vals.length; i++) {
    if (trim_(vals[i][0]).toUpperCase() === ticketNo) {
      if (newTitle && vals[i][1] !== newTitle) { vals[i][1] = newTitle; changed = true; }
      if (newModule && vals[i][2] !== newModule) { vals[i][2] = newModule; changed = true; }
    }
  }
  if (changed) range.setValues(vals);
}

function saveEntry_(ss, payload) {
  var main = ss.getSheetByName(MAIN_SHEET_);
  var cfg = ss.getSheetByName(CONFIG_SHEET_);
  var alloc = loadAllocator_(main, cfg);
  var mode = payload.mode === 'edit' ? 'edit' : 'add';
  var row1, entryId, ticketNo;

  if (mode === 'edit') {
    row1 = Number(payload.sheet_row);
    entryId = trim_(payload.entry_id) || trim_(payload.cells && payload.cells[0]);
    verifyExistingRow_(main, row1, entryId, payload.signature);
    ticketNo = alloc.allocateTicket(payload.client || payload.cells[3], payload.ticket || payload.cells[4], false);
    var editRow = normalizeCells14_(payload.cells, entryId || ('ENT-' + pad4_(row1 - 1)), ticketNo);
    main.getRange(row1, 1, 1, 14).setNumberFormats(ROW_FORMATS_).setValues([editRow]);
    if (payload.propagate_ticket) {
      propagateTicketMeta_(main, ticketNo, trim_(editRow[5]), trim_(editRow[6]));
    }
  } else {
    entryId = alloc.nextEntryId();
    ticketNo = alloc.allocateTicket(payload.client || payload.cells[3], payload.ticket || payload.cells[4], Boolean(payload.new_ticket));
    var addRow = normalizeCells14_(payload.cells, entryId, ticketNo);
    row1 = nextMainAppendRow_(main);
    main.getRange(row1, 1, 1, 14).setNumberFormats(ROW_FORMATS_).setValues([addRow]);
  }

  alloc.flushClients();
  return {
    entry_id: entryId,
    ticket: ticketNo,
    sheet_row: row1,
    workbook: readWorkbook_(ss)
  };
}

function saveBatch_(ss, payload) {
  var main = ss.getSheetByName(MAIN_SHEET_);
  var cfg = ss.getSheetByName(CONFIG_SHEET_);
  var edits = Array.isArray(payload.edits) ? payload.edits : [];
  if (!edits.length || edits.length > 300) throw new Error('Batch size must be between 1 and 300 rows.');

  // Pass 1: verify ALL edited row signatures before mutating any row
  for (var i = 0; i < edits.length; i++) {
    var it = edits[i];
    if (it.mode === 'edit') {
      verifyExistingRow_(main, Number(it.sheet_row), it.entry_id, it.signature);
    }
  }

  var alloc = loadAllocator_(main, cfg);
  var toAppend = [];
  var saved = 0;

  // Pass 2: apply edits in place & collect new rows for single batch append
  for (var j = 0; j < edits.length; j++) {
    var item = edits[j];
    if (item.mode === 'edit') {
      var r1 = Number(item.sheet_row);
      var eid = trim_(item.entry_id) || trim_(item.cells && item.cells[0]);
      var tkt = alloc.allocateTicket(item.client || item.cells[3], item.ticket || item.cells[4], false);
      var rowEdit = normalizeCells14_(item.cells, eid, tkt);
      main.getRange(r1, 1, 1, 14).setNumberFormats(ROW_FORMATS_).setValues([rowEdit]);
      saved++;
    } else {
      var newId = alloc.nextEntryId();
      var newTkt = alloc.allocateTicket(item.client || item.cells[3], item.ticket || item.cells[4], Boolean(item.new_ticket));
      toAppend.push(normalizeCells14_(item.cells, newId, newTkt));
      saved++;
    }
  }

  if (toAppend.length) {
    var startRow = nextMainAppendRow_(main);
    var fmts = [];
    for (var f = 0; f < toAppend.length; f++) fmts.push(ROW_FORMATS_[0]);
    main.getRange(startRow, 1, toAppend.length, 14).setNumberFormats(fmts).setValues(toAppend);
  }

  alloc.flushClients();
  return { saved_count: saved, workbook: readWorkbook_(ss) };
}

function deleteEntry_(ss, payload) {
  var main = ss.getSheetByName(MAIN_SHEET_);
  var row1 = Number(payload.sheet_row);
  verifyExistingRow_(main, row1, payload.entry_id, payload.signature);
  main.deleteRow(row1);
  return { deleted_row: row1, workbook: readWorkbook_(ss) };
}

function saveConfig_(ss, payload) {
  var main = ss.getSheetByName(MAIN_SHEET_);
  var cfg = ss.getSheetByName(CONFIG_SHEET_);
  var rows2d = payload && Array.isArray(payload.rows2d) ? payload.rows2d : null;
  if (!rows2d || rows2d.length < 2) throw new Error('Invalid Dropdown Values configuration.');

  var lastR = cfg.getLastRow();
  if (lastR > 1) cfg.getRange(2, 1, lastR - 1, 10).clearContent();
  var fmtGrid = [];
  for (var r = 0; r < rows2d.length; r++) {
    fmtGrid.push(['@', '@', '@', '@', '@', '@', '@', '@', '@', '@']);
  }
  cfg.getRange(1, 1, rows2d.length, 10).setNumberFormats(fmtGrid).setValues(rows2d);
  cfg.setFrozenRows(1);
  cfg.getRange(1, 1, 1, 10)
    .setBackground('#17365d')
    .setFontColor('#ffffff')
    .setFontWeight('bold');
  applyDropdownValidations_(main, cfg);
  return { saved: true, workbook: readWorkbook_(ss) };
}
