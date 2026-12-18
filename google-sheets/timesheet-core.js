'use strict';
/* Shared Timesheet Core Engine for Google Sheets Add-on.
   Zero DOM dependencies — runs in Browser, Google Apps Script, and Node.js tests.
   Tailored to the 8-column monthly Timesheet format:
   Date | Project | Description | Start Time | End Time | Effort Hours | Status | Remark */
const TimesheetCore = (() => {
  const COLS = ['Date', 'Project', 'Description', 'Start Time', 'End Time', 'Effort Hours', 'Status', 'Remark'];
  const MONTHS_SHORT = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const MONTH_ALIASES = {
    jan: 1, january: 1,
    feb: 2, february: 2,
    mar: 3, march: 3,
    apr: 4, april: 4,
    may: 5,
    jun: 6, june: 6,
    jul: 7, july: 7,
    aug: 8, augest: 8, august: 8,
    sep: 9, sept: 9, september: 9,
    oct: 10, october: 10,
    nov: 11, november: 11,
    dec: 12, december: 12
  };

  const str = v => (v == null ? '' : String(v));
  const trim = v => str(v).trim();
  const norm = v => trim(v).toLowerCase();
  const round2 = n => Math.round((Number(n) || 0) * 100) / 100;

  function todayLocal() {
    const d = new Date();
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
  }

  function validYmd(y, m, d) {
    if (!Number.isInteger(y) || !Number.isInteger(m) || !Number.isInteger(d)) return '';
    if (y < 1990 || y > 2100 || m < 1 || m > 12 || d < 1 || d > 31) return '';
    const dt = new Date(Date.UTC(y, m - 1, d));
    if (dt.getUTCFullYear() !== y || dt.getUTCMonth() !== m - 1 || dt.getUTCDate() !== d) return '';
    return `${String(y).padStart(4, '0')}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
  }

  // Parses DD.MM.YYYY, D-M-YYYY, DD/MM/YYYY, YYYY-MM-DD, DD-MMM-YYYY, or Sheets serial numbers.
  function parseDate(raw, rawNumeric = null) {
    if (typeof rawNumeric === 'number' && Number.isFinite(rawNumeric) && rawNumeric > 25000 && rawNumeric < 80000) {
      const dt = new Date(Math.round((rawNumeric - 25569) * 86400000));
      return dt.toISOString().slice(0, 10);
    }
    const s = trim(raw);
    if (!s) return '';
    if (/^\d{5}(\.\d+)?$/.test(s)) {
      const n = Number(s);
      if (n > 25000 && n < 80000) return new Date(Math.round((n - 25569) * 86400000)).toISOString().slice(0, 10);
    }
    let m = s.match(/^(\d{4})[.\-/](\d{1,2})[.\-/](\d{1,2})$/);
    if (m) return validYmd(+m[1], +m[2], +m[3]);
    m = s.match(/^(\d{1,2})[.\-/](\d{1,2})[.\-/](\d{2,4})$/);
    if (m) {
      const y = m[3].length === 2 ? 2000 + Number(m[3]) : Number(m[3]);
      // Primary locale in sheet is en_GB (DD.MM.YYYY / D-M-YYYY); fallback to MM/DD if middle > 12.
      const d1 = +m[1], m1 = +m[2];
      return validYmd(y, m1, d1) || validYmd(y, d1, m1);
    }
    m = s.match(/^(\d{1,2})[\s.\-/]+([A-Za-z]{3,9})[\s,.\-/]+(\d{2,4})$/);
    if (m) {
      const mo = MONTH_ALIASES[m[2].toLowerCase()];
      const y = m[3].length === 2 ? 2000 + Number(m[3]) : Number(m[3]);
      if (mo) return validYmd(y, mo, +m[1]);
    }
    return '';
  }

  function formatSheetDate(iso) {
    if (!/^\d{4}-\d{2}-\d{2}$/.test(str(iso))) return trim(iso);
    return `${iso.slice(8, 10)}.${iso.slice(5, 7)}.${iso.slice(0, 4)}`;
  }

  // Parses flexible human time strings ("9.30 am", "12.30PM", "6.300 pm", "14:30", "8:00 pm") -> minutes from 00:00 (0..1439) or null.
  function parseTimeMinutes(raw) {
    const s = trim(raw);
    if (!s) return null;
    const m = s.match(/^(\d{1,2})\s*[:.]\s*(\d{1,3})\s*(?::\d{1,2})?\s*([AaPp][Mm])?$/);
    if (!m) {
      const hOnly = s.match(/^(\d{1,2})\s*([AaPp][Mm])$/);
      if (!hOnly) return null;
      let hh = +hOnly[1];
      const ap = hOnly[2].toLowerCase();
      if (hh < 1 || hh > 12) return null;
      if (ap === 'pm' && hh !== 12) hh += 12;
      if (ap === 'am' && hh === 12) hh = 0;
      return hh * 60;
    }
    let hh = +m[1];
    // Handle trailing-zero typo like "6.300 pm" -> "30"
    const mmStr = m[2].length === 3 && m[2].endsWith('0') ? m[2].slice(0, 2) : m[2];
    const mm = +mmStr;
    const ap = (m[3] || '').toLowerCase();
    if (mm < 0 || mm > 59) return null;
    if (ap) {
      if (hh < 1 || hh > 12) return null;
      if (ap === 'pm' && hh !== 12) hh += 12;
      if (ap === 'am' && hh === 12) hh = 0;
    } else if (hh < 0 || hh > 23) return null;
    return hh * 60 + mm;
  }

  function formatTime12(mins) {
    if (!Number.isInteger(mins) || mins < 0 || mins >= 1440) return '';
    const h24 = Math.floor(mins / 60), mm = mins % 60;
    const ap = h24 >= 12 ? 'PM' : 'AM';
    const h12 = h24 % 12 || 12;
    return `${h12}:${String(mm).padStart(2, '0')} ${ap}`;
  }

  function formatTime24(mins) {
    if (!Number.isInteger(mins) || mins < 0 || mins >= 1440) return '';
    return `${String(Math.floor(mins / 60)).padStart(2, '0')}:${String(mins % 60).padStart(2, '0')}`;
  }

  // Computes duration in hours between start & end time strings.
  // Also handles common noon typo "12.00 AM" -> "6.30 PM" when user meant 12:00 PM noon (if 12:00 AM gives >14h while 12:00 PM gives <=10h).
  function calcDurationHours(startRaw, endRaw) {
    let s = parseTimeMinutes(startRaw), e = parseTimeMinutes(endRaw);
    if (s === null || e === null) return null;
    if (s < 60 && e >= 13 * 60 && /12\s*[:.]?\s*\d{0,2}\s*am/i.test(trim(startRaw))) {
      s += 12 * 60;
    }
    let diff = e - s;
    if (diff <= 0) diff += 24 * 60;
    if (diff <= 0 || diff > 24 * 60) return null;
    return round2(diff / 60);
  }

  function parseHours(raw, rawNumeric = null) {
    if (typeof rawNumeric === 'number' && Number.isFinite(rawNumeric) && rawNumeric >= 0 && rawNumeric <= 24) {
      return round2(rawNumeric);
    }
    const s = trim(raw).replace(/h(rs?)?$/i, '').trim();
    if (!s) return null;
    const n = Number(s);
    return Number.isFinite(n) && n >= 0 && n <= 24 ? round2(n) : null;
  }

  function classifyStatus(raw) {
    const s = norm(raw);
    if (!s || s === '-') return 'Unstated';
    if (['completed', 'complete', 'done', 'closed', 'resolved', 'finished', 'moved to prd'].some(w => s === w || s.startsWith(w))) return 'Completed';
    if (['hold', 'on hold', 'blocked', 'waiting', 'pending', 'deferred'].some(w => s.includes(w))) return 'Blocked / Waiting';
    return 'In Progress';
  }

  function normalizeStatusLabel(raw) {
    const t = trim(raw);
    if (!t) return '';
    const state = classifyStatus(t);
    if (state === 'Completed' && norm(t) === 'completed') return 'Completed';
    return t;
  }

  // Extracts a clean program / project topic prefix from entries like:
  // "ZAPI01 - Chnage Of TAX ID / Meeting" -> "ZAPI01"
  // "GO-FURGUL API Changes - MRP Price" -> "Go-Frugal API" / normalized prefix
  function extractTopic(project, description = '') {
    const src = trim(project) || trim(description);
    if (!src) return 'General';
    // Split on " - " or " / " or " – " when there is a concise leading identifier
    const parts = src.split(/\s+[-–/]\s+|\s*\/\s*/);
    let head = trim(parts[0] || src);
    // Catch compact hyphen without leading space like "ZAPI01 -Logic changes"
    const m = head.match(/^([A-Za-z0-9_]{3,28})\s*-\s*.+/);
    if (m) head = trim(m[1]);
    if (head.length > 42) head = head.slice(0, 42).trim();
    return head || 'General';
  }

  function parseMonthFromTitle(title) {
    const s = norm(title);
    // Look for month name + 4-digit or 2-digit year
    const re = /\b(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|jul(?:y)?|aug(?:est|ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)\b[\s\-_.,']*(\d{4}|\d{2})\b/i;
    const m = s.match(re);
    if (!m) return '';
    const mo = MONTH_ALIASES[m[1].toLowerCase()];
    const yr = m[2].length === 2 ? 2000 + Number(m[2]) : Number(m[2]);
    if (!mo || yr < 2000 || yr > 2100) return '';
    return `${yr}-${String(mo).padStart(2, '0')}`;
  }

  function canonicalTabTitle(ym) {
    if (!/^\d{4}-\d{2}$/.test(str(ym))) return 'Timesheet';
    const [y, m] = ym.split('-').map(Number);
    return `Timesheet - ${MONTHS_SHORT[m - 1]} ${y}`;
  }

  function monthLabel(ym) {
    if (!/^\d{4}-\d{2}$/.test(str(ym))) return str(ym || 'Unknown');
    const [y, m] = ym.split('-').map(Number);
    return `${MONTHS_SHORT[m - 1]} ${y}`;
  }

  // Detects if a 2D cell grid is a valid 8-column Timesheet tab (and NEVER a random notes/API sheet).
  function detectLayout(displayValues) {
    if (!Array.isArray(displayValues) || !displayValues.length) return null;
    const maxScan = Math.min(10, displayValues.length);
    for (let r = 0; r < maxScan; r++) {
      const row = displayValues[r] || [];
      for (let c = 0; c <= Math.min(4, row.length - 6); c++) {
        const h0 = norm(row[c]), h1 = norm(row[c + 1]), h2 = norm(row[c + 2]),
              h3 = norm(row[c + 3]), h4 = norm(row[c + 4]), h5 = norm(row[c + 5]);
        if (h0 === 'date' && h1 === 'project' && h2 === 'description' &&
            h3.startsWith('start') && h4.startsWith('end') && h5.includes('effort')) {
          return {
            headerRow: r,      // 0-based (4 for Row 5)
            colStart: c,       // 0-based (1 for Column B)
            totalCell: r >= 3 ? { row: 2, col: c + 5 } : null // G3 when colStart=1
          };
        }
      }
    }
    return null;
  }

  function rowSignature(cells8) {
    return JSON.stringify(cells8.map(v => trim(v)));
  }

  // Parses one worksheet into { isTimesheet, tab, entries }.
  function parseSheet({ sheetId = 0, title = '', displayValues = [], rawValues = [] }, tabOrder = 0) {
    const layout = detectLayout(displayValues);
    if (!layout) return { isTimesheet: false, title };

    const { headerRow, colStart, totalCell } = layout;
    const titleMonth = parseMonthFromTitle(title);
    const entries = [];
    const monthCounts = new Map();
    const maxRows = Math.max(displayValues.length, rawValues.length);

    for (let r = headerRow + 1; r < maxRows; r++) {
      const dRow = displayValues[r] || [];
      const vRow = rawValues[r] || [];
      const sliceD = COLS.map((_, i) => str(dRow[colStart + i] ?? ''));
      if (sliceD.every(cell => trim(cell) === '')) continue;
      // Skip accidental repeated header or total footer lines
      if (norm(sliceD[0]) === 'date' && norm(sliceD[1]) === 'project') continue;
      if (!trim(sliceD[0]) && !trim(sliceD[1]) && !trim(sliceD[2]) && norm(sliceD[5]).includes('total')) continue;

      const iso = parseDate(sliceD[0], vRow[colStart]);
      const ym = iso ? iso.slice(0, 7) : titleMonth;
      if (iso) monthCounts.set(iso.slice(0, 7), (monthCounts.get(iso.slice(0, 7)) || 0) + 1);

      const hours = parseHours(sliceD[5], vRow[colStart + 5]);
      const startMins = parseTimeMinutes(sliceD[3]);
      const endMins = parseTimeMinutes(sliceD[4]);
      const project = trim(sliceD[1]);
      const description = trim(sliceD[2]);
      const statusRaw = trim(sliceD[6]);
      const remark = trim(sliceD[7]);

      entries.push({
        id: `${sheetId || title}:${r + 1}`,
        sheet_id: sheetId,
        sheet_name: title,
        tab_order: tabOrder,
        sheet_row: r + 1,      // 1-based Google Sheets row number
        col_start: colStart + 1, // 1-based column (2 = Col B)
        date: iso,
        date_raw: trim(sliceD[0]),
        month: ym || '',
        project,
        topic: extractTopic(project, description),
        description,
        start_time: trim(sliceD[3]),
        end_time: trim(sliceD[4]),
        start_mins: startMins,
        end_mins: endMins,
        hours: hours ?? 0,
        hours_logged: hours !== null,
        status: normalizeStatusLabel(statusRaw),
        status_state: classifyStatus(statusRaw),
        remark,
        signature: rowSignature(sliceD)
      });
    }

    // Dominant month if title had no explicit month (e.g. "Timesheet" tab = 2026-06)
    let tabMonth = titleMonth;
    if (!tabMonth && monthCounts.size) {
      tabMonth = [...monthCounts.entries()].sort((a, b) => b[1] - a[1])[0][0];
    }
    for (const e of entries) {
      e.sheet_month = tabMonth;
      if (!e.month) e.month = tabMonth;
      e.date_invalid = Boolean(!e.date && e.date_raw);
      e.date_mismatch = Boolean(e.date && tabMonth && e.date.slice(0, 7) !== tabMonth);
      // Unparsed date typos (e.g. "26.209.2026" inside Sept 2026 tab) stay scoped to their tab's month so hours never vanish.
      e.sort_date = e.date || (tabMonth ? `${tabMonth}-28` : '');
    }

    const sheetTotalRaw = totalCell ? (rawValues[totalCell.row]?.[totalCell.col] ?? displayValues[totalCell.row]?.[totalCell.col]) : null;
    const sheetTotal = sheetTotalRaw !== '' && sheetTotalRaw != null && Number.isFinite(Number(sheetTotalRaw)) ? round2(Number(sheetTotalRaw)) : null;
    const computedHours = round2(entries.reduce((s, e) => s + (e.hours || 0), 0));
    const daysWorked = new Set(entries.filter(e => e.date && e.hours > 0).map(e => e.date)).size;

    return {
      isTimesheet: true,
      tab: {
        sheet_id: sheetId,
        sheet_name: title,
        month: tabMonth,
        month_label: tabMonth ? monthLabel(tabMonth) : trim(title),
        header_row: headerRow + 1,
        col_start: colStart + 1,
        entries_count: entries.length,
        hours: computedHours,
        sheet_total: sheetTotal,
        total_mismatch: sheetTotal !== null && Math.abs(sheetTotal - computedHours) > 0.01,
        days_worked: daysWorked,
        last_sheet_row: entries.length ? entries[entries.length - 1].sheet_row : headerRow + 1
      },
      entries
    };
  }

  function parseWorkbook(sheets, { userEmail = '', spreadsheetTitle = '' } = {}) {
    const tabs = [], entries = [], ignoredTabs = [];
    sheets.forEach((sh, idx) => {
      const res = parseSheet(sh, idx);
      if (!res.isTimesheet) {
        ignoredTabs.push(sh.title);
        return;
      }
      tabs.push(res.tab);
      for (const e of res.entries) entries.push(e);
    });

    // Sort tabs chronologically (preserving sheet order on ties)
    tabs.sort((a, b) => (a.month || '0000-00').localeCompare(b.month || '0000-00') || a.sheet_name.localeCompare(b.sheet_name));

    // Chronological ascending index + newest-first list
    entries.sort((a, b) => {
      const da = a.date || (a.month ? a.month + '-00' : '0000-00-00');
      const db = b.date || (b.month ? b.month + '-00' : '0000-00-00');
      if (da !== db) return da.localeCompare(db);
      if (a.tab_order !== b.tab_order) return a.tab_order - b.tab_order;
      return a.sheet_row - b.sheet_row;
    });

    const projects = [...new Map(entries.map(e => e.project).filter(Boolean).map(p => [norm(p), p])).values()].sort((a, b) => a.localeCompare(b));
    const topics = [...new Map(entries.map(e => e.topic).filter(t => t && t !== 'General').map(t => [norm(t), t])).values()].sort((a, b) => a.localeCompare(b));
    const statuses = [...new Map(['Completed', 'In Progress', 'Pending', 'On Hold', ...entries.map(e => e.status).filter(Boolean)].map(s => [norm(s), s])).values()];

    // Cheap fingerprint for skip-unchanged background refreshes
    let h = 2166136261 >>> 0;
    for (const e of entries) {
      const sig = e.id + e.signature;
      for (let i = 0; i < sig.length; i += 3) h = Math.imul(h ^ sig.charCodeAt(i), 16777619) >>> 0;
    }

    return {
      spreadsheet_title: spreadsheetTitle || 'Timesheet Workbook',
      user_email: userEmail || '',
      today: todayLocal(),
      tabs,
      ignored_tabs: ignoredTabs,
      entries,
      projects,
      topics,
      statuses,
      total_hours: round2(entries.reduce((s, e) => s + (e.hours || 0), 0)),
      fingerprint: `${h.toString(36)}:${entries.length}:${tabs.length}`
    };
  }

  // Finds existing tab for YYYY-MM or tells backend which template tab to clone.
  function resolveTargetTab(tabs, ym) {
    if (!/^\d{4}-\d{2}$/.test(str(ym))) return tabs[tabs.length - 1] || null;
    const exact = tabs.find(t => t.month === ym);
    if (exact) return { exists: true, tab: exact, title: exact.sheet_name };
    return {
      exists: false,
      tab: null,
      title: canonicalTabTitle(ym),
      template: tabs[tabs.length - 1] || null
    };
  }

  // Validates and prepares an 8-cell row array [Date, Project, Description, Start, End, Hours, Status, Remark] for writing.
  function prepareRow(input) {
    const iso = parseDate(input.date);
    if (!iso) throw new Error('Enter a valid work date.');
    const project = trim(input.project);
    const description = trim(input.description);
    if (!project && !description) throw new Error('Enter a Project / Program or Description.');
    if (project.length > 5000 || description.length > 32000) throw new Error('Text exceeds cell length limit.');

    const startRaw = trim(input.start_time);
    const endRaw = trim(input.end_time);
    const startMins = startRaw ? parseTimeMinutes(startRaw) : null;
    const endMins = endRaw ? parseTimeMinutes(endRaw) : null;
    if (startRaw && startMins === null) throw new Error(`Invalid Start Time "${startRaw}" (use e.g. 9:30 AM or 14:00).`);
    if (endRaw && endMins === null) throw new Error(`Invalid End Time "${endRaw}" (use e.g. 6:00 PM or 18:00).`);

    let hours = input.hours === '' || input.hours == null ? null : Number(input.hours);
    if (hours === null && startMins !== null && endMins !== null) {
      hours = calcDurationHours(startRaw, endRaw);
    }
    if (hours === null || !Number.isFinite(hours) || hours < 0 || hours > 24) {
      throw new Error('Effort Hours must be between 0 and 24.');
    }
    hours = round2(hours);

    const status = trim(input.status);
    const remark = trim(input.remark);
    const safe = s => (/^[=+@-]/.test(s) && s !== '-' ? "'" + s : s);

    return {
      iso,
      month: iso.slice(0, 7),
      cells: [
        formatSheetDate(iso),
        safe(project),
        safe(description),
        startMins !== null ? formatTime12(startMins) : safe(startRaw),
        endMins !== null ? formatTime12(endMins) : safe(endRaw),
        hours,
        safe(status),
        safe(remark)
      ]
    };
  }

  return {
    COLS, MONTHS_SHORT, str, trim, norm, round2, todayLocal,
    parseDate, formatSheetDate, parseTimeMinutes, formatTime12, formatTime24,
    calcDurationHours, parseHours, classifyStatus, extractTopic,
    parseMonthFromTitle, canonicalTabTitle, monthLabel,
    detectLayout, rowSignature, parseSheet, parseWorkbook,
    resolveTargetTab, prepareRow
  };
})();

globalThis.TimesheetCore = TimesheetCore;
if (typeof module !== 'undefined') module.exports = TimesheetCore;
