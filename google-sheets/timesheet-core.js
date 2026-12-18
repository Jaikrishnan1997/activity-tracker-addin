'use strict';
/* Unified Single-Sheet Client & Ticket Activity Engine (V2.0) for Google Sheets.
   Zero DOM dependencies — runs identically in Browser, Google Apps Script, and Node.js tests.
   Workbook Layout:
   1. "Daily Entries" (Main Sheet — all months & daily logs in one clean table):
      Entry ID | Date | Month | Client | Ticket Number | Ticket Title | Module |
      Work Description | From Time | To Time | Effort Hours | Status | Remark | Updated At
   2. "Dropdown Values" (Config & Standard Value Lists):
      A:D -> Client Name | Number Range Start | Last Ticket Number | Default Client
      F   -> Status
      G   -> Module
      I:J -> Setting | Value (Default Morning Start, Default Evening End) */
const TimesheetCore = (() => {
  const HEADERS = [
    'Entry ID', 'Date', 'Month', 'Client', 'Ticket Number', 'Ticket Title', 'Module',
    'Work Description', 'From Time', 'To Time', 'Effort Hours', 'Status', 'Remark', 'Updated At'
  ];
  const MAIN_SHEET = 'Daily Entries';
  const CONFIG_SHEET = 'Dropdown Values';
  const MONTHS_SHORT = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const DEFAULT_STATUSES = ['In Progress', 'Completed', 'UAT', 'Testing', 'On Hold', 'Pending Client', 'Moved to PRD', 'Cancelled'];
  const DEFAULT_MODULES = ['ABAP', 'MM', 'SD', 'FICO', 'PP', 'QM', 'UI5 / Fiori', 'API / OData', 'Smartform / Adobe', 'RAP / CDS', 'Workflow'];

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

  function parseDate(raw, rawNumeric = null) {
    if (typeof rawNumeric === 'number' && Number.isFinite(rawNumeric) && rawNumeric > 25000 && rawNumeric < 80000) {
      return new Date(Math.round((rawNumeric - 25569) * 86400000)).toISOString().slice(0, 10);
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
      return validYmd(y, +m[2], +m[1]) || validYmd(y, +m[1], +m[2]);
    }
    return '';
  }

  function monthTag(iso) {
    if (!/^\d{4}-\d{2}/.test(str(iso))) return '';
    const m = +iso.slice(5, 7);
    return `${MONTHS_SHORT[m - 1]}-${iso.slice(0, 4)}`;
  }

  function monthLabel(ym) {
    if (!/^\d{4}-\d{2}$/.test(str(ym))) return str(ym || 'Unknown');
    const [y, m] = ym.split('-').map(Number);
    return `${MONTHS_SHORT[m - 1]} ${y}`;
  }

  // Time parsing & native <input type="time"> ("HH:MM") <-> human display ("09:30 AM")
  function parseTimeMinutes(raw) {
    if (typeof raw === 'number' && Number.isFinite(raw) && raw >= 0 && raw < 1) {
      return Math.round(raw * 1440) % 1440;
    }
    const s = trim(raw);
    if (!s) return null;
    const m = s.match(/^(\d{1,2})\s*[:.]\s*(\d{1,3})(?:\s*[:.]\s*\d{1,2})?\s*([AaPp][Mm])?$/);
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

  function formatTime24(mins) {
    if (!Number.isInteger(mins) || mins < 0 || mins >= 1440) return '';
    return `${String(Math.floor(mins / 60)).padStart(2, '0')}:${String(mins % 60).padStart(2, '0')}`;
  }

  function formatTime12(mins) {
    if (!Number.isInteger(mins) || mins < 0 || mins >= 1440) return '';
    const h24 = Math.floor(mins / 60), mm = mins % 60;
    const ap = h24 >= 12 ? 'PM' : 'AM';
    const h12 = h24 % 12 || 12;
    return `${String(h12).padStart(2, '0')}:${String(mm).padStart(2, '0')} ${ap}`;
  }

  function toTimeInput(raw) {
    const mins = parseTimeMinutes(raw);
    return mins === null ? '' : formatTime24(mins);
  }

  function calcDurationHours(fromRaw, toRaw) {
    const s = parseTimeMinutes(fromRaw), e = parseTimeMinutes(toRaw);
    if (s === null || e === null) return null;
    let diff = e - s;
    if (diff <= 0) diff += 1440;
    if (diff <= 0 || diff > 1440) return null;
    return round2(diff / 60);
  }

  function parseHours(raw, rawNum = null) {
    if (typeof rawNum === 'number' && Number.isFinite(rawNum) && rawNum >= 0 && rawNum <= 24) return round2(rawNum);
    const s = trim(raw).replace(/h(rs?)?$/i, '').trim();
    if (!s) return null;
    const n = Number(s);
    return Number.isFinite(n) && n >= 0 && n <= 24 ? round2(n) : null;
  }

  function classifyStatus(raw) {
    const s = norm(raw);
    if (!s || s === '-') return 'Open';
    if (['completed', 'complete', 'done', 'closed', 'resolved', 'moved to prd'].some(w => s === w || s.startsWith(w))) return 'Done';
    if (['uat', 'testing', 'qa'].some(w => s === w || s.includes(w))) return 'UAT';
    if (['on hold', 'hold', 'pending client', 'blocked', 'waiting', 'cancelled'].some(w => s === w || s.includes(w))) return 'Hold';
    return 'Open';
  }

  // ---- Client Ticket Number Range Engine (e.g. "RTC001" -> prefix "RTC", pad 3, start 1) ----
  function parseSeed(seedStr) {
    const t = trim(seedStr).toUpperCase() || 'TKT001';
    const m = t.match(/^([A-Z][A-Z0-9_-]*?)(\d+)$/);
    if (!m) return { prefix: t.replace(/[^A-Z0-9_-]/g, '') || 'TKT', pad: 3, start: 1, seed: t + '001' };
    return { prefix: m[1], pad: m[2].length, start: Math.max(1, Number(m[2])), seed: t };
  }

  function formatTicketNo(prefix, num, pad) {
    return `${prefix}${String(num).padStart(pad, '0')}`;
  }

  function nextTicketNumber(clientName, clients, entries) {
    const cObj = (clients || []).find(c => norm(c.name) === norm(clientName)) || (clients || [])[0] || { name: clientName || 'Default', start: 'RTC001', last: '' };
    const { prefix, pad, start } = parseSeed(cObj.start);
    const re = new RegExp('^' + prefix.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '(\\d+)$', 'i');
    let maxFound = 0;
    if (cObj.last) {
      const lm = trim(cObj.last).match(re);
      if (lm && Number.isSafeInteger(Number(lm[1]))) maxFound = Math.max(maxFound, Number(lm[1]));
    }
    for (const e of entries || []) {
      const tm = trim(e.ticket || e['Ticket Number']).match(re);
      if (tm && Number.isSafeInteger(Number(tm[1]))) maxFound = Math.max(maxFound, Number(tm[1]));
    }
    const nextNum = maxFound === 0 ? start : Math.max(start, maxFound + 1);
    return formatTicketNo(prefix, nextNum, pad);
  }

  function nextEntryId(entries) {
    let max = 0;
    for (const e of entries || []) {
      const id = trim(e.entry_id || e['Entry ID'] || e);
      const m = id.match(/^ENT-(\d+)$/i);
      if (m && Number.isSafeInteger(Number(m[1]))) max = Math.max(max, Number(m[1]));
    }
    return `ENT-${String(max + 1).padStart(4, '0')}`;
  }

  function rowSignature(cells) {
    return JSON.stringify(cells.slice(0, 13).map(v => trim(v)));
  }

  // ---- Parse "Dropdown Values" Worksheet ----
  function parseDropdownValues(rows) {
    const clients = [];
    const statuses = [];
    const modules = [];
    const settings = { defaultStart: '09:30', defaultEnd: '18:00' };
    const seenClient = new Set(), seenSt = new Set(), seenMod = new Set();

    if (Array.isArray(rows) && rows.length > 1) {
      for (let i = 1; i < rows.length; i++) {
        const r = rows[i] || [];
        const cName = trim(r[0]), cStart = trim(r[1]), cLast = trim(r[2]), cDef = norm(r[3]);
        if (cName && !seenClient.has(norm(cName))) {
          seenClient.add(norm(cName));
          const parsed = parseSeed(cStart || 'RTC001');
          clients.push({
            row_index: i + 1,
            name: cName,
            start: parsed.seed,
            prefix: parsed.prefix,
            pad: parsed.pad,
            last: cLast,
            is_default: ['yes', 'true', '1', 'default', 'y'].includes(cDef)
          });
        }
        const st = trim(r[5]);
        if (st && !seenSt.has(norm(st))) { seenSt.add(norm(st)); statuses.push(st); }
        const mod = trim(r[6]);
        if (mod && !seenMod.has(norm(mod))) { seenMod.add(norm(mod)); modules.push(mod); }
        const sKey = norm(r[8]), sVal = trim(r[9]);
        if (sKey.includes('start') && sVal) settings.defaultStart = toTimeInput(sVal) || '09:30';
        if (sKey.includes('end') && sVal) settings.defaultEnd = toTimeInput(sVal) || '18:00';
      }
    }
    if (!clients.length) {
      clients.push({ row_index: 2, name: 'Ramachandran', start: 'RTC001', prefix: 'RTC', pad: 3, last: '', is_default: true });
    }
    if (!clients.some(c => c.is_default)) clients[0].is_default = true;
    return {
      clients,
      statuses: statuses.length ? statuses : DEFAULT_STATUSES.slice(),
      modules: modules.length ? modules : DEFAULT_MODULES.slice(),
      settings
    };
  }

  // Builds the 2D array to write back to "Dropdown Values"
  function serializeDropdownValues(config) {
    const clients = config.clients?.length ? config.clients : [{ name: 'Ramachandran', start: 'RTC001', last: '', is_default: true }];
    const statuses = config.statuses?.length ? config.statuses : DEFAULT_STATUSES;
    const modules = config.modules?.length ? config.modules : DEFAULT_MODULES;
    const settings = [
      ['Default Morning Start', config.settings?.defaultStart || '09:30'],
      ['Default Evening End', config.settings?.defaultEnd || '18:00']
    ];
    const maxLen = Math.max(clients.length, statuses.length, modules.length, settings.length, 1);
    const out = [['Client Name', 'Number Range Start', 'Last Ticket Number', 'Default Client', '', 'Status', 'Module', '', 'Setting', 'Value']];
    for (let i = 0; i < maxLen; i++) {
      const c = clients[i];
      out.push([
        c ? trim(c.name) : '',
        c ? parseSeed(c.start).seed : '',
        c ? trim(c.last || '') : '',
        c ? (c.is_default ? 'Yes' : '') : '',
        '',
        statuses[i] ? trim(statuses[i]) : '',
        modules[i] ? trim(modules[i]) : '',
        '',
        settings[i]?.[0] || '',
        settings[i]?.[1] || ''
      ]);
    }
    return out;
  }

  // ---- Parse Full Single-Sheet Workbook ----
  function parseWorkbook({ dailyDisplay = [], dailyRaw = [], dropdownDisplay = [], userEmail = '', spreadsheetTitle = '' } = {}) {
    const config = parseDropdownValues(dropdownDisplay);
    const entries = [];
    const ticketMap = new Map();
    const maxR = Math.max(dailyDisplay.length, dailyRaw.length);

    for (let r = 1; r < maxR; r++) {
      const d = dailyDisplay[r] || [];
      const v = dailyRaw[r] || [];
      const cells14 = HEADERS.map((_, i) => str(d[i] ?? ''));
      if (cells14.every(c => trim(c) === '')) continue;
      if (norm(cells14[0]) === 'entry id' && norm(cells14[1]) === 'date') continue;

      const entry_id = trim(cells14[0]) || `ROW-${r + 1}`;
      const date = parseDate(cells14[1], v[1]);
      const month = date ? date.slice(0, 7) : '';
      const client = trim(cells14[3]) || config.clients.find(c => c.is_default)?.name || 'Default';
      const ticket = trim(cells14[4]).toUpperCase() || 'UNASSIGNED';
      const title = trim(cells14[5]);
      const module = trim(cells14[6]);
      const description = trim(cells14[7]);
      const fromMins = parseTimeMinutes(cells14[8]);
      const toMins = parseTimeMinutes(cells14[9]);
      const hours = parseHours(cells14[10], v[10]);
      const status = trim(cells14[11]) || 'In Progress';
      const status_state = classifyStatus(status);
      const remark = trim(cells14[12]);
      const updated_at = trim(cells14[13]);

      const entry = {
        id: entry_id,
        entry_id,
        sheet_row: r + 1,
        date,
        date_raw: trim(cells14[1]),
        month,
        month_tag: date ? monthTag(date) : trim(cells14[2]),
        client,
        ticket,
        title,
        module,
        description,
        from_time: fromMins !== null ? formatTime24(fromMins) : trim(cells14[8]),
        to_time: toMins !== null ? formatTime24(toMins) : trim(cells14[9]),
        from_display: fromMins !== null ? formatTime12(fromMins) : trim(cells14[8]),
        to_display: toMins !== null ? formatTime12(toMins) : trim(cells14[9]),
        hours: hours ?? 0,
        hours_logged: hours !== null,
        status,
        status_state,
        remark,
        updated_at,
        signature: rowSignature(cells14)
      };
      entries.push(entry);
    }

    // Chronological ascending order (stable by sheet_row)
    entries.sort((a, b) => (a.date || '').localeCompare(b.date || '') || a.sheet_row - b.sheet_row);

    // Build Ticket rollup index & Month rollup index in a single O(N) pass
    const monthMap = new Map();
    for (const e of entries) {
      let t = ticketMap.get(e.ticket);
      if (!t) {
        ticketMap.set(e.ticket, t = {
          ticket: e.ticket, title: e.title, client: e.client, module: e.module,
          status: e.status, status_state: e.status_state,
          hours: 0, entries: 0, days: new Set(), months: new Set(),
          first_date: '', last_date: ''
        });
      }
      if (e.title) t.title = e.title;
      if (e.module) t.module = e.module;
      if (e.client) t.client = e.client;
      if (e.status) { t.status = e.status; t.status_state = e.status_state; }
      t.hours = round2(t.hours + (e.hours || 0));
      t.entries++;
      if (e.date && e.hours > 0) t.days.add(e.date);
      if (e.month) t.months.add(e.month);
      if (e.date && (!t.first_date || e.date < t.first_date)) t.first_date = e.date;
      if (e.date && e.date >= t.last_date) t.last_date = e.date;

      if (e.month) {
        let m = monthMap.get(e.month);
        if (!m) monthMap.set(e.month, m = { month: e.month, label: monthLabel(e.month), hours: 0, entries: 0, days: new Set(), tickets: new Set(), completed: 0 });
        m.hours = round2(m.hours + (e.hours || 0));
        m.entries++;
        if (e.date && e.hours > 0) m.days.add(e.date);
        m.tickets.add(e.ticket);
        if (e.status_state === 'Done') m.completed++;
      }
    }

    const tickets = [...ticketMap.values()].map(t => ({
      ...t, days_count: t.days.size, months_count: t.months.size
    })).sort((a, b) => (b.last_date || '').localeCompare(a.last_date || '') || b.ticket.localeCompare(a.ticket, undefined, { numeric: true }));

    const months = [...monthMap.values()].map(m => ({
      month: m.month, label: m.label, hours: m.hours, entries: m.entries,
      days_worked: m.days.size, tickets_worked: m.tickets.size, completed: m.completed
    })).sort((a, b) => a.month.localeCompare(b.month));

    // Attach live next_ticket preview to each client config
    for (const c of config.clients) {
      c.next_ticket = nextTicketNumber(c.name, config.clients, entries);
    }

    // Include any legacy statuses or modules present in entries so nothing disappears from filters
    const stSet = new Map(config.statuses.map(s => [norm(s), s]));
    const modSet = new Map(config.modules.map(m => [norm(m), m]));
    for (const e of entries) {
      if (e.status && !stSet.has(norm(e.status))) stSet.set(norm(e.status), e.status);
      if (e.module && !modSet.has(norm(e.module))) modSet.set(norm(e.module), e.module);
    }

    return {
      spreadsheet_title: spreadsheetTitle || 'Client Activity & Ticket Tracker',
      user_email: userEmail || '',
      today: todayLocal(),
      config,
      clients: config.clients,
      statuses: [...stSet.values()],
      modules: [...modSet.values()],
      settings: config.settings,
      entries,
      tickets,
      months,
      total_hours: round2(entries.reduce((s, e) => s + (e.hours || 0), 0))
    };
  }

  // Validates and builds a 14-column row for "Daily Entries"
  function prepareRow(input, { existingId = '', nowIso = new Date().toISOString() } = {}) {
    const iso = parseDate(input.date);
    if (!iso) throw new Error('Select a valid work date.');
    const client = trim(input.client);
    if (!client) throw new Error('Select a client.');
    const ticket = trim(input.ticket).toUpperCase();
    if (!ticket) throw new Error('Ticket number is required.');
    const title = trim(input.title);
    if (!title) throw new Error('Enter a ticket title / summary.');
    const module = trim(input.module);
    const description = trim(input.description);
    if (!description) throw new Error('Enter today’s work description.');

    const fromRaw = trim(input.from_time);
    const toRaw = trim(input.to_time);
    const fromMins = fromRaw ? parseTimeMinutes(fromRaw) : null;
    const toMins = toRaw ? parseTimeMinutes(toRaw) : null;
    if (fromRaw && fromMins === null) throw new Error(`Invalid From Time "${fromRaw}".`);
    if (toRaw && toMins === null) throw new Error(`Invalid To Time "${toRaw}".`);

    let hours = input.hours === '' || input.hours == null ? null : Number(input.hours);
    if (hours === null && fromMins !== null && toMins !== null) {
      hours = calcDurationHours(fromRaw, toRaw);
    }
    if (hours === null || !Number.isFinite(hours) || hours < 0 || hours > 24) {
      throw new Error('Effort hours must be between 0 and 24.');
    }
    hours = round2(hours);

    const status = trim(input.status) || 'In Progress';
    const remark = trim(input.remark);
    const safe = s => (/^[=+@-]/.test(s) && s !== '-' ? "'" + s : s);

    return {
      iso,
      month: iso.slice(0, 7),
      ticket,
      client,
      cells: [
        existingId || 'PENDING',
        iso,
        monthTag(iso),
        safe(client),
        safe(ticket),
        safe(title),
        safe(module),
        safe(description),
        fromMins !== null ? formatTime24(fromMins) : safe(fromRaw),
        toMins !== null ? formatTime24(toMins) : safe(toRaw),
        hours,
        safe(status),
        safe(remark),
        nowIso
      ]
    };
  }

  return {
    HEADERS, MAIN_SHEET, CONFIG_SHEET, MONTHS_SHORT, DEFAULT_STATUSES, DEFAULT_MODULES,
    str, trim, norm, round2, todayLocal,
    parseDate, monthTag, monthLabel,
    parseTimeMinutes, formatTime24, formatTime12, toTimeInput, calcDurationHours, parseHours,
    classifyStatus, parseSeed, formatTicketNo, nextTicketNumber, nextEntryId, rowSignature,
    parseDropdownValues, serializeDropdownValues, parseWorkbook, prepareRow
  };
})();

globalThis.TimesheetCore = TimesheetCore;
if (typeof module !== 'undefined') module.exports = TimesheetCore;
