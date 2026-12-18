'use strict';
/* Google Sheets Client Ticket & Activity Reports & Excel (.xlsx) Export Engine (V2.0).
   Dynamically extracts monthly, multi-month, or custom date-range reports from the single "Daily Entries" sheet.
   Cleanly split into:
   1. Fixed reports (ready-to-submit manager summaries, zero clutter)
   2. Dynamic report builder (any fields, multi-field grouping in chosen 1-2-3 order, filters, period) */
const TimesheetXlsx = (() => {
  const enc = new TextEncoder();
  const CRC = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
  function crc32(b) { let c = 0xFFFFFFFF; for (let i = 0; i < b.length; i++) c = CRC[(c ^ b[i]) & 255] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; }
  async function deflate(data) {
    if (typeof CompressionStream !== 'function') return null;
    try { const s = new Blob([data]).stream().pipeThrough(new CompressionStream('deflate-raw')); return new Uint8Array(await new Response(s).arrayBuffer()); } catch { return null; }
  }
  async function zip(files) {
    const parts = [], central = []; let offset = 0;
    const u16 = n => [n & 255, (n >>> 8) & 255], u32 = n => [n & 255, (n >>> 8) & 255, (n >>> 16) & 255, (n >>> 24) & 255];
    for (const f of files) {
      const name = enc.encode(f.name), data = typeof f.data === 'string' ? enc.encode(f.data) : f.data, crc = crc32(data);
      const packed = await deflate(data), method = packed && packed.length < data.length ? 8 : 0, body = method ? packed : data;
      const head = [0x50, 0x4b, 3, 4, ...u16(20), ...u16(0x0800), ...u16(method), ...u16(0), ...u16(0x21), ...u32(crc), ...u32(body.length), ...u32(data.length), ...u16(name.length), ...u16(0)];
      parts.push(new Uint8Array(head), name, body);
      central.push(new Uint8Array([0x50, 0x4b, 1, 2, ...u16(20), ...u16(20), ...u16(0x0800), ...u16(method), ...u16(0), ...u16(0x21), ...u32(crc), ...u32(body.length), ...u32(data.length), ...u16(name.length), ...u16(0), ...u16(0), ...u16(0), ...u16(0), ...u32(0), ...u32(offset)]), name);
      offset += head.length + name.length + body.length;
    }
    const size = central.reduce((n, p) => n + p.length, 0);
    const end = new Uint8Array([0x50, 0x4b, 5, 6, 0, 0, 0, 0, ...u16(files.length), ...u16(files.length), ...u32(size), ...u32(offset), 0, 0]);
    const all = [...parts, ...central, end], out = new Uint8Array(all.reduce((n, p) => n + p.length, 0)); let o = 0;
    for (const p of all) { out.set(p, o); o += p.length; }
    return out;
  }
  const cap = v => { const s = String(v); return s.length > 32760 ? s.slice(0, 32759) + '…' : s; };
  const esc = v => cap(v).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g, '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const col = i => { let s = ''; i++; while (i > 0) { const m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); } return s; };
  const serial = iso => Date.UTC(+iso.slice(0, 4), +iso.slice(5, 7) - 1, +iso.slice(8, 10)) / 86400000 + 25569;
  const ISO = /^\d{4}-\d{2}-\d{2}$/;
  const STYLES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="2"><numFmt numFmtId="164" formatCode="dd-mmm-yyyy"/><numFmt numFmtId="165" formatCode="0.00"/></numFmts><fonts count="3"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF103128"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFE7F2EE"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="7"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="0" fontId="2" fillId="3" borderId="0" xfId="0" applyFont="1" applyFill="1"/><xf numFmtId="165" fontId="2" fillId="3" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1"/><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`;
  function cell(ref, v, type, bold) {
    if (v === '' || v == null) return bold ? `<c r="${ref}" s="4"/>` : '';
    if (type === 'date' && ISO.test(v)) return `<c r="${ref}" s="2"><v>${serial(v)}</v></c>`;
    if ((type === 'number' || type === 'hours') && typeof v === 'number' && Number.isFinite(v)) return `<c r="${ref}" s="${bold ? 5 : type === 'hours' ? 3 : 0}"><v>${v}</v></c>`;
    return `<c r="${ref}" t="inlineStr" s="${bold ? 4 : type === 'long' ? 6 : 0}"><is><t xml:space="preserve">${esc(v)}</t></is></c>`;
  }
  function sheetXml(sh) {
    const cols = sh.columns, n = sh.rows.length;
    const out = [`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetViews><sheetView workbookViewId="0"><pane ${sh.freezeCols ? `xSplit="${sh.freezeCols}" ` : ''}ySplit="1" topLeftCell="${col(sh.freezeCols || 0)}2" activePane="${sh.freezeCols ? 'bottomRight' : 'bottomLeft'}" state="frozen"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/><cols>`];
    cols.forEach((c, i) => out.push(`<col min="${i + 1}" max="${i + 1}" width="${Math.max(6, Math.min(80, c.width || 14))}" customWidth="1"/>`));
    out.push('</cols><sheetData><row r="1">');
    cols.forEach((c, i) => out.push(`<c r="${col(i)}1" t="inlineStr" s="1"><is><t xml:space="preserve">${esc(c.label)}</t></is></c>`));
    out.push('</row>');
    for (let r = 0; r < n; r++) {
      const row = sh.rows[r], bold = sh.boldRows?.has(r); let s = `<row r="${r + 2}">`;
      for (let i = 0; i < cols.length; i++) s += cell(col(i) + (r + 2), row[i], cols[i].type, bold);
      out.push(s + '</row>');
    }
    out.push('</sheetData>');
    if (cols.length && n && !sh.noFilter) out.push(`<autoFilter ref="A1:${col(cols.length - 1)}${n + 1}"/>`);
    out.push('<pageMargins left="0.5" right="0.5" top="0.6" bottom="0.6" header="0.3" footer="0.3"/></worksheet>');
    return out.join('');
  }
  const safeName = (n, used) => { let b = String(n || 'Sheet').replace(/[\[\]:*?\/\\]/g, ' ').trim().slice(0, 31) || 'Sheet', x = b, i = 2; while (used.has(x.toLowerCase())) x = b.slice(0, 28) + ' ' + i++; used.add(x.toLowerCase()); return x; };
  async function build(sheets) {
    const used = new Set(), names = sheets.map(s => safeName(s.name, used));
    const files = [
      { name: '[Content_Types].xml', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>${sheets.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('')}</Types>` },
      { name: '_rels/.rels', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>` },
      { name: 'xl/workbook.xml', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><bookViews><workbookView/></bookViews><sheets>${names.map((n, i) => `<sheet name="${esc(n)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('')}</sheets></workbook>` },
      { name: 'xl/_rels/workbook.xml.rels', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${sheets.map((_, i) => `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('')}<Relationship Id="rId${sheets.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>` },
      { name: 'xl/styles.xml', data: STYLES },
      ...sheets.map((s, i) => ({ name: `xl/worksheets/sheet${i + 1}.xml`, data: sheetXml(s) }))
    ];
    return await zip(files);
  }
  function base64(bytes) { let s = ''; for (let i = 0; i < bytes.length; i += 0x8000) s += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000)); return btoa(s); }
  return { build, base64 };
})();

const TimesheetReports = (() => {
  const text = v => String(v ?? '').trim(), norm = v => text(v).toLowerCase();
  const html = v => String(v ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const round = n => Math.round((n || 0) * 100) / 100;
  const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'], DAYS = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
  const ISO = /^\d{4}-\d{2}-\d{2}$/;
  const utc = iso => new Date(iso + 'T00:00:00Z');
  const isoOf = d => d.getUTCFullYear() + '-' + String(d.getUTCMonth() + 1).padStart(2, '0') + '-' + String(d.getUTCDate()).padStart(2, '0');
  const weekOf = iso => { const d = utc(iso), k = (d.getUTCDay() + 6) % 7; d.setUTCDate(d.getUTCDate() - k); return isoOf(d); };
  const monthLabel = m => /^\d{4}-\d{2}$/.test(m) ? MONTHS[+m.slice(5, 7) - 1] + '-' + m.slice(0, 4) : m;
  const dayLabel = iso => iso.slice(8, 10) + ' ' + DAYS[utc(iso).getUTCDay()];
  const dm = iso => ISO.test(iso) ? iso.slice(8, 10) + '-' + MONTHS[+iso.slice(5, 7) - 1] : iso;
  const lastDay = m => { const [y, n] = m.split('-').map(Number); return m + '-' + String(new Date(Date.UTC(y, n, 0)).getUTCDate()).padStart(2, '0'); };

  // V2.0 Single-Sheet Column Catalogues
  const DETAIL = [
    ['entry_id', 'Entry ID', 'text', 11, e => e.entry_id],
    ['date', 'Date', 'date', 12, e => e.date || e.date_raw],
    ['day', 'Day', 'text', 6, e => ISO.test(e.date) ? DAYS[utc(e.date).getUTCDay()] : ''],
    ['month', 'Month', 'text', 10, e => monthLabel(e.month)],
    ['client', 'Client', 'text', 15, e => e.client],
    ['ticket', 'Ticket Number', 'text', 13, e => e.ticket],
    ['title', 'Ticket Title', 'long', 30, e => e.title],
    ['module', 'Module', 'text', 14, e => e.module],
    ['description', 'Work Description', 'long', 42, e => e.description],
    ['from_time', 'From Time', 'text', 10, e => e.from_time],
    ['to_time', 'To Time', 'text', 10, e => e.to_time],
    ['hours', 'Effort Hours', 'hours', 11, e => e.hours_logged ? e.hours : ''],
    ['status', 'Status', 'text', 14, e => e.status || ''],
    ['remark', 'Remark', 'long', 24, e => e.remark]
  ].map(([key, label, type, width, get]) => ({ key, label, type, width, get }));
  const DETAIL_DEFAULT = ['entry_id', 'date', 'day', 'client', 'ticket', 'title', 'module', 'description', 'from_time', 'to_time', 'hours', 'status', 'remark'];

  const EFF = [
    ['ticket', 'Ticket Number', 'text', 13, g => g.ticket],
    ['title', 'Ticket Title', 'long', 32, g => g.title],
    ['client', 'Client', 'text', 15, g => g.client],
    ['module', 'Module', 'text', 14, g => g.module],
    ['days', 'Days worked', 'number', 10, g => g.days.size],
    ['entries', 'Entries', 'number', 9, g => g.entries],
    ['first', 'First day in period', 'date', 12, g => g.first],
    ['last', 'Last day in period', 'date', 12, g => g.last],
    ['hours', 'Effort hours', 'hours', 11, g => round(g.hours)],
    ['status', 'Status', 'text', 14, g => g.latestStatus || [...g.statuses].join(' / ') || ''],
    ['entry_ids', 'Entry IDs', 'text', 20, g => g.entryIds.join(', ')],
    ['notes', 'Daily work notes', 'long', 58, g => { const s = g.notes.join('\n'); return s.length > 32000 ? s.slice(0, 32000) + '…' : s; }]
  ].map(([key, label, type, width, get]) => ({ key, label, type, width, get }));
  const EFF_DEFAULT = ['ticket', 'title', 'client', 'module', 'days', 'entries', 'first', 'last', 'hours', 'status', 'notes'];

  const GROUPS = {
    client: { label: 'Client', get: e => e.client || 'Default' },
    month: { label: 'Month', get: e => e.month || '', type: 'month' },
    week: { label: 'Week starting', get: e => ISO.test(e.date) ? weekOf(e.date) : '', type: 'date' },
    date: { label: 'Date', get: e => e.date || e.date_raw, type: 'date' },
    day: { label: 'Day of week', get: e => ISO.test(e.date) ? DAYS[utc(e.date).getUTCDay()] : '' },
    ticket: { label: 'Ticket Number', get: e => e.ticket || 'UNASSIGNED' },
    title: { label: 'Ticket Title', get: e => e.title || '(No title)', type: 'long', width: 32 },
    module: { label: 'Module', get: e => e.module || 'General' },
    status: { label: 'Status', get: e => e.status || 'In Progress' },
    remark: { label: 'Remark', get: e => e.remark || '—', width: 24 }
  };
  const MEASURES = {
    hours: 'Effort hours',
    tickets: 'Tickets worked',
    days: 'Days worked',
    entries: 'Entries',
    avg_day: 'Avg hours / day worked',
    completed: 'Completed entries',
    first: 'First date',
    last: 'Last date',
    notes: 'Daily work notes'
  };

  function bounds(o, today) {
    today = today || isoOf(new Date());
    if (o.period === 'all') return ['', ''];
    if (o.period === 'range') return [o.from || '', o.to || ''];
    if (o.period === 'months') { const f = o.fromMonth || today.slice(0, 7), t = o.toMonth || f; return [f + '-01', lastDay(t)]; }
    const m = o.month || today.slice(0, 7);
    return [m + '-01', lastDay(m)];
  }

  let idxSrc = null, idxList = [];
  function byDate(entries) {
    if (idxSrc !== entries) {
      idxSrc = entries;
      idxList = entries.slice().sort((a, c) => (a.date || '').localeCompare(c.date || '') || (a.sheet_row || 0) - (c.sheet_row || 0));
    }
    return idxList;
  }
  const firstAt = (list, d, after) => {
    let lo = 0, hi = list.length;
    while (lo < hi) { const m = (lo + hi) >> 1, v = list[m].date || ''; if (after ? v <= d : v < d) lo = m + 1; else hi = m; }
    return lo;
  };

  function scope(data, o) {
    const b = bounds(o, data.today), q = norm(o.search);
    const client = norm(o.client), module = norm(o.module), status = norm(o.status);
    const list = byDate(data.entries || []);
    const start = b[0] ? firstAt(list, b[0], false) : 0;
    const end = b[1] ? firstAt(list, b[1], true) : list.length;
    const acts = [];
    for (let i = start; i < end; i++) {
      const e = list[i];
      if ((b[0] || b[1]) && !e.date) continue;
      if (client && norm(e.client) !== client) continue;
      if (module && norm(e.module) !== module) continue;
      if (status && norm(e.status) !== status) continue;
      if (o.onlyHours && !(e.hours > 0)) continue;
      if (q && !norm([e.entry_id, e.date_raw, e.client, e.ticket, e.title, e.module, e.description, e.status, e.remark].join(' ')).includes(q)) continue;
      acts.push(e);
    }
    return { b, acts };
  }

  function periodText(o, b) {
    if (o.period === 'all') return 'All time';
    const m = o.period === 'month' ? monthLabel(b[0].slice(0, 7)) : o.period === 'months' ? monthLabel(b[0].slice(0, 7)) + ' to ' + monthLabel(b[1].slice(0, 7)) : '';
    return (m ? m + ' (' : '') + (b[0] || 'start') + ' to ' + (b[1] || 'today') + (m ? ')' : '');
  }

  function detail(o, sc) {
    const order = o.columns?.length ? o.columns : DETAIL_DEFAULT;
    const cols = DETAIL.filter(c => order.includes(c.key)).sort((a, c) => order.indexOf(a.key) - order.indexOf(c.key));
    const rows = sc.acts.map(e => cols.map(c => c.get(e)));
    const hi = cols.findIndex(c => c.key === 'hours'), bold = new Set();
    if (hi >= 0 && rows.length) {
      const t = cols.map(() => ''); if (hi > 0) t[0] = `Total (${rows.length} entries)`;
      t[hi] = round(sc.acts.reduce((n, e) => n + (e.hours || 0), 0));
      rows.push(t); bold.add(rows.length - 1);
    }
    return { name: 'Daily Entries', columns: cols.map(({ label, type, width }) => ({ label, type, width })), rows, boldRows: bold };
  }

  function effort(o, sc) {
    const order = o.effortColumns?.length ? o.effortColumns : EFF_DEFAULT;
    const byModule = o.groupEffortBy === 'module';
    const cols = EFF.filter(c => order.includes(c.key)).sort((a, c) => order.indexOf(a.key) - order.indexOf(c.key));
    const map = new Map();
    for (const e of sc.acts) {
      const k = byModule ? norm(e.module || 'General') : norm(e.ticket || 'UNASSIGNED');
      let g = map.get(k);
      if (!g) {
        map.set(k, g = {
          ticket: byModule ? (e.module || 'General') : (e.ticket || 'UNASSIGNED'),
          title: byModule ? '' : (e.title || ''),
          titlesSet: new Set(),
          client: e.client || '',
          module: e.module || '',
          days: new Set(),
          entries: 0,
          first: '',
          last: '',
          hours: 0,
          statuses: new Set(),
          latestStatus: '',
          entryIds: [],
          notes: []
        });
      }
      if (byModule && e.ticket) g.titlesSet.add(`${e.ticket}${e.title ? ' ' + e.title : ''}`);
      else if (e.title) g.title = e.title;
      if (e.client) g.client = e.client;
      if (e.module) g.module = e.module;
      g.hours += e.hours || 0;
      g.entries++;
      if (e.entry_id) g.entryIds.push(e.entry_id);
      if (e.date && e.hours > 0) g.days.add(e.date);
      if (e.date && (!g.first || e.date < g.first)) g.first = e.date;
      if (e.date && e.date >= g.last) { g.last = e.date; if (e.status) g.latestStatus = e.status; }
      if (e.status) g.statuses.add(e.status);
      const detailText = [byModule ? e.ticket : '', e.description, e.remark ? `[${e.remark}]` : ''].filter(Boolean).join(' — ');
      if (detailText) g.notes.push(`${dm(e.date || e.date_raw)}${e.hours ? ` (${round(e.hours)} h)` : ''}: ${detailText}`);
    }
    const list = [...map.values()].map(g => {
      if (byModule) g.title = [...g.titlesSet].join(' / ');
      return g;
    }).sort((a, c) => a.ticket.localeCompare(c.ticket, undefined, { numeric: true }));
    const rows = list.map(g => cols.map(c => c.get(g) ?? ''));
    const bold = new Set();
    if (rows.length) {
      const r = cols.map(() => '');
      if (!['hours', 'entries', 'days'].includes(cols[0]?.key)) r[0] = `Total (${list.length} ${byModule ? 'modules' : 'tickets'})`;
      const allDays = new Set(sc.acts.filter(e => e.date && e.hours > 0).map(e => e.date));
      cols.forEach((c, i) => {
        if (c.key === 'hours') r[i] = round(list.reduce((n, g) => n + g.hours, 0));
        if (c.key === 'entries') r[i] = list.reduce((n, g) => n + g.entries, 0);
        if (c.key === 'days') r[i] = allDays.size;
      });
      rows.push(r); bold.add(rows.length - 1);
    }
    return { name: 'Ticket Effort Summary', columns: cols.map(({ label, type, width }) => ({ label, type, width })), rows, boldRows: bold };
  }

  function summary(o, sc) {
    const keys = (o.groups || ['month']).filter((g, i, a) => GROUPS[g] && a.indexOf(g) === i);
    if (!keys.length) keys.push('month');
    const fns = keys.map(k => GROUPS[k]);
    const ms = (o.measures?.length ? o.measures : ['hours', 'tickets', 'days', 'entries', 'avg_day']).filter(m => MEASURES[m]);
    const withNotes = ms.includes('notes');
    const map = new Map();
    for (const e of sc.acts) {
      const parts = fns.map(g => g.get(e));
      const id = parts.map(v => norm(v)).join('\u0001');
      let m = map.get(id);
      if (!m) map.set(id, m = { parts, hours: 0, entries: 0, completed: 0, days: new Set(), tickets: new Set(), first: '', last: '', notes: withNotes ? [] : null });
      m.hours += e.hours || 0; m.entries++;
      if (e.status_state === 'Done') m.completed++;
      if (e.date && e.hours > 0) m.days.add(e.date);
      if (e.ticket) m.tickets.add(norm(e.ticket));
      if (e.date && (!m.first || e.date < m.first)) m.first = e.date;
      if (e.date && e.date > m.last) m.last = e.date;
      if (withNotes) {
        const txt = [e.ticket, e.description].filter(Boolean).join(' — ');
        if (txt) m.notes.push(`${dm(e.date || e.date_raw)}${e.hours ? ` (${round(e.hours)} h)` : ''}: ${txt}`);
      }
    }
    const val = (g, m, tot = false) =>
      m === 'hours' ? round(g.hours)
      : m === 'tickets' ? g.tickets.size
      : m === 'days' ? g.days.size
      : m === 'entries' ? g.entries
      : m === 'completed' ? g.completed
      : m === 'avg_day' ? (g.days.size ? round(g.hours / g.days.size) : '')
      : tot ? ''
      : m === 'first' ? g.first
      : m === 'last' ? g.last
      : (() => { const s = (g.notes || []).join('\n'); return s.length > 32000 ? s.slice(0, 32000) + '…' : s; })();

    const groups = [...map.values()].sort((a, c) => {
      for (let i = 0; i < keys.length; i++) {
        const x = norm(a.parts[i]), y = norm(c.parts[i]);
        if (x !== y) return x.localeCompare(y, undefined, { numeric: true });
      }
      return 0;
    });
    const cols = keys.map(k => ({ label: GROUPS[k].label, type: GROUPS[k].type === 'date' ? 'date' : GROUPS[k].type === 'long' ? 'long' : 'text', width: GROUPS[k].width || 16 }));
    ms.forEach(m => cols.push({ label: MEASURES[m], type: m === 'hours' || m === 'avg_day' ? 'hours' : m === 'first' || m === 'last' ? 'date' : m === 'notes' ? 'long' : 'number', width: m === 'notes' ? 55 : 13 }));
    const fmtPart = (k, v) => GROUPS[k].type === 'month' && /^\d{4}-\d{2}$/.test(v) ? monthLabel(v) : v;
    const rows = groups.map(g => [...keys.map((k, i) => fmtPart(k, g.parts[i])), ...ms.map(m => val(g, m, false))]);
    const bold = new Set();
    if (rows.length) {
      const all = { hours: 0, entries: 0, completed: 0, days: new Set(), tickets: new Set() };
      for (const e of sc.acts) {
        all.hours += e.hours || 0; all.entries++;
        if (e.status_state === 'Done') all.completed++;
        if (e.date && e.hours > 0) all.days.add(e.date);
        if (e.ticket) all.tickets.add(norm(e.ticket));
      }
      const r = cols.map(() => ''); r[0] = 'Total';
      ms.forEach((m, i) => r[cols.length - ms.length + i] = val(all, m, true));
      rows.push(r); bold.add(rows.length - 1);
    }
    return { name: 'Summary', columns: cols, rows, boldRows: bold };
  }

  function timesheet(o, sc) {
    let mode = o.columnsBy || 'day';
    const dated = sc.acts.filter(e => ISO.test(e.date));
    let start = sc.b[0] || dated[0]?.date, end = sc.b[1] || dated[dated.length - 1]?.date;
    let note = '';
    const keys = [];
    if (start && end && start <= end) {
      const days = Math.round((utc(end) - utc(start)) / 86400000) + 1;
      if (mode === 'day' && days > 93) { mode = 'week'; note = 'More than 93 days selected, switched columns to weeks.'; }
      if (mode === 'day') { for (let d = utc(start); isoOf(d) <= end; d.setUTCDate(d.getUTCDate() + 1)) keys.push(isoOf(d)); }
      else if (mode === 'week') { for (let d = utc(weekOf(start)); isoOf(d) <= end; d.setUTCDate(d.getUTCDate() + 7)) keys.push(isoOf(d)); }
      else { for (let d = new Date(Date.UTC(+start.slice(0, 4), +start.slice(5, 7) - 1, 1)); isoOf(d).slice(0, 7) <= end.slice(0, 7); d.setUTCMonth(d.getUTCMonth() + 1)) keys.push(isoOf(d).slice(0, 7)); }
    }
    const pos = new Map(keys.map((k, i) => [k, i]));
    const by = o.rowsBy || 'ticket';
    const leadLabel = by === 'module' ? 'Module' : by === 'month' ? 'Month' : 'Ticket';
    const groups = new Map();
    for (const e of dated) {
      if (!(e.hours > 0)) continue;
      const ck = mode === 'day' ? e.date : mode === 'week' ? weekOf(e.date) : e.date.slice(0, 7);
      if (!pos.has(ck)) continue;
      const rl = by === 'module' ? (e.module || 'General') : by === 'month' ? monthLabel(e.month) : `${e.ticket}${e.title ? ' — ' + e.title : ''}`;
      const id = by === 'ticket' ? norm(e.ticket) : norm(rl);
      if (!groups.has(id)) groups.set(id, { sortKey: by === 'ticket' ? e.ticket : rl, label: rl, cells: new Array(keys.length).fill(0) });
      groups.get(id).cells[pos.get(ck)] += e.hours;
    }
    const list = [...groups.values()].sort((a, c) => a.sortKey.localeCompare(c.sortKey, undefined, { numeric: true }));
    const head = keys.map(k => ({ label: mode === 'day' ? dayLabel(k) : mode === 'week' ? 'Wk ' + dm(k) : monthLabel(k), type: 'hours', width: mode === 'day' ? 7.5 : 10 }));
    const rows = list.map(g => [g.label, ...g.cells.map(v => v ? round(v) : ''), round(g.cells.reduce((n, v) => n + v, 0))]);
    const bold = new Set();
    if (rows.length) {
      const tot = keys.map((_, i) => round(list.reduce((n, g) => n + g.cells[i], 0)));
      rows.push(['Total', ...tot.map(v => v || ''), round(tot.reduce((n, v) => n + v, 0))]);
      bold.add(rows.length - 1);
    }
    return { name: 'Timesheet Matrix', columns: [{ label: leadLabel, type: 'text', width: by === 'ticket' ? 38 : 20 }, ...head, { label: 'Total hours', type: 'hours', width: 11 }], rows, boldRows: bold, freezeCols: 1, note };
  }

  const REPORTS = {
    effort: { label: 'Ticket effort summary (1 single row per ticket)' },
    summary: { label: 'Dynamic summary – choose any group fields & totals' },
    timesheet: { label: 'Timesheet matrix – hours by day / week / month' },
    detail: { label: 'Daily entries log (one row per daily entry)' }
  };

  const STANDARD = [
    { key: 'ticket_effort', label: 'Ticket effort summary', short: '1 row per RTC ticket · month hours · notes',
      desc: 'One single line per ticket worked in the selected month or range: Ticket Number (e.g. RTC001), Ticket Title, Client, Module, Days worked, Entries, First & Last day in period, Effort hours, Status, and Daily work notes. Counts ONLY effort logged inside the selected period — ready for manager submission.',
      o: () => ({ type: 'effort', effortColumns: EFF_DEFAULT, groupEffortBy: 'ticket' }) },
    { key: 'daily_log', label: 'Daily activity submission', short: 'Every daily row · From/To time, Hours, Status',
      desc: 'Every daily entry in chronological order extracted dynamically for the selected month or period (Entry ID, Date, Day, Client, Ticket Number, Ticket Title, Module, Work Description, From Time, To Time, Effort Hours, Status, Remark) with a bold Total Hours row.',
      o: () => ({ type: 'detail', columns: DETAIL_DEFAULT }) },
    { key: 'calendar_ts', label: 'Calendar timesheet · ticket by day', short: 'Tickets as rows · one column per day',
      desc: 'One line per ticket with a column for each calendar day of the month (switches to weeks above 93 days) plus row and column totals.',
      o: () => ({ type: 'timesheet', rowsBy: 'ticket', columnsBy: 'day' }) },
    { key: 'monthly_rollup', label: 'Month-over-month summary', short: 'Extracted per month from single sheet',
      desc: 'Dynamically extracts a monthly comparison from your single Daily Entries sheet: Month, Client, Effort hours, Tickets worked, Days worked, Entries, Avg hours per day worked, and Completed entries.',
      o: () => ({ type: 'summary', groups: ['month', 'client'], measures: ['hours', 'tickets', 'days', 'entries', 'avg_day', 'completed'] }) }
  ];

  function build(data, o, { preview = false } = {}) {
    const sc = scope(data, o);
    const main = o.type === 'effort' ? effort(o, sc) : o.type === 'summary' ? summary(o, sc) : o.type === 'timesheet' ? timesheet(o, sc) : detail(o, sc);
    const sheets = [main];
    if (o.includeSummary && !preview) {
      const s1 = summary({ groups: ['ticket', 'title'], measures: ['hours', 'days', 'entries'] }, sc); s1.name = 'By ticket';
      const s2 = summary({ groups: ['module'], measures: ['hours', 'tickets', 'days', 'entries'] }, sc); s2.name = 'By module';
      const s3 = summary({ groups: ['month'], measures: ['hours', 'tickets', 'days', 'entries', 'avg_day'] }, sc); s3.name = 'By month';
      sheets.push(s1, s2, s3);
    }
    const hours = round(sc.acts.reduce((n, e) => n + (e.hours || 0), 0));
    const uniqueTickets = new Set(sc.acts.map(e => norm(e.ticket))).size;
    sheets.push({
      name: 'Report info', noFilter: true,
      columns: [{ label: 'Item', type: 'text', width: 24 }, { label: 'Value', type: 'text', width: 58 }],
      rows: [
        ['Report', o.label || REPORTS[o.type]?.label || 'Activity report'],
        ['Period', periodText(o, sc.b)],
        ['Client filter', o.client || 'All clients'],
        ['Module filter', o.module || 'All modules'],
        ['Status filter', o.status || 'All statuses'],
        ['Tickets worked in period', String(uniqueTickets)],
        ['Daily entries in period', String(sc.acts.length)],
        ['Total effort hours', String(hours)],
        ['Generated', new Date().toLocaleString()]
      ]
    });
    return { sheets, main, acts: sc.acts.length, tickets: uniqueTickets, hours, note: main.note || '', sheetCount: 2 + (o.includeSummary ? 3 : 0) };
  }

  // UI Controller
  let api = null, mounted = false, timer = null, mode = 'standard', o = null, s = null, last = null;
  const $ = id => document.getElementById(id);
  const STORE = 'gsV2ReportPrefs', STD_STORE = 'gsV2ReportStd', MODE_STORE = 'gsV2ReportMode';
  const NEUTRAL = { client: '', module: '', status: '', search: '', columns: DETAIL_DEFAULT, effortColumns: EFF_DEFAULT, groupEffortBy: 'ticket', groups: ['month', 'ticket'], measures: ['hours', 'tickets', 'days', 'entries', 'avg_day'], rowsBy: 'ticket', columnsBy: 'day', includeSummary: false, onlyHours: false };
  const DEFAULTS = { ...NEUTRAL, type: 'effort', period: 'month', month: '', fromMonth: '', toMonth: '', from: '', to: '' };
  const STD_DEFAULTS = { report: 'ticket_effort', client: '', period: 'month', month: '', fromMonth: '', toMonth: '', from: '', to: '' };
  const CATALOG = { columns: [DETAIL, DETAIL_DEFAULT], effortColumns: [EFF, EFF_DEFAULT] };

  const loadJson = (k, def) => { try { return { ...def, ...JSON.parse(localStorage.getItem(k) || '{}') }; } catch { return { ...def }; } };
  const prevMonth = m => { let [y, n] = m.split('-').map(Number); if (!--n) { n = 12; y--; } return y + '-' + String(n).padStart(2, '0'); };
  function periodOf(st, today) {
    const m = (today || isoOf(new Date())).slice(0, 7);
    return { period: st.period || 'month', month: st.month || m, fromMonth: st.fromMonth || prevMonth(m), toMonth: st.toMonth || m, from: st.from || m + '-01', to: st.to || today };
  }
  const stdDef = () => STANDARD.find(r => r.key === s.report) || STANDARD[0];
  const periodFields = p => `<div class="field"><label for="${p}Period">Period</label><select id="${p}Period"><option value="month">One month</option><option value="months">From month – to month</option><option value="range">Date range</option><option value="all">All time</option></select></div>
    <div class="field" id="${p}MonthField"><label for="${p}Month">Month</label><input type="month" id="${p}Month"></div>
    <div class="field" id="${p}FromMonthField"><label for="${p}FromMonth">From month</label><input type="month" id="${p}FromMonth"></div>
    <div class="field" id="${p}ToMonthField"><label for="${p}ToMonth">To month</label><input type="month" id="${p}ToMonth"></div>
    <div class="field" id="${p}FromField"><label for="${p}From">From</label><input type="date" id="${p}From"></div>
    <div class="field" id="${p}ToField"><label for="${p}To">To</label><input type="date" id="${p}To"></div>`;

  function mount(config) {
    api = config;
    o = loadJson(STORE, DEFAULTS); if (!REPORTS[o.type]) o.type = 'effort';
    s = loadJson(STD_STORE, STD_DEFAULTS);
    try { mode = localStorage.getItem(MODE_STORE) === 'custom' ? 'custom' : 'standard'; } catch {}
    const sec = $('reports'); if (!sec) return;
    sec.innerHTML = `<style>
      #reports .rp-mode{display:inline-flex;border:1px solid var(--line-strong,#c7d7d0);border-radius:10px;overflow:hidden;margin:4px 0 14px;background:#fff}
      #reports .rp-mode button{border:0;border-radius:0;background:#fff;color:#103128;padding:8px 16px;font-weight:650;box-shadow:none}
      #reports .rp-mode button.on{background:#103128;color:#fff}
      #reports .rp-cards{display:grid;grid-template-columns:repeat(auto-fill,minmax(min(225px,100%),1fr));gap:8px;margin-bottom:10px}
      #reports .rp-card{display:flex;flex-direction:column;align-items:flex-start;gap:3px;text-align:left;background:#fff;color:inherit;border:1px solid var(--line,#d9e3df);border-radius:10px;padding:10px 12px;font-weight:400;box-shadow:none;cursor:pointer;transition:transform 160ms var(--ease-out),border-color 160ms var(--ease-out),background-color 160ms var(--ease-out)}
      #reports .rp-card b{font-size:13px;color:#103128}#reports .rp-card span{font-size:12px;color:#5a6d66}
      #reports .rp-card.on{border-color:#0f766e;background:#eef8f5;box-shadow:inset 0 0 0 1px #0f766e}
      #reports .rp-desc{font-size:12.5px;line-height:1.45;margin:0 0 12px;padding:9px 11px;background:#f5faf8;border-radius:8px;border:1px solid var(--line,#d9e3df)}
      #reports .rp-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(170px,100%),1fr));gap:10px}
      #reports .rp-opts{margin-top:12px;border:1px solid var(--line,#d9e3df);border-radius:10px;padding:12px;background:#f9fcfb}
      #reports .rp-checks{display:flex;flex-wrap:wrap;gap:6px}#reports .rp-checks label{display:inline-flex;align-items:center;gap:5px;border:1px solid #cfe0da;border-radius:999px;padding:4px 10px;font-size:12.5px;background:#fff;cursor:pointer;font-weight:500}
      #reports .rp-checks input{margin:0}#reports .rp-checks label.on{background:#e6f5f0;border-color:#0f766e;color:#0b4f4a}
      #reports .rp-ord{display:inline-grid;place-items:center;min-width:17px;height:17px;padding:0 4px;border-radius:999px;background:#103128;color:#fff;font-size:11px;font-weight:700}
      #reports .rp-bar{display:flex;flex-wrap:wrap;gap:8px;align-items:center;margin:14px 0 8px}#reports .rp-bar .muted{margin-right:auto}
      #reports .rp-preview{max-height:46vh;overflow:auto;border:1px solid var(--line,#d9e3df);border-radius:10px;background:#fff}#reports .rp-preview table{font-size:12.5px}
      #reports .rp-preview td,#reports .rp-preview th{white-space:nowrap;padding:7px 9px}#reports .rp-preview td.long{white-space:pre-line;min-width:210px;max-width:420px}#reports .rp-preview tr.tot td{font-weight:700;background:#ebf4f0}
      #reports h4{margin:0 0 8px;font-size:13px}</style>
    <div class="panel"><div class="heading"><div><h2>Reports &amp; Dynamic Monthly Excel Export</h2><p class="muted">All daily entries live in one unified sheet and are extracted dynamically by month or date range on demand. Fixed reports give ready-to-submit formats in one click; Dynamic report builder lets you assemble any custom view.</p></div></div>
    <div class="rp-mode" role="tablist"><button type="button" role="tab" data-mode="standard">Fixed reports</button><button type="button" role="tab" data-mode="custom">Dynamic report builder</button></div>
    <div id="rpStd">
      <div class="rp-cards" id="rpCards">${STANDARD.map(r => `<button type="button" class="rp-card" data-std="${r.key}"><b>${html(r.label)}</b><span>${html(r.short)}</span></button>`).join('')}</div>
      <p class="rp-desc" id="rpStdDesc"></p>
      <div class="rp-grid">
        <div class="field"><label for="rpSClient">Client</label><select id="rpSClient"></select></div>
        ${periodFields('rpS')}
      </div>
      <div class="rp-bar"><button type="button" class="secondary" id="rpCustomise" style="padding:5px 11px;font-size:12.5px">Open in Dynamic report builder →</button></div>
    </div>
    <div id="rpCustom">
      <div class="rp-grid">
        <div class="field"><label for="rpType">Report</label><select id="rpType">${Object.entries(REPORTS).map(([k, v]) => `<option value="${k}">${html(v.label)}</option>`).join('')}</select></div>
        <div class="field"><label for="rpClient">Client</label><select id="rpClient"></select></div>
        ${periodFields('rp')}
        <div class="field"><label for="rpModule">Module</label><select id="rpModule"></select></div>
        <div class="field"><label for="rpStatus">Status</label><select id="rpStatus"></select></div>
        <div class="field"><label for="rpSearch">Ticket / keyword</label><input id="rpSearch" placeholder="RTC001, title, description…"></div>
      </div>
      <div class="rp-opts" id="rpOpts"></div>
      <div class="rp-bar"><label style="display:inline-flex;gap:6px;align-items:center;font-size:13px"><input type="checkbox" id="rpOnlyHours"> Only rows with hours</label><label style="display:inline-flex;gap:6px;align-items:center;font-size:13px"><input type="checkbox" id="rpExtra"> Add extra summary sheets (by ticket, module, month)</label><button type="button" class="secondary" id="rpSave">Save as my default</button><button type="button" class="secondary" id="rpReset">Reset</button></div>
    </div>
    <div class="rp-bar"><span class="muted" id="rpCount"></span><button type="button" id="rpDownload">⬇ Download Excel (.xlsx)</button><span id="rpMsg" class="muted" role="status" aria-live="polite"></span></div>
    <h4>Preview <span class="muted" id="rpPreviewNote" style="font-weight:400"></span></h4><div class="rp-preview" id="rpPreview"></div></div>`;

    sec.addEventListener('change', onChange);
    sec.addEventListener('input', e => { if (e.target.matches('#rpSearch')) onChange(e); });
    sec.querySelector('.rp-mode').onclick = e => { const b = e.target.closest('[data-mode]'); if (!b || b.dataset.mode === mode) return; mode = b.dataset.mode; try { localStorage.setItem(MODE_STORE, mode); } catch {} msg(''); apply(); };
    $('rpCards').onclick = e => { const b = e.target.closest('[data-std]'); if (!b) return; s.report = b.dataset.std; if (s.report === 'monthly_rollup' && (!s.period || s.period === 'month')) s.period = 'all'; try { localStorage.setItem(STD_STORE, JSON.stringify(s)); } catch {} msg(''); apply(); };
    $('rpCustomise').onclick = () => { const def = stdDef(); o = { ...o, client: s.client || '', module: '', status: '', search: '', onlyHours: false, includeSummary: false, ...def.o(), period: s.period || 'month', month: s.month, fromMonth: s.fromMonth, toMonth: s.toMonth, from: s.from, to: s.to }; mode = 'custom'; try { localStorage.setItem(MODE_STORE, mode); } catch {} apply(); msg(`Copied "${def.label}" into the dynamic builder.`); };
    $('rpDownload').onclick = exportNow;
    $('rpSave').onclick = () => { try { localStorage.setItem(STORE, JSON.stringify(o)); msg('Saved as your default builder view.'); } catch {} };
    $('rpReset').onclick = () => { o = { ...DEFAULTS }; try { localStorage.removeItem(STORE); } catch {} apply(); };
    mounted = true;
  }

  function msg(t, err = false) { const el = $('rpMsg'); if (el) { el.textContent = t || ''; el.style.color = err ? '#a33b1f' : ''; } }
  const sel = (id, values, cur, ph) => { const el = $(id); if (!el) return; el.innerHTML = `<option value="">${html(ph)}</option>` + values.map(v => `<option${norm(v) === norm(cur) ? ' selected' : ''} value="${html(v)}">${html(v)}</option>`).join(''); };
  const checks = (name, list, chosen) => `<div class="rp-checks" data-checks="${name}">${list.map(([k, l]) => `<label class="${chosen.includes(k) ? 'on' : ''}"><input type="checkbox" value="${k}" ${chosen.includes(k) ? 'checked' : ''}>${html(l)}</label>`).join('')}</div>`;
  const groupChecks = chosen => `<div class="rp-checks" data-groups="1">${Object.entries(GROUPS).map(([k, v]) => { const i = chosen.indexOf(k); return `<label class="${i >= 0 ? 'on' : ''}"><input type="checkbox" value="${k}" ${i >= 0 ? 'checked' : ''}>${i >= 0 ? `<b class="rp-ord">${i + 1}</b>` : ''}${html(v.label)}</label>`; }).join('')}</div>`;
  const allDef = k => `<button type="button" class="secondary" data-all="${k}" style="padding:2px 8px;font-size:12px">All</button> <button type="button" class="secondary" data-def="${k}" style="padding:2px 8px;font-size:12px">Default</button>`;

  function opts() {
    if (o.type === 'effort') return `<div class="rp-grid" style="margin-bottom:10px"><div class="field"><label for="rpEffBy">Summarize one row per</label><select id="rpEffBy"><option value="ticket" ${o.groupEffortBy !== 'module' ? 'selected' : ''}>Ticket Number (e.g. RTC001)</option><option value="module" ${o.groupEffortBy === 'module' ? 'selected' : ''}>Module</option></select></div></div><h4>Columns ${allDef('effortColumns')}</h4>${checks('effortColumns', EFF.map(c => [c.key, c.label]), o.effortColumns)}`;
    if (o.type === 'timesheet') return `<div class="rp-grid"><div class="field"><label for="rpRows">Rows</label><select id="rpRows"><option value="ticket" ${o.rowsBy === 'ticket' ? 'selected' : ''}>Ticket (RTC### — Title)</option><option value="module" ${o.rowsBy === 'module' ? 'selected' : ''}>Module</option><option value="month" ${o.rowsBy === 'month' ? 'selected' : ''}>Month</option></select></div><div class="field"><label for="rpCols">Columns</label><select id="rpCols"><option value="day" ${o.columnsBy === 'day' ? 'selected' : ''}>Each day</option><option value="week" ${o.columnsBy === 'week' ? 'selected' : ''}>Each week</option><option value="month" ${o.columnsBy === 'month' ? 'selected' : ''}>Each month</option></select></div></div>`;
    if (o.type === 'summary') return `<p class="muted" style="margin:0 0 8px;font-size:12.5px">Click fields in the exact column order you want (1, 2, 3…), then select the totals or notes to display.</p><h4>Group rows by <button type="button" class="secondary" data-greset="def" style="padding:2px 8px;font-size:12px">Default</button> <button type="button" class="secondary" data-greset="clear" style="padding:2px 8px;font-size:12px">Clear</button></h4>${groupChecks(o.groups || [])}<h4 style="margin-top:10px">Show values</h4>${checks('measures', Object.entries(MEASURES), o.measures)}`;
    return `<h4>Columns ${allDef('columns')}</h4>${checks('columns', DETAIL.map(c => [c.key, c.label]), o.columns)}`;
  }

  function fillPeriod(p, st, today) {
    const v = periodOf(st, today);
    $(p + 'Period').value = v.period; $(p + 'Month').value = v.month; $(p + 'FromMonth').value = v.fromMonth; $(p + 'ToMonth').value = v.toMonth; $(p + 'From').value = v.from; $(p + 'To').value = v.to;
    $(p + 'MonthField').classList.toggle('hidden', v.period !== 'month');
    $(p + 'FromMonthField').classList.toggle('hidden', v.period !== 'months'); $(p + 'ToMonthField').classList.toggle('hidden', v.period !== 'months');
    $(p + 'FromField').classList.toggle('hidden', v.period !== 'range'); $(p + 'ToField').classList.toggle('hidden', v.period !== 'range');
  }

  function activeDefaultMonth(d) {
    if (d.months?.length) return d.months[d.months.length - 1].month;
    return (d.today || isoOf(new Date())).slice(0, 7);
  }

  function apply() {
    if (!mounted) return;
    const d = api.getData(), defM = activeDefaultMonth(d), today = d.today || isoOf(new Date());
    if (!s.month) s.month = defM;
    if (!o.month) o.month = defM;
    const clientNames = (d.clients || []).map(c => c.name);
    document.querySelectorAll('#reports [data-mode]').forEach(b => b.classList.toggle('on', b.dataset.mode === mode));
    $('rpStd').classList.toggle('hidden', mode !== 'standard');
    $('rpCustom').classList.toggle('hidden', mode !== 'custom');
    if (mode === 'standard') {
      const def = stdDef();
      document.querySelectorAll('#rpCards [data-std]').forEach(b => b.classList.toggle('on', b.dataset.std === def.key));
      $('rpStdDesc').innerHTML = '<b>Output:</b> ' + html(def.desc);
      sel('rpSClient', clientNames, s.client, 'All clients');
      fillPeriod('rpS', s, today);
    } else {
      $('rpType').value = o.type;
      sel('rpClient', clientNames, o.client, 'All clients');
      sel('rpModule', d.modules || [], o.module, 'All modules');
      sel('rpStatus', d.statuses || [], o.status, 'All statuses');
      $('rpSearch').value = o.search || '';
      $('rpExtra').checked = !!o.includeSummary;
      $('rpOnlyHours').checked = !!o.onlyHours;
      fillPeriod('rp', o, today);
      $('rpOpts').innerHTML = opts();
      $('rpOpts').querySelectorAll('[data-all],[data-def]').forEach(b => b.onclick = () => { const k = b.dataset.all || b.dataset.def, [cat, def] = CATALOG[k]; o[k] = b.dataset.all ? cat.map(c => c.key) : def.slice(); apply(); });
      $('rpOpts').querySelectorAll('[data-greset]').forEach(b => b.onclick = () => { o.groups = b.dataset.greset === 'def' ? ['month', 'ticket'] : []; apply(); });
    }
    preview();
  }

  function current() {
    const d = api.getData(), today = d.today || isoOf(new Date());
    if (mode === 'standard') {
      const def = stdDef();
      return { ...NEUTRAL, client: s.client || '', ...def.o(), ...periodOf(s, today), std: def.key, label: def.label };
    }
    return { ...o, ...periodOf(o, today) };
  }

  function onChange(e) {
    const t = e.target;
    if (t.closest('[data-groups]')) { const cur = (o.groups || []).filter(k => GROUPS[k]); o.groups = t.checked ? [...cur.filter(k => k !== t.value), t.value] : cur.filter(k => k !== t.value); t.closest('[data-groups]').outerHTML = groupChecks(o.groups); return schedule(); }
    if (t.closest('[data-checks]')) { const box = t.closest('[data-checks]'), k = box.dataset.checks; const order = (CATALOG[k]?.[0] || Object.keys(MEASURES).map(key => ({ key }))).map(c => c.key); o[k] = order.filter(x => box.querySelector(`input[value="${x}"]`)?.checked); t.closest('label').classList.toggle('on', t.checked); return schedule(); }
    const smap = { rpSClient: 'client', rpSPeriod: 'period', rpSMonth: 'month', rpSFromMonth: 'fromMonth', rpSToMonth: 'toMonth', rpSFrom: 'from', rpSTo: 'to' };
    if (smap[t.id]) { s[smap[t.id]] = t.value; try { localStorage.setItem(STD_STORE, JSON.stringify(s)); } catch {} if (t.id === 'rpSPeriod') return apply(); return schedule(); }
    const map = { rpType: 'type', rpClient: 'client', rpPeriod: 'period', rpMonth: 'month', rpFromMonth: 'fromMonth', rpToMonth: 'toMonth', rpFrom: 'from', rpTo: 'to', rpModule: 'module', rpStatus: 'status', rpSearch: 'search', rpRows: 'rowsBy', rpCols: 'columnsBy', rpEffBy: 'groupEffortBy' };
    if (map[t.id]) { o[map[t.id]] = t.value; if (['rpType', 'rpPeriod'].includes(t.id)) return apply(); return schedule(); }
    if (t.id === 'rpExtra') { o.includeSummary = t.checked; return schedule(); }
    if (t.id === 'rpOnlyHours') { o.onlyHours = t.checked; return schedule(); }
  }
  function schedule() { clearTimeout(timer); timer = setTimeout(preview, 150); }

  function problem(c) {
    if (c.period === 'range' && c.from && c.to && c.from > c.to) return '“From” must be on or before “To”.';
    if (c.period === 'months' && c.fromMonth > c.toMonth) return '“From month” must be on or before “To month”.';
    if (c.type === 'summary' && !(c.groups && c.groups.length)) return 'Select at least one group field.';
    if (c.type === 'summary' && !(c.measures && c.measures.length)) return 'Select at least one value to show.';
    if ((c.type === 'detail' && !c.columns.length) || (c.type === 'effort' && !c.effortColumns.length)) return 'Select at least one column.';
    return '';
  }

  const cellText = (v, col) => { if (col.type === 'date' && ISO.test(v)) return v.split('-').reverse().join('-'); const x = String(v ?? ''); return col.type === 'long' && x.length > 180 ? x.slice(0, 180) + '…' : x; };
  function preview() {
    if (!mounted || !$('rpPreview')) return;
    const c = current(), bad = problem(c);
    if (bad) { $('rpPreview').innerHTML = `<p class="empty">${html(bad)}</p>`; $('rpCount').textContent = ''; $('rpDownload').disabled = true; last = null; return; }
    last = build(api.getData(), c, { preview: true });
    const m = last.main, shown = m.rows.slice(0, 35);
    const row = (r, cls) => `<tr class="${cls}">${r.map((v, j) => `<td class="${m.columns[j]?.type === 'long' ? 'long' : ''}">${html(cellText(v, m.columns[j] || {}))}</td>`).join('')}</tr>`;
    $('rpCount').textContent = `${m.rows.length - (m.boldRows?.size || 0)} rows · ${last.tickets} tickets · ${last.acts} entries · ${last.hours} h`;
    $('rpPreviewNote').textContent = (m.rows.length > 35 ? `first 35 of ${m.rows.length} rows` : '') + (last.note ? ' · ' + last.note : '');
    $('rpPreview').innerHTML = m.rows.length ? `<table><thead><tr>${m.columns.map(x => `<th>${html(x.label)}</th>`).join('')}</tr></thead><tbody>${shown.map((r, i) => row(r, m.boldRows?.has(i) ? 'tot' : '')).join('')}${m.rows.length > 35 && m.boldRows?.has(m.rows.length - 1) ? row(m.rows[m.rows.length - 1], 'tot') : ''}</tbody></table>` : '<p class="empty">No daily entries found in this period.</p>';
    $('rpDownload').disabled = !m.rows.length;
  }

  async function exportNow() {
    preview(); if (!last) return;
    const c = current();
    try {
      msg('Building Excel file…');
      const full = build(api.getData(), c, { preview: false });
      const bytes = await TimesheetXlsx.build(full.sheets);
      const when = c.period === 'month' ? c.month : c.period === 'months' ? `${c.fromMonth}_to_${c.toMonth}` : c.period === 'range' ? `${c.from}_to_${c.to}` : 'All-time';
      const kind = { effort: 'Ticket-Effort', detail: 'Daily-Entries', timesheet: 'Ticket-Timesheet', summary: 'Summary' }[c.type] || 'Report';
      const clientSlug = c.client ? '-' + c.client.replace(/[^A-Za-z0-9]+/g, '') : '';
      const name = `Activity${clientSlug}-${kind}-${when}.xlsx`.replace(/-+/g, '-');
      await api.exportFile({ filename: name, base64: TimesheetXlsx.base64(bytes) });
      msg(`Downloaded ${name} (${Math.max(1, Math.round(bytes.length / 1024))} KB).`);
    } catch (e) { msg(e.message || String(e), true); }
  }

  function refresh() { if (mounted && !$('reports').classList.contains('hidden')) apply(); }
  return { mount, refresh, build, REPORTS, DETAIL, EFF, GROUPS, MEASURES, STANDARD };
})();

globalThis.TimesheetXlsx = TimesheetXlsx;
globalThis.TimesheetReports = TimesheetReports;
if (typeof module !== 'undefined') module.exports = { TimesheetXlsx, TimesheetReports };
