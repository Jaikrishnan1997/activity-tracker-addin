'use strict';
/* Google Sheets Timesheet Reports & Excel (.xlsx) Export Engine.
   Cleanly split into:
   1. Fixed reports (ready-made submission formats, zero clutter)
   2. Dynamic report builder (any fields, multi-field grouping in chosen order, filters, period) */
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
  const STYLES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="2"><numFmt numFmtId="164" formatCode="dd-mmm-yyyy"/><numFmt numFmtId="165" formatCode="0.00"/></numFmts><fonts count="3"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF17365D"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFE8EEF6"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="7"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="0" fontId="2" fillId="3" borderId="0" xfId="0" applyFont="1" applyFill="1"/><xf numFmtId="165" fontId="2" fillId="3" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1"/><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`;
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

  // Catalogues
  const DETAIL = [
    ['date', 'Date', 'date', 12, e => e.date || e.date_raw],
    ['day', 'Day', 'text', 6, e => ISO.test(e.date) ? DAYS[utc(e.date).getUTCDay()] : ''],
    ['month', 'Month', 'text', 10, e => monthLabel(e.month)],
    ['sheet', 'Sheet tab', 'text', 20, e => text(e.sheet_name)],
    ['topic', 'Program / topic', 'text', 18, e => e.topic],
    ['project', 'Project / task', 'long', 38, e => e.project],
    ['description', 'Description', 'long', 42, e => e.description],
    ['start_time', 'Start time', 'text', 11, e => e.start_time],
    ['end_time', 'End time', 'text', 11, e => e.end_time],
    ['hours', 'Effort hours', 'hours', 11, e => e.hours_logged ? e.hours : ''],
    ['status', 'Status', 'text', 13, e => e.status || ''],
    ['remark', 'Remark', 'long', 26, e => e.remark],
    ['sheet_row', 'Row #', 'number', 7, e => e.sheet_row]
  ].map(([key, label, type, width, get]) => ({ key, label, type, width, get }));
  const DETAIL_DEFAULT = ['date', 'day', 'project', 'description', 'start_time', 'end_time', 'hours', 'status', 'remark'];

  const EFF = [
    ['topic', 'Program / topic', 'text', 20, g => g.topic],
    ['project', 'Project / task', 'long', 38, g => g.projects.join(' / ')],
    ['days', 'Days worked', 'number', 10, g => g.days.size],
    ['entries', 'Entries', 'number', 9, g => g.entries],
    ['first', 'First day in period', 'date', 12, g => g.first],
    ['last', 'Last day in period', 'date', 12, g => g.last],
    ['hours', 'Effort hours', 'hours', 11, g => round(g.hours)],
    ['status', 'Status', 'text', 14, g => [...g.statuses].join(' / ') || ''],
    ['notes', 'Work notes & remarks', 'long', 58, g => { const s = g.notes.join('\n'); return s.length > 32000 ? s.slice(0, 32000) + '…' : s; }]
  ].map(([key, label, type, width, get]) => ({ key, label, type, width, get }));
  const EFF_DEFAULT = ['topic', 'project', 'days', 'entries', 'first', 'last', 'hours', 'status', 'notes'];

  const GROUPS = {
    month: { label: 'Month', get: e => e.month || '', type: 'month' },
    sheet: { label: 'Sheet tab', get: e => text(e.sheet_name) },
    week: { label: 'Week starting', get: e => ISO.test(e.date) ? weekOf(e.date) : '', type: 'date' },
    date: { label: 'Date', get: e => e.date || e.date_raw, type: 'date' },
    day: { label: 'Day of week', get: e => ISO.test(e.date) ? DAYS[utc(e.date).getUTCDay()] : '' },
    topic: { label: 'Program / topic', get: e => e.topic || 'General' },
    project: { label: 'Project / task', get: e => e.project || '(No project)', type: 'long', width: 36 },
    status: { label: 'Status', get: e => e.status || '(Not recorded)' },
    remark: { label: 'Remark', get: e => e.remark || '—', width: 24 }
  };
  const MEASURES = {
    hours: 'Effort hours',
    days: 'Days worked',
    entries: 'Entries',
    avg_day: 'Avg hours / day worked',
    completed: 'Completed entries',
    topics: 'Programs worked',
    first: 'First date',
    last: 'Last date',
    notes: 'Daily notes'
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
      idxList = entries.slice().sort((a, c) => (a.sort_date || '').localeCompare(c.sort_date || ''));
    }
    return idxList;
  }
  const firstAt = (list, d, after) => {
    let lo = 0, hi = list.length;
    while (lo < hi) { const m = (lo + hi) >> 1, v = list[m].sort_date || ''; if (after ? v <= d : v < d) lo = m + 1; else hi = m; }
    return lo;
  };

  function scope(data, o) {
    const b = bounds(o, data.today), q = norm(o.search), tabName = text(o.sheet), topic = norm(o.topic), status = norm(o.status);
    const list = byDate(data.entries || []);
    const start = b[0] ? firstAt(list, b[0], false) : 0;
    const end = b[1] ? firstAt(list, b[1], true) : list.length;
    const acts = [];
    for (let i = start; i < end; i++) {
      const e = list[i];
      if (tabName && text(e.sheet_name) !== tabName) continue;
      if (topic && norm(e.topic) !== topic) continue;
      if (status && (status === '(not recorded)' ? !!e.status : norm(e.status) !== status)) continue;
      if (o.onlyHours && !(e.hours > 0)) continue;
      if (q && !norm([e.date_raw, e.project, e.description, e.topic, e.status, e.remark].join(' ')).includes(q)) continue;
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
    return { name: 'Daily timesheet', columns: cols.map(({ label, type, width }) => ({ label, type, width })), rows, boldRows: bold };
  }

  function effort(o, sc) {
    const order = o.effortColumns?.length ? o.effortColumns : EFF_DEFAULT;
    const byExact = o.groupEffortBy === 'project';
    const cols = EFF.filter(c => order.includes(c.key)).sort((a, c) => order.indexOf(a.key) - order.indexOf(c.key));
    const map = new Map();
    for (const e of sc.acts) {
      const keyName = byExact ? (e.project || e.description || 'General') : (e.topic || 'General');
      const k = norm(keyName);
      let g = map.get(k);
      if (!g) map.set(k, g = { topic: e.topic || 'General', projectsSet: new Map(), projects: [], days: new Set(), entries: 0, first: '', last: '', hours: 0, statuses: new Set(), notes: [] });
      if (e.project && !g.projectsSet.has(norm(e.project))) g.projectsSet.set(norm(e.project), e.project);
      g.hours += e.hours || 0; g.entries++;
      if (e.date && e.hours > 0) g.days.add(e.date);
      if (e.date && (!g.first || e.date < g.first)) g.first = e.date;
      if (e.date && e.date > g.last) g.last = e.date;
      if (e.status) g.statuses.add(e.status);
      const detailText = [byExact ? '' : e.project, e.description, e.remark ? `[${e.remark}]` : ''].filter(Boolean).join(' — ');
      if (detailText) g.notes.push(`${dm(e.date || e.date_raw)}${e.hours ? ` (${round(e.hours)} h)` : ''}: ${detailText}`);
    }
    const list = [...map.values()].map(g => { g.projects = [...g.projectsSet.values()]; return g; }).sort((a, c) => c.hours - a.hours || a.topic.localeCompare(c.topic));
    const rows = list.map(g => cols.map(c => c.get(g) ?? ''));
    const bold = new Set();
    if (rows.length) {
      const r = cols.map(() => '');
      if (!['hours', 'entries', 'days'].includes(cols[0]?.key)) r[0] = `Total (${list.length} ${byExact ? 'tasks' : 'programs'})`;
      cols.forEach((c, i) => {
        if (c.key === 'hours') r[i] = round(list.reduce((n, g) => n + g.hours, 0));
        if (c.key === 'entries') r[i] = list.reduce((n, g) => n + g.entries, 0);
      });
      rows.push(r); bold.add(rows.length - 1);
    }
    return { name: 'Effort summary', columns: cols.map(({ label, type, width }) => ({ label, type, width })), rows, boldRows: bold };
  }

  function summary(o, sc) {
    const keys = (o.groups || ['month']).filter((g, i, a) => GROUPS[g] && a.indexOf(g) === i);
    if (!keys.length) keys.push('month');
    const fns = keys.map(k => GROUPS[k]);
    const ms = (o.measures?.length ? o.measures : ['hours', 'days', 'entries', 'avg_day']).filter(m => MEASURES[m]);
    const withNotes = ms.includes('notes');
    const map = new Map();
    for (const e of sc.acts) {
      const parts = fns.map(g => g.get(e));
      const id = parts.map(v => norm(v)).join('\u0001');
      let m = map.get(id);
      if (!m) map.set(id, m = { parts, hours: 0, entries: 0, completed: 0, days: new Set(), topics: new Set(), first: '', last: '', notes: withNotes ? [] : null });
      m.hours += e.hours || 0; m.entries++;
      if (e.status_state === 'Completed') m.completed++;
      if (e.date && e.hours > 0) m.days.add(e.date);
      if (e.topic) m.topics.add(norm(e.topic));
      if (e.date && (!m.first || e.date < m.first)) m.first = e.date;
      if (e.date && e.date > m.last) m.last = e.date;
      if (withNotes) {
        const txt = [e.project, e.description].filter(Boolean).join(' — ');
        if (txt) m.notes.push(`${dm(e.date || e.date_raw)}${e.hours ? ` (${round(e.hours)} h)` : ''}: ${txt}`);
      }
    }
    const val = (g, m, tot = false) => m === 'hours' ? round(g.hours) : m === 'days' ? g.days.size : m === 'entries' ? g.entries : m === 'completed' ? g.completed : m === 'topics' ? g.topics.size : m === 'avg_day' ? (g.days.size ? round(g.hours / g.days.size) : '') : tot ? '' : m === 'first' ? g.first : m === 'last' ? g.last : (() => { const s = (g.notes || []).join('\n'); return s.length > 32000 ? s.slice(0, 32000) + '…' : s; })();
    const groups = [...map.values()].sort((a, c) => { for (let i = 0; i < keys.length; i++) { const x = norm(a.parts[i]), y = norm(c.parts[i]); if (x !== y) return x.localeCompare(y, undefined, { numeric: true }); } return 0; });
    const cols = keys.map(k => ({ label: GROUPS[k].label, type: GROUPS[k].type === 'date' ? 'date' : GROUPS[k].type === 'long' ? 'long' : 'text', width: GROUPS[k].width || 16 }));
    ms.forEach(m => cols.push({ label: MEASURES[m], type: m === 'hours' || m === 'avg_day' ? 'hours' : m === 'first' || m === 'last' ? 'date' : m === 'notes' ? 'long' : 'number', width: m === 'notes' ? 55 : 13 }));
    const fmtPart = (k, v) => GROUPS[k].type === 'month' && /^\d{4}-\d{2}$/.test(v) ? monthLabel(v) : v;
    const rows = groups.map(g => [...keys.map((k, i) => fmtPart(k, g.parts[i])), ...ms.map(m => val(g, m, false))]);
    const bold = new Set();
    if (rows.length) {
      const all = { hours: 0, entries: 0, completed: 0, days: new Set(), topics: new Set() };
      for (const e of sc.acts) { all.hours += e.hours || 0; all.entries++; if (e.status_state === 'Completed') all.completed++; if (e.date && e.hours > 0) all.days.add(e.date); if (e.topic) all.topics.add(norm(e.topic)); }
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
    const by = o.rowsBy || 'topic';
    const leadLabel = by === 'project' ? 'Project / task' : by === 'month' ? 'Month' : 'Program / topic';
    const groups = new Map();
    for (const e of dated) {
      if (!(e.hours > 0)) continue;
      const ck = mode === 'day' ? e.date : mode === 'week' ? weekOf(e.date) : e.date.slice(0, 7);
      if (!pos.has(ck)) continue;
      const rl = by === 'project' ? (e.project || 'General') : by === 'month' ? monthLabel(e.month) : (e.topic || 'General');
      const id = norm(rl);
      if (!groups.has(id)) groups.set(id, { label: rl, cells: new Array(keys.length).fill(0) });
      groups.get(id).cells[pos.get(ck)] += e.hours;
    }
    const list = [...groups.values()].sort((a, c) => a.label.localeCompare(c.label));
    const head = keys.map(k => ({ label: mode === 'day' ? dayLabel(k) : mode === 'week' ? 'Wk ' + dm(k) : monthLabel(k), type: 'hours', width: mode === 'day' ? 7.5 : 10 }));
    const rows = list.map(g => [g.label, ...g.cells.map(v => v ? round(v) : ''), round(g.cells.reduce((n, v) => n + v, 0))]);
    const bold = new Set();
    if (rows.length) {
      const tot = keys.map((_, i) => round(list.reduce((n, g) => n + g.cells[i], 0)));
      rows.push(['Total', ...tot.map(v => v || ''), round(tot.reduce((n, v) => n + v, 0))]);
      bold.add(rows.length - 1);
    }
    return { name: 'Timesheet', columns: [{ label: leadLabel, type: 'text', width: by === 'project' ? 38 : 22 }, ...head, { label: 'Total hours', type: 'hours', width: 11 }], rows, boldRows: bold, freezeCols: 1, note };
  }

  const REPORTS = {
    effort: { label: 'Project / program effort summary (1 line per program)' },
    summary: { label: 'Dynamic summary – choose any group fields & totals' },
    timesheet: { label: 'Timesheet matrix – hours by day / week / month' },
    detail: { label: 'Daily timesheet log (one row per entry)' }
  };

  const STANDARD = [
    { key: 'project_effort', label: 'Program / task effort summary', short: 'One line per program · period hours · notes',
      desc: 'One line per program/topic worked in the period: Program / topic, Project / task, Days worked, Entries, First & Last day in period, Effort hours, Status, and combined Work notes. Counts ONLY hours logged inside the selected month or range — ready for reporting manager submission.',
      o: () => ({ type: 'effort', effortColumns: EFF_DEFAULT, groupEffortBy: 'topic' }) },
    { key: 'daily_log', label: 'Daily timesheet submission', short: 'Every entry · Date, Project, Start/End, Hours',
      desc: 'Every daily timesheet row in chronological order matching your 8-column Google Sheet layout (Date, Day, Project, Description, Start Time, End Time, Effort Hours, Status, Remark) with a bold Total Hours row.',
      o: () => ({ type: 'detail', columns: DETAIL_DEFAULT }) },
    { key: 'calendar_ts', label: 'Calendar timesheet · day by day', short: 'Programs as rows · one column per day',
      desc: 'One line per program/topic with a column for each calendar day of the month (switches to weeks above 93 days) plus row and column totals.',
      o: () => ({ type: 'timesheet', rowsBy: 'topic', columnsBy: 'day' }) },
    { key: 'monthly_rollup', label: 'Month-over-month summary', short: 'One row per month · hours, days, avg/day',
      desc: 'Compares months side-by-side: Month, Sheet tab, Effort hours, Days worked, Entries, Avg hours per day worked, Completed entries, and Programs worked.',
      o: () => ({ type: 'summary', groups: ['month', 'sheet'], measures: ['hours', 'days', 'entries', 'avg_day', 'completed', 'topics'] }) }
  ];

  function build(data, o, { preview = false } = {}) {
    const sc = scope(data, o);
    const main = o.type === 'effort' ? effort(o, sc) : o.type === 'summary' ? summary(o, sc) : o.type === 'timesheet' ? timesheet(o, sc) : detail(o, sc);
    const sheets = [main];
    if (o.includeSummary && !preview) {
      const s1 = summary({ groups: ['topic'], measures: ['hours', 'days', 'entries', 'avg_day'] }, sc); s1.name = 'By program';
      const s2 = summary({ groups: ['month'], measures: ['hours', 'days', 'entries', 'avg_day'] }, sc); s2.name = 'By month';
      const s3 = summary({ groups: ['date'], measures: ['hours', 'entries'] }, sc); s3.name = 'By date';
      sheets.push(s1, s2, s3);
    }
    const hours = round(sc.acts.reduce((n, e) => n + (e.hours || 0), 0));
    sheets.push({
      name: 'Report info', noFilter: true,
      columns: [{ label: 'Item', type: 'text', width: 24 }, { label: 'Value', type: 'text', width: 58 }],
      rows: [
        ['Report', o.label || REPORTS[o.type]?.label || 'Timesheet report'],
        ['Period', periodText(o, sc.b)],
        ['Sheet tab filter', o.sheet || 'All timesheet tabs'],
        ['Program / topic filter', o.topic || 'All'],
        ['Status filter', o.status || 'All'],
        ['Entries in scope', String(sc.acts.length)],
        ['Total effort hours', String(hours)],
        ['Generated', new Date().toLocaleString()]
      ]
    });
    return { sheets, main, acts: sc.acts.length, hours, note: main.note || '', sheetCount: 2 + (o.includeSummary ? 3 : 0) };
  }

  // UI Controller
  let api = null, mounted = false, timer = null, mode = 'standard', o = null, s = null, last = null;
  const $ = id => document.getElementById(id);
  const STORE = 'gsTsReportPrefs', STD_STORE = 'gsTsReportStd', MODE_STORE = 'gsTsReportMode';
  const NEUTRAL = { sheet: '', topic: '', status: '', search: '', columns: DETAIL_DEFAULT, effortColumns: EFF_DEFAULT, groupEffortBy: 'topic', groups: ['month', 'topic'], measures: ['hours', 'days', 'entries', 'avg_day'], rowsBy: 'topic', columnsBy: 'day', includeSummary: false, onlyHours: false };
  const DEFAULTS = { ...NEUTRAL, type: 'effort', period: 'month', month: '', fromMonth: '', toMonth: '', from: '', to: '' };
  const STD_DEFAULTS = { report: 'project_effort', period: 'month', month: '', fromMonth: '', toMonth: '', from: '', to: '' };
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
      #reports .rp-mode{display:inline-flex;border:1px solid #c9d6e6;border-radius:10px;overflow:hidden;margin:4px 0 14px;background:#fff}
      #reports .rp-mode button{border:0;border-radius:0;background:#fff;color:#17365d;padding:8px 16px;font-weight:650;box-shadow:none}
      #reports .rp-mode button.on{background:#17365d;color:#fff}
      #reports .rp-cards{display:grid;grid-template-columns:repeat(auto-fill,minmax(min(220px,100%),1fr));gap:8px;margin-bottom:10px}
      #reports .rp-card{display:flex;flex-direction:column;align-items:flex-start;gap:3px;text-align:left;background:#fff;color:inherit;border:1px solid #d6e0ec;border-radius:10px;padding:10px 12px;font-weight:400;box-shadow:none;cursor:pointer}
      #reports .rp-card b{font-size:13px;color:#17365d}#reports .rp-card span{font-size:12px;color:#5b6b7f}
      #reports .rp-card.on{border-color:#2463eb;background:#eef4fd;box-shadow:inset 0 0 0 1px #2463eb}
      #reports .rp-desc{font-size:12.5px;line-height:1.45;margin:0 0 12px;padding:8px 10px;background:#f6f9fd;border-radius:8px;border:1px solid var(--line)}
      #reports .rp-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(170px,100%),1fr));gap:10px}
      #reports .rp-opts{margin-top:12px;border:1px solid var(--line);border-radius:10px;padding:12px;background:#fafcff}
      #reports .rp-checks{display:flex;flex-wrap:wrap;gap:6px}#reports .rp-checks label{display:inline-flex;align-items:center;gap:5px;border:1px solid #d6e0ec;border-radius:999px;padding:4px 10px;font-size:12.5px;background:#fff;cursor:pointer;font-weight:500}
      #reports .rp-checks input{margin:0}#reports .rp-checks label.on{background:#e8f0fc;border-color:#9cb9e3}
      #reports .rp-ord{display:inline-grid;place-items:center;min-width:17px;height:17px;padding:0 4px;border-radius:999px;background:#17365d;color:#fff;font-size:11px;font-weight:700}
      #reports .rp-bar{display:flex;flex-wrap:wrap;gap:8px;align-items:center;margin:14px 0 8px}#reports .rp-bar .muted{margin-right:auto}
      #reports .rp-preview{max-height:46vh;overflow:auto;border:1px solid var(--line);border-radius:8px}#reports .rp-preview table{font-size:12.5px}
      #reports .rp-preview td,#reports .rp-preview th{white-space:nowrap;padding:6px 8px}#reports .rp-preview td.long{white-space:pre-line;min-width:210px;max-width:420px}#reports .rp-preview tr.tot td{font-weight:700;background:#eef3fa}
      #reports h4{margin:0 0 8px;font-size:13px}</style>
    <div class="panel"><div class="heading"><div><h2>Reports &amp; Excel export</h2><p class="muted">Fixed reports give ready-to-submit formats in one click. Dynamic report builder is a separate workspace where you pick any fields, multi-field grouping, period and filters yourself. Downloads a formatted .xlsx file; nothing overwrites your Google Sheet.</p></div></div>
    <div class="rp-mode" role="tablist"><button type="button" role="tab" data-mode="standard">Fixed reports</button><button type="button" role="tab" data-mode="custom">Dynamic report builder</button></div>
    <div id="rpStd">
      <div class="rp-cards" id="rpCards">${STANDARD.map(r => `<button type="button" class="rp-card" data-std="${r.key}"><b>${html(r.label)}</b><span>${html(r.short)}</span></button>`).join('')}</div>
      <p class="rp-desc" id="rpStdDesc"></p>
      <div class="rp-grid">${periodFields('rpS')}</div>
      <div class="rp-bar"><button type="button" class="secondary" id="rpCustomise" style="padding:4px 10px;font-size:12.5px">Open in Dynamic report builder →</button></div>
    </div>
    <div id="rpCustom">
      <div class="rp-grid">
        <div class="field"><label for="rpType">Report</label><select id="rpType">${Object.entries(REPORTS).map(([k, v]) => `<option value="${k}">${html(v.label)}</option>`).join('')}</select></div>
        ${periodFields('rp')}
        <div class="field"><label for="rpSheet">Sheet tab</label><select id="rpSheet"></select></div>
        <div class="field"><label for="rpTopic">Program / topic</label><select id="rpTopic"></select></div>
        <div class="field"><label for="rpStatus">Status</label><select id="rpStatus"></select></div>
        <div class="field"><label for="rpSearch">Keyword search</label><input id="rpSearch" placeholder="Project, description, remark…"></div>
      </div>
      <div class="rp-opts" id="rpOpts"></div>
      <div class="rp-bar"><label style="display:inline-flex;gap:6px;align-items:center;font-size:13px"><input type="checkbox" id="rpOnlyHours"> Only rows with hours</label><label style="display:inline-flex;gap:6px;align-items:center;font-size:13px"><input type="checkbox" id="rpExtra"> Add extra summary sheets (by program, month, date)</label><button type="button" class="secondary" id="rpSave">Save as my default</button><button type="button" class="secondary" id="rpReset">Reset</button></div>
    </div>
    <div class="rp-bar"><span class="muted" id="rpCount"></span><button type="button" id="rpDownload">⬇ Download Excel (.xlsx)</button><span id="rpMsg" class="muted" role="status" aria-live="polite"></span></div>
    <h4>Preview <span class="muted" id="rpPreviewNote" style="font-weight:400"></span></h4><div class="rp-preview" id="rpPreview"></div></div>`;

    sec.addEventListener('change', onChange);
    sec.addEventListener('input', e => { if (e.target.matches('#rpSearch')) onChange(e); });
    sec.querySelector('.rp-mode').onclick = e => { const b = e.target.closest('[data-mode]'); if (!b || b.dataset.mode === mode) return; mode = b.dataset.mode; try { localStorage.setItem(MODE_STORE, mode); } catch {} msg(''); apply(); };
    $('rpCards').onclick = e => { const b = e.target.closest('[data-std]'); if (!b) return; s.report = b.dataset.std; if (s.report === 'monthly_rollup' && (!s.period || s.period === 'month')) s.period = 'all'; try { localStorage.setItem(STD_STORE, JSON.stringify(s)); } catch {} msg(''); apply(); };
    $('rpCustomise').onclick = () => { const def = stdDef(); o = { ...o, sheet: '', topic: '', status: '', search: '', onlyHours: false, includeSummary: false, ...def.o(), period: s.period || 'month', month: s.month, fromMonth: s.fromMonth, toMonth: s.toMonth, from: s.from, to: s.to }; mode = 'custom'; try { localStorage.setItem(MODE_STORE, mode); } catch {} apply(); msg(`Copied "${def.label}" into the dynamic builder.`); };
    $('rpDownload').onclick = exportNow;
    $('rpSave').onclick = () => { try { localStorage.setItem(STORE, JSON.stringify(o)); msg('Saved as your default builder view.'); } catch {} };
    $('rpReset').onclick = () => { o = { ...DEFAULTS }; try { localStorage.removeItem(STORE); } catch {} apply(); };
    mounted = true;
  }

  function msg(t, err = false) { const el = $('rpMsg'); if (el) { el.textContent = t || ''; el.style.color = err ? '#a33b1f' : ''; } }
  const sel = (id, values, cur, ph) => { const el = $(id); el.innerHTML = `<option value="">${html(ph)}</option>` + values.map(v => `<option${norm(v) === norm(cur) ? ' selected' : ''} value="${html(v)}">${html(v)}</option>`).join(''); };
  const checks = (name, list, chosen) => `<div class="rp-checks" data-checks="${name}">${list.map(([k, l]) => `<label class="${chosen.includes(k) ? 'on' : ''}"><input type="checkbox" value="${k}" ${chosen.includes(k) ? 'checked' : ''}>${html(l)}</label>`).join('')}</div>`;
  const groupChecks = chosen => `<div class="rp-checks" data-groups="1">${Object.entries(GROUPS).map(([k, v]) => { const i = chosen.indexOf(k); return `<label class="${i >= 0 ? 'on' : ''}"><input type="checkbox" value="${k}" ${i >= 0 ? 'checked' : ''}>${i >= 0 ? `<b class="rp-ord">${i + 1}</b>` : ''}${html(v.label)}</label>`; }).join('')}</div>`;
  const allDef = k => `<button type="button" class="secondary" data-all="${k}" style="padding:2px 8px;font-size:12px">All</button> <button type="button" class="secondary" data-def="${k}" style="padding:2px 8px;font-size:12px">Default</button>`;

  function opts() {
    if (o.type === 'effort') return `<div class="rp-grid" style="margin-bottom:10px"><div class="field"><label for="rpEffBy">Summarize one row per</label><select id="rpEffBy"><option value="topic" ${o.groupEffortBy !== 'project' ? 'selected' : ''}>Program / topic (groups related tasks)</option><option value="project" ${o.groupEffortBy === 'project' ? 'selected' : ''}>Exact Project cell text</option></select></div></div><h4>Columns ${allDef('effortColumns')}</h4>${checks('effortColumns', EFF.map(c => [c.key, c.label]), o.effortColumns)}`;
    if (o.type === 'timesheet') return `<div class="rp-grid"><div class="field"><label for="rpRows">Rows</label><select id="rpRows"><option value="topic" ${o.rowsBy === 'topic' ? 'selected' : ''}>Program / topic</option><option value="project" ${o.rowsBy === 'project' ? 'selected' : ''}>Exact Project / task</option><option value="month" ${o.rowsBy === 'month' ? 'selected' : ''}>Month</option></select></div><div class="field"><label for="rpCols">Columns</label><select id="rpCols"><option value="day" ${o.columnsBy === 'day' ? 'selected' : ''}>Each day</option><option value="week" ${o.columnsBy === 'week' ? 'selected' : ''}>Each week</option><option value="month" ${o.columnsBy === 'month' ? 'selected' : ''}>Each month</option></select></div></div>`;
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
    if (d.tabs?.length) {
      for (let i = d.tabs.length - 1; i >= 0; i--) if (d.tabs[i].entries_count > 0 && d.tabs[i].month) return d.tabs[i].month;
      if (d.tabs[d.tabs.length - 1].month) return d.tabs[d.tabs.length - 1].month;
    }
    return (d.today || isoOf(new Date())).slice(0, 7);
  }

  function apply() {
    if (!mounted) return;
    const d = api.getData(), defM = activeDefaultMonth(d), today = d.today || isoOf(new Date());
    if (!s.month) s.month = defM;
    if (!o.month) o.month = defM;
    document.querySelectorAll('#reports [data-mode]').forEach(b => b.classList.toggle('on', b.dataset.mode === mode));
    $('rpStd').classList.toggle('hidden', mode !== 'standard');
    $('rpCustom').classList.toggle('hidden', mode !== 'custom');
    if (mode === 'standard') {
      const def = stdDef();
      document.querySelectorAll('#rpCards [data-std]').forEach(b => b.classList.toggle('on', b.dataset.std === def.key));
      $('rpStdDesc').innerHTML = '<b>Output:</b> ' + html(def.desc);
      fillPeriod('rpS', s, today);
    } else {
      $('rpType').value = o.type;
      sel('rpSheet', (d.tabs || []).map(t => text(t.sheet_name)), o.sheet, 'All timesheet tabs');
      sel('rpTopic', d.topics || [], o.topic, 'All programs / topics');
      sel('rpStatus', [...(d.statuses || []), '(Not recorded)'], o.status, 'All statuses');
      $('rpSearch').value = o.search || '';
      $('rpExtra').checked = !!o.includeSummary;
      $('rpOnlyHours').checked = !!o.onlyHours;
      fillPeriod('rp', o, today);
      $('rpOpts').innerHTML = opts();
      $('rpOpts').querySelectorAll('[data-all],[data-def]').forEach(b => b.onclick = () => { const k = b.dataset.all || b.dataset.def, [cat, def] = CATALOG[k]; o[k] = b.dataset.all ? cat.map(c => c.key) : def.slice(); apply(); });
      $('rpOpts').querySelectorAll('[data-greset]').forEach(b => b.onclick = () => { o.groups = b.dataset.greset === 'def' ? ['month', 'topic'] : []; apply(); });
    }
    preview();
  }

  function current() {
    const d = api.getData(), today = d.today || isoOf(new Date());
    if (mode === 'standard') {
      const def = stdDef();
      return { ...NEUTRAL, ...def.o(), ...periodOf(s, today), std: def.key, label: def.label };
    }
    return { ...o, ...periodOf(o, today) };
  }

  function onChange(e) {
    const t = e.target;
    if (t.closest('[data-groups]')) { const cur = (o.groups || []).filter(k => GROUPS[k]); o.groups = t.checked ? [...cur.filter(k => k !== t.value), t.value] : cur.filter(k => k !== t.value); t.closest('[data-groups]').outerHTML = groupChecks(o.groups); return schedule(); }
    if (t.closest('[data-checks]')) { const box = t.closest('[data-checks]'), k = box.dataset.checks; const order = (CATALOG[k]?.[0] || Object.keys(MEASURES).map(key => ({ key }))).map(c => c.key); o[k] = order.filter(x => box.querySelector(`input[value="${x}"]`)?.checked); t.closest('label').classList.toggle('on', t.checked); return schedule(); }
    const smap = { rpSPeriod: 'period', rpSMonth: 'month', rpSFromMonth: 'fromMonth', rpSToMonth: 'toMonth', rpSFrom: 'from', rpSTo: 'to' };
    if (smap[t.id]) { s[smap[t.id]] = t.value; try { localStorage.setItem(STD_STORE, JSON.stringify(s)); } catch {} if (t.id === 'rpSPeriod') return apply(); return schedule(); }
    const map = { rpType: 'type', rpPeriod: 'period', rpMonth: 'month', rpFromMonth: 'fromMonth', rpToMonth: 'toMonth', rpFrom: 'from', rpTo: 'to', rpSheet: 'sheet', rpTopic: 'topic', rpStatus: 'status', rpSearch: 'search', rpRows: 'rowsBy', rpCols: 'columnsBy', rpEffBy: 'groupEffortBy' };
    if (map[t.id]) { o[map[t.id]] = t.value; if (['rpType', 'rpPeriod'].includes(t.id)) return apply(); return schedule(); }
    if (t.id === 'rpExtra') { o.includeSummary = t.checked; return schedule(); }
    if (t.id === 'rpOnlyHours') { o.onlyHours = t.checked; return schedule(); }
  }
  function schedule() { clearTimeout(timer); timer = setTimeout(preview, 180); }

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
    const m = last.main, shown = m.rows.slice(0, 30);
    const row = (r, cls) => `<tr class="${cls}">${r.map((v, j) => `<td class="${m.columns[j]?.type === 'long' ? 'long' : ''}">${html(cellText(v, m.columns[j] || {}))}</td>`).join('')}</tr>`;
    $('rpCount').textContent = `${m.rows.length - (m.boldRows?.size || 0)} rows · ${last.acts} entries · ${last.hours} h · ${last.sheetCount} sheets`;
    $('rpPreviewNote').textContent = (m.rows.length > 30 ? `first 30 of ${m.rows.length} rows` : '') + (last.note ? ' · ' + last.note : '');
    $('rpPreview').innerHTML = m.rows.length ? `<table><thead><tr>${m.columns.map(x => `<th>${html(x.label)}</th>`).join('')}</tr></thead><tbody>${shown.map((r, i) => row(r, m.boldRows?.has(i) ? 'tot' : '')).join('')}${m.rows.length > 30 && m.boldRows?.has(m.rows.length - 1) ? row(m.rows[m.rows.length - 1], 'tot') : ''}</tbody></table>` : '<p class="empty">No timesheet entries for this selection.</p>';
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
      const kind = { effort: 'Program-Effort', detail: 'Daily-Timesheet', timesheet: 'Calendar-Timesheet', summary: 'Summary' }[c.type] || 'Report';
      const name = `Timesheet-${kind}-${when}.xlsx`.replace(/-+/g, '-');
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
