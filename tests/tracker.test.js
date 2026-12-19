'use strict';
// Run: node tests/tracker.test.js   (optionally: node tests/tracker.test.js v7)
const assert = require('assert');
const path = require('path');
const { makeBook, install, LIMIT } = require('./excel-mock');
const dir = process.argv[2] || 'v7';
const S = require(path.join(__dirname, '..', dir, 'office-backend.js'));

const TODAY = (() => { const d = new Date(); return [d.getFullYear(), String(d.getMonth() + 1).padStart(2, '0'), String(d.getDate()).padStart(2, '0')].join('-'); })();
const serial = iso => Date.parse(iso) / 86400000 + 25569;

function workbook(n, events = 0) {
  const book = makeBook();
  const t = book.add('Tracker');
  t.cells.push(S.HEADERS.slice());
  for (let i = 1; i <= n; i++) {
    const row = S.HEADERS.map(() => '');
    const set = (k, v) => { row[S.HEADERS.indexOf(k)] = v; };
    set('Entry ID', 'TRK-' + String(i).padStart(4, '0')); set('Created Date', serial('2026-11-0' + (1 + i % 9)));
    set('Type', 'Incident'); set('Module', 'MM'); set('Ticket Number', 'INC' + (100000 + i));
    set('Ticket Description', 'Posting issue for document ' + i + ' in plant 1000');
    set('Brief Description', 'Users cannot post goods receipt; error in account determination for movement type 101.');
    set('Requested by', 'Store user'); set('Assigned To', i % 2 ? 'Anu' : 'Ravi'); set('Status', i % 3 ? 'Open' : 'Closed');
    set('Pending With', i % 3 ? 'Consultant' : '-'); set('Project', 'Gradient');
    t.cells.push(row);
  }
  const d = book.add('Dropdown Values');
  d.cells.push(S.DH.slice(), ['Incident', 'MM', 'Store user', 'Anu', 'Open', 'Consultant', 'Gradient'], ['Request', 'SD', '', 'Ravi', 'Closed', 'Client', '']);
  const h = book.add('Activity History');
  h.cells.push(S.HH.slice());
  for (let i = 0; i < events; i++) h.cells.push(['LOG-' + i, 'TRK-' + String(1 + i % n).padStart(4, '0'), '2026-12-01', '2026-12-01T10:00:00Z', i % 2 ? 'Anu' : 'Ravi', 'edit', 'Worked on analysis and test ' + i, 1.5, 'Anu', 'Open', 'Consultant', '{"Status":["Open","In Progress"]}']);
  const a = book.add('Ticket Assignments');
  a.cells.push(S.AH.slice());
  return book;
}

const tests = [];
const test = (name, fn) => tests.push([name, fn]);

test('read small workbook', async () => {
  const book = workbook(10, 5); install(book);
  const d = await S.read();
  assert.strictEqual(d.rows.length, 10);
  assert.strictEqual(d.events.length, 5);
  assert.ok(!d.readOnly, d.notice);
});

test('daily log save (log_only) appends history', async () => {
  const book = workbook(5); install(book);
  const d = await S.read(); const r = d.rows[0];
  const res = await S.save({ mode: 'edit', 'Entry ID': r['Entry ID'], revision: r.revision, assignment_revision: r.assignment_revision, actor: 'Anu', activity_date: TODAY, note: 'x', hours: '2', log_only: true });
  assert.ok(res.ok && !res.warning, res.warning);
  assert.strictEqual(book.sheets.get('Activity History').usedRows(), 2);
});

test('Fast Entry: hours-only rows log effort per ticket, tracker untouched', async () => {
  const book = workbook(5, 2); install(book);
  const before = JSON.stringify(book.sheets.get('Tracker').cells);
  const d = await S.read();
  const edits = d.rows.slice(0, 3).map(r => ({ mode: 'edit', entry_id: r['Entry ID'], revision: r.revision, assignment_revision: r.assignment_revision || '', hours: '1.25' }));
  const res = await S.saveBatch({ actor: 'Ravi', edits, activity_date: TODAY });
  assert.ok(res.ok, res.warning);
  assert.strictEqual(res.events.length, 3);
  assert.strictEqual(JSON.stringify(book.sheets.get('Tracker').cells), before);
  const h = book.sheets.get('Activity History').cells;
  assert.strictEqual(h.length, 6);
  assert.deepStrictEqual(h.slice(3).map(r => [r[1], r[4], r[7], r[2]]), ['TRK-0001', 'TRK-0002', 'TRK-0003'].map(id => [id, 'Ravi', 1.25, TODAY]));
  const again = await S.read();
  const rep = S.effortReport(again.events);
  assert.strictEqual(rep.tickets.get('TRK-0001').hours, 1.5 + 1.25);
});

test('Fast Entry: status change + hours in one row', async () => {
  const book = workbook(3); install(book);
  const d = await S.read(); const r = d.rows[0];
  const res = await S.saveBatch({ actor: 'Anu', activity_date: TODAY, edits: [{ mode: 'edit', entry_id: r['Entry ID'], revision: r.revision, assignment_revision: '', Status: 'Closed', hours: '3' }] });
  assert.ok(res.ok, res.warning);
  assert.strictEqual(book.sheets.get('Tracker').get(1, S.HEADERS.indexOf('Status')), 'Closed');
  assert.strictEqual(res.events[0].hours, 3);
  assert.strictEqual(res.events[0].status, 'Closed');
});

test('Fast Entry: hours-only row is not blocked by a stale revision', async () => {
  const book = workbook(3); install(book);
  const d = await S.read(); const r = d.rows[1];
  book.sheets.get('Tracker').set(2, S.HEADERS.indexOf('Requested by'), 'Someone else');
  const res = await S.saveBatch({ actor: 'Anu', activity_date: TODAY, edits: [{ mode: 'edit', entry_id: r['Entry ID'], revision: r.revision, assignment_revision: '', hours: '1' }] });
  assert.ok(res.ok, res.warning);
});

test('Fast Entry: invalid hours rejected before writing', async () => {
  const book = workbook(3); install(book);
  const d = await S.read(); const r = d.rows[0];
  for (const hours of ['25', '-1', 'abc', '0']) {
    await assert.rejects(S.saveBatch({ actor: 'Anu', activity_date: TODAY, edits: [{ mode: 'edit', entry_id: r['Entry ID'], revision: r.revision, assignment_revision: '', hours }] }), /hours/i);
  }
  assert.strictEqual(book.sheets.get('Activity History').usedRows(), 1);
});

test('Fast Entry: new row with hours', async () => {
  const book = workbook(3); install(book);
  await S.read();
  const res = await S.saveBatch({ actor: 'Anu', activity_date: TODAY, edits: [{ mode: 'add', 'Ticket Number': 'INC999', 'Ticket Description': 'New one', 'Created Date': TODAY, Type: 'Incident', hours: '0.5' }] });
  assert.ok(res.ok, res.warning);
  assert.strictEqual(res.rows[0]['Entry ID'], 'TRK-0004');
  assert.strictEqual(res.events[0].entry_id, 'TRK-0004');
  assert.strictEqual(res.events[0].action, 'add');
});

test('new ticket via single save', async () => {
  const book = workbook(3); install(book);
  const res = await S.save({ mode: 'add', actor: 'Anu', activity_date: TODAY, note: '', hours: '', 'Ticket Number': 'INC777', 'Ticket Description': 'X', 'Created Date': TODAY, Type: 'Request', assignments: [{ module: 'MM', person: 'Anu' }] });
  assert.ok(res.ok && !res.warning, res.warning);
  assert.strictEqual(res.id, 'TRK-0004');
});

test('Manage entries: archive unused ticket still works', async () => {
  const book = workbook(4); install(book);
  const d = await S.read(); const r = d.maintenanceRows[3];
  const res = await S.retire({ actor: 'Anu', source_id: r['Entry ID'], source_revision: r.revision, source_assignment_revision: r.assignment_revision || '', reason: 'test' });
  assert.ok(res.ok, res.warning);
  assert.strictEqual((await S.read()).rows.length, 3);
});

test('effort editor: correct own entry, add new entries, audit kept', async () => {
  const book = workbook(3, 4); install(book);
  const d = await S.read();
  const mine = d.events.find(e => e.actor === 'Ravi' && e.entry_id === 'TRK-0001');
  const yday = new Date(Date.now() - 86400000); const Y = [yday.getFullYear(), String(yday.getMonth() + 1).padStart(2, '0'), String(yday.getDate()).padStart(2, '0')].join('-');
  const res = await S.saveEffort({ actor: 'Ravi', entry_id: 'TRK-0001', sheet_row: d.rows[0].sheet_row, updates: [{ log_id: mine.id, sheet_row: mine.sheet_row, hours: '0.5', old_hours: mine.hours, note: 'fixed', old_note: mine.note }], adds: [{ activity_date: Y, hours: '3', note: '' }, { activity_date: TODAY, hours: '1.25' }] });
  assert.ok(res.ok, res.warning);
  assert.strictEqual(res.events.length, 3);
  const row = book.sheets.get('Activity History').cells[mine.sheet_row];
  assert.strictEqual(row[7], 0.5); assert.strictEqual(row[6], 'fixed');
  assert.ok(JSON.parse(row[11])['Effort Hours'][0] === '1.5');
  const again = await S.read();
  const got = S.effortReport(again.events).tickets.get('TRK-0001').hours;
  assert.strictEqual(got, 0.5 + 1.5 + 3 + 1.25);
});

test('effort editor: cannot change another person\'s entry or a changed entry', async () => {
  const book = workbook(3, 4); install(book);
  const d = await S.read();
  const other = d.events.find(e => e.actor === 'Anu' && e.entry_id === 'TRK-0001'), mine = d.events.find(e => e.actor === 'Ravi' && e.entry_id === 'TRK-0001');
  await assert.rejects(S.saveEffort({ actor: 'Ravi', entry_id: 'TRK-0001', updates: [{ log_id: other.id, sheet_row: other.sheet_row, hours: '1', old_hours: other.hours }] }), /own/);
  book.sheets.get('Activity History').set(mine.sheet_row, 7, 9);
  await assert.rejects(S.saveEffort({ actor: 'Ravi', entry_id: 'TRK-0001', updates: [{ log_id: mine.id, sheet_row: mine.sheet_row, hours: '1', old_hours: mine.hours }] }), /changed by someone/);
  const elsewhere = d.events.find(e => e.actor === 'Ravi' && e.entry_id !== 'TRK-0001');
  await assert.rejects(S.saveEffort({ actor: 'Ravi', entry_id: 'TRK-0001', updates: [{ log_id: elsewhere.id, sheet_row: elsewhere.sheet_row, hours: '1', old_hours: elsewhere.hours }] }), /another ticket/);
  await assert.rejects(S.saveEffort({ actor: 'Ravi', entry_id: 'TRK-0001', adds: [{ activity_date: '2999-01-01', hours: '1' }] }), /future/);
  await assert.rejects(S.saveEffort({ actor: 'Ravi', entry_id: 'TRK-0001', adds: [{ activity_date: TODAY, hours: '25' }] }), /Hours/);
});

test('effort editor: stale row hints fall back to lookup', async () => {
  const book = workbook(3, 4); install(book);
  const d = await S.read();
  const mine = d.events.find(e => e.actor === 'Ravi' && e.entry_id === 'TRK-0001');
  const res = await S.saveEffort({ actor: 'Ravi', entry_id: 'TRK-0001', sheet_row: 3, updates: [{ log_id: mine.id, sheet_row: 1, hours: '2', old_hours: mine.hours }] });
  assert.ok(res.ok, res.warning);
  assert.strictEqual(book.sheets.get('Activity History').cells[mine.sheet_row][7], 2);
});

test('effort editor: delete own entry (kept as audit, excluded everywhere)', async () => {
  const book = workbook(3, 4); install(book);
  book.sheets.get('Activity History').cells.forEach((r, i) => { if (i) r[11] = '{}'; });
  const d = await S.read();
  const mine = d.events.find(e => e.actor === 'Ravi' && e.entry_id === 'TRK-0001');
  const res = await S.saveEffort({ actor: 'Ravi', entry_id: 'TRK-0001', deletes: [{ log_id: mine.id, sheet_row: mine.sheet_row, old_hours: mine.hours, old_note: mine.note }] });
  assert.ok(res.ok, res.warning);
  assert.deepStrictEqual(res.deleted, [mine.id]);
  const row = book.sheets.get('Activity History').cells[mine.sheet_row];
  assert.strictEqual(row[5], 'deleted'); assert.strictEqual(row[7], '');
  assert.ok(JSON.parse(row[11]).Deleted[0] === '1.5 h');
  assert.strictEqual(book.sheets.get('Activity History').cells[0].length, 12, 'same columns');
  const again = await S.read();
  assert.ok(!again.events.some(e => e.id === mine.id));
  assert.strictEqual(S.effortReport(again.events).tickets.get('TRK-0001').hours, 1.5);
  await assert.rejects(S.saveEffort({ actor: 'Ravi', entry_id: 'TRK-0001', deletes: [{ log_id: mine.id, sheet_row: mine.sheet_row, old_hours: mine.hours }] }), /already deleted/);
});

test('effort editor: entry recording ticket changes cannot be deleted; others\' cannot be deleted', async () => {
  const book = workbook(3, 4); install(book);
  const d = await S.read();
  const other = d.events.find(e => e.actor === 'Anu' && e.entry_id === 'TRK-0001');
  await assert.rejects(S.saveEffort({ actor: 'Ravi', entry_id: 'TRK-0001', deletes: [{ log_id: other.id, sheet_row: other.sheet_row, old_hours: other.hours }] }), /own/);
  // fixture rows carry a Status change in Changed Fields
  await assert.rejects(S.saveEffort({ actor: 'Anu', entry_id: 'TRK-0001', deletes: [{ log_id: other.id, sheet_row: other.sheet_row, old_hours: other.hours, old_note: other.note }] }), /ticket changes/);
});

test('archive allowed when only deleted history remains', async () => {
  const book = workbook(3, 0); install(book);
  let d = await S.read(); const r = d.rows[2];
  const res = await S.save({ mode: 'edit', 'Entry ID': r['Entry ID'], revision: r.revision, assignment_revision: '', actor: 'Anu', activity_date: TODAY, note: '', hours: '1', log_only: true });
  d = await S.read(); const e = d.events[0];
  await S.saveEffort({ actor: 'Anu', entry_id: r['Entry ID'], deletes: [{ log_id: e.id, sheet_row: e.sheet_row, old_hours: e.hours, old_note: e.note }] });
  d = await S.read(); const m = d.maintenanceRows.find(x => x['Entry ID'] === r['Entry ID']);
  const out = await S.retire({ actor: 'Anu', source_id: m['Entry ID'], source_revision: m.revision, source_assignment_revision: '', reason: 'unused' });
  assert.ok(out.ok, out.warning);
});

test('quick daily log uses row hint (few syncs) and falls back when stale', async () => {
  const book = workbook(2000, 10); install(book);
  const d = await S.read(); const r = d.rows[1500];
  book.syncs = 0;
  const res = await S.save({ mode: 'edit', 'Entry ID': r['Entry ID'], revision: r.revision, assignment_revision: '', sheet_row: r.sheet_row, assignment_row: null, actor: 'Anu', activity_date: TODAY, note: 'n', hours: '1', log_only: true });
  assert.ok(res.ok && !res.warning, res.warning);
  assert.ok(book.syncs <= 4, 'syncs ' + book.syncs);
  assert.strictEqual(res.event.sheet_row, 11);
  const res2 = await S.save({ mode: 'edit', 'Entry ID': r['Entry ID'], revision: r.revision, assignment_revision: '', sheet_row: 5, actor: 'Anu', activity_date: TODAY, note: 'n', hours: '1', log_only: true });
  assert.ok(res2.ok && !res2.warning, res2.warning);
  assert.strictEqual(book.sheets.get('Activity History').usedRows(), 13);
});

test('edit ticket with assignments on keys-only read', async () => {
  const book = workbook(5); install(book);
  let d = await S.read(); let r = d.rows[2];
  let res = await S.save({ mode: 'edit', 'Entry ID': r['Entry ID'], revision: r.revision, assignment_revision: r.assignment_revision, actor: 'Anu', activity_date: TODAY, note: '', hours: '', Status: 'Open', assignments: [{ module: 'MM', person: 'Anu' }, { module: 'SD', person: 'Ravi' }] });
  assert.ok(res.ok && !res.warning, res.warning);
  d = await S.read(); r = d.rows[2];
  assert.strictEqual(r.assignments.length, 2);
  res = await S.save({ mode: 'edit', 'Entry ID': r['Entry ID'], revision: r.revision, assignment_revision: r.assignment_revision, actor: 'Anu', activity_date: TODAY, note: '', hours: '', 'Requested by': 'Store user 2', assignments: [{ module: 'MM', person: 'Anu' }] });
  assert.ok(res.ok && !res.warning, res.warning);
  d = await S.read();
  assert.strictEqual(d.rows[2].assignments.length, 1);
  assert.strictEqual(d.rows[2]['Requested by'], 'Store user 2');
  const stale = await S.save({ mode: 'edit', 'Entry ID': r['Entry ID'], revision: r.revision, assignment_revision: r.assignment_revision, actor: 'Anu', activity_date: TODAY, note: '', hours: '', 'Requested by': 'X' }).catch(e => e);
  assert.ok(/changed/i.test(stale.message), 'stale edit must be rejected');
});

test('large workbook: 30k tickets + 60k history read under 5 MB per sync', async () => {
  const book = workbook(30000, 60000); install(book);
  const t = Date.now();
  const d = await S.read();
  assert.strictEqual(d.rows.length, 30000);
  assert.strictEqual(d.events.length, 60000);
  assert.ok(book.maxBytes <= LIMIT, 'max sync bytes ' + book.maxBytes);
  console.log(`    read 30k/60k: ${Date.now() - t} ms, ${book.syncs} syncs, largest sync ${(book.maxBytes / 1e6).toFixed(2)} MB`);
});

test('large workbook: single save reads only keys + target row', async () => {
  const book = workbook(30000, 60000); install(book);
  const d = await S.read(); const r = d.rows[29999];
  book.syncs = 0; book.maxBytes = 0;
  const t = Date.now();
  const res = await S.save({ mode: 'edit', 'Entry ID': r['Entry ID'], revision: r.revision, assignment_revision: r.assignment_revision, actor: 'Anu', activity_date: TODAY, note: 'done', hours: '1', log_only: true });
  assert.ok(res.ok && !res.warning, res.warning);
  assert.ok(book.maxBytes <= LIMIT);
  console.log(`    save on 30k: ${Date.now() - t} ms, ${book.syncs} syncs, largest sync ${(book.maxBytes / 1e6).toFixed(2)} MB`);
});

test('large workbook: Fast Entry batch of 50 hours rows', async () => {
  const book = workbook(30000, 1000); install(book);
  const d = await S.read();
  book.syncs = 0; book.maxBytes = 0;
  const edits = d.rows.slice(100, 150).map(r => ({ mode: 'edit', entry_id: r['Entry ID'], revision: r.revision, assignment_revision: '', hours: '2' }));
  const res = await S.saveBatch({ actor: 'Ravi', activity_date: TODAY, edits });
  assert.ok(res.ok, res.warning);
  assert.strictEqual(res.events.length, 50);
  assert.ok(book.maxBytes <= LIMIT);
  console.log(`    batch 50 on 30k: ${book.syncs} syncs, largest sync ${(book.maxBytes / 1e6).toFixed(2)} MB`);
});

test('large workbook: 1 lakh tickets + 2.5 lakh history readable', async () => {
  const book = workbook(100000, 250000); install(book);
  const t = Date.now();
  const d = await S.read();
  assert.strictEqual(d.rows.length, 100000);
  assert.ok(book.maxBytes <= LIMIT);
  global.gc?.();console.log(`    read 1L/2.5L: heap ${(process.memoryUsage().heapUsed/1e6).toFixed(0)} MB (incl. mock workbook), ${Date.now() - t} ms, ${book.syncs} syncs, largest sync ${(book.maxBytes / 1e6).toFixed(2)} MB`);
});

test('reports: ticket effort summary counts only hours inside the period', async () => {
  global.TrackerStore = S;
  const { TrackerReports, TrackerXlsx } = require(path.join(__dirname, '..', dir, 'reports.js'));
  const book = workbook(3, 0); install(book);
  const d = await S.read();
  const ev = (id, entry, date, actor, hours, note) => S.mapEvent([id, entry, date, date + 'T10:00:00Z', actor, 'edit', note, hours, '', 'Open', 'Consultant', '{}']);
  d.events = [
    ev('L1', 'TRK-0001', '2026-11-20', 'Ravi', 3, 'Analysis'), ev('L2', 'TRK-0001', '2026-11-21', 'Ravi', 4, 'Config'),
    ev('L3', 'TRK-0001', '2026-12-02', 'Ravi', 2, 'Testing'), ev('L4', 'TRK-0001', '2026-12-03', 'Ravi', 2.5, 'Fix'),
    ev('L5', 'TRK-0001', '2026-12-09', 'Ravi', 1, ''), ev('L6', 'TRK-0001', '2026-12-04', 'Anu', 5, 'Review'),
    ev('L7', 'TRK-0002', '2026-12-05', 'Ravi', 1.5, 'Call'), ev('L8', 'TRK-0003', '2027-01-02', 'Ravi', 8, 'Next year')
  ].reverse();
  d.today = '2026-12-18';
  const byId = new Map(d.rows.map(r => [r['Entry ID'], r])), rowById = id => byId.get(id);
  const def = TrackerReports.STANDARD.find(r => r.key === 'ticket_effort');
  const run = (o) => TrackerReports.build(d, { type: 'effort', effortColumns: def.o(o.who || 'me').effortColumns, ...o }, rowById, { preview: true }).main;
  const H = m => m.columns.findIndex(c => c.label === 'Effort hours');
  // Ravi, December only: ticket 1 = 2 + 2.5 + 1 (November hours excluded), ticket 2 = 1.5
  let m = run({ consultant: 'Ravi', period: 'month', month: '2026-12' });
  assert.deepStrictEqual(m.columns.map(c => c.label), ['Entry ID', 'Ticket number', 'Ticket description', 'Module', 'Project', 'Current status', 'Days worked', 'Effort hours', 'Daily notes']);
  assert.strictEqual(m.rows.length, 3);
  assert.strictEqual(m.rows[0][0], 'TRK-0001'); assert.strictEqual(m.rows[0][H(m)], 5.5); assert.strictEqual(m.rows[0][6], 3);
  assert.strictEqual(m.rows[0][8], '02-Dec (2 h): Testing\n03-Dec (2.5 h): Fix');
  assert.strictEqual(m.rows[1][H(m)], 1.5); assert.strictEqual(m.rows[2][H(m)], 7);
  // From month to month: November + December
  m = run({ consultant: 'Ravi', period: 'months', fromMonth: '2026-11', toMonth: '2026-12' });
  assert.strictEqual(m.rows[0][H(m)], 12.5); assert.strictEqual(m.rows.at(-1)[H(m)], 14);
  // Date range
  m = run({ consultant: 'Ravi', period: 'range', from: '2026-12-03', to: '2026-12-05' });
  assert.strictEqual(m.rows.at(-1)[H(m)], 4);
  // Team: one line per consultant + ticket
  m = run({ who: 'all', consultant: '', period: 'month', month: '2026-12' });
  assert.strictEqual(m.columns[0].label, 'Consultant');
  assert.deepStrictEqual(m.rows.slice(0, -1).map(r => r[0] + ':' + r[2] + ':' + r[H(m)]), ['Anu:INC100001:5', 'Ravi:INC100001:5.5', 'Ravi:INC100002:1.5']);
  // Team without consultant column: one line per ticket, notes carry the name
  m = run({ consultant: '', period: 'month', month: '2026-12' });
  assert.strictEqual(m.rows[0][H(m)], 10.5); assert.ok(m.rows[0][8].includes('04-Dec \u00b7 Anu (5 h): Review'));
  // Dynamic summary: arbitrary >3 group fields in chosen order + hours, days, daily notes across Nov..Dec
  const ds = TrackerReports.build(d, {
    type: 'summary', consultant: 'Ravi', period: 'months', fromMonth: '2026-11', toMonth: '2026-12',
    groups: ['month', 'entry_id', 'ticket', 'description', 'module', 'project'],
    measures: ['hours', 'days', 'notes']
  }, rowById, { preview: true }).main;
  assert.deepStrictEqual(ds.columns.map(c => c.label), ['Month', 'Entry ID', 'Ticket number', 'Ticket description', 'Module', 'Project', 'Hours', 'Days worked', 'Daily notes']);
  assert.strictEqual(ds.rows.length, 4); // Nov TRK-1 (7h), Dec TRK-1 (5.5h), Dec TRK-2 (1.5h), + Total (14h)
  assert.strictEqual(ds.rows[0][0], 'Nov-2026'); assert.strictEqual(ds.rows[0][6], 7); assert.strictEqual(ds.rows[0][7], 2);
  assert.strictEqual(ds.rows[1][0], 'Dec-2026'); assert.strictEqual(ds.rows[1][6], 5.5); assert.strictEqual(ds.rows[1][7], 3);
  assert.strictEqual(ds.rows[3][6], 14);
  // Excel file builds
  const full = TrackerReports.build(d, { type: 'effort', consultant: 'Ravi', period: 'month', month: '2026-12' }, rowById, {});
  const bytes = await TrackerXlsx.build(full.sheets);
  assert.ok(bytes.length > 500 && bytes[0] === 0x50 && bytes[1] === 0x4b);
  // Date index gives the same entries as a full scan for every report type
  for (const type of ['detail', 'timesheet', 'summary', 'tickets'])
    for (const o of [{ period: 'month', month: '2026-11' }, { period: 'all' }, { period: 'range', from: '2026-12-04', to: '2027-01-02' }]) {
      const r = TrackerReports.build(d, { type, ...o }, rowById, { preview: true });
      const b = o.period === 'all' ? ['', ''] : o.period === 'month' ? ['2026-11-01', '2026-11-30'] : [o.from, o.to];
      assert.strictEqual(r.acts, d.events.filter(e => (!b[0] || e.activity_date >= b[0]) && (!b[1] || e.activity_date <= b[1])).length, type + ' ' + o.period);
    }
});

test('reports: month report on 2.5 lakh history is fast after the first index', async () => {
  global.TrackerStore = S;
  const { TrackerReports } = require(path.join(__dirname, '..', dir, 'reports.js'));
  const rows = Array.from({ length: 20000 }, (_, i) => ({ 'Entry ID': 'TRK-' + i, 'Ticket Number': 'INC' + i, 'Ticket Description': 'D', Module: 'MM', Project: 'P', Status: 'Open', 'Assigned To': 'Ravi' }));
  const byId = new Map(rows.map(r => [r['Entry ID'], r]));
  const events = Array.from({ length: 250000 }, (_, i) => ({ id: 'L' + i, entry_id: 'TRK-' + (i % 20000), activity_date: '2026-' + String(1 + i % 12).padStart(2, '0') + '-' + String(1 + i % 28).padStart(2, '0'), saved_at: '', actor: i % 3 ? 'Ravi' : 'Anu', action: 'edit', note: 'n', hours: 1, status: 'Open', changes: {} }));
  const d = { rows, events, people: ['Anu', 'Ravi'], options: {}, today: '2026-12-18' };
  TrackerReports.build(d, { type: 'effort', consultant: 'Ravi', period: 'month', month: '2026-12' }, id => byId.get(id), { preview: true });
  const t = Date.now();
  for (let i = 0; i < 5; i++) TrackerReports.build(d, { type: 'effort', consultant: 'Ravi', period: 'month', month: '2026-12' }, id => byId.get(id), { preview: true });
  const ms = (Date.now() - t) / 5;
  console.log(`    effort month report on 2.5L history: ${ms.toFixed(0)} ms per build`);
  assert.ok(ms < 1500);
});

test('Dropdown Values: add/remove values, optimistic concurrency, auto-create sheet, and tiny sync count on 30k workbook', async () => {
  const book = workbook(30000, 1000); install(book);
  const d = await S.read();
  assert.deepStrictEqual(d.dropdownLists.Module, ['MM', 'SD']);
  assert.ok(d.dropdownRevision && d.dropdownRevision !== 'missing');

  book.syncs = 0; book.maxBytes = 0;
  const nextLists = {
    ...d.dropdownLists,
    Module: ['MM', 'ABAP', 'UI5'], // removed SD, added ABAP & UI5
    Status: ['Open', 'In Progress', 'UAT', 'Closed']
  };
  const saved = await S.saveDropdowns({ actor: 'Ravi', lists: nextLists, revision: d.dropdownRevision });
  assert.ok(saved.ok);
  assert.ok(book.syncs <= 4, 'saveDropdowns syncs: ' + book.syncs);
  assert.ok(book.maxBytes < 50000, 'saveDropdowns payload should stay tiny: ' + book.maxBytes);
  assert.deepStrictEqual(saved.lists.Module, ['MM', 'ABAP', 'UI5']);
  assert.deepStrictEqual(saved.lists.Status, ['Open', 'In Progress', 'UAT', 'Closed']);

  // Stale revision must be rejected safely
  await assert.rejects(
    S.saveDropdowns({ actor: 'Anu', lists: nextLists, revision: d.dropdownRevision }),
    /changed in Excel/i
  );

  // Invalid slash/comma in Module or Assigned To must be rejected cleanly
  await assert.rejects(
    S.saveDropdowns({ actor: 'Anu', lists: { ...saved.lists, Module: ['MM / SD'] }, revision: saved.dropdownRevision }),
    /cannot contain/i
  );

  // Auto-creates Dropdown Values sheet if missing from workbook
  book.sheets.delete('Dropdown Values');
  const dMissing = await S.read();
  assert.strictEqual(dMissing.dropdownMissing, true);
  assert.strictEqual(dMissing.dropdownRevision, 'missing');
  const created = await S.saveDropdowns({ actor: 'Ravi', lists: nextLists, revision: dMissing.dropdownRevision });
  assert.ok(created.ok && book.sheets.has('Dropdown Values'));
  const dAfter = await S.read();
  assert.deepStrictEqual(dAfter.options.Module, ['MM', 'ABAP', 'UI5']);
});

test('ExpandedTracker: 98% overlay & 100% full-browser window modes + 0-sync instant cached handoff', async () => {
  const Expanded = require(path.join(__dirname, '..', dir, 'expanded-view.js'));
  let lastDialogOpts = null, backendReads = 0, closedInfo = null, childHandler = null, parentHandler = null;
  const cachedPayload = { rows: [{ 'Entry ID': 'TRK-0001' }], events: [], options: {}, today: TODAY };
  const fakeDialog = {
    addEventHandler(type, fn) { if (type === 'msg') parentHandler = fn; },
    messageChild(str) { if (childHandler) setTimeout(() => childHandler({ message: str, origin: 'https://x.io' }), 0); },
    close() {}
  };
  const officeHost = {
    AsyncResultStatus: { Succeeded: 's' },
    EventType: { DialogMessageReceived: 'msg', DialogEventReceived: 'ev', DialogParentMessageReceived: 'pmsg' },
    context: {
      requirements: { isSetSupported: () => true },
      ui: {
        displayDialogAsync(url, opts, cb) { lastDialogOpts = opts; lastDialogOpts.url = url; setTimeout(() => cb({ status: 's', value: fakeDialog }), 0); },
        addHandlerAsync(type, fn, cb) { childHandler = fn; cb({ status: 's' }); },
        messageParent(str) { setTimeout(() => parentHandler({ message: str, origin: 'https://x.io' }), 0); }
      }
    }
  };
  const host = Expanded.createHost({
    office: officeHost,
    location: { href: 'https://x.io/index.html', origin: 'https://x.io' },
    backend: {
      read: async () => { backendReads++; return cachedPayload; },
      saveDropdowns: async () => ({ ok: true, lists: {}, dropdownRevision: 'r2' })
    },
    getCachedData: () => cachedPayload,
    getPreferences: () => ({ actor: 'Ravi', aliases: '', tab: 'entry', editing: 'TRK-0001', view: {} }),
    applyPreferences: () => {},
    onClose: info => { closedInfo = info; }
  });

  // 1. In-Excel Full Screen opens at 98x98 iframe and serves initial read from RAM (0 backend reads!)
  host.open({ inWindow: false });
  await new Promise(r => setTimeout(r, 20));
  assert.strictEqual(lastDialogOpts.width, 98);
  assert.strictEqual(lastDialogOpts.height, 98);
  assert.strictEqual(lastDialogOpts.displayInIframe, true);
  const tok = Expanded.expandedToken(new URL(lastDialogOpts.url).hash);
  const client = Expanded.createClient({ office: officeHost, location: { origin: 'https://x.io' }, token: tok, getPreferences: () => ({ actor: 'Ravi' }) });
  const prefs = await client.connect();
  assert.strictEqual(prefs.editing, 'TRK-0001');
  const firstData = await client.read({ initial: true });
  assert.strictEqual(firstData.rows[0]['Entry ID'], 'TRK-0001');
  assert.strictEqual(backendReads, 0, 'Initial full-screen load must use 0 Office.js backend reads');
  await client.read(); // Manual refresh hits backend
  assert.strictEqual(backendReads, 1);
  client.close();
  await new Promise(r => setTimeout(r, 20));
  assert.deepStrictEqual(closedInfo, { mutated: false });

  // 2. Full Browser Window mode opens at 100x100 displayInIframe:false and tracks mutations
  host.open({ inWindow: true });
  await new Promise(r => setTimeout(r, 20));
  assert.strictEqual(lastDialogOpts.width, 100);
  assert.strictEqual(lastDialogOpts.height, 100);
  assert.strictEqual(lastDialogOpts.displayInIframe, false);
  const tok2 = Expanded.expandedToken(new URL(lastDialogOpts.url).hash);
  const client2 = Expanded.createClient({ office: officeHost, location: { origin: 'https://x.io' }, token: tok2, getPreferences: () => ({ actor: 'Ravi' }) });
  await client2.connect();
  await client2.saveDropdowns({ actor: 'Ravi', lists: {} });
  client2.close();
  await new Promise(r => setTimeout(r, 20));
  assert.deepStrictEqual(closedInfo, { mutated: true });
});

(async () => {
  let failed = 0;
  for (const [name, fn] of tests) {
    try { await fn(); console.log('ok  ', name); }
    catch (e) { failed++; console.log('FAIL', name, '\n     ', String(e.message || e).split('\n')[0]); }
  }
  console.log(failed ? failed + ' failed' : 'all passed');
  process.exitCode = failed ? 1 : 0;
})();
