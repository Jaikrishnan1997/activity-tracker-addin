'use strict';
// Run: node tests/gsheets.test.js
const assert = require('assert');
const Core = require('../google-sheets/timesheet-core.js');
const { TimesheetReports, TimesheetXlsx } = require('../google-sheets/reports.js');

const tests = [];
const test = (name, fn) => tests.push([name, fn]);

const SAMPLE_DROPDOWN = [
  ['Client Name', 'Number Range Start', 'Last Ticket Number', 'Default Client', '', 'Status', 'Module', '', 'Setting', 'Value'],
  ['Ramachandran', 'RTC001', 'RTC002', 'Yes', '', 'In Progress', 'ABAP', '', 'Default Morning Start', '09:30'],
  ['Acme Retail', 'ACM010', '', '', '', 'Completed', 'MM', '', 'Default Evening End', '18:00'],
  ['', '', '', '', '', 'UAT', 'SD', '', '', ''],
  ['', '', '', '', '', 'On Hold', 'UI5 / Fiori', '', '', '']
];

test('date & time parser handles manual formats, 24h time pickers, and duration calculation', () => {
  assert.strictEqual(Core.parseDate('01.12.2026'), '2026-12-01');
  assert.strictEqual(Core.parseDate('8-12-2026'), '2026-12-08');
  assert.strictEqual(Core.parseDate('2026-06-02'), '2026-06-02');
  assert.strictEqual(Core.parseDate('46364', 46364), '2026-12-08');
  assert.strictEqual(Core.parseDate('26.209.2026'), '');

  assert.strictEqual(Core.toTimeInput('9.30 am'), '09:30');
  assert.strictEqual(Core.toTimeInput('6.300 pm'), '18:30');
  assert.strictEqual(Core.toTimeInput('18:00'), '18:00');
  assert.strictEqual(Core.calcDurationHours('09:30', '18:00'), 8.5);
  assert.strictEqual(Core.calcDurationHours('9.30 am', '5.30 pm'), 8);
  assert.strictEqual(Core.calcDurationHours('22:00', '01:30'), 3.5);
});

test('Client ticket number range engine derives sequential RTC### codes and round-trips Dropdown Values', () => {
  const cfg = Core.parseDropdownValues(SAMPLE_DROPDOWN);
  assert.strictEqual(cfg.clients.length, 2);
  assert.strictEqual(cfg.clients[0].name, 'Ramachandran');
  assert.strictEqual(cfg.settings.defaultStart, '09:30');
  assert.strictEqual(cfg.settings.defaultEnd, '18:00');

  // With Last Ticket Number = RTC002 and no higher entry yet -> next is RTC003
  assert.strictEqual(Core.nextTicketNumber('Ramachandran', cfg.clients, []), 'RTC003');
  // If sheet entries already reached RTC028 -> next is RTC029
  assert.strictEqual(Core.nextTicketNumber('Ramachandran', cfg.clients, [{ ticket: 'RTC028' }]), 'RTC029');
  // Fresh client Acme Retail with seed ACM010 and no entries yet -> first ticket is ACM010
  assert.strictEqual(Core.nextTicketNumber('Acme Retail', cfg.clients, []), 'ACM010');
  assert.strictEqual(Core.nextTicketNumber('Acme Retail', cfg.clients, [{ ticket: 'ACM010' }]), 'ACM011');

  // Entry ID sequence
  assert.strictEqual(Core.nextEntryId([]), 'ENT-0001');
  assert.strictEqual(Core.nextEntryId([{ entry_id: 'ENT-0145' }]), 'ENT-0146');

  // Serialize & re-parse round-trip
  const grid = Core.serializeDropdownValues(cfg);
  const cfg2 = Core.parseDropdownValues(grid);
  assert.deepStrictEqual(cfg2.statuses, ['In Progress', 'Completed', 'UAT', 'On Hold']);
  assert.deepStrictEqual(cfg2.modules, ['ABAP', 'MM', 'SD', 'UI5 / Fiori']);
  assert.strictEqual(cfg2.clients[0].start, 'RTC001');
});

test('Single-sheet Daily Entries workbook parser builds Ticket & Monthly rollups accurately', () => {
  const dailyDisplay = [
    Core.HEADERS,
    ['ENT-0001', '2026-11-10', 'Nov-2026', 'Ramachandran', 'RTC001', 'ZAPI01 Tax ID Service', 'API / OData', 'Created initial service', '09:30', '14:30', '5.00', 'In Progress', '', '2026-11-10T15:00:00Z'],
    ['ENT-0002', '2026-11-12', 'Nov-2026', 'Ramachandran', 'RTC001', 'ZAPI01 Tax ID Service', 'API / OData', 'Unit tested tax payloads', '09:30', '15:30', '6.00', 'UAT', '', '2026-11-12T16:00:00Z'],
    ['ENT-0003', '2026-12-02', 'Dec-2026', 'Ramachandran', 'RTC001', 'ZAPI01 Tax ID Service', 'API / OData', 'Added plant validation CR', '09:30', '14:00', '4.50', 'In Progress', 'TR901', '2026-12-02T14:10:00Z'],
    ['ENT-0004', '2026-12-05', 'Dec-2026', 'Ramachandran', 'RTC001', 'ZAPI01 Tax ID Service', 'API / OData', 'Moved to PRD after signoff', '14:00', '17:00', '3.00', 'Completed', '', '2026-12-05T17:10:00Z'],
    ['ENT-0005', '2026-12-10', 'Dec-2026', 'Ramachandran', 'RTC002', 'SD Invoice Smartform', 'Smartform / Adobe', 'Built GST layout', '09:30', '14:30', '5.00', 'In Progress', '', '2026-12-10T15:00:00Z']
  ];
  const wb = Core.parseWorkbook({
    dailyDisplay,
    dailyRaw: dailyDisplay.map((r, i) => i === 0 ? [] : [null, null, null, null, null, null, null, null, null, null, Number(r[10]), null, null, null]),
    dropdownDisplay: SAMPLE_DROPDOWN,
    spreadsheetTitle: 'Client Activity & Ticket Tracker (RTC - UAT)'
  });

  assert.strictEqual(wb.entries.length, 5);
  assert.strictEqual(wb.tickets.length, 2);
  assert.strictEqual(wb.months.length, 2);
  assert.strictEqual(wb.total_hours, 23.5);
  assert.strictEqual(wb.clients[0].next_ticket, 'RTC003');

  const rtc1 = wb.tickets.find(t => t.ticket === 'RTC001');
  assert.strictEqual(rtc1.hours, 18.5);
  assert.strictEqual(rtc1.days_count, 4);
  assert.strictEqual(rtc1.months_count, 2);
  assert.strictEqual(rtc1.status, 'Completed');
  assert.strictEqual(rtc1.status_state, 'Done');
});

test('Fixed & Dynamic Reports dynamically extract single-month hours for cross-month RTC tickets and export valid .xlsx', async () => {
  const dailyDisplay = [
    Core.HEADERS,
    ['ENT-0001', '2026-11-10', 'Nov-2026', 'Ramachandran', 'RTC001', 'ZAPI01 Tax ID Service', 'API / OData', 'Created initial service', '09:30', '14:30', '5.00', 'In Progress', '', ''],
    ['ENT-0002', '2026-11-12', 'Nov-2026', 'Ramachandran', 'RTC001', 'ZAPI01 Tax ID Service', 'API / OData', 'Unit tested tax payloads', '09:30', '15:30', '6.00', 'UAT', '', ''],
    ['ENT-0003', '2026-12-02', 'Dec-2026', 'Ramachandran', 'RTC001', 'ZAPI01 Tax ID Service', 'API / OData', 'Added plant validation CR', '09:30', '14:00', '4.50', 'In Progress', 'TR901', ''],
    ['ENT-0004', '2026-12-05', 'Dec-2026', 'Ramachandran', 'RTC001', 'ZAPI01 Tax ID Service', 'API / OData', 'Moved to PRD', '14:00', '17:00', '3.00', 'Completed', '', ''],
    ['ENT-0005', '2026-12-10', 'Dec-2026', 'Ramachandran', 'RTC002', 'SD Invoice Smartform', 'Smartform / Adobe', 'Built GST layout', '09:30', '14:30', '5.00', 'In Progress', '', '']
  ];
  const wb = Core.parseWorkbook({ dailyDisplay, dropdownDisplay: SAMPLE_DROPDOWN });

  // Dec only: RTC001 shows ONLY Dec effort (4.5 + 3.0 = 7.5 h), excluding Nov's 11.0 h!
  const dec = TimesheetReports.build(wb, { type: 'effort', period: 'month', month: '2026-12' }, { preview: true }).main;
  const hCol = dec.columns.findIndex(c => c.label === 'Effort hours');
  assert.strictEqual(dec.rows.length, 3); // RTC001, RTC002, Total
  assert.strictEqual(dec.rows[0][0], 'RTC001');
  assert.strictEqual(dec.rows[0][hCol], 7.5);
  assert.strictEqual(dec.rows[1][0], 'RTC002');
  assert.strictEqual(dec.rows[1][hCol], 5);
  assert.strictEqual(dec.rows[2][hCol], 12.5);

  // Nov to Dec: RTC001 combines Nov + Dec = 18.5 h
  const novDec = TimesheetReports.build(wb, { type: 'effort', period: 'months', fromMonth: '2026-11', toMonth: '2026-12' }, { preview: true }).main;
  assert.strictEqual(novDec.rows[0][hCol], 18.5);
  assert.strictEqual(novDec.rows[2][hCol], 23.5);

  // Dynamic summary grouped by Month -> Ticket Number -> Status
  const dyn = TimesheetReports.build(wb, {
    type: 'summary', period: 'months', fromMonth: '2026-11', toMonth: '2026-12',
    groups: ['month', 'ticket', 'status'], measures: ['hours', 'days', 'notes']
  }, { preview: true }).main;
  assert.deepStrictEqual(dyn.columns.map(c => c.label), ['Month', 'Ticket Number', 'Status', 'Effort hours', 'Days worked', 'Daily work notes']);
  assert.strictEqual(dyn.rows.at(-1)[3], 23.5);

  // Full multi-sheet .xlsx export
  const full = TimesheetReports.build(wb, { type: 'effort', period: 'month', month: '2026-12', includeSummary: true });
  assert.strictEqual(full.sheets.length, 5);
  const xlsx = await TimesheetXlsx.build(full.sheets);
  assert.ok(xlsx.length > 600 && xlsx[0] === 0x50 && xlsx[1] === 0x4b);
});

test('performance: 50,000 single-sheet rows build monthly ticket summary under 250 ms', () => {
  const entries = Array.from({ length: 50000 }, (_, i) => {
    const m = String(1 + (i % 12)).padStart(2, '0'), d = String(1 + (i % 28)).padStart(2, '0');
    const tkt = `RTC${String(1 + (i % 120)).padStart(3, '0')}`;
    return {
      id: `ENT-${i + 1}`, entry_id: `ENT-${i + 1}`, sheet_row: i + 2,
      date: `2026-${m}-${d}`, date_raw: `2026-${m}-${d}`, month: `2026-${m}`,
      client: 'Ramachandran', ticket: tkt, title: `Enhancement ${tkt}`, module: 'ABAP',
      description: 'Daily development work', from_time: '09:30', to_time: '18:00',
      hours: 8, hours_logged: true, status: 'Completed', status_state: 'Done', remark: ''
    };
  });
  const wb = { clients: [{ name: 'Ramachandran', start: 'RTC001' }], entries, months: [], tickets: [], today: '2026-12-18' };
  TimesheetReports.build(wb, { type: 'effort', period: 'month', month: '2026-12' }, { preview: true });
  const t0 = Date.now();
  const r = TimesheetReports.build(wb, { type: 'effort', period: 'month', month: '2026-12' }, { preview: true });
  const ms = Date.now() - t0;
  console.log(`    50k single-sheet monthly ticket report build: ${ms} ms (${r.acts} entries, ${r.tickets} tickets)`);
  assert.ok(ms < 250);
});

(async () => {
  let failed = 0;
  for (const [name, fn] of tests) {
    try { await fn(); console.log('ok  ', name); }
    catch (e) { failed++; console.error('FAIL', name, '\n    ', e.message); }
  }
  console.log(failed ? `${failed} failed` : 'all passed');
  process.exitCode = failed ? 1 : 0;
})();
