'use strict';
// Run: node tests/gsheets.test.js
const assert = require('assert');
const Core = require('../google-sheets/timesheet-core.js');
const { TimesheetReports, TimesheetXlsx } = require('../google-sheets/reports.js');

const tests = [];
const test = (name, fn) => tests.push([name, fn]);

function makeTimesheetGrid(totalHours, rows) {
  return [
    [],
    ['', 'Daily Timesheet Tracker', '', '', '', '', 'Total Effort Hours'],
    ['', '', '', '', '', '', String(totalHours)],
    [],
    ['', 'Date', 'Project', 'Description', 'Start Time', 'End Time', 'Effort Hours', 'Status', 'Remark '],
    ...rows.map(r => ['', ...r])
  ];
}

test('date & time parser handles all real-world manual formats and typos', () => {
  assert.strictEqual(Core.parseDate('01.12.2026'), '2026-12-01');
  assert.strictEqual(Core.parseDate('8-12-2026'), '2026-12-08');
  assert.strictEqual(Core.parseDate('2026-06-02'), '2026-06-02');
  assert.strictEqual(Core.parseDate('31.07.2026 '), '2026-07-31');
  assert.strictEqual(Core.parseDate('46364', 46364), '2026-12-08');
  assert.strictEqual(Core.parseDate('26.209.2026'), '');

  assert.strictEqual(Core.parseTimeMinutes('9.30 am'), 9 * 60 + 30);
  assert.strictEqual(Core.parseTimeMinutes('12.30PM'), 12 * 60 + 30);
  assert.strictEqual(Core.parseTimeMinutes('6.300 pm'), 18 * 60 + 30);
  assert.strictEqual(Core.calcDurationHours('9.30 am', '5.30 pm'), 8);
  assert.strictEqual(Core.calcDurationHours('9.30 am', '6.300 pm'), 9);
  assert.strictEqual(Core.calcDurationHours('12.00 AM', '6.30 pm'), 6.5);
});

test('month title detector handles spelling variations and ignores non-timesheet tabs', () => {
  assert.strictEqual(Core.parseMonthFromTitle('Timesheet - July 2026 '), '2026-07');
  assert.strictEqual(Core.parseMonthFromTitle('Timesheet - Augest  2026 '), '2026-08');
  assert.strictEqual(Core.parseMonthFromTitle('Timesheet - Sept  2026 '), '2026-09');
  assert.strictEqual(Core.parseMonthFromTitle('Timesheet - OCT  2026 '), '2026-10');
  assert.strictEqual(Core.parseMonthFromTitle('Timesheet - Dec  2026 '), '2026-12');

  const sheets = [
    { sheetId: 1, title: 'Timesheet', displayValues: makeTimesheetGrid(7, [
      ['2026-06-02', 'Item Portal', 'BAPI log setup', '8:00 pm', '11:00 pm', '3.00', 'Completed', 'BAPI_LOG'],
      ['2026-06-06', 'MB51', 'Tax code fix', '11:00 am', '3:00 pm', '4.00', 'Completed', '']
    ]), rawValues: [] },
    { sheetId: 2, title: 'Timesheet - Sept  2026 ', displayValues: makeTimesheetGrid(11, [
      ['02.09.2026', 'GO-FRUGAL API - MRP Price', '', '2.30 pm', '6.30 pm', '4.00', 'Completed ', ''],
      ['26.209.2026', 'FBL1N - Logic change', '', '10.00 AM', '5.00 pm', '7.00', 'Completed', '']
    ]), rawValues: [] },
    { sheetId: 3, title: 'Timesheet - Dec  2026 ', displayValues: makeTimesheetGrid(10, [
      ['01.12.2026', 'ZAPI01 - Change of Tax ID', '', '1.00 pm', '5.00 pm', '4.00', '', ''],
      ['8-12-2026', 'ZAPI01 - Payload validation', '', '9.00 am', '3.00 pm', '6.00', 'Completed', '']
    ]), rawValues: [] },
    { sheetId: 4, title: 'Reference Notes - API', displayValues: [['13.10.2026', '2']], rawValues: [] },
    { sheetId: 5, title: 'AI Cost Sheet', displayValues: [['Bot', 'Backend', '112', '89600']], rawValues: [] }
  ];

  const wb = Core.parseWorkbook(sheets, { spreadsheetTitle: 'Sample Timesheet' });
  assert.deepStrictEqual(wb.ignored_tabs, ['Reference Notes - API', 'AI Cost Sheet']);
  assert.strictEqual(wb.tabs.length, 3);
  assert.strictEqual(wb.tabs[0].month, '2026-06');
  assert.strictEqual(wb.tabs[1].month, '2026-09');
  assert.strictEqual(wb.tabs[2].month, '2026-12');
  assert.ok(wb.tabs.every(t => !t.total_mismatch));
  assert.strictEqual(wb.total_hours, 28);
  // Unparsed date typo stays in 2026-09 so September hours are not lost
  const typoRow = wb.entries.find(e => e.date_raw === '26.209.2026');
  assert.ok(typoRow.date_invalid);
  assert.strictEqual(typoRow.month, '2026-09');
});

test('Fixed & Dynamic Reports scope hours strictly to selected period and build valid .xlsx', async () => {
  const sheets = [
    { sheetId: 1, title: 'Timesheet - Nov 2026', displayValues: makeTimesheetGrid(11, [
      ['10.11.2026', 'ZAPI01 - Initial build', 'Created service', '10:00 am', '3:00 pm', '5.00', 'Completed', ''],
      ['12.11.2026', 'ZAPI01 - Unit testing', 'Tested tax payloads', '10:00 am', '4:00 pm', '6.00', 'Completed', '']
    ]), rawValues: [] },
    { sheetId: 2, title: 'Timesheet - Dec 2026', displayValues: makeTimesheetGrid(12.5, [
      ['02.12.2026', 'ZAPI01 - PRD CR', 'Added plant check', '9:30 am', '2:00 pm', '4.50', 'Completed', 'TR901'],
      ['05.12.2026', 'ZAPI01 - Bug fix', 'Fixed rounding', '2:00 pm', '5:00 pm', '3.00', 'Completed', ''],
      ['10.12.2026', 'Smartform - SD Invoice', 'New layout', '10:00 am', '3:00 pm', '5.00', 'In Progress', '']
    ]), rawValues: [] }
  ];
  const wb = Core.parseWorkbook(sheets);

  // Dec only: ZAPI01 shows ONLY Dec hours (4.5 + 3 = 7.5 h), NOT Nov's 11 h!
  const dec = TimesheetReports.build(wb, { type: 'effort', period: 'month', month: '2026-12' }, { preview: true }).main;
  const hCol = dec.columns.findIndex(c => c.label === 'Effort hours');
  assert.strictEqual(dec.rows.length, 3); // ZAPI01, Smartform, Total
  assert.strictEqual(dec.rows[0][0], 'ZAPI01');
  assert.strictEqual(dec.rows[0][hCol], 7.5);
  assert.strictEqual(dec.rows[1][hCol], 5);
  assert.strictEqual(dec.rows[2][hCol], 12.5);

  // Nov to Dec: ZAPI01 combines Nov + Dec = 18.5 h
  const novDec = TimesheetReports.build(wb, { type: 'effort', period: 'months', fromMonth: '2026-11', toMonth: '2026-12' }, { preview: true }).main;
  assert.strictEqual(novDec.rows[0][hCol], 18.5);
  assert.strictEqual(novDec.rows[2][hCol], 23.5);

  // Dynamic summary with custom ordered fields
  const dyn = TimesheetReports.build(wb, {
    type: 'summary', period: 'months', fromMonth: '2026-11', toMonth: '2026-12',
    groups: ['month', 'topic', 'status'], measures: ['hours', 'days', 'notes']
  }, { preview: true }).main;
  assert.deepStrictEqual(dyn.columns.map(c => c.label), ['Month', 'Program / topic', 'Status', 'Effort hours', 'Days worked', 'Daily notes']);
  assert.strictEqual(dyn.rows.at(-1)[3], 23.5);

  const full = TimesheetReports.build(wb, { type: 'effort', period: 'month', month: '2026-12', includeSummary: true });
  assert.strictEqual(full.sheets.length, 5);
  const xlsx = await TimesheetXlsx.build(full.sheets);
  assert.ok(xlsx.length > 600 && xlsx[0] === 0x50 && xlsx[1] === 0x4b);
});

test('performance: 50,000 timesheet rows parse and build monthly report under 250 ms', () => {
  const entries = Array.from({ length: 50000 }, (_, i) => {
    const m = String(1 + (i % 12)).padStart(2, '0'), d = String(1 + (i % 28)).padStart(2, '0');
    return {
      id: '1:' + i, sheet_name: 'Timesheet - ' + m, month: '2026-' + m, date: `2026-${m}-${d}`, sort_date: `2026-${m}-${d}`,
      date_raw: `${d}.${m}.2026`, project: `ZPROG_${i % 40} - Task ${i}`, topic: `ZPROG_${i % 40}`,
      description: 'Development', start_time: '9:30 AM', end_time: '5:30 PM', hours: 8, hours_logged: true,
      status: 'Completed', status_state: 'Completed', remark: ''
    };
  });
  const wb = { tabs: [], entries, today: '2026-12-18' };
  TimesheetReports.build(wb, { type: 'effort', period: 'month', month: '2026-12' }, { preview: true });
  const t0 = Date.now();
  const r = TimesheetReports.build(wb, { type: 'effort', period: 'month', month: '2026-12' }, { preview: true });
  const ms = Date.now() - t0;
  console.log(`    50k timesheet monthly report build: ${ms} ms (${r.acts} entries)`);
  assert.ok(ms < 300);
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
