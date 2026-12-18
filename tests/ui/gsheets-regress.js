'use strict';
// Real Chrome E2E Regression for Google Sheets Timesheet Add-on (including postMessage iframe bridge!)
const { chromium } = require('playwright');
const http = require('http'), fs = require('fs'), path = require('path'), os = require('os');
const root = path.join(__dirname, '..', '..', 'google-sheets');
const results = [];
const ok = (name, cond, info = '') => results.push([cond ? 'PASS' : 'FAIL', name, info]);

function makeMockSheets() {
  const mk = (tot, rows) => [
    [],
    ['', 'Daily Timesheet Tracker', '', '', '', '', 'Total Effort Hours'],
    ['', '', '', '', '', '', String(tot)],
    [],
    ['', 'Date', 'Project', 'Description', 'Start Time', 'End Time', 'Effort Hours', 'Status', 'Remark '],
    ...rows.map(r => ['', ...r])
  ];
  return [
    { sheetId: 10, title: 'Timesheet - Nov  2026 ', cells: mk(14, [
      ['10.11.2026', 'ZAPI01 - Tax ID Service', 'Initial OData setup', '10.00 am', '4.00 pm', '6.00', 'Completed', ''],
      ['14.11.2026', 'ZGRN_SCAN - Barcode Fix', 'Fixed scanner focus', '9.30 am', '5.30 pm', '8.00', 'Completed', '']
    ]) },
    { sheetId: 20, title: 'Timesheet - Dec  2026 ', cells: mk(12.5, [
      ['01.12.2026', 'ZAPI01 - PRD Tax Logic', 'Updated tax mapping', '1.00 pm', '5.00 pm', '4.00', 'Completed', 'TR100'],
      ['17.12.2026', 'Smartform - SD Invoice', 'Created new SD layout', '9.30 am', '6.00 pm', '8.50', '', '']
    ]) },
    { sheetId: 99, title: 'AI Application  ', cells: [['Bot', 'React', '110', '88000']] }
  ];
}

// Host page simulating Google Apps Script Bridge.html + Code.gs RPC over postMessage!
function bridgeHostHtml(port) {
  return `<!doctype html><html><body style="margin:0;height:100vh">
  <iframe id="f" style="border:0;width:100%;height:100%" src="http://127.0.0.1:${port}/index.html#gsheets-bridge=test-tok-1&surface=sidebar"></iframe>
  <script>
    const sheets = ${JSON.stringify(makeMockSheets())};
    window.__sheets = sheets;
    window.__expandedOpened = 0;
    function recomputeG3(sh) {
      if (sh.cells[4]?.[1] !== 'Date') return;
      let sum = 0;
      for (let r = 5; r < sh.cells.length; r++) sum += parseFloat(sh.cells[r]?.[6]) || 0;
      sh.cells[2][6] = sum.toFixed(2);
    }
    function readWb() {
      return {
        spreadsheetTitle: 'Consultant Timesheet 2026',
        userEmail: 'consultant@example.com',
        sheets: sheets.map(s => ({ sheetId: s.sheetId, title: s.title, displayValues: s.cells, rawValues: s.cells }))
      };
    }
    const MONTHS = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];
    function findOrMake(ym) {
      const m = Number(ym.slice(5,7)), y = ym.slice(0,4);
      let hit = sheets.find(s => s.title.toLowerCase().includes(MONTHS[m-1].toLowerCase()) && s.title.includes(y));
      if (hit) return { sh: hit, created: false };
      const title = 'Timesheet - ' + MONTHS[m-1] + ' ' + y;
      hit = { sheetId: Date.now(), title, cells: [[],['','Daily Timesheet Tracker','','','','','Total Effort Hours'],['','','','','','','0.00'],[],['','Date','Project','Description','Start Time','End Time','Effort Hours','Status','Remark ']] };
      sheets.push(hit);
      return { sh: hit, created: true };
    }
    const sig8 = row => JSON.stringify([1,2,3,4,5,6,7,8].map(i => String(row?.[i] ?? '').trim()));
    window.addEventListener('message', ev => {
      const msg = ev.data;
      if (!msg || msg.channel !== 'gsheets-timesheet-v1' || msg.kind !== 'request') return;
      const reply = (ok, data, error) => ev.source.postMessage({ channel: 'gsheets-timesheet-v1', kind: 'response', token: 'test-tok-1', id: msg.id, ok, data, error }, '*');
      try {
        const p = msg.payload || {};
        if (msg.op === 'read') return reply(true, readWb());
        if (msg.op === 'openExpanded') { window.__expandedOpened++; return reply(true, { opened: true }); }
        if (msg.op === 'downloadNotify') return reply(true, { ok: true });
        if (msg.op === 'ensureMonthTab') { const r = findOrMake(p.month); return reply(true, { sheet_name: r.sh.title, created: r.created, workbook: readWb() }); }
        if (msg.op === 'saveEntry') {
          if (p.mode === 'edit') {
            const sh = sheets.find(s => s.title === p.sheet_name);
            if (sig8(sh.cells[p.sheet_row - 1]) !== p.signature) throw new Error('Row modified concurrently');
            sh.cells[p.sheet_row - 1] = ['', ...p.cells.map(String)];
            recomputeG3(sh);
            return reply(true, { saved_sheet: sh.title, saved_row: p.sheet_row, workbook: readWb() });
          }
          const { sh } = findOrMake(p.month);
          sh.cells.push(['', ...p.cells.map(String)]);
          recomputeG3(sh);
          return reply(true, { saved_sheet: sh.title, saved_row: sh.cells.length, workbook: readWb() });
        }
        if (msg.op === 'deleteEntry') {
          const sh = sheets.find(s => s.title === p.sheet_name);
          if (sig8(sh.cells[p.sheet_row - 1]) !== p.signature) throw new Error('Row modified concurrently');
          sh.cells.splice(p.sheet_row - 1, 1);
          recomputeG3(sh);
          return reply(true, { deleted_sheet: sh.title, deleted_row: p.sheet_row, workbook: readWb() });
        }
        if (msg.op === 'saveBatch') {
          for (const it of p.edits) {
            if (it.mode === 'edit') {
              const sh = sheets.find(s => s.title === it.sheet_name);
              if (sig8(sh.cells[it.sheet_row - 1]) !== it.signature) throw new Error('Batch conflict');
              sh.cells[it.sheet_row - 1] = ['', ...it.cells.map(String)];
              recomputeG3(sh);
            } else {
              const { sh } = findOrMake(it.month);
              sh.cells.push(['', ...it.cells.map(String)]);
              recomputeG3(sh);
            }
          }
          return reply(true, { saved_count: p.edits.length, workbook: readWb() });
        }
      } catch (e) { reply(false, null, e.message); }
    });
  </script></body></html>`;
}

(async () => {
  let port = 0;
  const server = http.createServer((req, res) => {
    const u = decodeURIComponent(req.url.split('?')[0]);
    if (u === '/bridge-host') { res.writeHead(200, { 'content-type': 'text/html' }); res.end(bridgeHostHtml(port)); return; }
    const fp = path.join(root, u === '/' ? 'index.html' : u);
    fs.readFile(fp, (err, b) => {
      if (err) { res.writeHead(404); res.end(); return; }
      res.writeHead(200, { 'content-type': fp.endsWith('.html') ? 'text/html' : 'text/javascript' });
      res.end(b);
    });
  }).listen(0);
  port = server.address().port;

  const chromePath = process.env.CHROME_PATH || (process.platform === 'win32' ? 'C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe' : '/usr/bin/google-chrome');
  const browser = await chromium.launch({ executablePath: chromePath, args: ['--no-sandbox'] });
  const page = await browser.newPage({ viewport: { width: 1320, height: 920 }, acceptDownloads: true });
  const errors = [];
  page.on('pageerror', e => errors.push(String(e)));
  page.on('dialog', d => { errors.push('DIALOG:' + d.message()); d.dismiss(); });

  await page.goto(`http://127.0.0.1:${port}/bridge-host`);
  const f = page.frameLocator('#f');
  await f.locator('#startupPanel.hidden').waitFor({ state: 'attached', timeout: 10000 });
  const app = page.frames()[1];

  // 1. Bridge load & header
  ok('Loads workbook over postMessage bridge (ignores non-timesheet tab)', (await app.textContent('#headTotal')).includes('26.5 h across 2 tabs'), await app.textContent('#headTotal'));
  ok('Shows Google user email & workbook title', (await app.textContent('#wbTitle')) === 'Consultant Timesheet 2026' && (await app.textContent('#headUser')) === 'consultant@example.com');
  ok('Sidebar Full screen button triggers bridge openExpanded', await app.isVisible('#expandBtn'));
  await app.click('#expandBtn'); await app.waitForTimeout(80);
  ok('openExpanded RPC received by host', await page.evaluate(() => window.__expandedOpened === 1));

  // 2. Frozen sticky header + Executive Dashboard
  ok('Dashboard renders 5 executive KPI cards + exact G3 sync', (await app.$$('#metrics .metric')).length === 5 && (await app.textContent('#metrics')).includes('12.5 h') && (await app.textContent('#tabScorecard')).includes('Exact match'));
  await app.evaluate(() => window.scrollTo(0, 500)); await app.waitForTimeout(80);
  const st = await app.$eval('#appChrome', el => ({ pos: getComputedStyle(el).position, top: Math.round(el.getBoundingClientRect().top), sc: el.classList.contains('is-scrolled') }));
  ok('Header + tab bar frozen at top while scrolling', st.pos === 'sticky' && st.top === 0 && st.sc, JSON.stringify(st));
  await app.evaluate(() => window.scrollTo(0, 0));

  // 3. Dynamic SVG Charts
  ok('Default Trend SVG column chart renders', (await app.$('#dynStage svg.svg-chart')) !== null);
  await app.click('#dynDim [data-dim=topic]'); await app.click('#dynViz [data-viz=donut]'); await app.waitForTimeout(80);
  ok('Programs SVG donut renders', (await app.$$('#dynStage .donut-item')).length === 2);

  // 4. Log new entry with Start/End time auto-calculation + break chip
  await app.click('.nav [data-tab=entry]'); await app.waitForTimeout(80);
  await app.fill('#fDate', '2026-12-18'); await app.dispatchEvent('#fDate', 'change');
  await app.fill('#fProject', 'ZAPI01 - Transport release');
  await app.fill('#fDesc', 'Moved TR to QAS');
  await app.fill('#fStart', '9:30 AM'); await app.fill('#fEnd', '6:00 PM');
  ok('Start & End time auto-calculates 8.5 hours', (await app.inputValue('#fHours')) === '8.5', await app.inputValue('#fHours'));
  await app.click('[data-hchip="-0.5"]');
  ok('Break deduction chip adjusts to 8 hours', (await app.inputValue('#fHours')) === '8');
  await app.click('#saveEntryBtn');
  await app.waitForFunction(() => /Saved 8 h/.test(document.getElementById('message').textContent), null, { timeout: 5000 });
  ok('New entry saved to Dec 2026 tab and updates header total', (await app.textContent('#headTotal')).includes('34.5 h'));

  // 5. Auto-create new month tab (Jan 2027)
  await app.click('.nav [data-tab=entry]');
  await app.fill('#fDate', '2027-01-04'); await app.dispatchEvent('#fDate', 'change');
  ok('Shows auto-create hint for new month tab', (await app.textContent('#targetTabHint')).includes('Will auto-create tab: Timesheet - Jan 2027'));
  await app.fill('#fProject', 'S4 Migration - Kickoff'); await app.fill('#fHours', '5');
  await app.click('#saveEntryBtn');
  await app.waitForFunction(() => /Timesheet - Jan 2027/.test(document.getElementById('message').textContent), null, { timeout: 5000 });
  ok('Auto-created Timesheet - Jan 2027 tab (3 timesheet tabs total)', (await app.textContent('#headTotal')).includes('3 tabs'));

  // 6. Fast Grid multi-row batch save
  await app.click('.nav [data-tab=fast]'); await app.waitForTimeout(100);
  await app.click('#fastAdd1');
  await app.fill('#fastGridWrap tbody tr:first-child [data-fk=project]', 'Fast Grid Task');
  await app.fill('#fastGridWrap tbody tr:first-child [data-fk=start_time]', '2:00 PM');
  await app.fill('#fastGridWrap tbody tr:first-child [data-fk=end_time]', '5:00 PM');
  ok('Fast Grid auto-fills Effort Hours from Start/End time', (await app.inputValue('#fastGridWrap tbody tr:first-child [data-fk=hours]')) === '3');
  await app.click('#fastSaveBtn');
  await app.waitForFunction(() => /Saved 1 row/.test(document.getElementById('message').textContent), null, { timeout: 5000 });
  ok('Fast Grid batch save persisted', (await app.textContent('#headTotal')).includes('42.5 h'));

  // 7. Inline Delete confirmation (no browser confirm dialog)
  await app.click('.nav [data-tab=records]'); await app.waitForTimeout(100);
  await app.click('#recordsTable [data-rdel] >> nth=0');
  ok('Inline delete confirmation shown', !(await app.$eval('#deleteConfirmBar', e => e.classList.contains('hidden'))));
  await app.click('#confirmDelYes');
  await app.waitForFunction(() => /Deleted row/.test(document.getElementById('message').textContent), null, { timeout: 5000 });
  ok('Delete removed row and updated total', (await app.textContent('#headTotal')).includes('37.5 h'), await app.textContent('#headTotal'));

  // 8. Fixed & Dynamic Reports + .xlsx download
  await app.click('.nav [data-tab=reports]'); await app.waitForTimeout(150);
  ok('Reports opens on Fixed reports (4 fixed cards, Dynamic builder hidden)', (await app.$$('#rpCards [data-std]')).length === 4 && !(await app.isVisible('#rpCustom')));
  await app.evaluate(() => { const m = document.getElementById('rpSMonth'); m.value = '2026-12'; m.dispatchEvent(new Event('change', { bubbles: true })); });
  await app.waitForTimeout(250);
  ok('Dec Program effort summary isolates Dec hours (23.5 h, excludes Nov & Jan)', (await app.textContent('#rpCount')).includes('23.5 h'), await app.textContent('#rpCount'));
  const [dl] = await Promise.all([page.waitForEvent('download'), app.click('#rpDownload')]);
  const dlPath = path.join(os.tmpdir(), 'gs-report.xlsx');
  fs.copyFileSync(await dl.path(), dlPath);
  ok('Downloads valid .xlsx report', dl.suggestedFilename().endsWith('.xlsx') && fs.statSync(dlPath).size > 500, dl.suggestedFilename());

  await app.click('#reports [data-mode=custom]'); await app.waitForTimeout(150);
  await app.evaluate(() => { const s = document.getElementById('rpType'); s.value = 'summary'; s.dispatchEvent(new Event('change', { bubbles: true })); });
  await app.waitForTimeout(150);
  await app.click('#rpOpts [data-greset=clear]');
  await app.click('#rpOpts [data-groups] input[value=month]');
  await app.click('#rpOpts [data-groups] input[value=topic]');
  await app.waitForTimeout(250);
  ok('Dynamic report builder groups by custom ordered fields', (await app.$$eval('#rpPreview th', ths => ths.map(t => t.textContent).join('|'))).startsWith('Month|Program / topic|Effort hours'));
  ok('Zero page errors or blocked dialogs', errors.length === 0, errors.join(' | '));

  // Save verification screenshots
  await app.click('.nav [data-tab=dashboard]');
  await app.click('#quickPeriods [data-qp=all]');
  await app.waitForTimeout(200);
  if (process.env.SHOT_DIR) {
    await page.screenshot({ path: path.join(process.env.SHOT_DIR, 'gs-dashboard.png') });
    await app.click('.nav [data-tab=entry]'); await app.waitForTimeout(120);
    await page.screenshot({ path: path.join(process.env.SHOT_DIR, 'gs-entry.png') });
    await app.click('.nav [data-tab=reports]'); await app.click('#reports [data-mode=standard]'); await app.waitForTimeout(150);
    await page.screenshot({ path: path.join(process.env.SHOT_DIR, 'gs-reports.png') });
  }

  await browser.close();
  server.close();
  for (const r of results) console.log(r[0], r[1], r[2] ? '· ' + r[2] : '');
  const failed = results.filter(r => r[0] === 'FAIL').length;
  console.log(`${failed} failed of ${results.length}`);
  process.exitCode = failed ? 1 : 0;
})().catch(e => { console.error('CRASH', e); process.exit(1); });
