'use strict';
// Real Chrome E2E Regression for V2.0 Single-Sheet Client Ticket & Daily Activity Tracker
const { chromium } = require('playwright');
const http = require('http'), fs = require('fs'), path = require('path'), os = require('os');
const root = path.join(__dirname, '..', '..', 'google-sheets');
const results = [];
const ok = (name, cond, info = '') => results.push([cond ? 'PASS' : 'FAIL', name, info]);

function initialDailyRows() {
  return [
    ['Entry ID', 'Date', 'Month', 'Client', 'Ticket Number', 'Ticket Title', 'Module', 'Work Description', 'From Time', 'To Time', 'Effort Hours', 'Status', 'Remark', 'Updated At'],
    ['ENT-0001', '2026-11-10', 'Nov-2026', 'Ramachandran', 'RTC001', 'ZAPI01 Tax ID Service', 'API / OData', 'Initial OData service setup', '09:30', '15:30', '6.00', 'In Progress', '', '2026-11-10T16:00:00Z'],
    ['ENT-0002', '2026-11-14', 'Nov-2026', 'Ramachandran', 'RTC002', 'GRN Barcode Scanner', 'MM', 'Fixed scanner focus issue', '09:30', '17:30', '8.00', 'UAT', '', '2026-11-14T18:00:00Z'],
    ['ENT-0003', '2026-12-02', 'Dec-2026', 'Ramachandran', 'RTC001', 'ZAPI01 Tax ID Service', 'API / OData', 'Updated PRD tax mapping', '13:00', '17:00', '4.00', 'Completed', 'TR100', '2026-12-02T17:10:00Z'],
    ['ENT-0004', '2026-12-17', 'Dec-2026', 'Ramachandran', 'RTC002', 'GRN Barcode Scanner', 'MM', 'UAT feedback & batch check', '09:30', '18:00', '8.50', 'In Progress', '', '2026-12-17T18:05:00Z']
  ];
}

function initialDropdownRows() {
  return [
    ['Client Name', 'Number Range Start', 'Last Ticket Number', 'Default Client', '', 'Status', 'Module', '', 'Setting', 'Value'],
    ['Ramachandran', 'RTC001', 'RTC002', 'Yes', '', 'In Progress', 'ABAP', '', 'Default Morning Start', '09:30'],
    ['', '', '', '', '', 'Completed', 'MM', '', 'Default Evening End', '18:00'],
    ['', '', '', '', '', 'UAT', 'SD', '', '', ''],
    ['', '', '', '', '', 'On Hold', 'API / OData', '', '', ''],
    ['', '', '', '', '', 'Moved to PRD', 'Smartform / Adobe', '', '', '']
  ];
}

// Host page simulating Google Apps Script Bridge.html + V2.0 Code.gs RPC over postMessage!
function bridgeHostHtml(port) {
  return `<!doctype html><html><body style="margin:0;height:100vh">
  <iframe id="f" style="border:0;width:100%;height:100%" src="http://127.0.0.1:${port}/index.html#gsheets-bridge=test-tok-v2&surface=sidebar"></iframe>
  <script>
    let daily = ${JSON.stringify(initialDailyRows())};
    let dropdown = ${JSON.stringify(initialDropdownRows())};
    window.__expandedOpened = 0;

    const trim = v => String(v ?? '').trim();
    const sig13 = row => JSON.stringify((row || []).slice(0, 13).map(trim));
    function nextEntId() {
      let max = 0;
      for (let i = 1; i < daily.length; i++) {
        const m = trim(daily[i][0]).match(/^ENT-(\\d+)$/i);
        if (m) max = Math.max(max, Number(m[1]));
      }
      return 'ENT-' + String(max + 1).padStart(4, '0');
    }
    function allocTicket(clientName, reqTicket, isNew) {
      let cRow = 1;
      for (let r = 1; r < dropdown.length; r++) {
        if (trim(dropdown[r][0]).toLowerCase() === trim(clientName).toLowerCase()) { cRow = r; break; }
      }
      const seed = trim(dropdown[cRow]?.[1] || 'RTC001').toUpperCase();
      const sm = seed.match(/^([A-Z][A-Z0-9_-]*?)(\\d+)$/);
      const prefix = sm ? sm[1] : 'RTC', pad = sm ? sm[2].length : 3, start = sm ? Number(sm[2]) : 1;
      const re = new RegExp('^' + prefix + '(\\\\d+)$', 'i');
      let max = 0;
      const lastCfg = trim(dropdown[cRow]?.[2] || '').match(re);
      if (lastCfg) max = Math.max(max, Number(lastCfg[1]));
      for (let i = 1; i < daily.length; i++) {
        const tm = trim(daily[i][4]).match(re);
        if (tm) max = Math.max(max, Number(tm[1]));
      }
      let out = trim(reqTicket).toUpperCase();
      if (isNew || !out) {
        const n = max === 0 ? start : Math.max(start, max + 1);
        out = prefix + String(n).padStart(pad, '0');
        if (dropdown[cRow]) dropdown[cRow][2] = out;
      }
      return out;
    }
    function readWb() {
      return {
        spreadsheetTitle: 'Client Activity & Ticket Tracker (RTC - UAT)',
        userEmail: 'consultant@example.com',
        dailyDisplay: daily.map(r => r.map(String)),
        dailyRaw: daily.map((r, i) => i === 0 ? [] : r.map((v, c) => c === 10 ? Number(v) : null)),
        dropdownDisplay: dropdown.map(r => r.map(String))
      };
    }

    window.addEventListener('message', ev => {
      const msg = ev.data;
      if (!msg || msg.channel !== 'gsheets-timesheet-v1' || msg.kind !== 'request') return;
      const reply = (ok, data, error) => ev.source.postMessage({ channel: 'gsheets-timesheet-v1', kind: 'response', token: 'test-tok-v2', id: msg.id, ok, data, error }, '*');
      try {
        const p = msg.payload || {};
        if (msg.op === 'read') return reply(true, readWb());
        if (msg.op === 'openExpanded') { window.__expandedOpened++; return reply(true, { opened: true }); }
        if (msg.op === 'downloadNotify') return reply(true, { ok: true });
        if (msg.op === 'saveEntry') {
          if (p.mode === 'edit') {
            const idx = Number(p.sheet_row) - 1;
            if (sig13(daily[idx]) !== p.signature) throw new Error('Concurrent edit detected');
            const row = p.cells.map(String);
            row[0] = p.entry_id;
            daily[idx] = row;
            return reply(true, { entry_id: p.entry_id, ticket: row[4], sheet_row: p.sheet_row, workbook: readWb() });
          }
          const eid = nextEntId();
          const tkt = allocTicket(p.client, p.ticket, p.new_ticket);
          const row = p.cells.map(String);
          row[0] = eid; row[4] = tkt;
          daily.push(row);
          return reply(true, { entry_id: eid, ticket: tkt, sheet_row: daily.length, workbook: readWb() });
        }
        if (msg.op === 'saveBatch') {
          for (const it of p.edits) {
            if (it.mode === 'edit') {
              const idx = Number(it.sheet_row) - 1;
              if (sig13(daily[idx]) !== it.signature) throw new Error('Batch conflict');
              const row = it.cells.map(String); row[0] = it.entry_id;
              daily[idx] = row;
            } else {
              const eid = nextEntId();
              const tkt = allocTicket(it.client, it.ticket, it.new_ticket);
              const row = it.cells.map(String); row[0] = eid; row[4] = tkt;
              daily.push(row);
            }
          }
          return reply(true, { saved_count: p.edits.length, workbook: readWb() });
        }
        if (msg.op === 'deleteEntry') {
          const idx = Number(p.sheet_row) - 1;
          if (sig13(daily[idx]) !== p.signature) throw new Error('Delete signature mismatch');
          daily.splice(idx, 1);
          return reply(true, { deleted_row: p.sheet_row, workbook: readWb() });
        }
        if (msg.op === 'saveConfig') {
          dropdown = p.rows2d.map(r => r.map(String));
          return reply(true, { saved: true, workbook: readWb() });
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
  const page = await browser.newPage({ viewport: { width: 1360, height: 920 }, acceptDownloads: true });
  const errors = [];
  page.on('pageerror', e => errors.push(String(e)));
  page.on('dialog', d => { errors.push('DIALOG:' + d.message()); d.dismiss(); });

  await page.goto(`http://127.0.0.1:${port}/bridge-host`);
  const f = page.frameLocator('#f');
  await f.locator('#kpiGrid .kpi').first().waitFor({ state: 'visible', timeout: 10000 });
  const app = page.frames()[1];

  // 1. Single-sheet load, totals & Next Auto Ticket preview
  const subTxt = await app.textContent('#wbSub');
  ok('Loads single-sheet workbook over postMessage bridge with Next Auto Ticket RTC003', subTxt.includes('4 daily entries') && subTxt.includes('2 tickets') && subTxt.includes('26.5 h') && subTxt.includes('Next Ramachandran: RTC003'), subTxt);
  ok('Sidebar Full screen button triggers bridge openExpanded', await app.isVisible('#btnExpand'));
  await app.click('#btnExpand'); await app.waitForTimeout(60);
  ok('openExpanded RPC received by host', await page.evaluate(() => window.__expandedOpened === 1));

  // 2. Frozen sticky header + 5 Executive KPI cards
  ok('Dashboard renders 5 executive KPI cards including RTC003 Next Auto Ticket', (await app.$$('#kpiGrid .kpi')).length === 5 && (await app.textContent('#kpiGrid')).includes('RTC003'));
  await app.evaluate(() => window.scrollTo(0, 400)); await app.waitForTimeout(60);
  const st = await app.$eval('#appChrome', el => ({ pos: getComputedStyle(el).position, top: Math.round(el.getBoundingClientRect().top) }));
  ok('Header + tab bar frozen at top while scrolling', st.pos === 'sticky' && st.top === 0, JSON.stringify(st));
  await app.evaluate(() => window.scrollTo(0, 0));

  // 3. Dynamic SVG Analytics Charts
  ok('Default SVG column chart renders', (await app.$('#chartBox svg')) !== null);
  await app.click('#cDim [data-dim=modules]'); await app.click('#cKind [data-k=donut]'); await app.waitForTimeout(80);
  ok('Modules SVG donut chart renders', (await app.$('#chartBox svg circle')) !== null);

  // 4. Create + New Ticket (auto-generates RTC003) + Time Picker morning default 09:30 & break chip
  await app.click('#btnQuickNew'); await app.waitForTimeout(100);
  ok('+ New Ticket pre-fills sequential RTC003 and morning start 09:30', (await app.inputValue('#fTicket')) === 'RTC003' && (await app.inputValue('#fFromTime')) === '09:30' && (await app.inputValue('#fHours')) === '8.5');
  await app.click('#fTimeChips [data-break="0.5"]');
  ok('Break chip deducts 30m from auto-calculated time picker hours (8.0 h)', (await app.inputValue('#fHours')) === '8');
  await app.fill('#fDate', '2026-12-18');
  await app.fill('#fTitle', 'Sales Invoice Smartform GST Layout');
  await app.fill('#fDesc', 'Built GST HSN summary table and QR alignment');
  await app.click('#btnSaveEntry');
  await app.waitForFunction(() => document.getElementById('wbSub').textContent.includes('Next Ramachandran: RTC004'), null, { timeout: 5000 });
  ok('Saving RTC003 increments Next Auto Ticket to RTC004 and updates total to 34.5 h', (await app.textContent('#wbSub')).includes('34.5 h'));

  // 5. Continue Existing Ticket across days (logs another day on RTC003 without creating RTC004)
  await app.click('[data-continue-tkt="RTC003"]'); await app.waitForTimeout(80);
  ok('Continue Existing Ticket locks RTC003 and pre-fills its Title', (await app.inputValue('#fTicket')) === 'RTC003' && (await app.inputValue('#fTitle')) === 'Sales Invoice Smartform GST Layout');
  await app.fill('#fDate', '2026-12-19');
  await app.fill('#fFromTime', '09:30'); await app.dispatchEvent('#fFromTime', 'input');
  await app.fill('#fToTime', '13:30'); await app.dispatchEvent('#fToTime', 'input');
  ok('Time picker live recalculates 09:30 -> 13:30 = 4 hours', (await app.inputValue('#fHours')) === '4');
  await app.fill('#fDesc', 'UAT print testing with finance user');
  await app.click('#btnSaveEntry');
  await app.waitForFunction(() => document.getElementById('wbSub').textContent.includes('38.5 h'), null, { timeout: 5000 });
  ok('Continuing RTC003 keeps ticket count at 3 and Next Auto Ticket at RTC004', (await app.textContent('#wbSub')).includes('3 tickets') && (await app.textContent('#wbSub')).includes('RTC004'));

  // 6. Fast Grid multi-row batch add with sequential new ticket preview (RTC004) + time auto-calc
  await app.click('#navTabs [data-tab=fast]'); await app.waitForTimeout(100);
  await app.click('#fgAddNew');
  ok('Fast Grid + New Ticket Row previews next sequential ticket RTC004', (await app.inputValue('#fgBody tr:first-child [data-fgk=ticket]')) === 'RTC004');
  await app.fill('#fgBody tr:first-child [data-fgk=date]', '2026-12-20');
  await app.fill('#fgBody tr:first-child [data-fgk=title]', 'Vendor Aging ALV Report');
  await app.fill('#fgBody tr:first-child [data-fgk=description]', 'Built selection screen & aging buckets');
  await app.fill('#fgBody tr:first-child [data-fgk=from_time]', '14:00'); await app.dispatchEvent('#fgBody tr:first-child [data-fgk=from_time]', 'input');
  await app.fill('#fgBody tr:first-child [data-fgk=to_time]', '17:00'); await app.dispatchEvent('#fgBody tr:first-child [data-fgk=to_time]', 'input');
  ok('Fast Grid time picker auto-calculates 3 hours', (await app.inputValue('#fgBody tr:first-child [data-fgk=hours]')) === '3');
  await app.click('#fgSave');
  await app.waitForFunction(() => document.getElementById('wbSub').textContent.includes('RTC005'), null, { timeout: 5000 });
  ok('Fast Grid batch save persists RTC004 and advances next ticket to RTC005', (await app.textContent('#wbSub')).includes('41.5 h'));

  // 7. Inline 2-click Delete in Daily Entries view (zero window.confirm)
  await app.click('#navTabs [data-tab=records]');
  await app.click('#rViewSwitch [data-rv=daily]'); await app.waitForTimeout(80);
  await app.click('#rTableWrap [data-del-id="ENT-0007"]');
  ok('First click arms inline Confirm? button without browser dialog', (await app.textContent('#rTableWrap [data-del-id="ENT-0007"]')) === 'Confirm?');
  await app.click('#rTableWrap [data-del-id="ENT-0007"]');
  await app.waitForFunction(() => document.getElementById('wbSub').textContent.includes('38.5 h'), null, { timeout: 5000 });
  ok('Second click deletes row cleanly', (await app.textContent('#wbSub')).includes('6 daily entries'));

  // 8. Clients & Dropdowns configuration tab
  await app.click('#navTabs [data-tab=config]'); await app.waitForTimeout(80);
  await app.click('#cfgAddClient');
  await app.fill('#cfgClientsBody tr:last-child [data-cfgk=name]', 'SKS Textiles');
  await app.fill('#cfgClientsBody tr:last-child [data-cfgk=start]', 'SKS001');
  await app.click('#cfgSave');
  await app.waitForTimeout(180);
  await app.click('#btnQuickNew');
  await app.evaluate(() => {
    const sel = document.getElementById('fClient');
    sel.value = 'SKS Textiles';
    sel.dispatchEvent(new Event('change', { bubbles: true }));
  });
  ok('New client number range SKS001 saved to Dropdown Values and generates SKS001', (await app.inputValue('#fTicket')) === 'SKS001');

  // 9. Fixed & Dynamic Reports — Cross-Month RTC Ticket Isolation + .xlsx Download
  await app.click('#navTabs [data-tab=reports]'); await app.waitForTimeout(150);
  ok('Reports opens on Fixed reports (4 fixed cards, Dynamic builder hidden)', (await app.$$('#rpCards [data-std]')).length === 4 && !(await app.isVisible('#rpCustom')));
  await app.evaluate(() => { const m = document.getElementById('rpSMonth'); m.value = '2026-12'; m.dispatchEvent(new Event('change', { bubbles: true })); });
  await app.waitForTimeout(220);
  // Dec entries: ENT-0003 (RTC001 4h) + ENT-0004 (RTC002 8.5h) + ENT-0005 (RTC003 8h) + ENT-0006 (RTC003 4h) = 24.5h across 3 tickets (excludes Nov's 14h!)
  ok('Dec Ticket Effort Summary isolates Dec hours (24.5 h across 3 tickets, excludes Nov)', (await app.textContent('#rpCount')).includes('3 tickets') && (await app.textContent('#rpCount')).includes('24.5 h'), await app.textContent('#rpCount'));
  const [dl] = await Promise.all([page.waitForEvent('download'), app.click('#rpDownload')]);
  const dlPath = path.join(os.tmpdir(), 'gs-v2-report.xlsx');
  fs.copyFileSync(await dl.path(), dlPath);
  ok('Downloads valid .xlsx report', dl.suggestedFilename().endsWith('.xlsx') && fs.statSync(dlPath).size > 500, dl.suggestedFilename());

  await app.click('#reports [data-mode=custom]'); await app.waitForTimeout(120);
  await app.evaluate(() => { const s = document.getElementById('rpType'); s.value = 'summary'; s.dispatchEvent(new Event('change', { bubbles: true })); });
  await app.waitForTimeout(120);
  await app.click('#rpOpts [data-greset=clear]');
  await app.click('#rpOpts [data-groups] input[value=month]');
  await app.click('#rpOpts [data-groups] input[value=ticket]');
  await app.waitForTimeout(200);
  ok('Dynamic report builder groups by custom 1-2 ordered fields (Month, Ticket Number)', (await app.$$eval('#rpPreview th', ths => ths.map(t => t.textContent).join('|'))).startsWith('Month|Ticket Number|Effort hours'));
  ok('Zero page errors or blocked dialogs', errors.length === 0, errors.join(' | '));

  // Save fresh V2 UI verification screenshots
  if (process.env.SHOT_DIR) {
    await page.setViewportSize({ width: 1360, height: 920 });
    await app.evaluate(() => document.body.classList.remove('is-sidebar'));
    await app.click('#navTabs [data-tab=dashboard]');
    await app.click('#dPresets [data-p=all]');
    await app.click('#cDim [data-dim=tickets]');
    await app.click('#cKind [data-k=col]');
    await app.waitForTimeout(180);
    await page.screenshot({ path: path.join(process.env.SHOT_DIR, 'gs-dashboard.png') });

    await app.click('#btnQuickNew');
    await app.evaluate(() => {
      const sel = document.getElementById('fClient');
      sel.value = 'Ramachandran';
      sel.dispatchEvent(new Event('change', { bubbles: true }));
    });
    await app.waitForTimeout(140);
    await page.screenshot({ path: path.join(process.env.SHOT_DIR, 'gs-entry.png') });

    await app.click('#navTabs [data-tab=reports]');
    await app.click('#reports [data-mode=standard]');
    await app.waitForTimeout(160);
    await page.screenshot({ path: path.join(process.env.SHOT_DIR, 'gs-reports.png') });
  }

  await browser.close();
  server.close();
  for (const r of results) console.log(r[0], r[1], r[2] ? '· ' + r[2] : '');
  const failed = results.filter(r => r[0] === 'FAIL').length;
  console.log(`${failed} failed of ${results.length}`);
  process.exitCode = failed ? 1 : 0;
})().catch(e => { console.error('CRASH', e); process.exit(1); });
