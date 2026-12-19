# Support Activity Tracker — Excel Online add-in (V7.9)

## What's new in V7.9
- **Always-Visible Full-Screen & Full-Browser Modes + Instant `<15 ms` Handoff:**
  - Pinned **`↻ Refresh`**, **`⛶ Full screen`** (`98% × 98%` Office overlay), and **`↗ Full browser`** (`100% × 100%` separate OS-maximizable browser window via `displayInIframe: false`) directly in the top header so they remain **100% visible even inside narrow `350px` Excel task panes** (never scrolled off-screen), plus **`⛶ Max`** native monitor fullscreen (`requestFullscreen`) inside Expanded View and compact wrapped pill tabs so all 8 tabs stay visible at once on narrow side panes.
  - **Full-browser edge-to-edge fit:** Removed the `1640px` shell cap (`width: 100%; max-width: none`), added dynamic `calc(100vh - …)` viewport-fitted table heights across Dashboard, Tickets, Fast Entry, and Reports, and proportional full-width column auto-fill on large monitors.
  - **150x faster full-screen launch & 0 ms tab switching:** Opening Full Screen transfers the side pane's already-parsed workbook snapshot from RAM in **0 Office.js round trips (<15 ms)**, seamlessly carries over an open `Add / update` ticket, skips redundant Excel reloads on close when unmodified, and memoizes Dashboard / Tickets / History renders for **0 ms tab switching**.
- **Interactive `Dropdown values` tab (in-app management of the `Dropdown Values` worksheet):**
  - Add or remove **Modules**, **Consultants (Assigned To)**, **Workflow Statuses** (with live Open/Done classification dots), **Pending With Owners** (with live Consultant/Client classification dots), **Projects**, and **Requested By** users directly inside the add-in without leaving to hand-edit cells in Excel.
  - Shows active ticket-usage counts per value, supports pasting comma-separated values in bulk, offers 1-click **+ Sync from Tracker rows** to discover legacy values, auto-creates `Dropdown Values` if missing, enforces optimistic concurrency checks (`dropdownRevision`), and writes in `<= 4` tiny Office.js syncs (<5 KB) without reloading 1L+ `Tracker` or 2.5L+ `Activity History` rows.
- **Fluid Bottom-to-Top Motion & Apple Watch Concentric Activity Rings (`Donut` mode):**
  - GPU-accelerated (`transform` / `opacity`) bottom-to-top staggered rise across Dashboard KPI cards, sections, and SVG vertical column bars (`scaleY` rising from the baseline), with full `prefers-reduced-motion` compliance.
  - **Apple Watch Health-Tracker Concentric Activity Rings:** selecting **Donut** on the Dashboard Dynamic Analytics Graph renders concentric rounded rings (*circle inside circle*) with translucent tinted ring tracks, clockwise 12-o'clock sweep animation, bidirectional ring ↔ legend hover glow, click-to-drill, and a 1-click `Rings` / `Classic` sub-mode toggle.
- **Excel-Style Movable / Resizable Columns across Fast Entry & Data Tables:**
  - Drag any column header's right border in **Fast Entry**, **Tickets & activities**, **Dashboard Ticket Effort**, **Attention**, **Consultant Scorecard**, or **Reports Preview** to widen or narrow columns at 60fps (`requestAnimationFrame` + `<colgroup>` fixed layout so neighboring columns never squish and Fast Entry inputs/textareas stretch to fill the column).
  - Double-click any column divider to auto-fit width; custom widths persist per table in `localStorage` with a 1-click **⇄ Reset widths** button in Fast Entry.
- **10x Hot-Path Scale Optimizations (1 Lakh Tickets / 2.5 Lakh History):**
  - Indexed `O(1)` `eventsForEntry` and `eventById` maps plus binary-searched `dayCheck` range slicing eliminate `O(250,000)` per-keystroke scans in `EffortEditor` and ticket history panels.
  - Virtualized `TrackerDropdowns` `.trackerSource` on `Manage entries` (`#manageSource`) eliminates 100,000-node `<option>` DOM explosions; zero-allocation visible-page slicing and cached `<select>` option lists make `Fast Entry` pagination instantaneous.

## V7.8
- **Frozen app header & navigation bar across all pages.** The header (*Support Activity Tracker* + *Your name*) and the tab bar (*Dashboard*, *Tickets & activities*, *Add / update*, *Fast Entry*, *Manage entries*, *Daily history*, *Reports & export*, *Refresh*, *Expand view* / *Return to Excel*) stay pinned at the top while scrolling any page, with a single-row scrollable tab strip on narrow Excel side panes and automatic scroll-to-top when switching tabs.
- **Executive Project Manager Dashboard redesign:**
  - **5 high-signal executive KPI cards** (replacing 9 fragmented boxes): *Created in period* (with Incident / Request / CR mix), *Resolved in period* (with % of inflow & net backlog delta), *Logged effort* (hours, worked tickets, updates & avg hours/ticket), *Current open backlog* (with live Consultant/Client split bar), and *Action vs client wait* (with oldest client-ageing alert). Click any KPI card to drill straight into those tickets.
  - **Interactive Dynamic Analytics Graph** (replacing 6 static horizontal bar boxes): dynamically analyze *Consultants*, *Timeline Trend* (auto-grouped by day, week, or month), *SAP Modules*, *Projects*, or *Workflow Status* across *Effort hours*, *Created vs Resolved* (dual-series), *Open backlog* (split team vs client wait), or *Tickets worked*, rendered as *Ranked Bars*, *SVG Columns + Trend Line*, or *SVG Donut*, with 1-click drill-down filtering.
  - **Queue Health & Top Effort Spotlight**, **Sortable Team & Consultant Scorecard** (with workload/effort micro-bars, 1-click consultant focus, and Team sum row), **1-click Quick Period presets** (*This month*, *Last month*, *Last 90 days*, *All time*), and a **Segmented Workbench** (*Ticket effort & assignments* | *Open items needing attention*) so both tables don't stack into a 3,000 px wall.
- **Fluid UI & faster Dashboard at 1L/2.5L scale.** Single-pass ticket classification + binary-searched date index on `Activity History` in `index.html`, cached sub-view rendering (<2 ms chart/sort switches), tabular numbers, tactile press feedback, and `prefers-reduced-motion` / `prefers-reduced-transparency` support.

## V7.7
- **Reports & export split into Fixed reports and Dynamic report builder** (two separate workspaces, never mingled):
  - **Fixed reports** – ready-to-use layouts with a clear output description; pick one of 6 fixed reports (*Ticket effort summary*, *Timesheet · ticket by day*, *Daily entries*, *Team · hours by consultant*, *Team · effort by module*, *Team · tickets with hours per consultant*), select *Whose work* and *Period*, and download.
  - **Dynamic report builder** – choose any report structure, filter by module/project/status/ticket, and dynamically pick exact fields, multi-field grouping in any column order (14 group fields, no 3-field limit), totals/notes, and personal defaults. "Open in Dynamic report builder" copies any fixed report into the builder as a starting point.
- **Ticket effort summary** (new, default fixed report for consultant monthly manager submissions). One row per ticket worked in the selected period (`Entry ID`, `Ticket number`, `Ticket description`, `Module`, `Project`, `Current status`, `Days worked`, `Effort hours`, `Daily notes`). Only hours and notes logged inside the selected period count — a ticket created or worked in an earlier month shows only the selected month's effort when you report for this month. With *All consultants*, outputs one row per consultant + ticket.
- **Period selector: From month – to month** (e.g. `Nov-2026` to `Dec-2026`), alongside *One month*, *Date range*, and *All time*. Also fixes untouched *Date range* inputs so they always match the exact dates displayed on screen.
- **Faster reports & large-workbook safety.** Activity History is indexed by date once per load (binary-searched by period so a monthly report on 2.5 lakh history rows builds in ~220 ms instead of scanning every row), ticket search and dropdown lists are cached per load, all-time hours are computed only when requested, "Worked on in period" ticket registers skip scanning all 1 lakh Tracker rows, and all exported `.xlsx` text cells are safely capped under Excel's 32,767-character limit.

## V7.6
- **Delete a daily entry.** In "View / correct daily hours" each of your own entries has a 🗑 Delete button (with Undo before saving). A deleted entry stays in Activity History as an audit row: Action = `deleted`, hours blank, and Changed Fields records who deleted it and when. It is excluded from the app, dashboards and exports, and sheet totals of the hours column are no longer counted. An entry that also recorded ticket changes (for example a status change) can't be deleted; set its hours to 0 instead.
- **Reports & export tab.** Download Excel reports for yourself, a chosen consultant or the whole team, by month, date range or all time, filtered by module, project, status or ticket:
  - *Daily activity detail* – one row per entry; choose any of 26 columns.
  - *Timesheet* – rows by consultant, consultant + ticket, ticket, module, consultant + module or project; columns for each day, week or month; totals.
  - *Summary* – group by up to 3 of consultant, month, week, date, ticket, module, project, status, type, requested by or pending side; show hours, entries, tickets, days worked, average per day and consultants.
  - *Ticket register with effort* – tickets worked, created, resolved, open or all, with hours in the period and an optional column per consultant.
  - One-click presets (My month day by day, My daily entries, Team by consultant per day, Team by module, Team tickets worked) and "Save as my default".
  - Optional summary sheets (by consultant, module and day) plus a Report info sheet.
  - "Download Excel" or "Open as new Excel workbook". The .xlsx file is built in the browser and compressed; nothing is written to the shared workbook.

## V7.5
- **Correct earlier hours.** Use "✎ View / correct daily hours" in Fast Entry or in Add / update. It lists every daily entry on the ticket by date. Your own entries can be raised or lowered, notes can be edited, and new entries can be added for any past day. Ticket and personal totals update as you type. Changes are written to the same Activity History rows; the row's Changed Fields records the previous hours. You can change only your own entries. A change that pushes your total for a day above 24 h is blocked.
- **Add / update ticket picker.** Picking a ticket (or typing its number and pressing Enter or leaving the field) loads it straight away with all details visible and filled. The "Load typed ticket" button is gone. Only fields you change are written.
- **No blocked browser dialogs.** Office on the web silently blocks `confirm()`, which made ticket switching fail when the form had unsaved input. An in-page prompt replaces it.
- **Faster saves.** A daily log takes 4 Excel round trips using the row position from the last refresh, which is verified before writing. Effort corrections also take 4. Ticket edits read only the key columns of Tracker and Ticket Assignments, plus the changed rows.
- **Tests:** `node tests/tracker.test.js` (backend, mock Excel with the 5 MB limit). `node tests/ui/regress.js v7` runs a end-to-end regression (57 checks in V7.6) in Chrome (needs `npm i playwright`).

## V7.4
- **Fast Entry effort hours.** Each ticket row shows every assigned consultant with their logged hours and the ticket's total. Type your hours in the "(you)" box and the total updates as you type. Saving writes one Activity History row per ticket (same 12 columns) under your name and the chosen work date. Tracker and Ticket Assignments columns are unchanged.
- **Hours-only Fast Entry rows** don't conflict with other people's ticket edits. Hours must be above 0 and up to 24 (max 2 decimals).
- **Large workbooks.** Reads are split into chunks under Excel on the web's 5 MB request limit. The row limit is now 3,00,000 per sheet (was 25,000). Saves read only Entry ID and Ticket Number plus the rows being changed, not the full Tracker.
- **Smoother UI.** Background refresh leaves the screen alone when nothing changed, and large workbooks refresh less often. Searches wait for typing to stop and use cached text. Lookups by Entry ID use an index. Daily history is paged. The attention list shows the 50 oldest items. The ticket picker no longer creates one DOM element per ticket.
- **Tests:** `node tests/tracker.test.js` (mock Excel workbook with the 5 MB limit enforced, up to 1 lakh tickets and 2.5 lakh history rows).

The app is served both at `/index.html` (root) and `/v7/index.html`, so either installed manifest picks up the update after Excel is refreshed.

This package contains application code only. It does not contain ticket data, credentials, workbook copies or company links. The workbook opened in Excel Online is the data source. No Python, database server, Client ID or Tenant ID is required.

## Deploy on GitHub Pages (first time)

1. This repository is configured for the public GitHub Pages URL `https://jaikrishnan1997.github.io/activity-tracker-addin/`. Obtain company approval before using this externally hosted code with company data; never publish the workbook or exports.
2. In [Settings → Pages](https://github.com/Jaikrishnan1997/activity-tracker-addin/settings/pages), enable **Deploy from a branch**, select **main / (root)** and save. Wait for Pages deployment to succeed.
3. Download [manifest.xml](https://jaikrishnan1997.github.io/activity-tracker-addin/manifest.xml) once the site is live. Alternatively, use the [manifest generator](https://jaikrishnan1997.github.io/activity-tracker-addin/manifest-generator.html).
4. Upload the manifest in Excel Online: Home → Add-ins → Upload My Add-in. Open Activity Tracker from Home. Restore A1 to Entry ID first if the Hello World test changed it.
5. Each colleague may need to install the add-in individually or IT may deploy the manifest. All colleagues must have appropriate permission to the same shared workbook.

## Workbook and first test

- Use a disposable copy of the migrated Activity Tracker workbook first, not the original live workbook. It must contain the `Tracker` tab with all 19 original headers in row 1, including `Entry ID` in A1. The Hello World test changes A1; restore it if necessary.
- If your current SharePoint workbook has just 11 sample records, use the separately delivered migrated workbook (136 source-derived records) as a new test copy or reconcile changes with it without overwriting new work.
- The add-in validates headers, IDs and duplicates. New rows receive unique IDs; existing IDs stay unchanged. Blank or missing status remains Unknown.
- A first app save creates an `Activity History` worksheet for daily notes and before/after values. This is the only new tab and does not redesign the Tracker. App-saved notes use the user-entered name, not independently authenticated identity. Direct edits in Excel are reflected after refresh but do not generate daily history in the add-in.
- Save on a test copy: open an existing ticket, edit status or pending owner, enter today's activity and name, save. Check the same row in Excel and check Activity History. Add a test activity and verify a new row. Excel may require extending the existing AutoFilter range manually when adding new records on the non-table tracker. Refresh, then edit a cell directly in Excel and check the add-in refreshes.
- With AutoSave enabled, Excel handles coauthoring. The app checks loaded row values immediately before edit and writes only fields changed by the user; it checks new rows before appending and uses randomized IDs. This is **best effort**, not a transactional cross-user lock. Concurrent saves at exactly the same time and direct row inserts/sorts can still race; test with two users on a copy and coordinate overlapping edits. If the ticket save succeeds but a history write fails, the UI warns; avoid repeating the ticket save blindly.
- Manager and consultant dashboards are report views, not authorization roles. All users need normal SharePoint workbook access and use Excel's existing permissions. A user who can edit the workbook can edit all accessible sheet data. This is not intended as a secure immutable audit log.

## Daily usage

Open the shared workbook and add-in, type your name in the header or Updated by field, select a ticket or add an activity, enter the note and optionally effort hours, and save. Refresh reads the same opened workbook; periodic refresh runs every 30 seconds. Date-range and month dashboards summarize ticket creation and resolution dates, current backlog, separate client/consultant pending counts and pending side, and app-logged work. Missing statuses are separately reported rather than assumed open. Existing tracker rows and 19-column format are retained.

Do not share the raw workbook publicly. Share its existing organization-protected SharePoint link with authorized colleagues. The public GitHub Pages address serves application code; it is not the shared workbook and cannot read the workbook when opened as a standalone browser page.

## Release checks

Run `node tests/tracker.test.js` for deterministic validation of row mapping, date conversion, status and pending side classification, existing row preservation and daily update rules. Live Excel, SharePoint coauthoring, and corporate policy still require a test on the shared workbook.
