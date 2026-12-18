# Client Ticket & Daily Activity Tracker (V2.0) — Google Sheets Setup Guide

This Google Sheets add-on turns a **single organized Google Sheet** into a high-speed **Client Ticket & Daily Activity Tracker** with automatic sequential ticket numbering (`RTC001`, `RTC002`, `RTC003`…), native morning/evening **Time Pickers** with live auto-calculated Effort Hours, **Executive Project Manager Dashboard**, **Fast Grid Multi-Row Editor**, and **Dynamic Per-Month Excel (`.xlsx`) Report Exports** — with **zero Google Cloud / OAuth project setup**.

---

## Workbook Architecture (2 Clean Worksheets)

Instead of creating separate tabs every month, all work is stored cleanly in two worksheets:

1. **`Daily Entries` (Main Worksheet)** — Every daily work entry across all months in one normalized 14-column table:
   `Entry ID | Date | Month | Client | Ticket Number | Ticket Title | Module | Work Description | From Time | To Time | Effort Hours | Status | Remark | Updated At`
2. **`Dropdown Values` (Configuration & Standard Lists)** — Drives all dropdowns and client ticket number ranges:
   - **Columns A–D (`Client Name | Number Range Start | Last Ticket Number | Default Client`)**: e.g. `Ramachandran | RTC001 | RTC028 | Yes`. Clicking **+ New Ticket** automatically assigns the next sequential number (`RTC029`, `RTC030`…).
   - **Column F (`Status`)**: `In Progress`, `Completed`, `UAT`, `Testing`, `On Hold`, `Pending Client`, `Moved to PRD`, `Cancelled`.
   - **Column G (`Module`)**: `ABAP`, `MM`, `SD`, `FICO`, `PP`, `QM`, `UI5 / Fiori`, `API / OData`, `Smartform / Adobe`, `RAP / CDS`, `Workflow`.
   - **Columns I–J (`Setting | Value`)**: `Default Morning Start` (`09:30`), `Default Evening End` (`18:00`).

*(If you open the add-on on a blank Google Sheet, it automatically creates and formats both worksheets for you.)*

---

## One-Time Installation in Your Google Sheet (2 Minutes)

1. Open your Google Sheet.
2. In the top menu, click **Extensions → Apps Script**.
3. In the Apps Script editor:
   - **File 1 — `Code.gs`**: Replace everything in `Code.gs` with [`google-sheets/apps-script/Code.gs`](./apps-script/Code.gs).
   - **File 2 — `App.html`**: Click **`+` (Add a file) → HTML**, name it **`App`** (Apps Script adds `.html` automatically), and paste [`google-sheets/apps-script/App.html`](./apps-script/App.html).
   - *(Optional File 3 — `Bridge.html`)*: Only needed later if you switch `PREFER_EMBEDDED_HTML = false` in `Code.gs` after merging `/google-sheets/` to `main` on GitHub Pages.
4. Press **Ctrl + S** (Save) in Apps Script, switch back to your Google Sheet tab, and **refresh the browser page**.
5. Click **`⏱ Ticket & Activity Tracker`** in the top menu bar:
   - **Open Full-Screen Tracker** — large `1280 × 840` workspace inside Google Sheets.
   - **Open Compact Sidebar** — docked right-hand pane alongside your cells.
   - *(First time only)*: Google asks you to approve script access to **this spreadsheet only** (`@OnlyCurrentDoc`). Click **Continue → Allow**, then click **Open Full-Screen Tracker** once more.

---

## Running Automated Tests & Rebuilding Bundle

```powershell
cd activity-tracker-addin

# 1. Rebuild self-contained Apps Script App.html after UI edits
node google-sheets/build-gas.js

# 2. Core single-sheet parser, RTC### number range engine, cross-month report isolation & 50k-row benchmark
node tests/gsheets.test.js

# 3. Live Chrome end-to-end UI + postMessage bridge regression
node tests/ui/gsheets-regress.js
```
