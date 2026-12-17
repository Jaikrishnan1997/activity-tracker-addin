ACTIVITY TRACKER V4 — EXPANDED VIEW UPDATE
=========================================
Use the same protected SharePoint Excel workbook. Users open Activity Tracker
inside Excel Online; they never need to visit the GitHub website directly.

This is a focused UI upgrade. The workbook, original 19-column API, ticket
update logic, history, dashboard, existing permissions and manifest are unchanged.

ONE-TIME CODE UPDATE BY THE REPOSITORY OWNER
Your installed manifest references a GitHub Pages URL so Excel can load the
web add-in. Keep that repository and Pages deployment active unless your IT
team provides a replacement HTTPS host. No workbook data belongs in GitHub.

1. Extract this ZIP. Open your existing repository:
   https://github.com/Jaikrishnan1997/activity-tracker-addin
2. Upload ONLY index.html (replace existing) and expanded-view.js (new)
   to the root of the main branch and commit. Do not upload the ZIP itself.
3. Wait for GitHub Pages deployment to finish.
4. Close and reopen Activity Tracker in Excel Online, or reload Excel Online.
   If the old page is cached, reload the browser after saving your changes.
   Your existing manifest.xml is unchanged; no new add-in installation needed.
5. Open Activity Tracker from the Home ribbon. Click Expand view.
   This opens a large Office-hosted overlay (requested at 95% width/height).
   The actual available space is controlled by Excel.
6. Use Dashboard, Tickets & activities, Add / update, Daily history as before.
   Click Return to Excel to close the overlay and refresh the side pane.

No separate login, client ID, tenant ID, subscription, Python, or database.
The parent task pane must stay open during the expanded session. All reads
and saves go through the same existing Excel workbook API. The standalone
public address is only the static code host and shows an explanation instead
of a disconnected dashboard.

FIRST TEST ON A COPY
- Open a copy of the shared workbook in Excel Online. Verify the existing
  add-in reads the records. Expand view and check the same initial records.
- Select an existing test ticket, save one daily note, verify the Excel row
  and Activity History. Add one test activity and verify the new row.
- Return to Excel and confirm the normal task pane refreshes.
- If Excel reports that DialogApi 1.2 is unsupported, continue using the
  original side pane. If a save response times out, inspect the workbook
  and activity history before retrying; a write may have succeeded.
- Do not close the parent pane or workbook while saving.
- Coauthoring limitations and organizational permissions remain unchanged.

Script syntax and mocked Office dialog protocol tests passed. Actual Office
Online dialog opening, sizing, and workbook read/write need live testing.
