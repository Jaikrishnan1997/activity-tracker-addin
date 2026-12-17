ACTIVITY TRACKER V6 — FASTER SAVE & SIMPLE TICKET FORM
==================================================
Upgrade on top of V5. Existing Excel workbook, manifest, permissions, IDs,
assignment details, Excel formulas and activity history do not need migration.

DEPLOY
1. Back up the current shared workbook and test on a copy.
2. Extract the ZIP and open the existing repository:
   https://github.com/Jaikrishnan1997/activity-tracker-addin
3. Upload these three files to the root of the main branch, replacing them:
   index.html
   office-backend.js
   expanded-view.js
4. Commit and wait for GitHub Pages to deploy. Then save any unfinished work,
   close/reopen Activity Tracker or refresh Excel Online once. Check the
   header reads "SharePoint Excel · V6". Everyone should reload their add-in.
5. The manifest and existing SharePoint link are unchanged. No new XML file,
   Python, server, tenant ID, database or workbook required.

FORM
- Keep created date, ticket description/reference, brief description,
  requested by, module/consultant assignments, status, pending with,
  pending-with-business date and resolved date.
- Hide Type (the legacy classification column), Comments / Progress,
  Deferred Justification and Deferred Date in the routine add/update form.
  Existing values are retained in Excel, not submitted as blank or deleted.
  A newly created activity leaves these unused fields empty.
- Daily note ("What did you work on today?") and effort hours are optional.
  A status/date/assignment update is saved to Activity History even when both
  are blank; logged effort is still credited only to the named updater.
  V6 no longer copies notes into Comments / Progress. Notes belong in history.
- Name and activity date are still required for traceability.
- All V5 assignment/dashboard features remain; open items, individual effort
  and project manager reporting use the same source data.

SAVE PERFORMANCE
- Batch independent worksheet discovery, range metadata, and row reads
  into sync calls rather than separately re-reading all three sheets.
- On save, read only the Activity History header and proposed append row;
  no full-history scan. Keep the original row and assignment conflict checks.
- Validate/commit Tracker before side records; recheck side row destinations.
- Return the verified updated row and history event from the save operation.
  Refresh local screens from that response; normally no second workbook read.
  Other users continue to pick up edits on manual or periodic refresh.
  A warning / older backend response uses a full refresh fallback.
- Show "Saving…" and disable duplicate submissions while writing.

MOCK PERFORMANCE BENCHMARK (1,000 existing history entries)
                     V5    V6
Initial full read     9     3     ctx.sync() calls
Typical edit save    15     7     ctx.sync() calls
Immediate reload      9     0     ctx.sync() calls
Total edit + reload  24     7     ctx.sync() calls (about 71% fewer)
Largest history range read on routine save: 1,001 rows -> 1 row.
This measures request count in a simulated Office workbook, not
actual seconds on your network. New-ticket validation may use one extra
synchronization call for ID uniqueness. Actual latency depends on Excel
Online, workbook size, coauthoring and network conditions.

OPENING / CONNECTION RECOVERY
- Keep the Microsoft Office.js CDN and Office.onReady initialization.
- Show connecting status, handle slow/failed initialization, and provide Retry
  connection and Reload add-in in the pane when startup fails.
- Install host and start refresh timer only once. Avoid repeated dialog
  message handler registration; release stale expanded-window open attempts.
- This helps when the pane loads but Office.js / workbook initialization
  stalls. If Excel does not create the task pane at all when clicking the
  ribbon command, application code has not started. This host/browser-level
  condition cannot be fully fixed by the add-in; try closing/reopening it or
  refreshing Excel. Network policy or Office runtime problems may also block it.

VALIDATION
Passed automated base tracker, assignments, simulated workbook, dashboard,
expanded-view protocol, startup recovery / local save and performance tests.
Blank notes/hours, historical comments and deferred data, sequential IDs,
per-person effort and stale-edit rejection were verified in the mock.
Real Excel Online save time, live coauthoring, intermittent ribbon opening,
and actual browser layout still require testing on a workbook copy.
If Excel reports a partial save or a connection timeout, check Tracker,
Ticket Assignments and Activity History before retrying. Simultaneous
coauthoring is not transactional; warnings are not automatically retried.
