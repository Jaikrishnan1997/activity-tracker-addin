ACTIVITY TRACKER V5 — MULTI-CONSULTANT ASSIGNMENTS & EFFORT DASHBOARD
==================================================================

YOU DO NOT NEED A NEW EXCEL WORKBOOK.
Keep your existing shared SharePoint workbook and installed add-in. All existing
Tracker rows, headers, extra columns, formulas, activity history and IDs remain
in the workbook. The release contains only application code and documentation;
no ticket data, client data, credentials or workbook is included.

ONE-TIME UPDATE BY REPOSITORY OWNER
1. Back up your shared workbook and test on a copy first.
2. Extract this ZIP. Open:
   https://github.com/Jaikrishnan1997/activity-tracker-addin
3. Upload index.html, office-backend.js and expanded-view.js to the root of the
   existing main branch, replacing those files. (expanded-view.js is unchanged
   from V4; it is supplied for users upgrading from V3 as well.)
4. Commit, wait for GitHub Pages to finish deploying, save your Excel changes,
   then close and reopen the add-in or reload Excel Online. All users should
   reload their add-in before using V5. The existing manifest.xml is unchanged.
5. Open Activity Tracker from the shared Excel workbook. Select Expand view
   to use the existing large Office-hosted window. The public code host is
   not a standalone application and does not contain your Excel data.

WHAT CHANGED
- Entry ID: New entries use the highest existing numeric TRK ID + 1, padded
  to at least four digits, e.g. TRK-0137 -> TRK-0138. External ticket references
  (INC/CR etc.) are unchanged. Existing UUID-format IDs stay as they are:
  rewriting them could break the history references.
- Add / update: Add assignment lets you enter one module and one consultant,
  then repeat for additional consultants/modules. A single consultant can
  have multiple modules; duplicate pairs are removed. The module and person
  lists permit new values. A completely unassigned ticket is permitted.
- Data storage: Tracker.Module and Tracker.Assigned To store slash-separated
  unique summaries. A new worksheet, Ticket Assignments, is created
  automatically when explicit assignments are first saved. It holds one
  row per Entry ID, readable pair list, structured pair data and timestamp.
  Do not delete or rename this sheet or alter IDs manually. Direct edits to
  Tracker are refreshed as before; if the module or owner summary no longer
  matches assignment details, a review warning appears instead of silently
  trusting stale details. Imported rows with ambiguous module-to-person
  mapping are not guessed. Correct the pairs using the V5 form.
- Daily history: Updated by is the actual logger, separate from assigned
  consultants. Effort is summed once from that person's own dated history
  entries. A blank effort cell means not recorded, not zero. Enter only the
  incremental time spent on that activity; do not re-enter total ticket hours.
  Unchanged legacy assignment data can be retained while logging notes.
- Manager dashboard: One line per distinct internal Entry ID, all module /
  consultant pairs, total hours in the selected period, individual effort,
  updates and status. The period can be month, date range, or all time.
  Graphs show effort by consultant, current workload, highest-effort tickets,
  effort by day, status and pending ownership. Current backlog is not a
  historical month-end snapshot. Assignment counts across consultants or
  modules can exceed team totals because tickets may be shared.
- Consultant dashboard: Includes currently assigned tickets whether or not
  they have logged effort, plus tickets actually worked on in the selected
  period. Hours are limited to the selected person's own history entries.
  Assignment is based on the current workbook (not historical assignments).
- The existing name field is self-entered. It is NOT a verified identity or
  permission boundary. Use consistent names, and share the workbook only with
  authorized users. Manager/consultant perspective is a reporting filter.

FIRST TEST ON A COPY
a. Existing records and activity history remain present.
b. Add new entry with MM/Alex, ABAP/Blair and SD/Casey. Confirm a short numeric
   TRK ID, one Tracker row and a matching Ticket Assignments row.
c. Alex logs 2 hours. Blair opens the same entry, logs 3 hours. Manager should
   see one ticket with 5 hours, Alex 2, Blair 3, Casey no effort; Casey should
   still see the ticket in the consultant view.
d. Add another assignment to the same ticket. Verify existing history stays
   intact. Directly edit an assigned owner in Excel, refresh and verify warning.
e. Test both normal and expanded view. Have two colleagues test adding tickets
   from separate sessions BEFORE using the release in production.

LIMITATIONS & RECOVERY
Excel coauthoring is not a transactional database. V5 checks the latest IDs
and target cells, detects changed rows/assignments and checks the saved ID
before linking history. Exactly simultaneous saves cannot be guaranteed
collision-free. Serialize new-ticket creation if needed. If Excel reports
a write/verification warning or connection timeout, inspect Tracker, Ticket
Assignments and Activity History before retrying. Do not blindly duplicate
a saved update. Direct Excel edits do not create dated effort logs. Period
metrics cannot infer historical hours missing from the workbook. If Excel
does not support the Office dialog, use the normal task pane.

VALIDATION
Automated Node tests passed: base tracker, assignment logic, mock workbook
read/save/history, dashboard renderer, expanded-view protocol. Syntax checks
passed. The real browser UI test is supplied but could not be executed in
the build environment (Chromium executable unavailable). Live Excel Online,
SharePoint permissions, actual coauthoring and display need the test above.
