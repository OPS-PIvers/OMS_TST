# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

OMS TST Manager is a Google Apps Script web application for managing TST (Time Saving Team/Teacher) hours at Orono Middle School. Staff can earn time by subbing for colleagues and redeem accumulated credits. The application features role-based access for Admins and Teachers.

## Technology Stack

- **Platform:** Google Apps Script (V8 Runtime)
- **Backend:** [Code.js](Code.js) - Server-side logic using Google Apps Script APIs
- **Frontend:** [Index.html](Index.html) - Single Page Application (SPA)
- **Styling:** Tailwind CSS 3.4.17, **pre-built and inlined** into Index.html (see *Styling build* below) — not the Play CDN
- **Icons:** FontAwesome v6.x (via CDN)
- **Database:** Google Spreadsheet (accessed via SpreadsheetApp)
- **Deployment:** clasp (Command Line Apps Script Projects)

## Development Commands

### Prerequisites
- Node.js and npm installed
- `@google/clasp` installed globally: `npm install -g @google/clasp`
- Logged in to clasp: `clasp login`

### Common Commands

```bash
# Push local changes to Google Apps Script
clasp push

# Pull remote changes from Google Apps Script
clasp pull

# Open the project in browser (Apps Script editor)
clasp open

# Deploy a new version to the existing deployment
clasp deploy -i AKfycbzPvaCCovRLEUVSe05KfRaDlXEs9k64oMCtpcXdOnYzVpP2BW16PaXV5SJVHNk3Ea3TBQ --description "Version description"
```

### Styling build (Tailwind)

Index.html's Tailwind CSS is generated ahead of time and inlined between the `BEGIN/END generated Tailwind CSS` markers in its `<style id="tailwind-css">` block. The page used to load Tailwind's Play CDN, which downloaded ~400 KB of JavaScript on every visit and rebuilt the stylesheet in the browser whenever the page changed.

```bash
npm install          # once: tailwindcss + postcss (build tooling only)
npm run build:css    # after adding/changing classes in Index.html — commit the result
npm run check:css    # what CI runs: fails if the inlined CSS is stale
```

- The theme (OPS colors, Lexend) lives in [tailwind.config.js](tailwind.config.js); [scripts/build-css.js](scripts/build-css.js) scans Index.html (minus the generated block) and rewrites the block on one line.
- **A class added without rebuilding has no styles.** `check:css` runs in `test.yml` and again in `deploy.yml` before `clasp push`, so a stale block cannot ship. Never edit the generated block by hand.
- Tailwind only finds **complete class names written out in the source**. Don't assemble them (`'bg-' + color + '-100'`); write each full name, e.g. in a lookup object.
- `package.json`, `tailwind.config.js`, `scripts/` and `node_modules/` are not deployed (`.claspignore` is an allow-list), and `node test/run.js` still needs none of it.

**Important:**
- Merging to `main` already runs `clasp push` and redeploys the web app through GitHub Actions (see *Deployment Notes*), so the commands above are for deploying outside that flow.
- `clasp push` overwrites remote files completely. Always verify changes before pushing.
- Always use the deployment ID (`-i` flag) to update the existing web app deployment rather than creating a new one.
- [.claspignore](.claspignore) is an **allow-list**: only `Code.js`, `config.js`, `Index.html` and `appsscript.json` are pushed. A new server-side file is not deployed until it is added there, and non-Apps-Script files (the Node tests, [Code_legacy.js](Code_legacy.js)) must stay out — Apps Script shares one global scope across a project's files and evaluates them in order, so a stray file's top-level code runs on every execution and its duplicate function names shadow the real ones.

## Architecture

### Client-Server Communication

All client-server communication uses `google.script.run`:

```javascript
// Client-side call
google.script.run
  .withSuccessHandler(callback)
  .withFailureHandler(errorHandler)
  .serverFunction(args);
```

Server-side functions in [Code.js](Code.js) are directly callable from the client.

### State Management

The frontend uses a global `STATE` object to manage application state:

```javascript
STATE = {
  user: { email, name, role, staffData },
  currentTab: 'admin-earned' | 'admin-used' | 'teacher-totals' | 'teacher-history',
  dataCache: {}
}
```

### Data Model (Google Sheets)

The application relies on four key sheets within the bound Google Spreadsheet:

1. **Staff Directory** - User directory with roles and balances
   - Columns: Name (A), Email (B), Role (C), Earned (D), Used (E), Carry Over (F), Paid Out (G), Running Total (H, ARRAYFORMULA), Building (I), Archived (J), Last Finalized (K), Pending Finalize (L), Also Notify (M)
   - Role determines access level: "Teacher", "Admin", or "Super Admin"
   - Building (I) supports comma-separated multi-building assignment (e.g. `OMS, OHS`). **The first building listed is the PRIMARY building** (existing implicit convention — `getUserContext` uses `assignedBuildings[0]`).
   - Archived (J): **per-building** soft-delete — a comma-separated list of buildings the person is archived FROM. Archiving from one building doesn't affect others; "fully archived" = archived from all assigned buildings. Auto-created if missing.
   - Last Finalized (K): school-year name of the last year-end roll for this person; prevents double-rolling staff who span buildings. Auto-created if missing.
   - Pending Finalize (L): school-year name set when a **non-primary** building finalizes a shared person (primary elsewhere); drives the "Pending finalize" UI chip and is cleared when the primary building finalizes them. Auto-created if missing.
   - Also Notify (M): optional, up to 3 addresses that get a CC of every **coverage** email sent to this person (assigned, edited, cancelled, reminders), e.g. the teacher a para works with. Set in Add/Edit Staff, checked by `normalizeAlsoNotify_`, applied through `coverageEmailOpts_` → the queue's `options.cc`. It is never an identity: lookups, history and Record links stay on Email (B), so don't put a second address in B instead. Created on the first value set (`setAlsoNotify_`); approval, denial and status-report emails are not copied.
   - When adding rows programmatically, set individual cells and leave H blank so the ARRAYFORMULA fills it (do NOT use `appendRow`).

   **Ownership model (combined totals + primary building):**
   - **Earned hours** may be contributed by **any** building the person works in (each transaction is tagged with its building: earned col N/13, used col H/7). Directory/Totals balances and a teacher's own summary are **combined across all of a person's buildings** — `staffDirectoryData_` computes balances via `calculateDynamicBalances_(null, …)`; `buildingFilter` is used only for directory membership and per-building archived logic.
   - **Carry Over, Paid Out, and finalize** are **owned by the PRIMARY building's admin**. `isPrimaryAdminFor_(ctx, buildingCell)` gates the owned-column writers (`updateStaffBatch`, `updateStaffCarryOver`, `updateStaffMember`): Super Admins always pass; otherwise the admin must be assigned to that person's primary building. Non-primary admins see those columns read-only but can still submit/approve **Earned** for their building.
   - **Carry Over cap (`carryOverMax`)** is a per-building config value (default 12) editable **only by Super Admins** in Settings; `saveBuildingConfig` preserves it for non-Super-Admins regardless of payload. It caps the Carry Over rolled at finalize (excess is forfeited) — manual Carry Over edits are **not** capped.
   - **Approval queues + dashboard counts stay building-scoped** (`getDashboardCounts`, `getPendingEarned/Used`) — do not make these combined.

2. **TST Approvals (New)** - Pending and processed earned requests
   - Columns: Email (A), Name (B), SubbedFor (C), Date (E), Period (F), TimeType (G), Hours (H), Approved (I), ApprovedTS (J), Denied (K), DeniedTS (L), DenialReason (M)
   - Filtering logic: Pending = NOT Approved AND NOT Denied
   - **Notes** is an optional column found by its header ("Notes"), not a fixed letter: `ensureApprovalsNotesCol_` adds it after the last used column (O on a standard sheet) the first time anyone saves a note, so a sheet that never gets one is unchanged. Usage keeps its note in its own column G. Notes are typed by admins (Add TST Requests, the Edit modals), capped at 500 characters (`cleanRequestNote_`), shown in the pending queues and an admin's staff history, and never returned to teachers (`teacherHistory_` has none; `getStaffHistoryWithActions` drops them for non-admins). They are not in Form Responses 1 or any email.
   - Archive sheets keep their **School Year** column where it was when the archive was created; a source column added later (Notes) goes after it. All writes go through `appendArchiveRows_`, and `archiveRowsWithLabel_` / `restorePriorYear` find the label by the School Year header. Don't go back to "label = one past the source width".

3. **TST Usage (New)** - Pending and processed usage requests
   - Columns: Email (A), Name (B), Date (C), Used (D), Status (E), Timestamp (F)
   - Filtering logic: Pending = Status is false/empty

4. **Form Responses 1** - Raw Google Form submissions
   - Source of truth for form-based earned requests
   - Synced to TST Approvals (New) via `onFormSubmit()` trigger

5. **TST Assignments** - Coverage the admin has assigned (auto-created)
   - Columns: ID (A), Created (B), Building (C), Assigned By (D), Assigned By Name (E), Sub Email (F), Sub Name (G), Covered For (H), Covered For Email (I), Date (J), Period (K), Time Type (L), Hours (M), Note (N), Note To Sub (O), Note To Covered (P), Status (Q), Recorded TS (R), Recorded By (S), Nudged TS (T), Calendar Event ID (U), Calendar Status (V), Notified TS (W), Cancelled TS (X), Cancelled By (Y), Edited TS (Z), Edited By (AA), Change Notice (AB)
   - Column indexes live in `A_` and the status values in `ASSIGNMENT_STATUS_` (`Assigned` → `Recorded` | `Cancelled`); use those rather than literals.
   - The row is written **when the admin assigns**, not when the teacher acts. That is what makes the app the record: the Assignments queue, Cancel/Reassign/Remind, Record-on-behalf, the nudge and the duplicate guard all read it, and it is why an un-acted-on assignment is still visible.
   - Covered For Email is blank for free-text entries ("Activity Bus"), which is the only reason the covered-for notification is ever skipped.
   - Calendar Status drives the calendar state machine (`CAL_`): blank (no calendar) → `Pending` → `Created` | `Failed: <reason>`, `Pending Delete` → `Deleted`, and `Pending Update` → `Created` | `Failed: <reason>` after an edit. Change Notice holds the edit's "before" snapshot and who to email (JSON) until the trigger sends the change emails, then is cleared. Notified TS records when the assignment emails actually went out — a cancellation checks it, because emailing someone that a coverage is off when they were never told about it is worse than saying nothing. Cancelled TS / Cancelled By are written by `cancelAssignment`; they exist so the re-assign warning can say *who* called it off and *when*, which is what tells an admin whether they cancelled it themselves by mistake. `assignmentsSheet_` fills a short header out on its own, so a sheet from an earlier version migrates without anyone touching it.
   - Rows archive to **TST Assignments Archive** at year-end, by building (`archiveAssignmentsForBuilding_`).

6. **TST Schedule Notes** - Admin notes on Master Schedule cells (auto-created)
   - Columns: Building (A), Month (B), Period (C), Day (D), Note (E), Updated (F), Updated By (G), Teacher Email (H)
   - For things availability can't say ("7th grade team meeting") so the admin doesn't pick someone who listed themselves there. **Admin-only both ways** — `getScheduleNotes(building)` reads, and `updateSchedulePeriod`'s optional `dayNotes` / `notesAllMonths` args write. Omitting `dayNotes` leaves notes untouched; "every month" copies to all of `MONTH_ORDER`. Kept out of `getScheduleData` so its month-keyed shape stays as is.
   - **A cell holds a list of notes**, one row each, read back in sheet order as `{ month: { period: { Mon: [{ text, email }] } } }` (up to `SCHEDULE_NOTES_PER_CELL_` = 10, 200 characters each; line breaks are kept and drawn). `dayNotes` takes the same `[{ text, email }]` per day; a plain string per day is still accepted as one whole-period note.
   - **Teacher Email** blank = about the whole period (drawn at the top of the cell); set = about that person in that cell, drawn on their card. A note about someone not listed in the cell is drawn at the top with their name, so removing a teacher from a cell never hides a note. A sheet from before the column existed gains it on the next save, and its rows read as whole-period notes.
   - A teacher note must name a member of the building (`prepareScheduleNotes_`, checked before availability is touched, like `dayUpdates`) — **or someone already noted on that period**, so a note about a teacher archived since doesn't make the period impossible to save.

7. **TST Declines** - Jobs a teacher turned down, logged by an admin (auto-created on the first decline)
   - Columns: ID (A), Logged (B), Building (C), Logged By (D), Logged By Name (E), Teacher Email (F), Teacher Name (G), Covered For (H), Covered For Email (I), Date (J), Period (K), Notes (L). Indexes in `D_`.
   - **Job Declined** button (next to Add Request) logs one; the modal's "Declined Jobs" tab lists the building's declines with a count per teacher, and an admin's staff detail shows that teacher's. A decline does not change any balance.
   - **Off for building admins until a Super Admin turns it on for them** (Settings → Job Declined Tracking; `DECLINE_TRACKING_ADMINS` in Script Properties). Super Admins always have it; teachers never get the button or the building list (`canTrackDeclines_` checks role, not just the list). A teacher does see **their own** declines, read-only, on My Report (`getMyDeclines`, self or managing admin): date, who needed coverage and period only, no notes or logged-by, like request notes. `getInitialData.declineTracking` drives the button; every endpoint (`logDeclinedJob`, `getDeclines`, `getStaffDeclines`, `deleteDecline`) re-checks on the server, plus the usual building scoping.
   - This is an admin's record, not a teacher action. Don't add a decline button for teachers (see *Coverage Assignments*).

### Key Server Functions

- **getInitialData()** - Authenticates user, determines role, returns initial app data
- **getDashboardCounts()** - Returns pending request counts for admin badges (admin only)
- **getPendingEarned() / getPendingUsed()** - Fetch pending requests for admin view (admin only)
- **getTeacherHistory(email)** - Fetch complete history for a teacher
- **approveEarnedRow(rowIndex, emailData)** - Approve earned request, optionally send email
- **denyEarnedRow(rowIndex, emailData)** - Deny earned request with reason
- **submitEarned(formObj) / submitUsage(formObj)** - Create new requests
- **processBatch(queue)** - Add TST Requests (Batch), admin only. For an admin a Super Admin has turned **Add Request Emails** on for (Settings; `ADD_REQUEST_EMAIL_ADMINS` in Script Properties, set by `setAddRequestEmailAdmins`, read by `addRequestEmailsOn_`), the modal shows an "Email each staff member" box, ticked by default, and when it is left ticked (`options.notify`) each staff member gets one email listing what was added for them (`sendAddedRequestEmails_`), sent as the building's admin. Off by default for everyone, Super Admins included: the box isn't shown (`getInitialData.addRequestEmails`), and the server ignores `notify` for an admin who isn't on the list. Requests that weren't added (duplicates, failures) are left out, and request notes never go in it. Batch approve still sends no email
- **batch* functions** - Process multiple actions at once (batchApproveEarned, batchDenyEarned, etc.)
- **sendStatusEmail(email, name)** - Generate and send TST report email
- **assignCoverage(payload)** - Assign coverage: writes the TST Assignments row, then queues three emails (the person covering, the person being covered for, the admin's record copy)
- **getAssignments(building) / getMyAssignments(email)** - The admin queue, and a teacher's own (both the coverage they are providing and the coverage arranged for their classes)
- **recordAssignment(id, email) / cancelAssignment(id) / remindAssignment(id)** - Record, cancel, re-send
- **editAssignment(id, payload)** - Edit an open assignment's date, period, duration, covered-for and note (payload as `assignCoverage`, plus `notifySub` / `notifyCovered`)
- **nudgeOutstandingAssignments()** - The one automatic 7am reminder, installed by `setupEmailService`
- **sendTestCalendarEvent(building) / getCalendarTestResult(building)** - Queue and then read the end-to-end calendar check behind Settings' "Send Test Event"
- **getEmailServiceStatus(building)** - Whether that building's mail is actually going out; drives the warning banner
- **setAuthorizeUrl(url)** - **Super Admin only.** The address of the second (user-accessing) deployment

#### Server-side authorization (every public function is callable via `google.script.run`)

Any signed-in domain user can call any public (non-`_`) function from the browser console, so each endpoint checks on the server. Public wrappers authorize, then call a private `_` variant; internal code calls the `_` variants directly. Apps Script does not expose functions ending in `_` to the client.
- **Request rows** (approve/deny/delete/edit/revert Earned & Used, and the `batch*` versions): `authorizeRequestRows_(ctx, 'earned'|'used', rows)` — Admin/Super Admin; row must be an integer within the sheet (>= 2); the row's building (Approvals col N, Usage col H, blank = OMS) must be one of the caller's buildings (Super Admins: any). Batches authorize **every** row before applying anything.
- **Acting for staff** (`processBatch`, `adminSubmitRequest`, `sendStatusEmail`, `sendBatchStatusEmails`, `assignCoverage`): `assertCanManageStaffEmails_(ctx, emails)` — admin sharing a building with each person (Super Admins: anyone); all checked up front. `assignCoverage` checks the person covering **and** the person being covered for.
- **Self or manager** (`submitEarned`, `submitUsage`, `getTeacherHistory`, `getStaffHistoryWithActions`): `assertSelfOrManagerOf_(email)` — the session user's own email, or an admin who manages that person (covers View As).
- **Assignments** (`getAssignments`, `cancelAssignment`, `remindAssignment`): `assertCanManageAssignment_(ctx, a)` — Admin/Super Admin, and the assignment's building must be one of the caller's (Super Admins: any). `getAssignments` resolves its building through `allowedBuildingFor_` like every other queue, so a bad filter falls back to the caller's own building rather than returning the district.
- **Recording** (`recordAssignment`): `assertSelfOrManagerOf_(target)` — the teacher's own, or an admin who manages them (which is Record-on-behalf). The target must match the assignment's Sub Email, so a valid session cannot record someone else's row. `recordAssignment_` **claims the row before writing the earned request** (status → `Recorded`, then `submitEarned_`, rolling back on failure), the same way `processEmailQueue_` claims a queue row — that is the duplicate guard, and a double-click or re-opened link cannot produce two requests.
- **Record links**: `sendAssignmentEmails_` builds them with `buildAssignmentLink_`, HMAC-SHA256-signed with `COVERAGE_LINK_SECRET` in Script Properties (auto-created). The signature covers only `action`, `id` and `tEmail` — every other detail is read from the assignment row, so nothing about the coverage can be forged from a URL. `doGet` rejects links failing `verifyAssignmentLink_`; `handleAssignmentRecord_` also requires the signed-in user to be the invited teacher, and refuses a cancelled, already-recorded or **expired** assignment (`ASSIGNMENT_LINK_DAYS_`, 14 days past the coverage date).
  - Every emailed link comes from `scriptUrl_()`, which returns the **main deployment's fixed URL** (`WEB_APP_URL_`). Don't switch it back to `ScriptApp.getService().getUrl()`: emails go out from the admin's trigger, where that call hands back the second ("user accessing") deployment, and a teacher opening that sees Google's "Sorry, unable to open the file at this time". If the main deployment ID ever changes, update `WEB_APP_DEPLOYMENT_ID_` along with `deploy.yml`.
  - The email template styles are **inline** (the `<style>` block is kept only as a fallback). Gmail and Outlook drop `<style>`, which is what turned the button into a bare link.
  - The **in-app** Record button deliberately has no expiry: the emailed link is a bearer token sitting in an inbox, the button is an authenticated action on a row the admin created. Don't "fix" this inconsistency.
  - Old `accept` / `reject` links from the request-era flow are answered with a plain "no longer valid" page rather than a forged-link error.
- **Reads are scoped too** — the queues and the directory are as sensitive as the writes:
  - **Admin queues** (`getPendingEarned`, `getPendingUsed`, `getDashboardCounts`): `assertAdmin_` plus `allowedBuildingFor_`. The counts are derived from the same `pendingEarnedFor_`/`pendingUsedFor_` helpers as the lists, so a badge can never disagree with the queue under it.
  - **Directory** (`getStaffDirectoryData`, and the `staffData` in `getInitialData`): `directoryFor_(ctx, building, …)` decides what comes back — an admin gets the building's full table, a Teacher gets their own row plus **name/email only** for colleagues (the Submit forms need to name who was covered), and anyone not in the directory gets `[]`. The unrestricted reader is `staffDirectoryData_` (private).
  - **Schedule** (`getScheduleData`): admins get the building's grid; a teacher gets only their own availability rows (the teacher Schedule tab renders nothing else).
  - A missing or unauthorized `buildingFilter` **falls back to the caller's own building** rather than returning the district — no public read is district-wide.
- **`allowedBuildingFor_(ctx, requested)`** is the one building rule for reads and schedule writes: no request (or an unknown code) means the caller's own building; Super Admins may name any configured building; everyone else may name one of their own assigned buildings (so a multi-building admin who switched school sees that building's queue). Returns `null` when the request isn't allowed — read endpoints fall back, `updateSchedulePeriod` throws.
- **Maintenance entry points**: `syncMissingSubmissions` is admin-only (run from the Apps Script editor). `processEmailQueue` and `nudgeOutstandingAssignments` must stay public for the triggers `setupEmailService` installs, so they allow trigger invocations (`isTriggerEvent_` compares `e.authMode` against the real `ScriptApp.AuthMode` enum, which a `google.script.run` payload cannot carry) and require an admin otherwise. `setupEmailService` is admin-only.
- `onFormSubmit` stays public for its trigger but refuses events without a live `Range` (i.e. calls from the client).
- The staff detail modal locks row actions for requests filed under a building the admin doesn't manage (`canActOnRequestBuilding`), mirroring the server.
- Aggregation helpers that read across the whole district are private: `calculateDynamicBalances_`, `calculateMonthlyHours_`, `getPendingEarnedMap_`.

#### Staff Management (admin-only, self-authorizing via `getUserContext`)

- **addStaffMember(data)** - Add a staff member. `data = { name, email, role, building, carryOver, paidOut }`. Building accepts comma-separated codes. Writes individual cells (never `appendRow`) to preserve the column-H ARRAYFORMULA. Returns `{ added: true }`. **If the email already exists it writes nothing** and returns `{ exists: true, name, email, buildings, archivedFrom, missing, archived, active, nameDiffers }` (`missing`/`archived`/`active` classify only the requested building(s)); the client shows an "Already in the Directory" notice. The one-click fix is the same call with `resolveExisting: true`, which appends each missing building (so the existing primary stays primary) and removes each requested building from Archived, leaving name, role and balances alone. A building admin adds to `data.building` when it is one of their own (the building they switched to), else their primary. Never go back to merging silently: re-adding someone archived here used to report success while nothing changed.
- **updateStaffMember(email, data)** - Edit a staff member matched by (unchanged) email. Email is never rewritten because it keys all transaction history.
- **archiveStaffMember(email, building) / restoreStaffMember(email, building)** - Add/remove a building from the per-building Archived (J) list. Defaults to the caller's current building.
- **deleteStaffMemberPermanent(email)** - **Super Admin only.** Deletes the spreadsheet row; only permitted for fully-archived staff (archived from every assigned building).
- **getArchivedStaff()** - **Super Admin only.** Returns fully-archived staff (for the Settings permanent-delete list).
- **getStaffDirectoryData(buildingFilter, targetEmail, includeArchived)** - Reads the directory through `directoryFor_` (see Server-side authorization: admins get the full table, teachers a name/email roster plus their own row). Earned/Used are **combined across all buildings** (`buildingFilter` only controls membership + the per-building `archived` flag). Also returns `primaryBuilding`, `pendingFinalize` (bool) and `pendingFinalizeYear`. Archived staff are excluded unless `includeArchived` is true. Server-side callers use the private `staffDirectoryData_(…)`, which has the same signature and no role check.
- **isPrimaryAdminFor_(ctx, buildingCell) / assertPrimaryAdminFor_(…)** - Gate owned-column edits (Carry Over / Paid Out). True for Super Admins, or when the caller is assigned to the staff member's primary (first-listed) building.

#### Coverage Assignments

Coverage is **assigned**, not requested — there is no accept/decline handshake. A teacher who is picked is expected to cover, and a genuine conflict goes to their administrator directly. Don't reintroduce a decline path (including a Google Calendar RSVP prompt); it was removed deliberately, because an easy "no" was being used to opt out in the moment.

- **Assign** from the Schedule grid (hover a teacher's cell) or via Reassign. The modal mirrors the teacher's own Submit form rather than hardcoding Full/Half Period: a `periods` building gets its configured `coverageTypes`, a `time_range` building gets start/end pickers with hours from the span (matching how OIS/SE record time everywhere else).
- **Duplicate guard:** a **live** assignment for the same person, date and period is refused outright — no confirmation makes two of the same coverage correct. Two other cases are questions rather than refusals, and both come back as `{ conflict: true, existing: [...], cancelled: [...] }` (the block-with-override shape `finalizeSchoolYear` uses); the client confirms and re-sends with `force: true`:
  - `existing` — a *different* period on the same date, which is legitimate.
  - `cancelled` — this exact date and period was assigned to this person and then **cancelled**. Putting someone straight back on a period they were just let off is usually a slip, but it is also precisely how an admin undoes an accidental cancellation, so it warns rather than blocks. Sorted most-recently-cancelled first, and carries `cancelledBy` / `cancelledOn` so the dialog can name them. A cancellation for a different period or date does not warn — that was never the coverage being called off.
- **Edit** (pen icon, open assignments only) reopens the Assign modal on the row. The person covering is fixed — changing them is Reassign, because their emailed Record link is signed for them. Same duplicate guard and staff-management check as assigning; a date moved to today or later clears Nudged TS. The admin ticks who is emailed (covering / covered for); the email lists only what changed, a reader with nothing visible changed is skipped, and a change of covered-for person tells the new one coverage is arranged and the old one it no longer covers them. With a calendar the row goes to `Pending Update` and the admin's trigger moves the event (title, time, description, guests — or creates it if it never existed), *then* sends the emails; a second edit before the trigger runs keeps the first one's "before". An assignment not yet announced (`Notified TS` blank) needs no change email. Cancelling a `Pending Update` row turns it into `Pending Delete` and drops the change emails.
- **Cancel** removes a *pending* earned request and emails both staff. If the hours are already **approved** it refuses and points at the existing Revert flow — approved hours are never clawed back silently.
- **Filed without pressing Record:** a teacher who files the hours through the Submit form or the Google Form instead of the Record button still records the assignment. `linkFiledAssignments_` matches a non-denied earned row by email + date + `periodKey_` (the period name without bell times) and marks it `Recorded` with Recorded By `filed`. It runs at filing time (`processEarnedSubmission_`), when the queues are read (`assignmentsFor_`, `getMyAssignments`) and before the nudge. Before it existed, such an assignment sat at "Not recorded" with the hours already approved, and Cancel — the only button that looked like a fix — emails both staff. `recordAssignment_` likewise skips `submitEarned_` when a matching request already exists.
- **Reminders:** one automatic nudge at ~7am the day after the coverage date (`nudgeOutstandingAssignments`, marked via Nudged TS so it fires once), plus a manual Remind button. A manual reminder counts as the one nudge.
- **Assignments tab history:** the list opens on the assignments still open (status `Assigned` — upcoming, or past and not recorded); Recorded and Cancelled ones sit behind "Show recorded & cancelled (N)" (`STATE.showAssignmentHistory`, kept for the session). It only changes what is drawn: `getAssignments` still returns every row, and nothing is moved to another sheet — the duplicate guard, the cancelled-reassign warning and `linkFiledAssignments_` all need the full history in one place.
- **Badges:** the admin Assignments badge and the teacher's Assignments badge both count only **past-date, not-yet-recorded** coverage. Upcoming assignments are not actionable, so counting them would leave a permanent number on the tab. The admin count comes from `assignmentsFor_`, the same helper as the list, so badge and list cannot disagree.
- **Emails all go through the queue** (`addToEmailQueue_`), which is what makes the **building's own admin** the sender. Nothing about an assignment may call `MailApp.sendEmail` directly — that was the bug in the old `sendCoverageRequest`, which sent as the deployer.

#### Period times, and how a period reads to a person

- **Never put a stored time in front of someone.** Times are stored 24-hour; `periodDisplay_(building, period, date)` produces what a person should read — `Period 3 (10:24 AM – 11:04 AM)`. It strips the times out of an OMS label rather than repeating them, and returns just the span for a time-range building whose period *is* the span. Use it in every email, list and calendar description. `a.period` on its own is a storage key, not a label for humans.
- `periodTimesFor_(building, period, date)` resolves in order: **day-group override → building default (`periodTimes`) → times written into the label**. It returns `null` when nothing is configured, and that `null` is meaningful — the calendar reports it instead of inventing a time.
- **OHS runs two bell schedules**: Mon/Wed/Fri are the defaults, Tue/Thu is a `dayGroups` entry. **Spartan Hour only exists on Tue/Thu**, so it deliberately has no default time; assigning it on a Monday reports "no time set for that day". Do not add a Mon/Wed/Fri default to silence that — it would put someone on a calendar at a time that does not exist.
- `parseTimeRange_` reads a **one-digit hour as 12-hour** and a two-digit one as 24-hour. That is what keeps `Period 8 - 12:37 - 1:08` from becoming a twelve-hour event while leaving an `<input type="time">` value alone.
- `getConfig()` reads the App Config sheet **once per execution** (`configRowsMemo_`) and parses a fresh copy for each caller, so callers may still mutate what they get. `periodDisplay_`, `calendarIdFor_` and friends run once per assignment in the queues and the schedule; re-reading the sheet each time made those screens slower with every assignment ever made. Apps Script gives every execution fresh globals, so the memo never outlives a request; anything that writes App Config must clear it (as `saveBuildingConfig` does). The test harness calls `resetExecutionCache_()` before each simulated call.
- `config.js` seeds App Config **only when the sheet does not exist**, so editing it does nothing to a district already running — a schedule added to `config.js` later never appears, and Settings shows empty time fields while the times are perfectly well defined in the source. **Settings → Periods → "Load Built-In Schedule"** (`installBellSchedule(building)`) copies them across, leaving calendar ID, carry-over cap and name untouched.
  - `installBellSchedule` **requires an explicit building** rather than falling back to the caller's own the way reads do. It replaces a building's periods, and the Apps Script editor's Run button passes no arguments, so a default would quietly rewrite the wrong school.

#### The TST Calendar (per building)

Each building has its own calendar, and **a blank `calendarId` means that building has no calendar** — no event, no calendar sentence in any email, no failure alerts. There is no separate on/off switch, so the two can never disagree. `calendarName` is typed by the admin and is what the emails say ("added to the OMS TST Calendar"); `calendarNameFor_` falls back to "<Building> TST Calendar".

**The building's own admin creates the event, through their trigger** — not the web app. The app runs as the deployer (`executeAs: USER_DEPLOYING`), so anything it created would be owned by the deployer rather than by the admin whose calendar it is. `processEmailQueue` therefore runs `processPendingAssignments_()` before draining the mail queue, scoped to the trigger owner's buildings.

That ordering is deliberate and load-bearing:

- `assignCoverage` writes the row with `Calendar Status = Pending` and **sends nothing**. The admin's next trigger run creates the event, then sends the three emails — so the "added to the ... TST Calendar" line only ever appears when there is really something to look at. A building with no calendar skips all of this and emails immediately.
- A failure never blocks the assignment. The emails still go (minus the calendar sentence), the row records `Failed: <reason>`, and `alertCalendarFailure_` emails the admin. A missing period time is reported as such rather than guessed at — see `periodTimesFor_`.
- **Cancelling** marks `Pending Delete`; the trigger removes the event and *then* sends the cancellation emails, so they never claim a removal that has not happened.
- Guests are added with **`sendInvites: false`**. Google's own invite carries a Yes/No/Maybe prompt, which would put a decline button back into a flow that deliberately has none. Do not turn it on.
- **Settings → Send Test Event** (`sendTestCalendarEvent`) queues a job the building admin's trigger picks up, creating and removing a throwaway event. That is the only check that proves the calendar ID, the admin's edit rights *and* their trigger together; validating the ID from Settings would run as the deployer and prove none of it. The result comes back through Script Properties (`CAL_TEST_<building>`) and the client polls `getCalendarTestResult`.

**Setup each building admin needs:** "Make changes to events" on their building's calendar, plus the trigger from **TST Admin → Authorize Email Service**. A building whose admin has no trigger will leave assignments sitting at `Pending` and send nothing — the stalled-queue banner is what surfaces that.

#### Year-End Finalize (primary-aware)

- **finalizeSchoolYear(yearName, building, force)** - For staff whose **primary** building is `building`: snapshots their **combined** totals into a new metadata-tagged sheet, rolls their combined remaining balance into Carry Over and zeros Paid Out (once per person per year, via Last Finalized), and archives **all** of their approved transactions across **every** building so combined Earned/Used reset to 0. Staff assigned here but whose primary is elsewhere are **not** changed — they get a Pending Finalize flag (cleared when their primary finalizes). Building admins finalize their own building; Super Admins may pass a building.
  - **Carry Over cap:** the rolled Carry Over is capped at the building's `carryOverMax` (default 12; see `carryOverMaxFor_`). Anything above the cap is **forfeited**. The snapshot sheet records `New Carry Over` and `Forfeited` columns for audit.
  - **Block-with-override:** when `force` is falsy and any primary-here staff would roll **above** the cap, the function makes **no changes** and returns `{ blocked: true, cap, overCap: [{name, email, projected, over}] }` so the UI can list the offending staff. Call again with `force = true` to proceed and forfeit the excess. On success returns `{ building, name, count, pending, cap, forfeitedCount }`.
- **archiveTransactionsByEmails_(emailsLower, yearName)** - Archives every approved transaction (all buildings) for a set of staff emails (used by primary finalize). The older `archiveBuildingTransactions_`/`archiveRowsByBuilding_` (by-building) are kept for backward compatibility.
- **archivePriorYear(building, cutoff, label, apply) / restorePriorYear(label, apply)** - **Super Admin only**, one-off repair for a building that skipped finalize and set Carry Over by hand. Moves approved **Earned and Used** rows dated before `cutoff` (Earned col E, Used col C) for staff whose **primary** building is `building` to TST Approvals Archive / TST Usage Archive, tagged with `label`; touches nothing else. Both sides always move together — removing only one shifts every balance by the other. Dry run unless `apply === true`; the dry run returns each person's balance now and after (`byPerson`) plus `goesNegative`, so the hand-entered Carry Over can be checked first. `restorePriorYear(label, true)` moves everything back. Run from the web app console via `google.script.run`.
- **listArchivedYears(building) / getArchivedYearData(sheetName)** - List and read the year-end snapshot sheets (scoped to the caller's building; identified by developer metadata, not name).

#### View As (admin → teacher)

- **getViewAsData(targetEmail, building)** - Returns a `getInitialData`-shaped payload for a **Teacher** so an admin can use the app exactly as that teacher. Requires Admin/Super Admin; non-Super-Admins must share a building with the target (`assertCanManageRow_`), and the returned `buildings` are limited to the buildings they share. Admin/Super Admin targets are rejected. Logs `[View As]` to the execution log.
- **saveAvailability(month, list, targetEmail, periodsShown, copyToLaterMonths)** - `targetEmail` is passed only during View As (same authorization as above); otherwise the session user is used. `periodsShown` limits which of the person's rows for that month get replaced: availability rows aren't building-tagged and buildings name periods differently, so a multi-building teacher saving one building's grid keeps their rows for the other building. `copyToLaterMonths` writes the same availability into every later month too (replacing them, same period scope), so a teacher fills in September once and adjusts month by month. The teacher form's "Also use this for … – June" box starts ticked only while every later month is still empty for them, so it never quietly replaces an adjustment.
- **copyScheduleForward(fromMonth, building, periods)** - Admin only ("Copy a month forward" on the Master Schedule; building via `allowedBuildingFor_`). Copies each member's `fromMonth` rows into every later month **that member has not filled in yet** — a month already entered is never overwritten, so it is safe to re-run. Scoped to the building's members and periods.
- **getScheduleData(buildingFilter)** - Membership matches the Directory (`staffDirectoryData_(building)`): staff assigned to the building anywhere in a multi-building list and not archived from it, compared by lowercased email. Hours/pending lookups are also lowercased; pending requests use the same building as the schedule. The building rule lives in `allowedBuildingFor_(ctx, requested)` and membership in `scheduleMembers_(building)`; the grid itself is built by `scheduleData_(building, onlyEmail)`, and a Teacher caller is limited to their own rows.
  - The number under each name is **approved hours earned so far this school year**, combined across the person's buildings — literally `calculateDynamicBalances_(null).earned`, the same value the Directory's Earned column shows, so the two screens cannot disagree. It is what the grid sorts by, so whoever has contributed least is offered first.
    - **Earned, not available.** Used hours, Paid Out and Carry Over must never be subtracted from it. It measures who has been covering, not who has hours banked — someone who covers constantly and spends it all must not read as the least busy person in the building. Don't "fix" it to match the Directory's Running Total.
    - Pending and denied rows are excluded. Counting a denied request would steer coverage away from the person whose request you turned down, and pending coverage is already surfaced in the same cell by its own hourglass.
    - **Scheduled hours sit beside it, never inside it**: "6.0 hrs earned (+2 scheduled)". `scheduledHoursMap_` gives each entry `scheduledHours` — coverage already assigned but not yet approved, combined across buildings — and the grid **sorts on `hours + scheduledHours`**, so the person booked for next week isn't offered first just because those hours aren't approved yet (a building admin's request). An assignment counts until its hours are approved, then they are in `hours` instead, so nothing is counted twice: *Assigned* counts unless an approved request matches it; *Recorded* counts only while its request is pending (denied or deleted means those hours aren't coming); *Cancelled* never. Matching is email + date + period name (`earnedKey_`), as in `linkFiledAssignments_`. `hours` itself must still equal the Directory's Earned.
    - It is **not** date-filtered, so it is the same number in every month a person appears in — the months organise availability, not hours. `finalizeSchoolYear` deletes approved rows from the sheet, and that is what resets it. An earlier version bucketed by month against the real clock; the building admins asked for a running total instead.
  - Each entry's `pendingRequests` carry `month` and `weekday` (`getPendingEarnedMap_`), and the hourglass only shows in the grid cell that matches both **and the period**, so a pending Tuesday Period 3 submission shows only on that cell. Periods are compared by name (`schedulePeriodKey()` in Index.html: `Period 3 - 9:52 - 10:39` and a legacy `3` both read `period 3`), so editing bell times doesn't strand older requests; a combined period (`Period 4/5`) only matches its own row. A `time_range` building compares no period, the same as the Assigned chips. A request whose date can't be read has a blank month and shows on its period in every column rather than disappearing.
  - A second, **gray** hourglass (`otherPeriodsSameDay()` in Index.html) marks a person who already has a pending request *or* an assignment in a **different** period on that same month and weekday. Narrowing the orange one to the period (#27) took that signal away, and admins use it to avoid taking two preps from someone on one day. It is a warning, not a refusal — the server's same-date conflict prompt is unchanged. Not shown for `time_range` buildings.
  - Each entry's `pendingRequests` and `assignments` are **only that entry's month** (an undated pending request has no month and rides on every row). The client never draws an item outside its month, and sending a person's whole list on each of their availability rows grew the payload with rows × assignments — megabytes by spring.
  - Each entry also carries `assignments` — coverage already assigned to that person, from `assignedCoverageMap_(building)`. The client shows the dates on the person's card in the one grid cell a second booking would collide in (same month, same weekday, same period), with the detail on hover.
    - The source is the **TST Assignments row, not the calendar event**, which is the whole point: the row exists from the moment the admin assigns, so someone who was given coverage and never filed the form still reads as taken. The hourglass beside it only ever knew about a request that was filed, which is how the same person got booked twice.
    - For that reason it is **not gated on the building having a calendar** — a building with no calendar has the same double-booking problem. Where there *is* a calendar, each entry's `calendar` string says where the event stands (on the calendar / still queued / failed), and it is blank when the building has none.
    - Cancelled assignments are excluded (freeing the person up is the reason to cancel); recorded ones stay, flagged `recorded`, until their date passes — but only while the earned request they filed is still pending or approved. Denying or deleting that request is how admins call a recorded coverage off, so it drops the card too (`earnedRequestKeys_`, the same reading `scheduledHoursMap_` uses).
    - **Past dates drop off** — assignments and pending requests alike (`daysSinceDate_ > 0`; today still shows, an unreadable pending date is kept). The cell is month × weekday, so last Friday's coverage otherwise sat on every Friday of the month and read as if the person were still taken; building admins asked for it gone. A past pending request is still in the Earned queue, and an unrecorded past assignment is still in the Assignments tab — the grid only answers "is this person taken that day".
    - The cell match compares the period only in a `periods` building. A `time_range` building (OIS, SE) stores the assignment's period as the **time span that was picked** while its grid row is a placeholder ("Time Range"), so there the month and weekday are the whole cell — `schedulePeriodsAreComparable()` in Index.html is that rule.
    - Assigning from the grid reloads it (`sendAssignment`), so the card the admin is looking at stops saying the person is free.
  - **Only open months are drawn.** `renderAdminSchedule` draws the month headers and the grid of each month in `STATE.expandedMonths` (`adminScheduleMonthBody(month)`); `toggleAccordion` draws any other month the first time it is opened (the content div carries `data-month` / `data-rendered`). Building all ten months and hiding nine was most of the cost of opening the tab. Anything that needs a month's cells must open it first — editing a period already forces its month open.
- **updateSchedulePeriod(month, period, dayUpdates, building)** - Admin only; `building` must pass `allowedBuildingFor_` (defaults to the caller's own building). Only deletes/rebuilds rows for that building's `scheduleMembers_` — buildings can share period names (OIS and SE both use "Time Range"), so other buildings' rows must survive. Rejects (before touching the sheet) any email in `dayUpdates` that isn't a member.
- Client: the eye button in the Directory's Actions column calls `startViewAs(email)`, which stashes the admin's `STATE.user`/`STATE.building` in `STATE.viewAs` and swaps in the teacher; `exitViewAs()` (banner or profile menu) restores them. Teacher actions already send `STATE.user.email`, so submissions made while viewing as someone are recorded under that teacher.

Authorization: add/edit/archive/restore require Admin or Super Admin; non-Super-Admins are scoped to their own building(s). Editing Carry Over / Paid Out and running finalize for a person additionally require being that person's **primary** building admin (or Super Admin). Permanent delete and archived-staff listing require Super Admin.

### Profile Menu (admins)

Switch School (multi-building) · Update Carry Over · Finalize School Year · View Archived Years · Settings (Settings also hosts the Super-Admin "Archived Staff" permanent-delete list).

### Row Index Convention

**Critical:** All row operations use 1-based indices where index 1 is the header row. When working with arrays from `.getValues()`:
- Remove header with `.shift()` before processing
- Map rows to objects with `rowIndex: i + 2` (array index + 2 accounts for 0-based array and header row)
- Delete operations must process indices in **descending order** to preserve row positions

### Frontend Architecture

[Index.html](Index.html) is ~1900 lines containing:
- HTML structure with Tailwind utility classes
- Pre-built Tailwind CSS (inlined; theme with OPS brand colors `ops-blue`, `ops-red`, etc. in `tailwind.config.js`)
- Client-side JavaScript for UI rendering and state management
- Modal system for forms and confirmations
- Toast notification system

### Tab cache (admin tabs)

`switchTab` redraws an admin tab (Earned, Used, Assignments, Schedule, Directory) from the data it last drew (`TAB_CACHE`, filled by each loader via `cacheTab`) while the loader fetches fresh data exactly as before — every visit still fetches. Rules that keep it safe:
- The copy is drawn **locked** (`inert`, dimmed, `aria-busy`) and only unlocked by `tabLoaded()` once the fresh data has been drawn over it. Approve/Deny address rows by number, which shift, so nothing may ever be clicked on a cached copy.
- If the fetch fails, `discardCachedView()` replaces a locked copy with an error rather than unlocking it.
- It is keyed by building + signed-in (or View As) email + `showArchived`, so a school switch or View As never shows someone else's copy.
- `showCachedTab` mirrors each loader's own before/after steps (selection resets, `STATE` fields); keep the two in step when changing a loader.

`updateBadges` sends one `getDashboardCounts` at a time and coalesces calls made meanwhile into a single re-run, so the badge always ends on a count requested after the latest change.

### Role-Based Views

**Admin Views:**
- `admin-earned`: Pending TST Approvals with multiselect for batch approve/deny
- `admin-used`: Pending TST Usage with multiselect for batch approve/delete
- `admin-reports`: Staff directory with balance overview and email functionality

**Teacher Views:**
- `teacher-submit`: Submit earned time. When assigned coverage is waiting to be recorded, a banner points to the Assignments tab instead of listing it here
- `teacher-assignments`: The teacher's own coverage (`getMyAssignments`): **Needs recording** (past, not recorded, with the Record button), **Upcoming coverage**, **Coverage arranged for your classes**, and recorded ones behind "Show recorded" (`STATE.showMyAssignmentHistory`). "Needs recording" uses the same rule as the badge (`countRecordableAssignments`), so the two cannot disagree
- `teacher-schedule`: Own availability
- `teacher-totals`: My Report: balance and full transaction history

### Form Validation & Safety

- Critical actions (Delete/Deny) require user confirmation via modals
- Email notifications are optional for batch operations (performance optimization)
- Denial reasons support predefined options + custom notes
- Database writes target specific column indices - be careful when changing sheet structure

## Custom Color Palette

Defined in [tailwind.config.js](tailwind.config.js) (run `npm run build:css` after changing it):
- `ops-blue`: #2d3f89 (primary brand color)
- `ops-blue-dark`: #1d2a5d
- `ops-blue-lighter`: #eaecf5 (backgrounds)
- `ops-red`: #ad2122 (alerts, denials)
- `ops-red-lighter`: #e5c7c7 (warning backgrounds)

## Important Conventions

### HTML Escaping (XSS)
Staff names/emails, transaction fields (subbed for, period, hours, notes, denial reasons), App Config values (building codes/names, periods, coverage labels), snapshot/archive names and server error messages are all user-controlled.
- **Index.html:** wrap every such value in `escapeHtml()` when building markup (text or quoted attribute). Never interpolate data into an inline handler's JS string (`onclick="fn('${x}')"`) — put it in a `data-*` attribute and read `this.dataset.x`. `showToast()` takes plain text. `openConfirmModal()`'s `message` is HTML, so callers escape what they put in it.
- **Code.js:** use `escapeHtml_()` for values placed in email or `HtmlService` HTML. `sendStyledEmail_()` escapes `subject`/`title`/`buttonText`/`buildingName` itself; `contentHtml` must be escaped by the caller. `handleCoverageAccept_/Reject_` render URL parameters, so always escape them.

### Name Display ("Last, First")
Names are stored "First Last" everywhere. Each person can choose to *see* them "Last, First" from the profile menu (**Show Names As**). It's a personal setting: `saveMyPreferences(prefs)` stores it in Script Properties under `PREFS_<email>`. It always writes the session user's own setting, and `getInitialData` returns it as `preferences`. UserProperties can't be used because the app runs as the deployer. During View As, the admin's own setting still applies.
- In Index.html, draw names through `displayName()` (a staff member) or `displayCoveredName()` (a free-text "covered for", which is only reordered when it matches someone in the directory, so "Activity Bus" is left alone).
- **Only change what is drawn.** `data-name`, `<option value>` and anything sent to the server keep the stored name, because requests and Form Responses are matched on it. Read a selected name from `data-name`, never from an option's visible text.
- Emails, the header's own name, and sentence-style prompts ("Send report to …?", "… is covering your Period 3") stay "First Last".

### Editing Earned Requests
When updating earned requests via `updateEarnedRow()`, **both** sheets must be synchronized:
1. Update "TST Approvals (New)" directly
2. Find matching row in "Form Responses 1" using email + date + period
3. Update the form response row to maintain data consistency

### Delete vs Deny
- **Deny**: Sets Denied flag, preserves record, optionally sends email with reason
- **Delete**: Removes row from BOTH "TST Approvals (New)" AND "Form Responses 1"

### Period Formatting
Class periods are stored as full strings (e.g., "Period 1 - 8:10 - 8:57"). Reference [class_periods.md](class_periods.md) for the complete schedule. Legacy forms may use short numbers ("1") - the `getPeriodOptions()` function handles both formats.

### Email Templates
Styled HTML emails are sent via `sendStyledEmail_()` (private; queued through `addToEmailQueue_()`) with:
- Branded header (Orono Middle School)
- Color-coded content based on action type
- Direct link to web app
- Consistent footer with OPS branding

### Triggers
The `onFormSubmit(e)` function must be set up as an **installable trigger** in the Apps Script editor. This syncs Google Form submissions into the approval workflow.

**Each building admin** installs their own triggers from the spreadsheet menu (**TST Admin → Authorize Email Service**), which is what makes queued mail go out as them. `setupEmailService` installs three: `processEmailQueue` on change, `processEmailQueue` every minute, and `nudgeOutstandingAssignments` daily at 7am. Re-running it clears the old set first, so it is also the fix for a trigger Apps Script has disabled.

Because triggers are per-user, a building admin needs **standing access to the TST spreadsheet** — `processEmailQueue_` reads and writes the Email Queue sheet as the trigger owner. Without it, that building's mail queues and never sends.

**Locking.** `processEmailQueue_` and `processPendingAssignments_` share `queueLock_()` — the **document** lock (script lock only as a fallback) — and only with each other. The script lock belongs to `processEarnedSubmission_`'s duplicate guard; when the processors held it, a teacher's Submit waited behind another admin's whole email batch. They never write the same cells (the processors own Email Queue rows and the calendar columns; a submission appends earned rows and marks an assignment recorded), so keep them on separate locks. Each processor first checks for work without any lock (`emailQueueHasWork_`, `assignmentCalendarHasWork_`), so an idle minute costs one sheet read — no lock and no directory read — and then re-reads under the lock before acting.

A Super Admin's trigger **does not** process other buildings' queue rows (`processEmailQueue_`). It used to, which raced the building admin every minute and made the From name a coin flip. The trade-off is deliberate: a building with nobody authorized queues mail rather than sending it under the wrong name.

### Email service health and the second deployment

Queued mail is sent by each building admin's **own** trigger — that is what makes them the sender. Triggers are per-user, so:

- **Nobody can install one on anyone else's behalf.** The main web app runs as the deployer (`executeAs: USER_DEPLOYING`), so a button in it would only ever create the deployer's triggers again. That is why there is a **second deployment of the same project, configured "Execute as: user accessing the web app"**, reached at `?action=authorizeEmail` (`authorizeEmailServicePage_`). It is admin-gated and renders its own errors, because an Apps Script exception page tells a school secretary nothing.
  - Both deployments serve the same `Code.js`, so **redeploy them together**. The Super Admin stores the second URL via `setAuthorizeUrl`; blank is fine, and the banner then points at the spreadsheet menu instead.
  - It requires the admin to have access to the TST spreadsheet (the trigger binds to it, and the page reads the Staff Directory). That is the same access `processEmailQueue_` needs anyway.
- **The app cannot see whether a trigger exists.** `ScriptApp.getUserTriggers()` only ever returns the *effective* user's, so running as the deployer it cannot enumerate anyone else's. Health is therefore judged from the symptom: `oldestPendingMinutes_` finds mail sitting `Pending` beyond `QUEUE_STALL_MINUTES_` (15). That catches a trigger that was never installed **and** one Apps Script has since disabled — whose failure notice goes to its owner, not to whoever notices the silence. An authorization record (`EMAIL_AUTH_<building>`, written by `installEmailTriggers_`) separates "never set up" from "it broke", because those need different responses.
- `setupEmailService` (menu) and the authorization page share `installEmailTriggers_`, so both install the same three triggers and both are safe to re-run — re-running is the documented fix for a disabled trigger.

## Testing & Debugging

```bash
node test/run.js     # no dependencies, no network
```

[test/](test/) loads the real `Code.js` + `config.js` into a Node `vm` context with mocked Apps Script services (SpreadsheetApp, Session, LockService, PropertiesService, Utilities, MailApp, ScriptApp, HtmlService) and sheets as plain arrays. It covers the authorization rules above, the coverage-assignment flow, the calendar (via a `CalendarApp` stand-in, where an id the account cannot open simply returns null — exactly how a wrong id or a missing share behaves), the `google.script.run` calls [Index.html](Index.html) actually makes (recorded from a real browser into `test/ui_calls.json` by `test/record_ui_calls.js`, replayed without one), and the deployed file set. Run it before pushing; CI runs it on PRs and again before every deploy. See [test/README.md](test/README.md).

`ui_calls.json` is **stale for the assignment screens** — re-recording needs Playwright (`npm i playwright`), which is not installed here. The new endpoints are covered directly by `test/assignments.test.js` with the arguments the client sends, and `ui_flows.test.js` additionally checks statically that Index.html never calls a private (`_`) server function and that the endpoints it dispatches by computed name still exist.

When adding an endpoint, add a case for what a Teacher, an admin from another building, and a Super Admin each get from it.

For debugging in the live project:

1. Use `Logger.log()` in [Code.js](Code.js) - view logs in Apps Script editor (Ctrl+Enter to run functions)
2. Use `console.log()` in [Index.html](Index.html) - view in browser console
3. Test with different user roles by modifying entries in "Staff Directory"
4. Use "Executions" tab in Apps Script editor to view runtime logs and errors

## OAuth Scopes

Defined in [appsscript.json](appsscript.json):
- `https://www.googleapis.com/auth/spreadsheets` - Read/write spreadsheet data
- `https://www.googleapis.com/auth/script.send_mail` - Send emails via MailApp
- `https://www.googleapis.com/auth/userinfo.email` - Get active user email
- `https://www.googleapis.com/auth/script.scriptapp` - Install the email/nudge triggers
- `https://www.googleapis.com/auth/calendar` - Create and remove TST coverage events

**Adding the calendar scope means every admin re-authorizes once** — the deployment prompts on next use, and each building admin must re-run "Authorize Email Service" so their triggers carry the new scope.

## Deployment Notes

- Web app execution: "User Deploying" (runs as the deployer, accesses deployer's sheets)
- Access level: "DOMAIN" (restricted to domain users only)
- Timezone: America/Chicago
- **Merging to `main` deploys automatically.** [.github/workflows/deploy.yml](.github/workflows/deploy.yml) runs on every push to `main` that touches deployable source (`*.js`, `*.gs`, `*.html`, `appsscript.json`, `.clasp.json` or the workflow itself): it runs the tests and `check:css`, then `clasp push --force`, then `clasp deploy -i <main deployment ID>`. Don't run `clasp push`/`clasp deploy` by hand after a merge. It can also be run on demand from the Actions tab ("Run workflow"). A docs-only change (e.g. this file) does not trigger it.
  - It redeploys **only the main deployment**. The second ("user accessing") deployment behind `?action=authorizeEmail` is not touched, so redeploy that one by hand when a change affects it (see *Email service health and the second deployment*).
  - Manual `clasp push` + `clasp deploy` is only for deploying without merging; after a bare `clasp push`, the web app doesn't change until it is redeployed.
