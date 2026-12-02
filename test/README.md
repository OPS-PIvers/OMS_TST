# Tests

Google Apps Script has no local runtime, so the suite loads the real `Code.js`
(plus `config.js`) into a Node `vm` context alongside stand-ins for the services it
uses — `SpreadsheetApp`, `Session`, `LockService`, `PropertiesService`, `Utilities`,
`MailApp`, `ScriptApp`, `HtmlService`. Sheets are plain 2-D arrays, so a test can
assert on what a function wrote as easily as on what it returned.

```bash
node test/run.js       # no dependencies, no network
```

| File | What it is |
| --- | --- |
| `apps_script_env.js` | The sandbox. `createEnv({ activeUser, sheets, files })` returns `run` / `attempt` helpers; `run` refuses names ending in `_`, exactly as `google.script.run` does. |
| `fixtures.js` | A two-building district (OMS/OHS) with admins, teachers, a multi-building teacher and an archived one. |
| `authorization.test.js` | Who may read what: teachers, admins from the wrong building, and people missing from the directory. |
| `config_times.test.js` | Who may edit a building's settings, and how a period's start/end time resolves (day schedule, building default, then the times baked into the label). |
| `schedule_hours.test.js` | The hours under each name in the Master Schedule: approved only, earned rather than available, year-to-date, combined across buildings, and equal to the Directory's Earned column. |
| `schedule_scheduled_hours.test.js` | The "(+N scheduled)" beside those hours: upcoming and unfiled assignments count, a pending recorded one counts until approved (then it is in the hours instead), denied and cancelled never do, other buildings' coverage counts too. |
| `calendar.test.js` | The per-building calendar: the event comes before the emails, only the building's own admin creates it, a failure still lets the assignment through, and the test-event button. |
| `email_service.test.js` | Whether a building's mail is actually going out (authorized, and the queue draining), and the second-deployment page that installs an admin's own triggers. |
| `assignments.test.js` | Coverage assignments end to end: who may assign, the duplicate guard, the three queued emails, recording (including that it cannot happen twice), cancellation against approved hours, the one nudge, and the signed Record link's expiry. |
| `assignment_edit.test.js` | Editing an assignment: who may, the duplicate guard, the event moved by the admin's trigger before anyone is emailed, the admin choosing who is told, and emails that list only what changed. |
| `ui_flows.test.js` | Replays the `google.script.run` calls `Index.html` actually makes (recorded in `ui_calls.json`) and checks each flow still gets what the page renders. |
| `performance.test.js` | Read cost: App Config is read once per call however many assignments there are, the cache never serves stale or shared config, and each Master Schedule row carries only its own month's items. |
| `queue_lock.test.js` | The every-minute email/calendar trigger: it takes the document lock (never the script lock a Submit waits on), skips the lock and the directory read when idle, still cleans up and still sends with no document lock. |
| `staff_add.test.js` | Add Staff with an email already in the directory: nothing is written until the admin confirms, then they are added to the building and/or reactivated there, balances and primary building untouched. |
| `request_notes.test.js` | Notes on Earned and Usage requests: saved from the batch window and the Edit modals, shown to admins and never to teachers, the Earned Notes column added only when needed, and archives keeping School Year in place once it exists. |
| `legacy_globals.test.js` | `Code_legacy.js` stays out of the deployed file set, and what its duplicate globals used to shadow. |
| `record_ui_calls.js` | Regenerates `ui_calls.json`. Needs Playwright; everything else does not. |

## Re-recording the UI calls

`ui_calls.json` comes from driving `Index.html` in Chromium with `google.script.run`
replaced by a stub that forwards every call to this same server code, so the page
gets real responses (refusals included) and the recording is what the UI actually
asks for:

```bash
node test/record_ui_calls.js
```

Re-run it when a change alters which server calls the UI makes, and commit the
result. `node test/run.js` then replays those calls without a browser.

**The recording does not yet cover the assignment screens** — it needs Playwright,
which is not installed in every checkout. Until it is re-recorded, those endpoints
are covered directly in `assignments.test.js`, and `ui_flows.test.js` adds two
static checks over Index.html that need no browser: that it never calls a private
(`_`) server function, and that the endpoints it dispatches by computed name
(`batch${Action}${Type}`, the revert pair) still exist. A full chain-by-chain scan
was tried and removed: Index.html nests template literals and contains regex
literals with quotes in them, so resolving each endpoint by name needs a real
JavaScript parser, and anything less reports phantom failures.

## Adding a server file

`.claspignore` is an allow-list. A new `.js` file is **not** deployed until it is
added there — and Node test files must stay out of it, or `clasp push` would upload
them into the Apps Script project.
