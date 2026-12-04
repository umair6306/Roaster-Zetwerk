# Roaster Zetwerk

Internal **Google Apps Script** web app for shift-roster management at Zetwerk. Supervisors and
Managers upload roster changes, Admins approve or reject them, and Agents raise shift-change
requests that flow through Manager and Admin approvals over email — all backed by a single
Google Spreadsheet.

> **Portfolio / demo copy.** This repository is a sanitised showcase of an internal tool.
> Every email address is a placeholder on the reserved `example.com` domain, all people named in
> the documentation are fictional, and no credentials, script IDs or spreadsheet IDs are
> included. Replace the placeholder addresses in `Code.gs` (`VIEW_ONLY_EMAILS`,
> `ADMIN_APPROVER_EMAILS`) and the `Users` sheet before running it against real data.

---

## Engineering highlights

* **Server-authoritative authorisation** — every mutation re-verifies the signed-in Google
  account against the `Users` sheet; role decisions are never trusted from the client.
* **Append-only schema evolution** — new workflow columns are header-guarded and appended to the
  right of the existing range, so a live spreadsheet upgrades itself with no migration step and
  no data loss.
* **Batched sheet I/O and server-side paging** — reads are cached per execution, and request /
  audit data is paged and filtered on the server to keep payloads small.
* **Tokenised email approvals** — approve/reject links are single-use tokens with an expiry,
  validated against the request group before any write happens.
* **Partial-failure-safe batch processing** — upload rows are processed individually; failures
  stay `Pending` and are reported back instead of aborting the whole batch.
* **Poll-based soft refresh** — a change token lets other open sessions refresh only the active
  view, pausing while the user is typing or has a dialog open.
* **Mocked test harness** — the upload-rejection workflow is covered by a Node harness with an
  in-memory Apps Script API stub (`tests/upload-rejection.test.js`).

## Features

* **Role-based access** — `Admin`, `Supervisor`, `Manager`, `Agent` and hard-coded read-only
  `Viewer` accounts, resolved from the `Users` sheet on every session.
* **Dashboards & roster views** — next-day roster, supervisor roster, agent grid with date
  filters, clipboard/CSV export.
* **Upload Roaster** — Excel/CSV upload (`.xlsx`, `.xls`, `.csv`) with auto-detected Emp Code,
  name and date columns, BU-scoped validation, and an in-app preview before submitting.
* **Upload approvals** — submitted batches sit in `PendingUploads` until an Admin approves or
  rejects them. **Rejection requires written remarks**, which are stored on the row and emailed
  to the uploader with a greeting and the list of rejected entries.
* **Shift-change requests** — one request can hold many agents/dates; Supervisor requests route
  Manager → Admin, Manager requests go straight to Admin, with tokenised approve links in email.
* **Audit log** — paged, filterable history of approvals, rejections and deletions.
* **Soft auto-refresh** — clients poll a change token every few seconds and refresh only the
  active view; pauses while a modal is open or the user is typing.

## Project structure

| File | Purpose |
|---|---|
| `Code.gs` | All server-side logic: auth, sheet access, requests workflow, upload processing, emails, audit log. |
| `Index.html` | Entry template (`doGet`), loads Style + JavaScript. |
| `JavaScript.html` | The whole client app: routing, views, filters, modals, XLSX parsing. |
| `Style.html` | Global stylesheet (single `<style>` block). |

The app is a single HTML-service web app: `Index.html` includes `Style` and `JavaScript` through
`HtmlService.createHtmlOutputFromFile` template includes (`<?!= include('Style'); ?>`).

## Required spreadsheet sheets

| Sheet | Role |
|---|---|
| `@ALL` | Master employee roster. A–J fixed fields; **K onwards are one column per date** (shift values). |
| `Users` | Access control: `A=Email`, `B=Role`, `C=Name`, `D=BU Groups`, `E=Emp Code`. |
| `Requests` | Shift-change requests, one row per change, grouped by Group ID (cols A–AB). |
| `PendingUploads` | Upload batches awaiting approval. **J = Uploader Email**, **K = Rejection Remarks** (created automatically). |
| `Supervisor` | Supervisor reference view (columns configured by `SUPERVISOR_SHEET_FIRST_COLUMN` / `LAST_COLUMN`). |
| `AuditLog` | Append-only audit trail. |

## Configuration

Key settings at the top of `Code.gs`:

| Constant | Meaning |
|---|---|
| `VIEW_ONLY_EMAILS` | Hard-coded, read-only stakeholders (checked before `Users`). |
| `ADMIN_APPROVER_EMAILS` | Final Admin approvers notified after Manager approval. |
| `EMAIL_APPROVAL_TOKEN_HOURS` | Lifetime of email approval links (default 168 h). |
| `ROSTER_CURRENT_MONTH_ONLY` | Limit roster views to the current month. |
| `REQUEST_PAGE_SIZE_*`, `AUDIT_PAGE_SIZE_*` | Server-side paging sizes. |
| `UPLOAD_REJECTION_REMARKS_MAX` | Max length of rejection remarks (default 1000). |

## Deploying

1. Create a new Apps Script project bound to the roster spreadsheet (or standalone).
2. Paste `Code.gs`, `Index.html`, `JavaScript.html`, `Style.html`.
3. **Deploy → New deployment → Web app**; execute as *User accessing the web app*, access per policy.
4. On updates: replace the changed files → **Save** → **Deploy → Manage deployments → Edit →
   New version** (keeps the same URL).

No trigger installation is required for normal use. `onEdit` publishes change events
automatically; `handleRosterSpreadsheetChange` is optional for installable change triggers.

### Optional: `clasp` workflow

```bash
npm install -g @google/clasp
clasp login
clasp clone <scriptId>       # or: clasp create --type webapp
# edit locally, then
clasp push
```

Keep `.clasp.json` and `.clasprc.json` out of version control (see `.gitignore`).

## Conventions

* Existing spreadsheet columns are preserved; new workflow metadata is **appended** to the right
  of the existing range and header-guarded, so old sheets upgrade themselves.
* Every mutating server function verifies the role with `verifyUser` / `verifyAllowedRoles_` and
  returns `{ success, message }`; the client surfaces failures as toasts.
* Mutations publish a change token via `withAppEvent_` so other open sessions refresh.

## Running the tests

```bash
node tests/upload-rejection.test.js
```

The harness stubs `SpreadsheetApp`, `MailApp`, `Session`, `PropertiesService` and `Utilities`
in memory, loads `Code.gs` into a sandbox, and asserts the rejection contract: blank remarks are
refused, remarks land in `PendingUploads!K`, exactly one email goes to the uploader with the
greeting and remarks, and the approve path still behaves as before.

## Support

For access requests, add the user to the `Users` sheet; for behaviour changes, raise a change
request with the Admin approvers configured in `Code.gs`.
