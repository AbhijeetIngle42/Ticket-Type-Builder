# Ticket Type Builder — full project context (for any new LLM / developer)

> Read this file first. It explains what the project is, the data model, every rule the owner has set, the Excel
> ("our format") design, what each app version added, how to test, and the traps to avoid.
> Last updated against `src/v36.jsx` (v35 is what `src/App.jsx` held at last check; v36 = v35 + sheet automation).

---

## 1. What this project is

A single-page **React 19 + Vite + Tailwind 4** web app (`ticket-schema-builder/`) that builds **ticket-type schemas** for a
retail ticketing module (clients: Style Baazar / stylebaazar, SPAR / spar, Pantaloons / pantaloons, Royal Oak, Homecentre, …).
A ticket type = ticket-level settings + **sub-types** + custom fields + a **status workflow** + optional **auto-escalation**.
The app imports / edits / exports these as **JSON** (what the backend stores) and **Excel** (what non-developers fill in).

The owner (user) converts client spec sheets into this schema all the time, updates live (prod) JSON from sheets, and
keeps improving the Excel experience so that people type as little as possible.

* Stack: `react`, `lucide-react`, `xlsx` + **`xlsx-js-style`** (the app imports `xlsx-js-style` for cell styles).
* Run: `npm run dev` (Vite, port 5173; `.claude/launch.json` has a `dev` config). Lint: `npx eslint src/vNN.jsx`.
* **Lint baseline: exactly 24 pre-existing errors in v35/App.jsx** (react-hooks set-state-in-effect, unused vars …). A change must not raise it.
* Everything lives in ONE big file per version: `src/vNN.jsx` (~7,000 lines). `src/main.jsx` imports `./App.jsx`.

### Versioning convention (important)
* Every round of work is done in a **new copy** `src/vNN.jsx` of the previous version; the owner reviews and **merges it into `src/App.jsx` themselves** (currently `App.jsx` is identical to `v35.jsx`).
* **Never edit `src/App.jsx` directly** unless asked. To try a version in the browser, temporarily change `src/main.jsx` to `import App from './vNN.jsx'`, test, then **always revert it to `./App.jsx`**.
* Git: the owner commits (recent commits: "added bulk updates", "updated the sheet and also fixed bugs", "updated the sheet, like automated things like added dropdown"). Don't commit/push unless asked.

---

## 2. Data model — the ticket-type JSON

Exports are `{ "result": [ <ticketType>, ... ] }`; import also accepts a bare array or a single object (`extractRawDocs`).

```jsonc
{
  "_id": { "$oid": "6b04063fd9e7518cb9430e2e" },   // newer files use {"$oid": ...}; older prod files a plain string. Keep whatever is there; new docs get a new ObjectId.
  "ticketKey": "NSO", "ticketType": "NSO",
  "tenantId": "stylebaazar",                       // ALWAYS present, "" when unknown (never omit)
  "creators":  [{ "roleId": "corpadmin" }],        // TICKET LEVEL ONLY
  "viewers":   [{ "roleId": "corpadmin" }],        // TICKET LEVEL ONLY
  "assignee":  [{ "roleId": "projecthead" }],      // root assignee roles
  "deleted": false,
  "ticketSubType": [{
    "ticketKey": "Light", "prefix": "${locationId}-NSO", "ticketType": "Light",
    "assignee": [{ "roleId": "projecthead" }],     // assignee roles per sub-type (roles are NEVER stored on a sub-type's "roles")
    "customFieldsMetaData": [ /* fields, see below */ ],
    "statusWorkFlow": [ /* statuses */ ],
    "deleted": false, "isAutoEscalation": false
  }]
}
```

**Field** (`customFieldsMetaData`): `{ label, key, type, isMandatory (explicit boolean on sub-type fields), roles: [edit roles], options?, ... }`
* types: `text, number, date, time, dropdown, radio, multiplechoice, fileUpload, matrix, casecadeDropdown (sic), apiDropdown`. **There is no date-time type** → "Date and time" = a `date` field + a `time` field (same pattern as existing "Start Date"/"Start Time").
* options: `{ "value": "Opening", "key": "1" }` — **`value` + `key`** (never `label`). Excel import numbers keys 1..n; live data may use key = value.
* **matrix**: `{ type:"matrix", label, key, hideTotalColumn:false, isMandatory, roles, row:[ {label,key,type:text|number|date|dropdown, options?, formula?} ] }`.
  A column `formula` is plain JS-ish arithmetic over **other columns' keys of the same row**, e.g. `openingStock+receiptsForTheDay-salesForTheDay` — it cannot reference other fields. (One live file also uses `stockCount.closingStock-systemStock` on a normal field; the app passes it through untouched.)
* cascading: `{type:"casecadeDropdown", options:[{value,key,options:[{value,key}]}], childLabel, childKey, ...}`; api dropdown: `{type:"apiDropdown", labelKey, valueKey, fillOnSelect, apiFilters}`.
* Edit roles (`roles`) are **per field (per whole matrix)** — the schema has **no per-column visibility/roles**.

**Status** (`statusWorkFlow[]`): `{ status (code), label, public, roles, assignee, notification, notificationType, notificationRole, mandatoryCustomFields, dependentStatus, customFieldsMetaData, autoEscalationConfig }`
* `status` code = lowercase, no spaces/symbols (`toStatusCode`): "Resolved and Closed" → `resolvedandclosed`. (Some live Gap tickets use codes like `"Open"`/`"In Progress"`; never rewrite live codes.)
* `assignee` on a status = the **"new assignee" roles** (used with the `newAssignee` mandatory flag): `[{ "roleId": "projectmanager" }]`.
* `mandatoryCustomFields` = **field KEYS** (not labels!) of fields in this status's `customFieldsMetaData`, plus the reserved `"images"` and `"newAssignee"`. A status file-upload field always uses the fixed key `uploadImage`.
* **Escalation level** (`autoEscalationConfig[]`): `{ assignee, days, notification, overrideStatus?, notificationType, ccAddress, _id: "<uuid v4>" }` — every level carries its own uuid; order = escalation order (level 1 first).

---

## 3. Rules the owner has set (follow them)

1. **Creators & viewers are ticket-level only; both are required** (export is blocked with a toast if empty). Assignee roles live per sub-type (and on the root).
2. **Only the `open` status is public (`public:true`); all others `false`** unless a sheet says otherwise.
3. **Every status defaults to `notification:true`, `notificationType:["inApp","email"]`, and `notificationRole` = that status's `roles`.**
4. `"tenantId": ""` is **never omitted**.
5. **Never change keys that already exist in live data** when updating a ticket (keys = prod identifiers). Excel cannot hold exact keys → **use JSON for prod updates**, Excel for authoring/review. (Explicit renames asked for in a sheet are done and flagged.)
6. **Sub-type fields get explicit `isMandatory` booleans.**
7. **Auto-escalation**: any sub-type with ≥1 level gets `isAutoEscalation:true` (automatic, can't be switched off while levels exist); each level gets its own uuid `_id`; **the escalation assignee role must be listed in BOTH the sub-type's and the ticket type's assignee roles** (export blocked otherwise; a toast button "Add the missing assignee roles" fixes it). A status's own *new-assignee* role does **not** need to be in those lists.
8. **Prefix** = `${locationId}-<name>`; the placeholder must be spelled exactly `${locationId}` — any variant (`${LocationId}`, `{locationId}`, `${ location_id }`) is auto-corrected with a soft amber toast ("Prefix corrected … please review"). Prefix case is **not always upper-case**: keep it as written.
9. **Strikethrough in a client sheet means delete** (e.g. a struck "Closed" status) — the strike-aware reader honours it.
10. Excel re-upload = **merge, never replace** (v25+): only what the sheet states is applied; notification settings, dependent statuses, field keys, status remarks fields etc. stay as they are.
11. Prefix automation and "bulk prefix" belong **in the sheet only** (the owner removed the Bulk Prefix tab from the app).
12. Conversions: compare with the live JSON when given; keep existing keys; list assumptions; say what you could not verify; don't present unverified claims as verified.

---

## 4. "Our format" Excel (`excelWorkbookToDocs` ⇄ `excelWorkbookFromDocs`)

The importer is **header-driven and forgiving**; the exporter writes the clean layout. Sheet names are matched ignoring case/punctuation.
Core sheets: `Ticket Details`, `Sub Types`, `Ticket Structure`, `Matrix Fields`, `Cascading Dropdowns`, `API Dropdowns`, `Status Access Roles`, `Mandate rules for status change`, `Escalation details`. Extra tabs (`Lists`, `Roles`, `Start here`, notes) are ignored by the importer.

| Sheet | Columns / behaviour |
|---|---|
| **Ticket Details** | Ticket Key · Ticket Type (defaults to key) · Tenant (**carries down** from the row above) · Creator / Viewer / Assignee Roles (comma lists) · *Prefix (optional)* · *Sub Types (comma separated)* (creates sub-types) · Delete |
| **Sub Types** | Ticket Key (**sticks down**, only first row of a ticket needed) · Ticket Subtype · Subtype Key (default = name) · Prefix (default `${locationId}-<ticket key>`, or the Details prefix) · Assignee Roles (default = ticket's assignee roles) · Auto Escalation · Delete |
| **Ticket Structure** | Ticket Key · Ticket Subtype (**blank or `(all sub-types)` = every sub-type of that ticket**) · **Field** · **Field Type** (Text, Number, Date, Time, **Date and time → date+time pair**, Dropdown, Radio, Multiple choice, File upload) · **Choices** (all choices of a dropdown/radio/multichoice in ONE cell: `Opening; Closing; Others`; one-per-row layout still imports) · Mandatory · Edit Roles. Legacy layout `Field (Type)` with `(Dropdown)` in brackets still works; **only real type words in brackets are types** — `No. of keys (on return)` keeps its brackets and key `noOfKeysOnReturn` |
| **Matrix Fields** | One block per matrix: row with Ticket Key/Subtype/Mandatory/Edit Roles + `Field (Matrix)` + columns to the right as `Name (Text\|Number\|Date\|Dropdown)`. A **number column may carry a formula** `Closing (Number) = opening - sales`; a **dropdown column carries its choices** `Brand (Dropdown) = Brand 1; Brand 2` (old rows-below layout still imports). One blank row ends a block |
| **Cascading / API Dropdowns** | Own tabs (parent/child option rows; label/value keys, filters JSON) |
| **Status Access Roles** | Ticket Key · Ticket Subtype · Status · Roles Allowed · Public (· Status Code). Blocks per sub-type; **blank sub-type = all sub-types**; blank key = all tickets. Role cells accept tokens `<assignee>`, `<creators>`, `<viewers>`, `<ticket assignee>` |
| **Mandate rules for status change** | … · Mandatory Images · Mandatory Comments · **Comment Field Label / Type** · Mandatory New Assignee · New Assignee Role. **Several mandatory fields per status**: either extra rows with an **empty Status** (the exporter writes this) or `Label A; Label B` + `date; time; number` in one cell. "Date and time" → date+time |
| **Escalation details** | Ticket Key · Ticket Subtype (blank = all) · Status · **Level (1 = first; the number sets the order, rows may be anywhere)** · Days · Assignee Role · Notification (Yes/No) · Notification Type · CC Email Addresses · Override Status (· Status Code). One row per level. Empty Days+Role rows are ignored |

Prefix placeholders usable in any prefix cell: `{ticketKey} {ticketType} {subType}` (as typed) and `{TICKETKEY} {TICKETTYPE} {SUBTYPE}` (UPPER CASE), e.g. `${locationId}-{ticketType}`.

**Exporter output ("latest look")** — every Excel the app writes (`Export to Excel`, `Export All to Excel`) goes through `exportedWorkbookBytes()`:
coloured tabs (blue = core, grey = optional, purple = Lists), frozen header, Yes/No & Field Type dropdowns, a hint on `Choices`, a **`Lists` tab** (Tenants, Statuses, Roles — known + found in data) behind defined names (`lstTenants, lstStatuses, lstRoles, lstKeys, lstSubs`), dropdowns for Tenant / Ticket Key / Ticket Subtype / Status / Override Status / role columns (typing something else is always allowed), **dependent dropdowns** (sub-types of the row's ticket key; statuses of the row's sub-type read from Status Access Roles), and a ready placeholder escalation row (Open, level 1) for each sub-type that has none. Status sheets repeat key+sub-type on every row.
Exporter notes: a choice containing `;` is written with `,` and reported (`notes`); fields of unsupported types are listed as skipped.

**Starter workbook** (`excelStarterWorkbook()` / `excelStarterBytes()`, sidebar button "Download starter sheet"): minimal typing, formula-driven.
Tabs: `Start here` (8 short steps) · `Ticket Details` · `Sub Types` (type key via dropdown + sub-type names; Subtype Key/Prefix/Assignee/Ticket Key fill by formula, overtype to override) · `Default Status Flow` (type once; every sub-type gets it) · `Ticket Structure` (Field Type dropdown, Choices cell) · `Matrix Fields` (12 column slots) · `Cascading Dropdowns` · `API Dropdowns` · `Escalation details` (rows for every sub-type pre-listed: first flow status, levels 1+2; user types Days + Role) · `Roles` · `Lists` · **hidden, formula-generated**: `Status Access Roles`, `Mandate rules for status change` (every sub-type × every status of the default flow).
Colour code: blue header = type here, green = fills itself, slate = optional; red/amber conditional highlights (unknown/duplicate key, missing roles); hidden helper columns.
Constants to extend: `KNOWN_TENANTS = ["pantaloons","spar","stylebaazar"]` (**the owner will supply the full tenant list**) and `STANDARD_STATUSES`.
Capacity: 50 tickets, 150 sub-types, 8 statuses, 100 roles (copy last row down for more).

How SheetJS limits are worked around: SheetJS can't write freeze panes, data validation, tab colours or conditional formats, so `xlsxInject()` post-edits the finished zip via `XLSX.CFB.read/write(… fileType:"zip")`: element order matters (`conditionalFormatting`, `dataValidations` go **before** `ignoredErrors`). Cross-sheet list sources go through **defined names**. Truly-empty styled cells are produced by stripping `t="str"` empty values.

**Import extras:** prefix auto-fix (toast), `Date and time` pairs, sticky keys/tenant, token roles, sub-types created from the Details list, **and a question when sub-types arrive with no statuses**: "give them the usual flow (Open, In Progress, Closed, Reopen) so every sub-type has at least Open?" (`usualStatusFlow`: Open public/creators, In Progress + Closed = assignee with "Closure Remarks", Reopen = creators with "Reopen Remarks").

---

## 5. App features (tabs & behaviours)

* **Ticket Types (library)**: search, expand, multi-select (types and sub-types) with **bulk delete**, per-row Duplicate, **Copy sub-types / Paste** (works across ticket types, new ids, `_copy` suffix on key clash), Export all.
* **Details / Roles / Sub-Types / JSON** editors. Roles tab marks Creators/Viewers required. Sub-type editor: auto-escalation levels with **Level N**, up/down arrows and drag-to-reorder; escalation assignee role required.
* **Export checks** (Excel + JSON): creators/viewers required; assignee rules (§3.7); toasts with fix button.
* **Clear all** button (wipes workspace after confirm). Toast system with `error / warning / success / info` tones.
* **Bulk Escalation**: paste an Excel table (ticket type + assignee columns, header like "Assignee 2 after 72 hours" sets days), add/replace levels on one status for all sub-types, sort by days, CC options; roles auto-synced to sub-type + ticket type assignee lists.
* **Bulk Mandatory**: make fields (e.g. Resolution Images, Action Taken) mandatory on chosen statuses of many sub-types; conflict handling for same-label/different-key.
* **Bulk Roles** (v27): add / remove / replace roles on Creators, Viewers, ticket assignee, sub-type assignee, status roles (optionally notification roles), scope by ticket type / sub-type, preview with "export blocked" warnings.
* **Bulk Status** (v30): add / change / remove ONE status on many sub-types (position after any status, roles, public, notifications, mandatory images/remarks/new assignee; "change" mode only touches ticked groups).
* **Smart Update**, **Templates / Bulk create from template**, sample ticket type, **Download starter sheet**.
* (Removed on request: Bulk Prefix tab. Prefix shortcuts exist only in the sheet.)

---

## 6. Version history (what each file added)

| Version | Main additions |
|---|---|
| v14–v18 | Matrix/Cascading/API sheets, UI redesign (v18 = white-text indigo UI, merged), fonts |
| v19 | Public only for `open`; tenantId always present; per-sub-type Status/Mandate sheet blocks; multi-select bulk delete; creators/viewers + assignee export validation + toasts; escalation uuid + automatic `isAutoEscalation`; clearer Mandate columns; Escalation sheet redesign (Level, CC, notification…); escalation reorder UI; Bulk Escalation; copy/paste sub-types; Clear all; prefix `${locationId}` auto-fix |
| v20–v25 | Built outside this session's notes: Bulk Mandatory, `$oid` ObjectIds, status-code normalisation, Excel re-upload = merge, `Status Code` column (App.jsx == v25 at one point) |
| v26 | Import smart defaults (derived prefix, sub-type list in Details, assignee inheritance, role tokens, blank sub-type = all for fields/escalation), first starter sheets (a plain one, then a first formula-wired one) |
| v27 | Bulk Roles |
| v28 | Prefix placeholders in the sheet; case preserved; (Bulk Prefix tab added then removed at owner's request) |
| v29 | Redesigned formula starter: borders, dropdowns, freeze panes, tab colours, Roles tab, hidden helper columns, `xlsxInject` post-processing, defined-name lists; tenant carries down; notification type "both" |
| v30 | Bulk Status |
| v31 | Matrix column `= formula` in the sheet (import/export/merge) |
| v32 | Three format fixes (multiple mandatory fields per status; brackets only when a real type; Date and time pair), Field Type column, starter simplified (hidden generated tabs, tabs for every field kind) |
| v33 | Every app export in the latest look; `Choices` one-cell; matrix dropdown choices inline; `saveXlsxBytes` |
| v34 | `Lists` tab, tenant list, dropdowns on key/sub-type/status/roles/tenant everywhere |
| v35 | Escalation rows auto-listed per sub-type (starter + export), dependent dropdowns, "usual flow" question on import |
| v36 | Excel-native automation in EXPORTED workbooks (`addSheetAutomation`, `DEFAULT_FLOW`, Lists tab cols D:G): type a new sub-type (key + name) in the first empty rows of Sub Types and formulas create its Open/In Progress/Closed/Reopen rows in Status Access Roles + Mandate rules; Escalation spare rows fill key/status/level from the picked sub-type (40 new sub-types, 80 escalation rows). Excel cannot show popups without macros, so formulas do the fetching. Test: `scratchpad/test_v36.cjs` |

---

## 7. Code map (`src/v36.jsx`, search by name)

* Schema: `docToJson, jsonToDoc, statusToJson, statusFromJson, fieldToJson, fieldFromJson, normalizeStatus, toStatusCode, newObjectId`
* Rules: `missingRequiredRoles, assigneeProblems, syncAssigneeRoles, subTypeHasEscalation, normalizePrefix / normalizeDocPrefixes, renderPrefix, usualStatusFlow`
* Excel import: `excelWorkbookToDocs` + `xParseTicketDetails / SubTypes / TicketStructure / StatusAccessRoles / MandateRules / EscalationRows / MatrixFields / CascadeDropdowns / ApiDropdowns`; helpers `xTypeOfWord, xSplitLabelType, xKeyFromLabel, xDateTimeLabels, xResolveRoleTokens, xSplitChoices, xIsAllLabel`
* Excel export: `excelWorkbookFromDocs`, `exportedWorkbookBytes`, `saveXlsxBytes`, `xlsxInject`, starter: `STARTER, SX_*, sxSheet, excelStarterWorkbook, excelStarterBytes`
* Merge on re-upload: `mergeExcelDoc / SubType / Status / Field / FieldList / Options, importDocsIntoLibrary`
* Bulk logic (pure, testable): `bulkEscalationPlan, parseBulkEscalationPaste, bulkMandatoryPlan, bulkRolesPlan, bulkStatusPlan`; UI: `BulkEscalationTab, BulkMandatoryTab, BulkRolesTab, BulkStatusTab, LibraryTab, SmartUpdateTab`
* App component: `export default function App` (state: `library`, `templates`, `toasts`, `clip`, …; `checkDocsForExport`, `copySubs/pasteSubs`, `clearAll`, `handleImportExcel` (prompt for bare sub-types), `exportSelectedToExcel / exportAllToExcel`).

---

## 8. Data deliverables so far (owner's working folders)

* Converted/updated files: `C:\Users\Abhijeet(Intern)Ingl\Downloads\sumit p\` — ATR (v2/v3), Item Request (v2), NSO, SPAR BCP (Promo Update, Price Change…), REFIT, SPAR QFS (Converted), Key Movement, Global Count (Rough / Starter filled / oid id), IT ASSET HANDOVER (NSO) corrected, Matrix Sample, `ticket-types-starter.xlsx`.
* SPAR QFS source/updated JSON: `...\OneDrive - Smaclify\Desktop\Ticket Type Data\Rahul spar\27 oct\` (`SPAR QFS.json`, `SPAR QFS - updated.json` = corpadmin added as creator on all 11 ticket types, `SPAR QFS - updated v2.json` = assignee `dutymanager→dutymanagerasmfood` for QFS-ASM/F&G + Open escalation (0 days, email) on all 24 sub-types).
* Client specifics: stylebaazar → ATR (14 sub-types + Gap (AM)/Gap (Admin)/Stock Gap), NSO (14 sub-types, "Assigned" status, OpsHead escalation on "Store facia"), IT Handover (13 matrix fields); spar → QFS (11 tickets/24 sub-types), BCP; pantaloons → Global Count; Royal Oak → 12 tickets, 68 escalation chains with CC emails.
* **Global Count** (open design): staff enter stock figures in a matrix (Opening, Receipts, Sales, Repairs, Outward, **Closing = formula**), department manager adds System Stock and **Difference = closingStock − systemStock**. The schema cannot hide one matrix *column*; options discussed: two matrices (staff / manager-only) but a formula cannot read another matrix; per-column roles or cross-field formulas would need platform support. Roles `"department manager"` (with a space) in the owner's JSON differs from `departmentmanager` — flagged, left as given.

---

## 9. Pending / open items

* Owner to send the **full tenant list** → put in `KNOWN_TENANTS` (and it feeds the Lists tab).
* Key Movement ticket has an empty tenant; Global Count tenant is `pantaloons` in the owner's latest JSON.
* Global Count: confirm manager-only column visibility with the platform team (per-column roles / cross-matrix reads are not in the schema).
* QFS-ASM / F&G: viewers still list `dutymanager`, not the new `dutymanagerasmfood` assignee (as in the sheet) — confirm.
* Dependent status/sub-type dropdowns look the sub-type up **by name** (duplicates across tickets show the first match).

---

## 10. How to work on this (recipes + traps)

**Testing pure logic in Node (no browser):** extract the pure region and run it in a `vm` sandbox:
`src.slice(src.indexOf('let uidCounter = 0;'), src.indexOf('\nfunction templateFromRawJson('))` (add `crypto: require('crypto').webcrypto`, `TextDecoder/TextEncoder` for `xlsxInject`). Export `jsonToDoc, docToJson, excelWorkbookToDocs, excelWorkbookFromDocs, exportedWorkbookBytes, bulk*Plan, assigneeProblems …` and assert round-trips (JSON → Excel → JSON must be lossless for fields, choices, matrix columns/formulas, status roles/mandatory/escalation; ignore `_id` uuids). Regression files: SPAR QFS, IT handover (13 matrices), Key Movement, Global Count.
**Strike-aware sheet reading:** read `xl/styles.xml` + sheet XML via `XLSX.readFile(f,{bookFiles:true})`; struck cells → null.
**Evaluating the starter's formulas without Excel:** `npm i hyperformula` in a scratch dir; feed sheets as `'='+cell.f`, replace `SUMPRODUCT(--(LEN(r)>0))` by `COUNTA(r)` (engine lacks array maths; Excel runs the real one), write results back as cached `v`, then import.
**Browser verification:** `preview_start dev`, set `window.confirm=()=>true`, inject files via `DataTransfer` + `change` event on the hidden `<input type=file>`; for downloads stub `URL.createObjectURL` / anchor `click`. Serve local test files with a tiny node HTTP server (CORS `*`) and `fetch` them in the page.
**Excel COM (Windows):** opening workbooks **read-only** works (check validations, names, hidden sheets); **editing/saving is blocked** — Excel's licence shows as expired on this machine. Run PowerShell via `node` + `execFileSync('powershell.exe',['-NoProfile','-Command',text])`; `-ExecutionPolicy Bypass` and killing processes are denied by the harness; always `Quit()` in `finally` (hung hidden `EXCEL.EXE` instances may remain — they can only be ended manually).

**Traps seen:**
* Bash heredocs mangle `\\` escapes in JS; write helper scripts with the Write tool instead. In PowerShell `Set` is an alias — don't name a function `Set`.
* `mandatoryCustomFields` must hold **keys**, not labels; matrix/dropdown options must be `{value,key}`.
* Excel XML element order for injected parts; cross-sheet validation/CF via defined names; `<c t="str"><v></v></c>` blanks must be stripped.
* In the Excel sheets exact status codes/keys cannot be carried — don't promise exact prod keys from Excel.
* Folders move (the OneDrive folder was renamed `Rahul spar` → `Ticket Type Data/Rahul spar`); re-check paths before reading.
* When the owner attaches a file with no instruction they usually want it converted / applied to the latest JSON — state the interpretation and what changed.
* Keep answers short and concrete: say what was changed, what was verified (and how), and what was NOT verified.
