# IC Onboarding Portal: refactored Apps Script

This folder holds a rewrite of the IC Customer/Vendor onboarding app (`AppScript App/Code.gs` + `AppScript App/index.html`). It follows OOP and SOLID principles. **Users should notice no difference.** The layout, the screens, the navigation, the server calls, the sheet writes, the emails and the D365 DMF workbooks are the same as before. The original files were not touched.

| | Original | Refactored |
|---|---|---|
| Server | 1 file, `Code.gs` (1,880 lines, 47 global functions) | 12 `.gs` files, 51 single-purpose classes |
| Page | 1 file, `index.html` (3,711 lines: markup + one 2,700-line script) | `index.html` (markup only, byte-identical to the original) + 11 `client_*.html` script modules, 41 classes |
| Public server API (`google.script.run`) | 21 entry points (17 of them called by the page) | the same 21, with the same names, arguments and return values |
| Apps Script services and permissions | SpreadsheetApp, MailApp, LockService, Session, ScriptApp, HtmlService, Utilities, Logger | the same. Users are **not** asked to re-authorise. |

---

## 1. What is in this folder

```
AppScript Refactored/
├── README.md                     ← this file
├── Apps Script project/          ← the files to paste into the Apps Script editor
│   ├── 00_Config.gs  …  09_Container.gs, Code.gs, LegacyApi.gs
│   ├── index.html                ← page markup (unchanged) + template hooks
│   └── client_01_Core.html  …  client_11_App.html   ← browser code
└── Parity tests/                 ← the tests that prove "nothing changed" (Node.js, not deployed)
    ├── server/                   ← original Code.gs vs refactored .gs files, call by call
    └── client/                   ← original page vs refactored page in a real browser, click by click
```

## 2. How to deploy (about 15 minutes)

1. **Back up first.** In the Apps Script editor, use *File › Make a copy*, or write down the current deployment version under *Deploy › Manage deployments*.
2. **Server files.** Replace the content of `Code.gs` with the new `Code.gs`. Then add one script file (*+ › Script*) for each other `.gs` file: `00_Config`, `01_Core`, `02_RequestSchema`, `03_Repositories`, `04_Workflow`, `05_Notifications`, `06_RequestServices`, `07_ValidationServices`, `08_Dmf`, `09_Container`, `LegacyApi`. The order of the files in the editor does not matter. The tests load them in three different orders.
3. **Page.** Replace the content of the existing page file (today `index.html`, which the server opens as `Index`) with the new `index.html`. Keep the file's current name.
4. **Browser modules.** Add one HTML file (*+ › HTML*) for each `client_*.html`, named exactly `client_01_Core`, `client_02_State`, … `client_11_App`. The editor adds `.html` itself.
5. **Test before releasing.** Open *Deploy › Test deployments* and use the test URL with `?env=uat`. Click through a UAT request: open it, edit it, validate it, export it.
6. **Release.** Open *Deploy › Manage deployments*, edit the existing web-app deployment and pick *New version*. The URL stays the same, so the links in emails, the SOP and the bookmarks keep working.

**Rollback:** in *Manage deployments*, select the previous version again. It takes one click and changes no data, because the sheets were never migrated.

## 3. Architecture

### 3.1 Server (`.gs`)

The design has layers. Each layer only talks to the layer below it:

```
Code.gs (public API facades: what google.script.run calls)
   └─ 09_Container.gs (composition root: builds and wires every object once per execution)
        └─ Services (06, 07, 08): one use case each: save, validate, reassign, export…
             ├─ Workflow rules (04): pure logic, no I/O: completeness, pending actions, stage
             ├─ Notifications (05): email templates + sender
             └─ Repositories (03): the only code that reads/writes sheets
                  └─ Schema (02) + Core (01) + Config (00)
```

| File | Classes / contents | Responsibility |
|---|---|---|
| `00_Config.gs` | `APP_CONFIG`, `STAGES`, `COL`, `DEPARTMENTS`, `ROLE_PERMISSIONS`, `SITE_ALIASES`, `MIDDLEMAN_DMF_VALUES`, … | Every ID, sheet name, column index, stage name, e-mail rule and constant, in one frozen place. |
| `01_Core.gs` | `Values`, `Environment`, `SpreadsheetGateway`, `SheetData`, `LockRunner`, `SessionUser`, `AppUrlProvider`, `OptimisticLock`, `DepartmentRegistry`, `ChainRules`, `OffsetAccountPolicy` | Small building blocks: PROD/UAT switch, value normalisation, script lock, "Last Update Date" conflict check, Chain of 2 vs Chain of 4. |
| `02_RequestSchema.gs` | `RequestRecordMapper`, `RequestRowBuilder`, `DraftRowFactory`, `RichImportRowFactory`, `BatchImportRowFactory` | Conversion between a 53-column sheet row and a request object, plus row factories for new drafts and imports. |
| `03_Repositories.gs` | `RequestTable`, `RequestRepository`, `MasterDataRepository`, `ReferenceDataRepository`, `DuplicateChecker`, `AccessLogRepository` | All spreadsheet access: `Requests_*`, `Master_*`, `Ref_*`, `Access_Logs`. |
| `04_Workflow.gs` | `SECTION_RULES`, `SectionStatus`, `PendingActionsCalculator`, `StageEvaluator`, `KeyLookup` | Business rules for "which section is complete", "who still has to validate" and "which stage is this request in". |
| `05_Notifications.gs` | `EmailTemplates`, `EmailNotifier` | The three e-mails (validation request, fully validated, reassignment) and their shared layout, with the same HTML as before. |
| `06_RequestServices.gs` | `RequestQueryService`, `DraftRequestService`, `RequestImportService`, `StageFieldSpec`, `RoleFieldWriter`, `StageDataService`, `ApfTicketService`, `RequestDeletionService`, `AccessLogService` | Use cases: list, create draft, DMF/batch import, save a department's fields, APF ticket, delete, access log. |
| `07_ValidationServices.gs` | `ValidationSubmissionService`, `ValidationToggleService`, `FullValidationNotifier`, `AssignmentService` | Use cases: submit to validators, validate/undo a section, "fully validated" e-mail, reassign a department. |
| `08_Dmf.gs` | `DMF_HEADERS`, `DMF_FIXED_VALUES`, `DmfEntityBuilders`, `DmfFilePlanner`, `DmfPackageMerger`, `DmfProjectBuilder`, `DmfExportService` | D365 DMF export: the 7 entity sheets, the Chain-of-2 / Chain-of-4 file plan (ONCH middleman) and merging several requests into one package. |
| `09_Container.gs` | `WebAppRenderer`, `CLIENT_FILES`, `AppContainer`, `app_()` | Builds the object graph lazily, once per server execution (Apps Script starts every `google.script.run` call fresh). Renders the page. |
| `Code.gs` | `doGet`, `getRequests`, `saveStageData`, `toggleDepartmentValidation`, `generateSelectedDmfCsv`, … (21) | Thin facades, each 1–3 lines: apply the PROD/UAT flag, then delegate to a service. **The page calls only these.** |
| `LegacyApi.gs` | `getSpreadsheet`, `evaluateStage`, `buildAllProjects`, `getVal`, … | The old global helper names, kept as one-line delegations so that nothing that might still call them breaks (see §5). |

**Example: what happens on "Save" (`saveStageData`).** The facade in `Code.gs` sets the environment and calls `StageDataService.save()`. The service takes the script lock through `LockRunner`, loads both rows through `RequestRepository`, and rejects stale edits with `OptimisticLock`. `RoleFieldWriter` then writes only the fields the role may edit, and `StageEvaluator` recomputes the stage. One `setValues` call writes the result back. Before, all of this lived in one 160-line function.

### 3.2 Browser (`client_*.html`)

`index.html` keeps the original markup byte for byte. At the place where the inline script used to be, it prints the 11 modules, in this order:

| Module | Main classes | Responsibility |
|---|---|---|
| `client_01_Core` | `Stages`, `Roles`, `Dom`, `Html`, `ServerApi`, `Toast`, `BusyButton`, `SyncOverlay`, `Modals`, `Clipboard` | Shared building blocks (DOM helpers, toasts, busy buttons, the Bootstrap modal instances, the google.script.run wrapper). |
| `client_02_State` | `AppState`, `LocalCache` | The one place for page state (was ~20 loose globals) and for the localStorage caches. |
| `client_03_Reference` | `ReferenceData`, `IcCodeResolver` | Drop-downs and their cascades (company › site › warehouse, cost centre › mgmt/channel), and turning `ICT_XXX_YYY` into legal entities. |
| `client_04_Dashboard` | `PortalData`, `RequestVisibility`, `DashboardStats`, `Dashboard`, `RequestRowView`, `RequestBoard`, `ValidatedSelection` | KPI cards, filters, search, role views, the five stage tables and the export check-boxes. |
| `client_05_MasterData` | `MASTER_CATEGORIES`, `MasterDataView` | Master Data tab: one registry entry per category instead of an 8-branch `if`. |
| `client_06_EditModal` | `EditForm`, `EditModal`, `AssigneeLabels`, `Conflicts`, `RecordSaver`, `AutoSave` | The request modal: loading, completeness badges, role collapsing, saving and autosave. |
| `client_07_Workflow` | `ValidationWorkflow`, `Reassignment`, `ValidatorSubmission`, `RequestDeletion`, `JiraText`, `JiraTicket` | Sign-offs, reassignment, "Submit to Validators", delete, Jira helper and APF ticket. |
| `client_08_DmfExport` | `DmfExport`, `ZipDownload` | Single / selected export and the ZIP download. |
| `client_09_DmfImport` | `DMF_IMPORT_MAPPINGS`, `DmfFileParser`, `DmfRecordSanitizer`, `DmfImport` | Smart DMF import: parse, clean against master data, preview, confirm. |
| `client_10_NewRequest` | `NewRequestModal`, `UatNewRequestForm` | "New IC Relationship" in PROD and in UAT. |
| `client_11_App` | `UatFreeTextForm`, `EnvironmentController`, `PortalApp` + global facades | Start-up, PROD/UAT switching, and the global function names that the `onclick=` attributes in the markup call. |

The markup still calls `onclick="saveRecord(this)"`, `onchange="setGlobalRole(this.value)"` and so on. `client_11_App` keeps every one of those global names as a one-line facade into the classes. That is how the HTML can stay identical.

## 4. SOLID, concretely

- **Single responsibility.** Each class has one reason to change. Examples: an e-mail wording change touches only `EmailTemplates`. A new sheet column touches `COL` and `RequestRecordMapper`. A new DMF column touches `DMF_HEADERS` and `DmfEntityBuilders`.
- **Open/closed.** Rules are data that code reads. A new department, master-data category, DMF import column or section rule is one new entry in `DEPARTMENTS`, `MASTER_CATEGORIES`, `DMF_IMPORT_MAPPINGS` or `SECTION_RULES`. No new `if/else` branch is needed.
- **Liskov.** The row factories (`DraftRowFactory`, `RichImportRowFactory`, `BatchImportRowFactory`) all return the same row shape, so `RequestRepository` treats them the same way.
- **Interface segregation.** Services get only the collaborators they use. For example, `ApfTicketService` gets the repository and the lock, but not the mailer or the DMF builder.
- **Dependency inversion.** Services never call `SpreadsheetApp`, `MailApp` or `LockService` directly. They receive gateways and repositories from `AppContainer`. That is also why the whole server can run in the test harness with fake sheets.

## 5. Workflow behaviour and known issues

Validators use shared department queues. A department with an early assignment can open an In Progress request to complete its fields. Once the requestor has signed both sides and assigned all three departments, refreshing the dashboard keeps the pair in Pending Validation even when a section needs correction. Each department sees the pending request until it has signed both sides. The existing full-validation, APF and D365 activation rules still apply.

To remind validators about an existing request, select Requestor or Full Overview, open the request in its original environment, and click **Remind validators**. The portal checks the saved assignments and sign-offs at the time of the click. Each department with an assignment and outstanding work receives the IC code, its remaining customer or vendor sections, the dashboard stage, and the portal link for that environment. The result identifies the departments whose email Apps Script accepted and reports any send errors.

1. **"Export All Validated (ZIP)"** (`#btnExportCsv`) calls `exportDmfCsv()`, which has never existed. The button is always hidden, so nobody sees the error.
2. **Import toast says "into PROD" in UAT too** ("Successfully imported N DMF records into PROD!"). → `DmfImport.confirm`.
3. **Partial assignments** carry forward into the validator submission form. Reassignment uses the same department fields as the dashboard.
4. **Master Data tab always reads PROD** (`getActiveMasterCustomers/Vendors` ignore the UAT switch).
5. **Server and browser completeness indicators can differ.** The server groups the customer price group and party type under Supply Chain and calculates completeness from saved fields and sign-offs. The modal groups those fields under Finance and supports temporary "mark complete" overrides. A recorded handoff keeps the request available for validation through these differences. See `SECTION_RULES` and `CLIENT_SECTION_RULES`.
6. **The vendor row's stage is not rewritten** when `getRequests` recomputes the customer's stage.
7. **A purely numeric IC code typed into the sheet** (e.g. `12345` instead of `ICT_…`) makes the dashboard fail to render (`r.id.toLowerCase is not a function`). The test harness found this. It cannot happen through the app, because the app enforces `ICT_`/`ICC_`, but it can happen through a manual edit of the sheet.
8. **Saving does not detect concurrent edits.** The page sends the record's "last update" token only when someone validates, undoes a validation or reassigns, not when they save. The server's conflict check on save therefore never runs, and the last writer wins. Validation and reassignment are protected (the test journeys include a real reassignment conflict).
9. **Legacy global helpers** (`LegacyApi.gs`) are still callable from the browser through `google.script.run`, as they were before. They can be made private (trailing `_`) once nobody needs them.

Only one thing was removed: `readImportCol()` in the page. It was never called.

## 6. How "no change" was proven

Run `node --test tests/validator-workflow.test.cjs tests/validator-reminders.test.cjs` from this folder to check the current handoff, department queues, and reminder workflow. The parity results below describe the original refactor.

Both test suites run the **original** and the **refactored** code side by side on identical copies of a realistic database. The copies hold 9 requests covering every stage, Chain of 2 and Chain of 4, legacy 46-column rows, a missing counterpart column and a numeric IC code. The suites then compare everything observable.

**Server (`Parity tests/server`)**: **567 / 567 steps identical** across 9 scenarios × 3 file load orders.
Each `google.script.run` call runs in a fresh V8 context, like Apps Script does. For every call the suite compares the return value, every cell written, every lock taken and released, every e-mail (recipient, subject, HTML body), every log line and a full snapshot of all spreadsheets. The scenarios cover reads, drafts and imports, edit → validate → export, missing tabs, an empty database, a missing access log, UAT without reference tabs, lock time-outs, mail quota errors and write failures.

**Browser (`Parity tests/client`)**: **241 / 241 steps identical** across 4 journeys, in headless Chromium.
The suite plays the same clicks and typing on both pages. Each page is wired to its own server version. After every step it compares the full page HTML, every field value, checkbox and disabled state, the visible modals, the localStorage caches, the server calls with their exact arguments, the confirm dialogs, the JavaScript errors, the console output, the spreadsheets, and the downloaded ZIPs (unzipped, every sheet of every workbook). The original page was also played twice, to show that the replay is deterministic.

The journeys cover:
- start-up role, cards, search, the five role views, collapsing sections
- the edit modal: every section filled, company/site/warehouse and cost-centre cascades, autosave, overrides, save, a lock time-out
- requestor sign-offs and undo, "Submit to Validators", every validator sign-off up to "Fully Validated", a concurrent edit during reassignment (conflict), a mail failure
- reassignment (rejected and accepted e-mails), delete from the modal and from the table (cancel and confirm)
- single and selected exports, the Jira helper (single and consolidated), APF ticket validation
- DMF import (skipped, valid, duplicates, customer-only, vendor-only, broken file)
- "New IC Relationship": invalid, unknown, Chain of 4, Chain of 2, duplicate, direct company code
- every Master Data category with search and sync
- the full UAT flow (free-text companies, UAT duplicate check, create), and opening the app with `?env=uat`

One thing was left out of the browser comparison: which element has keyboard focus after a button was briefly disabled. Chromium decides that by frame timing, and the original page differed from itself there between runs.

**Re-running the tests** (Node 18+):

```bash
cd "Parity tests/server" && node compare.js
cd "../client" && npm install && npx playwright install chromium && node run.js   # ~4 min
```

They expect the original files in `../AppScript App/`, next to this folder, which is where they are today. Set `ORIGINAL_DIR=/path/to/original` if you move them.

## 7. Suggested next steps (each one a separate, visible change)

1. Align the completeness indicators between server and browser (§5.5).
2. Send the "last update" token with saves too (§5.8), so two people editing the same request cannot silently overwrite each other.
3. Fix the small issues in §5.1, §5.2, §5.4 and §5.7.
4. Make the legacy helpers private once confirmed unused.
