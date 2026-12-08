# Survey Field Packet Checklist

React + TypeScript frontend (`web/`) and ASP.NET Core 10 API (`api/`).

## Deployment

The application publishes as a single Azure App Service: the API serves the compiled React frontend at `/` and authenticated endpoints at `/api/`. GitHub Actions builds the combined application and supports isolated DEV (`dev`) and PROD (`main`) deployment using OIDC. Deployment is disabled until the corresponding repository enable variable and Azure/GitHub environment are configured. See [deployment setup and smoke tests](docs/deployment.md). Local development is unchanged.

## Data architecture

The **only application data tables** are in Azure SQL. The DEV API uses `bgeazrpowerappsDBDev`, while production uses `bgeazrpowerappsDB` on the same Azure SQL server:

| SQL table | Purpose |
| --- | --- |
| `dbo.Survey_FieldPacketChecklists` | Parent checklist, status, project, region code, employee numbers, and auditing |
| `dbo.Survey_FieldPacketPhases` | Phases linked to the parent by `ParentID`, and survey tasks stored in `Tasks` JSON |
| `dbo.Survey_FieldPacketTaskCatalog` | Active Survey Type / Sub Type dropdown values |

`ProjectManagerNumber`, `SecondaryApproverNumber`, `CreatedByNumber`, `ModifiedByNumber`, and the JSON array `TechNumbersJson` store **`ukg.Employee.number` values**; names and emails are joined from `ukg.Employee` when reading records. The API identifies the signed-in employee using their Entra email claim, then queries UKG for the matching employee number.

### Survey request regions

The checklist editor loads region options from `[vp].[OrgMapping]` using
`RegionCode` and `RegionName`, limited to **TXH, TXN, TXC, and SE**.
The selected region code is required for new or edited checklists and is
stored in the existing `dbo.Survey_FieldPacketChecklists.Region` column
(`NVARCHAR(100)`). The region also appears on the dashboard and checklist
details. No database migration or extra table is needed.

**Security:** The Region column prepares for region-scoped administration,
but by itself it does not limit visibility. The current API still returns
all checklists to signed-in users. Before enabling region-based admin access,
define a trusted mapping from each admin's authenticated Entra identity to
the region codes they are allowed to manage, then enforce that rule in the
API for list, item, phase, attachment, and write endpoints—not only in the
frontend. Existing records with a NULL Region must be assigned before
region-based enforcement can be activated.

The API saves a checklist and all its phases in **one SQL transaction**. Existing checklists can only be updated while SQL status is `Pending Changes`. Newly submitted checklists start at `Pending Approval`. Approval automation has not been connected yet.

### Employee identity in DEV

By default, checklist creation resolves the authenticated Microsoft account email to the unique `ukg.Employee.number` and stores that number in `CreatedByNumber` / `ModifiedByNumber`. DEV can also recognize the company's separate elevated account naming convention: the `EmployeeIdentity:AdminAccountPrefix` setting in `appsettings.Development.json` is `ADM.`. When the exact signed-in email is not in UKG, the API removes this prefix **only from the email lookup candidate** and accepts the resulting employee number only if it is unambiguous. SQL audit columns still store only employee numbers. This fallback is **not enabled by default in production**; prefer an explicitly verified admin-account alias mapping there rather than inferring a person's identity from account naming alone.

The Entra API access token may omit `email`, `preferred_username`, and `upn` claims even when the React MSAL account shows an email. In DEV only, `EmployeeIdentity:AllowUniqueDisplayNameFallback = true` permits the API to match the token's authenticated `name` (or signed `given_name` plus `family_name`) to `ukg.Employee.fullName`, **only if exactly one employee number matches**. It never trusts a browser-submitted email for the Created By audit. If this still cannot resolve the employee, configure a verified Entra object-ID-based employee mapping; do not infer employee numbers from ambiguous names. This fallback is off by default outside development.

The task catalog table is initially empty. If the Survey Type dropdown says **No options loaded from SQL**, run `api/sql/seed-survey-task-catalog.sql` in SSMS. The form has a **Reload types** button that refreshes options without discarding an in-progress checklist.

Existing `/api/packets`, `/api/packets/{id}`, `/api/packets/{id}/phases`, `/api/survey-task-options`, `/api/people`, `/api/projects`, and phase attachment routes are retained, but checklist, phase, and catalog data no longer read/write any SharePoint lists.

## Power Automate approval handoff (DEV)

The checklist editor deliberately starts an approval **only after the SQL transaction, all SharePoint uploads, and attachment deletions finish successfully**. Once files are saved, React calls the authenticated backend `POST /api/packets/{id}/submit`; the C# backend POSTs the checklist ID to a Power Automate **When an HTTP request is received** trigger using the Graph app's service principal credentials. The trigger must restrict access to that service principal.

**Before enabling**, run `api/sql/add-approval-dispatch-columns.sql` against the existing checklist table. The extra dispatch status, ID, and timestamp columns guard against duplicate approvals and ambiguous network retries. No new application tables or indexes are added.

Configuration: keep `ApprovalWorkflow:Enabled` set to `false` until you've created the DEV HTTP-triggered flow and stored its trigger URL in Key Vault as `ApprovalWorkflow--TriggerUrl`. Then enable and restart the API. When disabled, checklists still save, but **no Teams approval is created**.

See [DEV Power Automate flow setup](docs/power-automate-approval-flow.md) for the exact trigger schema, OAuth settings, early HTTP 202 response, SQL actions, Teams approval response handling, and smoke tests. This first pass handles **new submissions only**; resubmissions and production-grade recovery/queuing remain future work.

## SharePoint document library

Phase attachments are stored in a SharePoint **document library**, not list item Attachments.

Required configuration in `api/appsettings.Development.json`:

- `SharePoint:Hostname` = `bge.sharepoint.com`
- `SharePoint:SitePath` = `sites/DEV`
- `SharePoint:DocumentLibraryName` = **actual display name of your library** (currently set to `Documents`; change it if your library is named differently)
- `SharePoint:DocumentFolderName` = `Survey Field Packet Checklist`

The library must have a **Number** column with display name `PhaseID`. Its value is `dbo.Survey_FieldPacketPhases.ID`, the **unique SQL row ID**, *not* the logical `PhaseID` (1, 2, 3...) within a checklist.

New uploads are stored **directly in one document folder**, with no per-phase subfolders:

```text
Documents/
  Survey Field Packet Checklist/
    <guid>_Boundary.pdf     (PhaseID = 101)
    <guid>_Notes.docx       (PhaseID = 102)
    <guid>_Survey.jpg       (PhaseID = 101)
```

The API sets and verifies the document library's `PhaseID` **Number column on every uploaded file**, using the unique SQL phase row `dbo.Survey_FieldPacketPhases.ID`. To retrieve or delete attachments, the API filters file metadata by that SQL phase ID, regardless of filename. Existing files from older versions are still readable and removable from legacy `phase-<ID>` subfolders, but new uploads never create those subfolders. The old folders are not moved or deleted automatically.

The frontend stages files until **Save Checklist**, and its retry behavior is preserved if a file operation fails. Files are limited to 25 MB each. SQL phases cannot be deleted while attachments remain in either the new flat folder or an old per-phase folder; remove those files first to avoid orphaned documents.

**Graph permissions:** Uses the existing Graph app registration (`Graph:ClientId`, `Graph:ClientSecret`, `Graph:TenantId` loaded from Azure Key Vault) with **write access to the DEV SharePoint site/document library**. Unlike the previous list-item attachment design, the API no longer needs the SharePoint REST delegated OBO attachment flow. Graph-created document audit columns show the app identity; the real checklist requester is recorded in SQL as `CreatedByNumber`.

The document library is used for user-uploaded attachments. Generated PDFs and Teams approvals are not implemented yet and can be added using this architecture.

## DEV/PROD database configuration

Keep the API code identical. Set these **Azure App Service > Environment variables > App settings** separately on your DEV and PROD apps (or deployment slots):

| App setting | DEV | PROD |
| --- | --- | --- |
| `ProjectSql__Server` | `bgeazrpowerapps.database.windows.net` | `bgeazrpowerapps.database.windows.net` |
| `ProjectSql__Database` | `bgeazrpowerappsDBDev` | `bgeazrpowerappsDB` |
| `ASPNETCORE_ENVIRONMENT` | `Development` | `Production` |

**The API reads these environment variables automatically** through `IConfiguration["ProjectSql:Server"]` and `IConfiguration["ProjectSql:Database"]`. Double underscores become colons. The API explicitly reloads environment variables after Key Vault to give App Service values highest precedence, then logs the selected SQL server/database at startup (never credentials). When hosted in Azure App Service, it **requires both SQL app settings**; it will not fall back silently to the values in JSON. It also refuses to start if Development points to the production DB or Production points to the DEV DB.

Local Visual Studio / `dotnet run` development continues to use the DEV fallback from `api/appsettings.Development.json` when no environment overrides exist. The production JSON file deliberately leaves the database destination blank; configure the production App Service app settings before deploying. **The server and database settings are not secrets**, but SQL username/password stay in Key Vault. Changing an App Service environment variable normally restarts the app; restart the local API manually.

To verify, check the API startup logs for `Survey SQL configured for <server>/<database> in <Environment>` and test `/api/packets`. Do not test with production user data in DEV.

**Power Automate:** Define a **Text** environment variable `SurveySqlDatabase` in the solution and use it in the SQL connector's **Database** field using **Enter custom value** / Dynamic content. Set its current value to `bgeazrpowerappsDBDev` in the DEV environment and to `bgeazrpowerappsDB` on importing the solution into PROD. Each environment should have its own SQL connection reference and permissions. Updating an environment variable directly may require resaving or turning the flow off/on before the new value is used. The databases must independently contain the survey tables and reference datasets (or supported DEV reference views); the variable does not clone data.

## Run locally

From the repository root, in one terminal:

```powershell
git switch dev
git pull origin dev
cd api
dotnet run --urls http://localhost:5000
```

The checked-in `api/Properties/launchSettings.json` automatically sets `ASPNETCORE_ENVIRONMENT=Development` for local `dotnet run` and Visual Studio. This uses `bgeazrpowerappsDBDev`. The launch profile does **not** affect Azure App Service. You can also set `$env:ASPNETCORE_ENVIRONMENT = "Development"` explicitly to override an inherited terminal setting.

For Azure SQL DEV cold starts, `ProjectSql:ConnectTimeoutSeconds` defaults to **60** in Development, and the app applies it to checklist, region, project, and employee connections. The production default remains **15 seconds** unless overridden with `ProjectSql__ConnectTimeoutSeconds`. A longer timeout is not a substitute for database access or firewall diagnostics. If requests still fail with post-login SQL timeout, test `bgeazrpowerappsDBDev` in SSMS using the **same SQL login** that the API retrieves from Key Vault (not just your admin SQL account), check the Azure SQL database's state and compute tier, and verify connectivity. If the database is serverless and paused, a connection can initiate auto-resume and may need retry after the database becomes online.

If Vite displays HTTP 500 for **all** API lookups, first open `http://localhost:5000/health`. If that endpoint does not return `{"status":"ok"}`, the API is not listening: inspect the `dotnet run` terminal for a startup error. Only if `/health` succeeds should you troubleshoot SQL. Run `api/sql/check-dev-database.sql` (read-only) in SSMS against `bgeazrpowerappsDBDev` to verify the three Survey tables, the `ukg.Employee`, `ldw.DimProjectHeader` and `vp.OrgMapping` reference objects, and SQL login permissions. Missing reference objects or denied access will prevent dropdowns from loading.

In another terminal:

```powershell
cd web
npm install
npm run dev
```

Open http://localhost:5173. Vite proxies `/api` to port 5000.

## One-time DEV setup and smoke test

1. Confirm the three `dbo.Survey_*` tables were created in `bgeazrpowerappsDBDev` with the agreed columns. Run `api/sql/check-dev-database.sql` to validate tables, lookup objects, and access.
2. **Populate `dbo.Survey_FieldPacketTaskCatalog`** with the 41 original options. Run the optional idempotent `api/sql/seed-survey-task-catalog.sql` in SSMS. This script will not duplicate existing type/subtype pairs.
3. Confirm the actual document library name and update `SharePoint:DocumentLibraryName` if it is not `Documents`. Confirm the library `PhaseID` is a Number column.
4. Verify the existing Graph application has DEV site write access and the existing Azure SQL Key Vault secrets are readable.
5. Restart the API; open the app, create a test checklist with a Project Manager, Techs, a phase, and an attachment. Verify the SQL rows and SharePoint file metadata `PhaseID` = SQL phase **ID**.
6. Open the saved checklist and confirm the employee names, saved tasks, attachments, and `Pending Approval` status.

**Important:** Switching the API to SQL **does not automatically migrate old SharePoint checklist/phase records or existing SharePoint list-item attachments**. Those old records stay in their original lists until a deliberate migration is carried out. New SQL checklist IDs may differ from the old SharePoint IDs.

## Configuration and security

The API loads its secrets from `KeyVault:Uri` through `DefaultAzureCredential` (developer login locally, managed identity in Azure). SQL credentials use `bgeazrpowerapps--Username` and `bgeazrpowerapps--Password` in Key Vault. Graph credentials are also stored there. Never commit secrets.

Entra ID authentication continues to protect API routes. SQL updates enforce `Pending Changes` on the server, not just in React. The current application does not yet implement per-checklist role authorization or native Microsoft Teams Approvals; implement these before production rollout.
