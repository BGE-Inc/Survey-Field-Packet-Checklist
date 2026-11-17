# Survey Field Packet Checklist

React + TypeScript frontend (`web/`) and ASP.NET Core 10 API (`api/`).

## Data architecture

The **only application data tables** are in Azure SQL database `bgeazrpowerappsDB`:

| SQL table | Purpose |
| --- | --- |
| `dbo.Survey_FieldPacketChecklists` | Parent checklist, status, project, employee numbers, and auditing |
| `dbo.Survey_FieldPacketPhases` | Phases linked to the parent by `ParentID`, and survey tasks stored in `Tasks` JSON |
| `dbo.Survey_FieldPacketTaskCatalog` | Active Survey Type / Sub Type dropdown values |

`ProjectManagerNumber`, `SecondaryApproverNumber`, `CreatedByNumber`, `ModifiedByNumber`, and the JSON array `TechNumbersJson` store **`ukg.Employee.number` values**; names and emails are joined from `ukg.Employee` when reading records. The API identifies the signed-in employee using their Entra email claim, then queries UKG for the matching employee number.

The API saves a checklist and all its phases in **one SQL transaction**. Existing checklists can only be updated while SQL status is `Pending Changes`. Newly submitted checklists start at `Pending Approval`. Approval automation has not been connected yet.

### Employee identity in DEV

By default, checklist creation resolves the authenticated Microsoft account email to the unique `ukg.Employee.number` and stores that number in `CreatedByNumber` / `ModifiedByNumber`. DEV can also recognize the company's separate elevated account naming convention: the `EmployeeIdentity:AdminAccountPrefix` setting in `appsettings.Development.json` is `ADM.`. When the exact signed-in email is not in UKG, the API removes this prefix **only from the email lookup candidate** and accepts the resulting employee number only if it is unambiguous. SQL audit columns still store only employee numbers. This fallback is **not enabled by default in production**; prefer an explicitly verified admin-account alias mapping there rather than inferring a person's identity from account naming alone.

The Entra API access token may omit `email`, `preferred_username`, and `upn` claims even when the React MSAL account shows an email. In DEV only, `EmployeeIdentity:AllowUniqueDisplayNameFallback = true` permits the API to match the token's authenticated `name` (or signed `given_name` plus `family_name`) to `ukg.Employee.fullName`, **only if exactly one employee number matches**. It never trusts a browser-submitted email for the Created By audit. If this still cannot resolve the employee, configure a verified Entra object-ID-based employee mapping; do not infer employee numbers from ambiguous names. This fallback is off by default outside development.

The task catalog table is initially empty. If the Survey Type dropdown says **No options loaded from SQL**, run `api/sql/seed-survey-task-catalog.sql` in SSMS. The form has a **Reload types** button that refreshes options without discarding an in-progress checklist.

Existing `/api/packets`, `/api/packets/{id}`, `/api/packets/{id}/phases`, `/api/survey-task-options`, `/api/people`, `/api/projects`, and phase attachment routes are retained, but checklist, phase, and catalog data no longer read/write any SharePoint lists.

## SharePoint document library

Phase attachments are stored in a SharePoint **document library**, not list item Attachments.

Required configuration in `api/appsettings.Development.json`:

- `SharePoint:Hostname` = `bge.sharepoint.com`
- `SharePoint:SitePath` = `sites/DEV`
- `SharePoint:DocumentLibraryName` = **actual display name of your library** (currently set to `Documents`; change it if your library is named differently)
- `SharePoint:DocumentFolderName` = `Survey Field Packet Checklist`

The library must have a **Number** column with display name `PhaseID`. Its value is `dbo.Survey_FieldPacketPhases.ID`, the **unique SQL row ID**, *not* the logical `PhaseID` (1, 2, 3...) within a checklist.

Files are stored in folders resembling:

```text
Documents/
  Survey Field Packet Checklist/
    phase-101/
      <guid>_Boundary.pdf
    phase-102/
      <guid>_Notes.docx
```

The API sets and verifies the document library's `PhaseID` column **on the phase folder itself and on every uploaded file**. Existing `phase-<ID>` folders created by older builds are backfilled when their phase attachments are next loaded or uploaded. Listing/deletion verify the SQL relationship and document metadata. The frontend stages files until **Save Checklist**; its existing retry behavior is preserved if any file operation fails. Files are limited to 25 MB each. Do not delete SQL phases that have associated files until those documents have been cleaned up; deleting a phase row does not automatically delete documents.

**Graph permissions:** Uses the existing Graph app registration (`Graph:ClientId`, `Graph:ClientSecret`, `Graph:TenantId` loaded from Azure Key Vault) with **write access to the DEV SharePoint site/document library**. Unlike the previous list-item attachment design, the API no longer needs the SharePoint REST delegated OBO attachment flow. Graph-created document audit columns show the app identity; the real checklist requester is recorded in SQL as `CreatedByNumber`.

The document library is used for user-uploaded attachments. Generated PDFs and Teams approvals are not implemented yet and can be added using this architecture.

## Run locally

From the repository root, in one terminal:

```powershell
git pull origin feature/sharepoint-phase-reads
cd api
$env:ASPNETCORE_ENVIRONMENT = "Development"
dotnet run --urls http://localhost:5000
```

In another terminal:

```powershell
cd web
npm install
npm run dev
```

Open http://localhost:5173. Vite proxies `/api` to port 5000.

## One-time DEV setup and smoke test

1. Confirm the three `dbo.Survey_*` SQL tables were created in `bgeazrpowerappsDB` with the agreed columns.
2. **Populate `dbo.Survey_FieldPacketTaskCatalog`** with the 41 original options. Run the optional idempotent `api/sql/seed-survey-task-catalog.sql` in SSMS. This script will not duplicate existing type/subtype pairs.
3. Confirm the actual document library name and update `SharePoint:DocumentLibraryName` if it is not `Documents`. Confirm the library `PhaseID` is a Number column.
4. Verify the existing Graph application has DEV site write access and the existing Azure SQL Key Vault secrets are readable.
5. Restart the API; open the app, create a test checklist with a Project Manager, Techs, a phase, and an attachment. Verify the SQL rows and SharePoint file metadata `PhaseID` = SQL phase **ID**.
6. Open the saved checklist and confirm the employee names, saved tasks, attachments, and `Pending Approval` status.

**Important:** Switching the API to SQL **does not automatically migrate old SharePoint checklist/phase records or existing SharePoint list-item attachments**. Those old records stay in their original lists until a deliberate migration is carried out. New SQL checklist IDs may differ from the old SharePoint IDs.

## Configuration and security

The API loads its secrets from `KeyVault:Uri` through `DefaultAzureCredential` (developer login locally, managed identity in Azure). SQL credentials use `bgeazrpowerapps--Username` and `bgeazrpowerapps--Password` in Key Vault. Graph credentials are also stored there. Never commit secrets.

Entra ID authentication continues to protect API routes. SQL updates enforce `Pending Changes` on the server, not just in React. The current application does not yet implement per-checklist role authorization or native Microsoft Teams Approvals; implement these before production rollout.
