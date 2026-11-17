# Survey Field Packet Checklist

React + TypeScript frontend (`web/`) and ASP.NET Core API (`api/`).

The DEV application reads and writes these SharePoint lists:
- **Survey Field Packet Checklist** (parent records)
- **Survey Field Packet Phases** (phases, tasks stored as JSON)
- **Survey Field Packet Task Catalog** (Type/Sub Type options)

Phase attachments are staged in the browser while the form is completed. Clicking **Save Checklist** saves the parent and phase records, then uploads each file directly to the **built-in Attachments field of its Survey Field Packet Phases list item**. No document-library folders are created for these user uploads. Future generated PDFs may still use the document library.

## Run locally

In Visual Studio Developer PowerShell, from the repository root:

```powershell
git pull origin feature/sharepoint-phase-reads
cd api
$env:ASPNETCORE_ENVIRONMENT = "Development"
dotnet run --urls http://localhost:5000
```

In a second terminal:

```powershell
cd web
npm install
npm run dev
```

Open http://localhost:5173. The Vite development server proxies `/api` to the ASP.NET backend on port 5000.

## Phase attachments (SharePoint list-item attachments)

Microsoft Graph list-item metadata APIs do not include classic SharePoint list-item attachments. The backend uses SharePoint Online **REST** for attachment listing/upload/removal:

- `GET /_api/web/lists/getbytitle('Survey Field Packet Phases')/items(<SharePoint phase item ID>)/AttachmentFiles`
- `POST .../AttachmentFiles/add(FileName='<file name>')`
- `DELETE .../AttachmentFiles('<file name>')`

The API always resolves the selected checklist's logical `PhaseID` to the correct **SharePoint phase list item ID**, and verifies the phase belongs to that checklist before changing its attachments. The frontend still stages up to 25 MB per file before one Save operation.

**One-time setup is required for SharePoint REST authentication.** Our existing Graph **application** credentials are not valid for SharePoint REST app-only authentication with a client secret. Rather than requiring a new certificate or a new app registration, attachment operations use the signed-in user's delegated SharePoint Online token obtained by on-behalf-of (OBO) exchange:

1. In the existing **API app registration** identified by `AzureAd:ClientId`, add **Office 365 SharePoint Online** → **Delegated permissions** → `AllSites.Write`. Obtain consent as required by your tenant policies.
2. Create an API app client secret and store its **value** in `kv-surveyfieldpkt-dev` as `AzureAd--ClientSecret`. This is separate from the Graph application credential `Graph--ClientSecret`; never commit secrets.
3. Ensure users have permission to edit the **Survey Field Packet Phases** list in the DEV SharePoint site. The scope alone does not override SharePoint user permissions.
4. Restart the API. The configured scope in `api/appsettings.Development.json` is `SharePoint:AttachmentDelegatedScope = https://bge.sharepoint.com/AllSites.Write`.

The frontend checks `GET /api/attachments/ready` before creating a new checklist with queued files, and reports a configuration/permission failure before any parent record is created. Files can be selected and previewed even before permissions are configured.

The app does **not** automatically move documents previously uploaded to the document library. If you already tested library uploads, those original files remain in place. This change does not affect the eventual final generated phase PDFs.

## SharePoint identity: Created By / Modified By

**Current default:** The backend uses Microsoft Graph application credentials (`Graph:ClientId`, `Graph:ClientSecret`, `Graph:TenantId`) from Key Vault. Because it acts as an application, SharePoint's native **Created By** and **Modified By** columns display the app identity (for example, **SharePoint App**). These are system-managed audit fields; never patch them to impersonate an employee.

**Optional delegated write mode:** Use Microsoft Entra's **on-behalf-of** (OBO) token exchange to have SharePoint record the actual employee who clicked Save. The API reads can remain app-only. This requires a one-time setup:

1. Open the **API** Entra app registration (the app registered as `AzureAd:ClientId` in `api/appsettings.Development.json`), **not** the SPA registration or the separate Graph application registration.
2. Give that API registration a Microsoft Graph **delegated** `Sites.Selected` permission and arrange consent in your tenant. Assign the API app registration **write** access to the DEV SharePoint site. The employee must also have their own permission to write to the DEV lists/library. A grant to the separate Graph app registration does not grant the API registration access.
3. Create a client secret **for the API app registration**. Store the **secret value** (not secret ID) in Key Vault `kv-surveyfieldpkt-dev` as `AzureAd--ClientSecret`. It must be distinct from `Graph--ClientSecret` unless the registrations are actually the same. Never commit credentials.
4. Set `Graph:WriteAsSignedInUser` to `true` in local configuration or set environment variable `Graph__WriteAsSignedInUser=true`. Restart the API.

When `Graph:WriteAsSignedInUser` is enabled, the backend **requires** a valid delegated Graph token for every write: there is intentionally no fallback to app-only writes (so audit metadata cannot silently revert to **SharePoint App**). App-only reads and SQL project/employee lookup remain unchanged.

**Important:** Enabling delegated writes affects **future** item creation and modifications; it does not retroactively rewrite Created By on existing items. Changing the identity used for writes can also change which user permissions apply. Validate a test save and an attachment upload in DEV before production.

## Configuration

The `api/appsettings.Development.json` file defines non-secret site/SQL settings. The API loads credentials using the configured Azure Key Vault and `DefaultAzureCredential` (Visual Studio login or managed identity). Do not put passwords or Graph secrets in source control.

This project does not yet send native Microsoft Teams Approvals; a status of **Pending Approval** currently represents only the checklist status.
