# Survey Field Packet Checklist

React + TypeScript frontend (`web/`) and ASP.NET Core API (`api/`).

The DEV application reads and writes these SharePoint lists:
- **Survey Field Packet Checklist** (parent records)
- **Survey Field Packet Phases** (phases, tasks stored as JSON)
- **Survey Field Packet Task Catalog** (Type/Sub Type options)

Phase attachments are staged in the browser while the form is being completed. Clicking **Save Checklist** writes the checklist and phases, then uploads queued files to the DEV **Shared Documents / Survey Field Packet Checklist** folder.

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
