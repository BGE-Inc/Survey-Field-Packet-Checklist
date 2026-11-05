# Azure DEV deployment checklist

## Implemented
- ASP.NET Core API targets .NET 10 and validates Entra access tokens with the `access_as_user` scope.
- React MSAL sign-in uses the SPA registration and requests a token for the API.
- GET `/api/packets` reads up to 2,000 list items from Microsoft Graph with application permissions. It returns raw SharePoint fields; the React screen maps only JobNames, JobNumbers and Status pending schema validation.
- POST/PUT are deliberately disabled. Phase attachment retrieval, SQL people/projects lookup, and role authorization beyond the scope are not implemented.

## Azure Web App settings
Existing settings:
- `AzureAd__TenantId` = BGE tenant ID
- `AzureAd__ClientId` = API registration client ID
- `Graph__TenantId` = BGE tenant ID
- `Graph__ClientId` = existing SharePoint app registration client ID
- `Graph__ClientSecret` = Key Vault reference, not a literal secret

**Required before Graph read can work:**
- `SharePoint__SiteId` = Microsoft Graph site ID for `https://bge.sharepoint.com/sites/DEV`
- `SharePoint__ChecklistListId` = Graph list ID for `Survey Field Packet Checklist`
- `SharePoint__PhasesListId` = Graph list ID for `Survey Field Packet Phases` (reserved for phase integration)

Retrieve IDs using Graph Explorer or an administrator-approved Graph client; do not assume SharePoint display names equal list IDs. Confirm internal column names before enabling writes. The Graph app registration currently has broad tenant permissions; apply API authorization and plan to reduce privileges.

## Build and deployment prerequisites
- .NET 10 SDK
- Node.js 22 or later
- GitHub Packages read permission for private `@bge-inc/ui`; configure a local token through a user-level npm configuration or a scoped GitHub Actions token. Never commit credentials.
- `cd web && npm ci` once a lockfile is generated, then `npm run build`.
- `dotnet publish api/SurveyFieldPacket.Api.csproj -c Release -o publish`; copy `web/dist/*` into `publish/wwwroot/` before deploying the publish directory to Azure App Service.
- GitHub Actions deployment should use Azure OIDC federation and scoped permissions. Deployment automation is intentionally not enabled until Azure deployment identity and package access are confirmed.

## Validation
1. `/health` returns status ok without signing in.
2. Sign in from the SPA; `/api/me` with a valid access token succeeds.
3. `/api/packets` without a bearer token returns 401.
4. `/api/packets` with a valid token but missing list settings returns 503.
5. After setting list IDs, verify that Graph returns fields for known DEV items.
6. Ensure POST and PUT still return 503.

Note: this repository has not yet been built in a runner with access to the private UI package, and the deployed App Service has not been verified. Do not consider this production-ready.
