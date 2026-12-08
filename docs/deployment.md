# Deployment: combined React + ASP.NET Core App Service

The React source remains in `web/`; the .NET 10 API remains in `api/`. The publish target builds the React production bundle and includes it in the .NET output under `wwwroot/`. Both parts share one HTTPS origin. There is no separate API URL or CORS requirement for this app. Local development still uses the two existing processes (Vite on port 5173 and .NET on port 5000).

## Branch and deployment policy

| Git branch | Validation | Deployment |
| --- | --- | --- |
| feature/** | Combined build and package validation | Never |
| Pull request to dev or main | Combined build and package validation | Never |
| dev | Combined build and package validation | DEV App Service, after enabling ENABLE_DEV_DEPLOYMENT |
| main | Combined build and package validation | PROD App Service, after enabling ENABLE_PROD_DEPLOYMENT |

The repository already has a main branch, not a prod branch. Main is the designated future production release branch; do not create a second production branch. DEV and PROD use the same build target and code. The production deployment remains disabled until its resources, access controls and settings have been reviewed.

The workflow `.github/workflows/app-service-ci-cd.yml` runs build jobs with read-only repository permissions and no Azure credentials. Only the deployment jobs request an OIDC token. A successful build produces a ZIP artifact retained for 14 days on branch pushes and manual runs. Deployment uses that exact artifact from the same run, not a second build in the privileged job. Per-environment concurrency prevents simultaneous deployments. A post-deploy smoke test checks /health, index.html, a built JavaScript asset and rejection of an unauthenticated /api/me request. These are startup checks, not authenticated end-to-end tests.

### 1. Prepare DEV App Service

Existing target: `app-surveyfieldpacket-dev` in `rg-survey-field-packet-dev` (Windows, .NET 10). Keep the existing App Service plan.

In App Service > Settings > Environment variables, confirm:

| Setting | DEV value |
| --- | --- |
| ASPNETCORE_ENVIRONMENT | Development |
| ProjectSql__Server | bgeazrpowerapps.database.windows.net |
| ProjectSql__Database | bgeazrpowerappsDBDev |
| KeyVault__Uri | https://kv-surveyfieldpkt-dev.vault.azure.net/ |
| ApprovalWorkflow__Enabled | true only when the DEV flow is ready |

Ensure any DOTNET_ENVIRONMENT setting agrees with ASPNETCORE_ENVIRONMENT. The workflow checks the environment and explicit SQL routing settings before deployment. Configure HTTPS Only, system-assigned runtime managed identity with access to the DEV Key Vault, SQL network access, correct DEV SharePoint configuration and the DEV approval trigger secret. The workflow does not change those settings. The deploy identity and runtime identity serve different purposes; do not grant the deploy identity Key Vault secret access.

In the existing Entra frontend SPA app registration, add the Web App's exact default HTTPS origin with a trailing slash to the Single-page application redirect URIs. Preserve localhost for development. The current MSAL configuration uses the current origin at runtime. The API already validates Entra bearer tokens and scopes; do not turn on a conflicting App Service authentication configuration without testing the sign-in flow.

### 2. Configure GitHub and Azure OIDC (one time)

Use a dedicated user-assigned managed identity for GitHub deployments (suggested: `id-surveyfieldpacket-deploy-dev`). Grant it **Website Contributor** only on the DEV Web App, not at subscription scope. An Azure administrator may need to create the identity or grant the role. This deployment identity is not the app's existing system-assigned runtime identity.

In GitHub > Settings > Environments, create an environment named exactly `dev`. Restrict deployment branches to the selected branch `dev`. Set three environment secrets:

- AZURE_CLIENT_ID: deployment managed identity client ID
- AZURE_TENANT_ID: Microsoft Entra tenant ID
- AZURE_SUBSCRIPTION_ID: Azure subscription ID

In Azure, open the deployment identity > Federated credentials > Add credential. Choose GitHub Actions, organization BGE-Inc, repository Survey-Field-Packet-Checklist, entity type **Environment**, name **dev**. Use immutable organization ID `158359634` and repository ID `1446137120` as shown in the Azure credential form. The expected token subject is:

```text
repo:BGE-Inc@158359634/Survey-Field-Packet-Checklist@1446137120:environment:dev
```

Issuer: `https://token.actions.githubusercontent.com`; audience: `api://AzureADTokenExchange`. Environment-scoped OIDC subjects differ from branch-scoped subjects. Do not select a branch subject when the job references a GitHub environment.

No publish-profile password, client secret or deployment token is needed. If using Azure Deployment Center to create credentials instead, avoid generating a second competing workflow and ensure the federated subject matches this workflow.

### 3. Enable DEV deployments

After DEV identity, secrets, branch restrictions, Azure settings and SPA redirect are configured, go to GitHub > Settings > Secrets and variables > Actions > Variables. Create a **repository variable** (not environment secret) `ENABLE_DEV_DEPLOYMENT` with value `true`. It defaults to disabled when absent. Leave `ENABLE_PROD_DEPLOYMENT` absent or false.

Merge feature/deployment-setup into dev after its build passes. If already merged, the next push to dev deploys automatically. Manual Run workflow is available once the workflow also exists on the repository's default branch; select dev when manually dispatching it. Do not promote to main merely to enable manual dispatch.

The existing Static Web Apps workflow is retained as manual-only fallback after this merge; it no longer automatically deploys on pushes or PRs. Leave the Static Web App resource and its deployment token alone until the combined app is confirmed. Then remove the unused resource, legacy workflow and corresponding GitHub secret after confirming no other app relies on them.

### 4. Prepare production later

Create and review the dedicated production Web App (planned name: app-surveyfieldpacket-prod), separate runtime and deployment identities, SQL schema and data access, Key Vault, SharePoint library and Power Automate flow. Configure production ASPNETCORE_ENVIRONMENT=Production, ProjectSql__Database=bgeazrpowerappsDB and ProjectSql__Server, and set production Key Vault, AzureAd, Graph and SharePoint configuration explicitly. Register the production frontend origin in Entra. The existing frontend uses the shared SPA/API app registration IDs; if separate registrations are chosen, configure the frontend and API together before enabling PROD.

Create a GitHub environment named `prod`, restrict deployments to `main`, and set the three Azure OIDC secrets to the production deployment identity and subscription. Set the **environment variable** AZURE_RESOURCE_GROUP to the actual production resource group. The identity must have a federated credential with subject `repo:BGE-Inc@158359634/Survey-Field-Packet-Checklist@1446137120:environment:prod` and Website Contributor access only to the production Web App. If a different production app name/server is chosen, update the explicit workflow target via a reviewed change.

Protect main with a reviewed pull request and required build check. Configure required deployment reviewers if available for BGE's GitHub plan (availability differs for private repositories); otherwise rely on enforced PR reviews and a controlled enable switch. Never use the same deployment identity for DEV and PROD. Only after approval and verification set the repository variable ENABLE_PROD_DEPLOYMENT=true. The workflow will then deploy from main only.

### 5. Manual fallback / local validation

From a complete checkout:

```powershell
dotnet publish api/SurveyFieldPacket.Api.csproj -c Release -o .\publish
```

Verify publish/wwwroot/index.html, wwwroot/assets and SurveyFieldPacket.Api.dll. Visual Studio can also Publish the API project to the Windows App Service using Release, .NET 10, framework-dependent and the same existing app. The same MSBuild target packages React, so do not manually copy web/dist to api/wwwroot. Node.js 22 and npm must be on PATH when publishing locally. A failed frontend build fails the entire publish.

There is currently no committed web/package-lock.json. Publish uses npm install in that case and switches to npm ci when the lockfile exists. Generate and review a lockfile from a trusted install, then commit it before production for reproducibility. The known vulnerable transitive System.Security.Cryptography.Pkcs 9.0.4 dependency is overridden with 10.0.13, the patched version for the two reported advisories; review NuGet audit output and run a fresh build to verify. Do not suppress vulnerability warnings. Runtime patching and other dependency reviews remain separate requirements.

### 6. Verify DEV after deployment

Check the Actions log, /health and App Service startup logs (DEV database). Sign in with BGE Entra, test Global Admin and standard user security, Southeast scoped access, new and returned checklist submissions, attachments and DEV-only approval notifications. The automated checks do not verify these authenticated integrations or SQL/SharePoint permissions. If deployment fails, inspect Actions and App Service logs, then fix via the feature/dev workflow. A previously retained successful ZIP is available for a controlled rollback; do not republish a production artifact to DEV or vice versa without verifying environment settings.

Official references:
- https://learn.microsoft.com/azure/app-service/deploy-github-actions
- https://learn.microsoft.com/azure/developer/github/connect-from-azure-openid-connect
- https://docs.github.com/en/actions/how-tos/deploy/configure-and-manage-deployments/manage-environments
- https://learn.microsoft.com/aspnet/core/client-side/spa/intro


## Application diagnostics

The ASP.NET Core Azure App Service logging provider writes application logs to Log stream when filesystem application logging is enabled. In the Web App, open Monitoring > App Service logs, enable Application logging (Filesystem), select Information for troubleshooting (Error for routine failure monitoring), save, then open Log stream. Azure can turn temporary filesystem logging off after 12 hours; re-enable it if necessary. Files are bounded to five retained files of 5 MiB each. This is not a replacement for durable centralized telemetry.

API completion logs include HTTP method, route template, status, duration and correlation ID. Dependency failures record exception type, allowlisted Entra error codes, SQL error number/state, dependency HTTP status, and recognized configuration keys. SharePoint checks log Graph operation and request ID on unexpected HTTP failures. Startup configuration logs report presence only, not values. Signed flow URLs, raw exception messages, tokens, names, file contents and search strings are excluded from the new application diagnostics. Existing platform telemetry is separately configured and should be reviewed for privacy and retention.

To investigate attachment failures, retry the saved form with Log stream open and search for the support reference shown in the UI, then look for Graph token acquisition or library resolution failures. Common identity codes: AADSTS7000215 (invalid client secret), AADSTS7000222 (expired client secret), AADSTS700016 (application not found). HTTP 403 from Graph suggests checking the app's site permissions; HTTP 404 can mean an incorrect site or library. No permissions should be widened simply to eliminate an error. Do not share raw credentials or tokens in support requests.
