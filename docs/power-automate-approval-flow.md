# DEV: Survey Field Packet — Submit for Approval (Power Automate)

This flow is invoked **explicitly by the Survey Field Packet web app** after:
1. The C# API commits the checklist and all phases to Azure SQL.
2. Every queued file is uploaded to the SharePoint **Documents / Survey Field Packet Checklist** folder.
3. Every attachment file's SharePoint **PhaseID** Number column has been set and verified.
4. Any queued attachment deletions have completed.

The frontend then calls POST /api/packets/{id}/submit. The authenticated C# API (not the browser) calls the Power Automate HTTP trigger.

## One-time SQL setup

Execute **api/sql/add-approval-dispatch-columns.sql** in **bgeazrpowerappsDBDev**. This adds ApprovalDispatchStatus, ApprovalDispatchId, and ApprovalDispatchStartedAtUtc to the existing dbo.Survey_FieldPacketChecklists table; it adds no new tables or indexes.

Allowed dispatch states:
- NotStarted: no approval request has been sent (default).
- Starting: API has claimed the request. Could already be received by flow; do not blindly retry.
- Sent: HTTP flow endpoint acknowledged the request (not necessarily approved yet).
- NeedsReview: request handoff may have succeeded despite a timeout/error. Check flow runs before manually resetting.

An atomic compare-and-swap update requires the authenticated requester to own the checklist. It accepts Pending Approval + NotStarted for initial submission, or Pending Changes + Sent/NotStarted for a resubmission. It moves the checklist to Pending Approval, updates SubmittedAtUtc and claims a new dispatch ID before contacting Power Automate. Starting/NeedsReview are never reset automatically. This blocks normal duplicate submissions.

## Environment configuration

Keep the same flow definition in DEV and PROD. In the Power Platform Solution, create a **Text environment variable** called `SurveySqlDatabase` (no hardcoded default required). Set its current value to `bgeazrpowerappsDBDev` in DEV, and specify `bgeazrpowerappsDB` when importing into PROD. Use the variable in **every SQL connector action's Database field**. Configure each environment's SQL connection reference separately. If an environment variable is changed directly, resave or turn the flow off/on to refresh it.

The App Service API uses `ProjectSql__Database` (`bgeazrpowerappsDBDev` DEV, `bgeazrpowerappsDB` PROD). Both databases must have the required survey and lookup objects and permissions; environment variables do not provision schemas or data. Use separate Power Automate HTTP flows, SharePoint locations, and Key Vault secrets by environment.

## Create the flow

1. In https://make.powerautomate.com select the **DEV** environment and **Create > Instant cloud flow**. Name it **Survey Field Packet - DEV - Submit for Approval**. Choose **When an HTTP request is received**.
2. Set **Who can trigger the flow?** to **Specific users in my tenant**, restricted to the **service principal object ID** of the Graph app registration used by the API (the service principal's *Enterprise applications* object ID, **not** the App registration client ID). This requires an OAuth bearer token from the API with audience **https://service.flow.microsoft.com/**. Do not use "Anyone" for production.
3. Set the JSON schema to:
   ```json
   {
     "type": "object",
     "properties": {
       "eventType": { "type": "string" },
       "checklistId": { "type": "integer" },
       "region": { "type": "string" },
       "dispatchId": { "type": "string" }
     },
     "required": ["eventType", "checklistId", "dispatchId"]
   }
   ```
4. Immediately add **Response** with status **202** and a small body such as `{"accepted":true}`. Place this **before** the long-running approval. All actions after Response continue executing; the C# caller doesn't wait for the approver.
5. If validating `eventType`, accept either `New` (initial submission) or `Update` (resubmission from Pending Changes). The backend derives this from the previous SQL status in the atomic dispatch claim. Save Changes Only does not trigger this flow. Update any existing `ChecklistSubmitted` conditions before deploying the new backend.
6. Add **SQL Server – Get row (V2)** using:
   - Server: `bgeazrpowerapps.database.windows.net`
   - Database: **Power Platform solution environment variable `SurveySqlDatabase`** (Text): DEV current value `bgeazrpowerappsDBDev`; PROD current value `bgeazrpowerappsDB`. In the Database selector choose **Enter custom value**, then insert the environment variable.
   - Table: `dbo.Survey_FieldPacketChecklists`
   - Row ID: `checklistId` from the trigger.
7. Check that SQL `ApprovalDispatchId` equals the trigger `dispatchId` and that the checklist's Status is `Pending Approval`. A very fast flow may run while ApprovalDispatchStatus is `Starting`; after the API receives the 202 response it becomes `Sent`. Both are normal.
8. Determine the approver's employee number: choose **SecondaryApproverNumber** when nonempty; otherwise **ProjectManagerNumber**. Use **Get rows (V2)** on `ukg.Employee` filtered by employee `number`, order latest `snapshotDate` first, Top Count = 1, and use the returned employee `email` for the approval recipient. The app stores only employee *numbers* in the checklist table.
9. Optionally **Get rows (V2)** from `dbo.Survey_FieldPacketPhases` using `ParentID eq <checklistId>` to build a phase/task summary. For attachments, use SharePoint **Get files (properties only)** on the DEV document library and associate each file with the SQL phase row ID via the SharePoint **PhaseID** Number column. Do not use the logical phase sequence number.
10. Add **Approvals – Start and wait for an approval**, with Type **Approve/Reject – First to respond**, Assigned to the employee email from step 8, Title containing JobName + checklist ID, and Details containing JobNumber, Region, SiteAccess, Comments, phases, and a link to a deployed web app if available. Do not use localhost:5173 in a Teams approval for other users.
11. Add a **Condition** checking the exact approval Outcome. If Approved, **SQL Server – Update row (V2)**: Status = `Approved`, ApprovedAtUtc = `utcNow()`, ApproverComments = response comments. If Rejected, set Status = `Pending Changes` and save the comments to ApproverComments. Test the case-sensitive outcome values in DEV.
12. Notify the requester by looking up CreatedByNumber in UKG and using a Teams or Outlook action. Add a timeout/recovery branch for abandoned approvals. Long-running flow runs have a maximum lifetime (currently 30 days).

The flow must have SQL Server connector permissions, which are Premium. Flow administration/connection ownership should use an organization-managed service identity where appropriate.

## Connect the backend to the HTTP trigger

1. Save the flow. Copy the **HTTP POST URL** from its request trigger.
2. Save the URL as a **Key Vault secret** in `kv-surveyfieldpkt-dev` named `ApprovalWorkflow--TriggerUrl`. **Never** paste it into the React source or commit it to Git.
3. Confirm that Key Vault already holds `Graph--TenantId`, `Graph--ClientId`, and `Graph--ClientSecret`, used by the existing backend Graph app registration. The C# approval dispatcher requests the OAuth scope `https://service.flow.microsoft.com//.default` (**two slashes** before `.default`), which produces the Microsoft-documented token audience `https://service.flow.microsoft.com/`. Without the audience's trailing slash, the HTTP trigger can respond with HTTP 403 even when the Enterprise Application Object ID is correct.
4. Change `ApprovalWorkflow:Enabled` in `api/appsettings.Development.json` to `true` (or set `ApprovalWorkflow__Enabled=true` in the API process environment) and restart the API.

If the approval flow URL has not been configured or Enabled is false, the API **does not send approvals**. Checklist saves still work and the user sees a notice.

## HTTP 403 troubleshooting

If there is no Power Automate run and the C# API logs HTTP 403, inspect the API's logged error **code** (for example, `MisMatchingOAuthClaims`). The request may have been rejected *before* the flow started. Confirm the flow's **Specific users in my tenant** list contains the **Enterprise Application/service principal Object ID** for the `Graph--ClientId` app, not the App Registration object ID or application/client ID. The Flow OAuth scope in the C# API must be `https://service.flow.microsoft.com//.default`, yielding audience `https://service.flow.microsoft.com/` with a trailing slash. Confirm the copied URL is the full current HTTPS POST URL and restart the API after updating its Key Vault secret. Do not log or share access tokens or signed trigger URLs. Keep the Response action (202) immediately after the trigger, before SQL/SharePoint lookups.

Before retrying an earlier `NeedsReview` checklist, check Power Automate's trigger/run history by dispatch ID. A failed HTTP response could happen after a request was accepted; blindly resetting the SQL marker can cause duplicate approvals. For a clean integration test, use a separate new DEV checklist after code/configuration fixes.

## End-to-end test

- Sign in with the normal BGE account and submit a **new** checklist with a phase and at least one file.
- Verify that the document library file has PhaseID = **dbo.Survey_FieldPacketPhases.ID**.
- Confirm the flow run begins only after all uploads complete.
- Confirm the checklist's SQL ApprovalDispatchStatus transitions NotStarted -> Starting -> Sent.
- Confirm the assigned approver sees it in **Teams Approvals**, and that Approve / Reject updates the SQL row, with comments.
- Test a duplicate POST to /api/packets/{id}/submit: the backend must block a second approval dispatch.
- On a 502 or NeedsReview, inspect the Power Automate run history **before** attempting another send. Network failures can occur after Power Automate has accepted a request.

## Scope of this initial integration

- Implemented: API-to-HTTP-trigger handoff for **new and corrected checklists**, after all attachment operations, with duplicate suppression.
- Not implemented yet: approval flow creation in the Power Automate tenant, automatic recovery of ambiguous dispatches, reminders, PDF generation, and region-based admin authorization.
- The current API still saves the initial SQL checklist with Status = `Pending Approval`; only its separate dispatch state indicates whether the external approval was actually accepted. For production, plan an outbox/queue and reconciliation process so a browser closing before calling /submit cannot leave a request unnotified.

### Resubmission test

Reject a DEV checklist through Teams, confirm Pending Changes and saved approver comments, edit the checklist and select Resubmit for Approval. Verify all attachment changes finish first, then the same checklist ID moves to Pending Approval with a fresh dispatch ID and a new Teams approval. Verify duplicate POST requests and NeedsReview states are blocked. The flow must continue checking the current dispatch ID and status before processing each approval; avoid overwriting a later dispatch with an old run. The original requester must perform resubmission.

Pending Changes also offers Save Changes without dispatching another approval.

### Staged phase deletion

Click X on a phase and confirm. The client removes it from the draft, discards its unuploaded files, and sends explicit removed phase IDs only when the user saves or resubmits. Cancelling before saving leaves SQL and SharePoint unchanged. The original requester may delete saved phases; at least one named phase must remain.

On save, the API validates the checklist and takes SQL locks. It identifies the actual SQL phase row IDs, removes only documents with matching PhaseID metadata from the configured SharePoint folder (including verified legacy folder files), verifies no matching documents remain, and deletes the phase rows and their embedded survey tasks. Empty legacy phase folders are cleaned up; unverified contents block deletion. The shared document folder is never deleted. Approval handoff occurs only after successful SQL save and remaining attachment operations.

SQL rolls back if document cleanup fails; SharePoint and SQL do not share a transaction, so files already deleted may remain in the SharePoint recycle bin. Retrying the save removes any remaining matching documents. Cancelling after a failed or interrupted save cannot restore files already deleted. An administrator can review/recover files via the SharePoint recycle bin subject to retention policies. 

DEV test cases: cancel before save; delete with Save Changes; delete with Resubmit for Approval; retain another phase's files; reject deletion of the last phase; simulate a Graph failure and retry; verify the original requester's authorization and stale unconfirmed phase deletion rejection.

Verify the trigger body contains `eventType: New` on the initial submission and `eventType: Update` when a rejected checklist is resubmitted. Both use the same checklist ID and a fresh dispatch ID for each approval cycle.

### Phase labels in generated PDFs and notifications

For existing projects the phase dropdown reads Phase and ProjectName from dbo.PhaseSummary for the selected Project and combines them as "number - name". For new projects the approved hardcoded catalog already uses that format. The chosen combined label is stored in dbo.Survey_FieldPacketPhases.Phase as a snapshot; when Other is selected, Phase contains Other and PhaseOther contains the required custom description. PhaseOther is NULL for standard selections. Do not confuse PhaseID (the checklist phase sequence) or ID (the SQL row key used for attachments) with the Vantagepoint phase code.

Use the following Power Automate expression within a phase loop or a Select mapping where item() is the current SQL phase row:

```text
if(equals(item()?['Phase'], 'Other'), coalesce(item()?['PhaseOther'], 'Other'), item()?['Phase'])
```

This yields a printable phase label directly from the saved row, with no PhaseSummary lookup needed in the flow. Earlier code-only or free-text rows are not migrated automatically; editing a checklist may require reselecting its phase from the current catalog or selecting Other and entering a custom description. The separate Task column is not used by this change.
