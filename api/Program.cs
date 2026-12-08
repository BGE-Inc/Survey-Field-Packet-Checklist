using System.Net;
using Azure.Identity;
using Microsoft.AspNetCore.Authentication.JwtBearer;
using Microsoft.Identity.Web;
using Microsoft.Data.SqlClient;

var builder = WebApplication.CreateBuilder(args);
builder.Logging.AddAzureWebAppDiagnostics();
builder.Services.Configure<Microsoft.Extensions.Logging.AzureAppServices.AzureFileLoggerOptions>(options =>
{
    options.FileName = "survey-diagnostics-";
    options.FileSizeLimit = 5 * 1024 * 1024;
    options.RetainedFileCountLimit = 5;
    // Framework scopes can contain actual paths; record our own safe correlation IDs instead.
    options.IncludeScopes = false;
});
// Use route templates in our own request logs rather than framework logs
// containing actual attachment names and search query strings.
builder.Logging.AddFilter("Microsoft.AspNetCore.Hosting.Diagnostics", LogLevel.Warning);
builder.Logging.AddFilter("Microsoft.AspNetCore.Routing", LogLevel.Warning);
builder.Logging.AddFilter("Microsoft.AspNetCore.Http.Result", LogLevel.Warning);
builder.Logging.AddFilter("Microsoft.AspNetCore.HttpLogging", LogLevel.None);
builder.Logging.AddFilter("Microsoft.IdentityModel", LogLevel.Warning);
builder.Logging.AddFilter("System.Net.Http.HttpClient", LogLevel.None);

// Load Graph credentials from Key Vault using Visual Studio/Azure CLI locally
// or managed identity when hosted. No client secrets belong in source control.
var keyVaultUri = builder.Configuration["KeyVault:Uri"];
if (!string.IsNullOrWhiteSpace(keyVaultUri))
{
    try
    {
        builder.Configuration.AddAzureKeyVault(new Uri(keyVaultUri), new DefaultAzureCredential());
    }
    catch (Exception ex)
    {
        // The main logger has not been built yet. Never print the provider's
        // raw exception (it may contain credential or connection details).
        using var startupLogger = LoggerFactory.Create(logging =>
        {
            logging.AddSimpleConsole();
            logging.AddAzureWebAppDiagnostics();
        });
        DiagnosticLog.Failure(startupLogger.CreateLogger("Survey.Startup"), "Load Key Vault configuration", ex);
        throw new InvalidOperationException("Unable to load Key Vault configuration. Check startup diagnostics and runtime identity permissions.");
    }
}
else if (builder.Environment.IsDevelopment())
{
    throw new InvalidOperationException("KeyVault:Uri is required in development configuration.");
}

// Azure App Service settings (ProjectSql__Server and ProjectSql__Database)
// must take precedence over appsettings and even Key Vault configuration.
// ASP.NET Core maps double underscores in environment variables to colons.
builder.Configuration.AddEnvironmentVariables();

// A deployed API must receive its SQL destination from its App Service slot
// settings, not silently fall back to an appsettings.*.json database. Local
// development retains the Development JSON defaults for easy debugging.
var isAzureAppService = !string.IsNullOrWhiteSpace(
    Environment.GetEnvironmentVariable("WEBSITE_SITE_NAME"));
if (isAzureAppService)
{
    foreach (var name in new[] { "ProjectSql__Server", "ProjectSql__Database" })
    {
        if (string.IsNullOrWhiteSpace(Environment.GetEnvironmentVariable(name)))
            throw new InvalidOperationException(
                $"Azure App Service requires the '{name}' app setting. " +
                "Configure it on the current deployment slot before starting the API.");
    }
}

// Environment isolation: startup must never silently connect DEV to the
// production survey database (or production to DEV). ProjectSql is shared
// by checklist storage, employee/project searches, and region lookups.
var sqlServer = builder.Configuration["ProjectSql:Server"];
var sqlDatabase = builder.Configuration["ProjectSql:Database"];
if (string.IsNullOrWhiteSpace(sqlServer) || string.IsNullOrWhiteSpace(sqlDatabase))
    throw new InvalidOperationException(
        "SQL target is missing. Set ProjectSql__Server and ProjectSql__Database " +
        "in the App Service environment variables (or local Development configuration).");
if (builder.Environment.IsDevelopment() &&
    !string.Equals(sqlDatabase, "bgeazrpowerappsDBDev", StringComparison.OrdinalIgnoreCase))
    throw new InvalidOperationException(
        "The Development environment must use ProjectSql:Database=bgeazrpowerappsDBDev.");
if (builder.Environment.IsProduction() &&
    !string.Equals(sqlDatabase, "bgeazrpowerappsDB", StringComparison.OrdinalIgnoreCase))
    throw new InvalidOperationException(
        "The Production environment must use ProjectSql:Database=bgeazrpowerappsDB. " +
        "Set ASPNETCORE_ENVIRONMENT=Development on DEV deployments.");

builder.Services.AddAuthentication(JwtBearerDefaults.AuthenticationScheme)
    .AddMicrosoftIdentityWebApi(builder.Configuration.GetSection("AzureAd"));
builder.Services.AddAuthorization();
builder.Services.AddHttpClient("graph", client =>
{
    client.BaseAddress = new Uri("https://graph.microsoft.com/v1.0/");
    client.Timeout = TimeSpan.FromMinutes(3);
}).RemoveAllLoggers();
builder.Services.AddHttpContextAccessor();
builder.Services.AddScoped<SurveySqlStore>();
builder.Services.AddScoped<SurveyDocumentLibrary>();
builder.Services.AddScoped<SurveyApprovalWorkflow>();
builder.Services.AddHttpClient("approvalFlow", client => client.Timeout = TimeSpan.FromSeconds(30)).RemoveAllLoggers();
builder.Services.AddSingleton<ProjectLookup>();
var app = builder.Build();
app.Logger.LogInformation(
    "Survey SQL configured for {SqlServer}/{SqlDatabase} in {Environment}",
    sqlServer, sqlDatabase, app.Environment.EnvironmentName);
DiagnosticLog.ConfigurationSummary(app.Logger, app.Configuration);
app.UseDefaultFiles();
app.UseStaticFiles();
app.UseRouting();
app.Use(async (context, next) =>
{
    if (!context.Request.Path.StartsWithSegments("/api"))
    {
        await next(context);
        return;
    }

    var correlationId = System.Diagnostics.Activity.Current?.TraceId.ToString()
        ?? Guid.NewGuid().ToString("N");
    var route = (context.GetEndpoint() as RouteEndpoint)?.RoutePattern.RawText ?? "unmatched API route";
    using var diagnosticContext = DiagnosticLog.BeginRequest(correlationId, route);
    context.Response.Headers["X-Correlation-ID"] = correlationId;
    var timer = System.Diagnostics.Stopwatch.StartNew();
    try
    {
        await next(context);
    }
    catch (OperationCanceledException) when (context.RequestAborted.IsCancellationRequested)
    {
        app.Logger.LogInformation("API request canceled by caller; reference {CorrelationId}", correlationId);
        return;
    }
    catch (Exception ex) when (!context.Response.HasStarted)
    {
        DiagnosticLog.Failure(app.Logger, "Unhandled API failure", ex);
        var unavailable = ex is AuthenticationFailedException or InvalidOperationException;
        await Results.Problem(
            unavailable ? "A server dependency or configuration is unavailable. Contact Technology Solutions."
                : "An unexpected server error occurred. Contact Technology Solutions.",
            statusCode: unavailable ? 503 : 500,
            extensions: new Dictionary<string, object?> { ["traceId"] = correlationId })
            .ExecuteAsync(context);
    }
    finally
    {
        var status = context.Response.StatusCode;
        var level = status >= 500 ? LogLevel.Error : status >= 400 ? LogLevel.Warning : LogLevel.Information;
        // Keep the log free of URLs, bodies, headers, search values and names.
        app.Logger.Log(level, "API {Method} {Route} returned {StatusCode} in {ElapsedMs} ms; reference {CorrelationId}",
            context.Request.Method, route, status, timer.ElapsedMilliseconds, correlationId);
    }
});
app.UseAuthentication();
app.UseAuthorization();
app.MapGet("/health", () => Results.Ok(new { status = "ok" }));
var routes = app.MapGroup("/api").RequireAuthorization().RequireScope("access_as_user");
// Authorization errors must fail closed; never fall back to unrestricted data.
routes.AddEndpointFilter(async (context, next) =>
{
    try { return await next(context); }
    catch (SurveyAccessDeniedException ex) { return Results.Json(new { error = ex.Message }, statusCode: 403); }
    catch (SurveyAdminConflictException ex) { return Results.Conflict(new { error = ex.Message }); }
    catch (ArgumentException ex) { return Results.BadRequest(new { error = ex.Message }); }
    catch (SqlException ex) { DiagnosticLog.Failure(app.Logger, "Handled API dependency failure", ex); return Results.Problem("Unable to complete the SQL operation.", statusCode: 502); }
});
routes.MapGet("/me", async (SurveySqlStore sql, CancellationToken ct) =>
    Results.Ok(await sql.ReadAccess(ct)));
routes.MapGet("/admins", async (SurveySqlStore sql, CancellationToken ct) =>
    Results.Ok(await sql.ReadAdmins(ct)));
routes.MapPost("/admins", async (SurveyAdminWrite payload, SurveySqlStore sql, CancellationToken ct) =>
    Results.Ok(await sql.SaveAdmin(null, payload, ct)));
routes.MapPut("/admins/{id:int}", async (int id, SurveyAdminWrite payload, SurveySqlStore sql, CancellationToken ct) =>
    Results.Ok(await sql.SaveAdmin(id, payload, ct)));
routes.MapGet("/packets", async (int? page, int? pageSize, string? search, string? createdBy,
    string? projectNumber, string? status, string? sort, bool? myChecklists, string? region, string? location,
    SurveySqlStore sql, ILogger<SurveySqlStore> logger, CancellationToken ct) =>
{
    if (search?.Length > 4000 || createdBy?.Length > 4000 || projectNumber?.Length > 4000 || status?.Length > 4000 || region?.Length > 50 || location?.Length > 50)
        return Results.BadRequest(new { error = "Checklist filter text is too long." });
    try { return Results.Json(await sql.ReadPackets(page ?? 1, pageSize ?? 25,
        search, createdBy, projectNumber, status, sort, myChecklists ?? false, region, location, ct)); }
    catch (SqlException ex)
    {
        DiagnosticLog.Failure(logger, "Checklist dashboard SQL query", ex);
        return Results.Problem("Unable to load survey checklists from SQL. Check API logs for the SQL error.", statusCode: 502);
    }
    catch (InvalidOperationException ex)
    {
        DiagnosticLog.Failure(logger, "Checklist dashboard configuration", ex);
        return Results.Problem(ex.Message, statusCode: 503);
    }
});
routes.MapGet("/packets/{id:int}", async (int id, SurveySqlStore sql, CancellationToken ct) =>
{
    try
    {
        var item = await sql.ReadPacket(id, ct);
        return item is null ? Results.NotFound(new { error = "Checklist not found." }) :
            Results.Json(new { item });
    }
    catch (SqlException ex) { DiagnosticLog.Failure(app.Logger, "Handled API dependency failure", ex); return Results.Problem("Unable to load checklist from SQL.", statusCode: 502); }
    catch (InvalidOperationException ex) { DiagnosticLog.Failure(app.Logger, "Handled API dependency failure", ex); return Results.Problem(ex.Message, statusCode: 503); }
});
routes.MapGet("/packets/{id:int}/phases", async (int id, SurveySqlStore sql, CancellationToken ct) =>
{
    try { return Results.Json(await sql.ReadPhases(id, ct)); }
    catch (SqlException ex) { DiagnosticLog.Failure(app.Logger, "Handled API dependency failure", ex); return Results.Problem("Unable to load phases from SQL.", statusCode: 502); }
    catch (InvalidOperationException ex) { DiagnosticLog.Failure(app.Logger, "Handled API dependency failure", ex); return Results.Problem(ex.Message, statusCode: 503); }
});
routes.MapGet("/regions", async (SurveySqlStore sql, CancellationToken ct) =>
{
    try { return Results.Ok(await sql.ReadRegions(ct)); }
    catch (SqlException ex) { DiagnosticLog.Failure(app.Logger, "Handled API dependency failure", ex); return Results.Problem("Unable to load region options from vp.OrgMapping.", statusCode: 502); }
    catch (InvalidOperationException ex) { DiagnosticLog.Failure(app.Logger, "Handled API dependency failure", ex); return Results.Problem(ex.Message, statusCode: 503); }
});
routes.MapGet("/project-phases", async (string? project, SurveySqlStore sql, CancellationToken ct) =>
{
    try { return Results.Ok(await sql.ReadProjectPhases(project, ct)); }
    catch (ArgumentException ex) { return Results.BadRequest(new { error = ex.Message }); }
    catch (SqlException ex) { DiagnosticLog.Failure(app.Logger, "Handled API dependency failure", ex); return Results.Problem("Unable to load project phases from dbo.PhaseSummary.", statusCode: 502); }
    catch (InvalidOperationException ex) { DiagnosticLog.Failure(app.Logger, "Handled API dependency failure", ex); return Results.Problem(ex.Message, statusCode: 503); }
});
routes.MapGet("/project-tasks", async (string? project, SurveySqlStore sql, CancellationToken ct) =>
{
    try { return Results.Ok(await sql.ReadProjectTasks(project, ct)); }
    catch (ArgumentException ex) { return Results.BadRequest(new { error = ex.Message }); }
    catch (SqlException ex) { DiagnosticLog.Failure(app.Logger, "Handled API dependency failure", ex); return Results.Problem("Unable to load project tasks from dbo.TaskSummary.", statusCode: 502); }
    catch (InvalidOperationException ex) { DiagnosticLog.Failure(app.Logger, "Handled API dependency failure", ex); return Results.Problem(ex.Message, statusCode: 503); }
});
routes.MapGet("/locations", async (SurveySqlStore sql, CancellationToken ct) =>
{
    try { return Results.Ok(await sql.ReadLocations(ct)); }
    catch (SqlException ex) { DiagnosticLog.Failure(app.Logger, "Handled API dependency failure", ex); return Results.Problem("Unable to load Southeast location options from ukg.Locations.", statusCode: 502); }
    catch (InvalidOperationException ex) { DiagnosticLog.Failure(app.Logger, "Handled API dependency failure", ex); return Results.Problem(ex.Message, statusCode: 503); }
});
routes.MapGet("/survey-task-options", async (SurveySqlStore sql, CancellationToken ct) =>
{
    try { return Results.Ok(await sql.ReadTaskOptions(ct)); }
    catch (SqlException ex) { DiagnosticLog.Failure(app.Logger, "Handled API dependency failure", ex); return Results.Problem("Unable to load survey task catalog from SQL.", statusCode: 502); }
    catch (InvalidOperationException ex) { DiagnosticLog.Failure(app.Logger, "Handled API dependency failure", ex); return Results.Problem(ex.Message, statusCode: 503); }
});
routes.MapPost("/packets", async (PacketWrite payload, SurveySqlStore sql, CancellationToken ct) =>
{
    try { return Results.Json(await sql.SavePacket(null, payload, ct)); }
    catch (ArgumentException ex) { return Results.BadRequest(new { error = ex.Message }); }
    catch (InvalidOperationException ex) { DiagnosticLog.Failure(app.Logger, "Handled API dependency failure", ex); return Results.Problem(ex.Message, statusCode: 503); }
    catch (SqlException ex) { DiagnosticLog.Failure(app.Logger, "Handled API dependency failure", ex); return Results.Problem("SQL rejected the checklist save.", statusCode: 502); }
});
routes.MapPut("/packets/{id:int}", async (int id, PacketWrite payload,
    SurveySqlStore sql, SurveyDocumentLibrary documents, CancellationToken ct) =>
{
    try
    {
        return Results.Json(await sql.SavePacket(id, payload, ct, documents.RemovePhaseDocuments));
    }
    catch (PhaseDocumentCleanupException ex) { DiagnosticLog.Failure(app.Logger, "Handled API dependency failure", ex); return Results.Problem(ex.Message, statusCode: 502); }
    catch (ChecklistNotEditableException ex) { return Results.Conflict(new { error = ex.Message }); }
    catch (ArgumentException ex) { return Results.BadRequest(new { error = ex.Message }); }
    catch (InvalidOperationException ex) { DiagnosticLog.Failure(app.Logger, "Handled API dependency failure", ex); return Results.Problem(ex.Message, statusCode: 503); }
    catch (SqlException ex) { DiagnosticLog.Failure(app.Logger, "Handled API dependency failure", ex); return Results.Problem(
        payload.RemovedPhaseIds is { Count: > 0 }
            ? "SQL could not confirm the checklist save. If phase cleanup began, some files may already be in the SharePoint recycle bin. Reopen the checklist or retry the save after verifying its status."
            : "SQL rejected the checklist save.", statusCode: 502); }
    catch (HttpRequestException ex) { DiagnosticLog.Failure(app.Logger, "Handled API dependency failure", ex); return Results.Problem(
        "Unable to complete document-library operations during the save.",
        statusCode: ex.StatusCode == HttpStatusCode.Forbidden ? 403 : 502); }
});
// The SPA calls this ONLY after every attachment upload/delete has completed.
// This endpoint is intentionally separate from SQL CRUD: the initial SQL save
// must not start an approval before the document-library upload is finished.
routes.MapPost("/packets/{id:int}/submit", async (
    int id, SurveySqlStore sql, SurveyApprovalWorkflow workflow,
    ILogger<SurveyApprovalWorkflow> logger, CancellationToken ct) =>
{
    if (id <= 0) return Results.BadRequest(new { error = "Checklist ID is required." });
    await sql.EnsurePacketManage(id, ct);
    if (!workflow.Enabled)
    {
        logger.LogWarning("Approval workflow unavailable for checklist {ChecklistId}: disabled or trigger URL missing", id);
        return Results.Ok(new { configured = false, accepted = false,
            message = "Checklist saved, but Power Automate approval is not yet configured." });
    }

    var dispatchId = Guid.NewGuid();
    var claimed = false;
    try
    {
        var dispatch = await sql.BeginApprovalDispatch(id, dispatchId, ct);
        claimed = true;
        await workflow.TriggerAsync(id, dispatch.Region, dispatchId, dispatch.EventType, ct);
        await sql.CompleteApprovalDispatch(id, dispatchId, true, CancellationToken.None);
        return Results.Accepted(value: new { configured = true, accepted = true, dispatchId });
    }
    catch (ChecklistNotEditableException ex)
    {
        return Results.Conflict(new { error = ex.Message });
    }
    catch (SurveyAccessDeniedException) { throw; }
    catch (Exception ex)
    {
        if (claimed)
        {
            // A network failure may occur AFTER the flow accepted the request.
            // Never automatically retry and risk duplicate Teams approvals.
            try { await sql.CompleteApprovalDispatch(id, dispatchId, false, CancellationToken.None); }
            catch (Exception persistError)
            {
                DiagnosticLog.Failure(logger, "Record approval dispatch uncertainty", persistError);
            }
        }
        DiagnosticLog.Failure(logger, "Approval dispatch", ex);
        logger.LogWarning("Approval dispatch unconfirmed for checklist {ChecklistId}, dispatch {DispatchId}, claimed {Claimed}", id, dispatchId, claimed);
        return Results.Problem(
            claimed
                ? "Checklist and files were saved. Approval handoff is unconfirmed; " +
                  "an administrator must check the flow run history before attempting another dispatch."
                : "Approval request could not start. Confirm SQL dispatch columns and workflow configuration.",
            statusCode: 502);
    }
});
routes.MapGet("/attachments/ready", async (SurveyDocumentLibrary library, CancellationToken ct) =>
{
    try { await library.CheckReady(ct); return Results.Ok(new { ready = true }); }
    catch (InvalidOperationException ex) { DiagnosticLog.Failure(app.Logger, "Handled API dependency failure", ex); return Results.Problem(ex.Message, statusCode: 503); }
    catch (HttpRequestException ex) { DiagnosticLog.Failure(app.Logger, "Handled API dependency failure", ex); return Results.Problem(
        "Graph cannot access the configured SharePoint document library. Verify Graph site access and library settings.",
        statusCode: ex.StatusCode == HttpStatusCode.Forbidden ? 403 : 502); }
});
routes.MapGet("/packets/{id:int}/phases/{phaseId:int}/attachments",
    async (int id, int phaseId, SurveyDocumentLibrary library, CancellationToken ct) =>
{
    try { return Results.Ok(await library.ListAttachments(id, phaseId, ct)); }
    catch (ArgumentException ex) { return Results.BadRequest(new { error = ex.Message }); }
    catch (InvalidOperationException ex) { DiagnosticLog.Failure(app.Logger, "Handled API dependency failure", ex); return Results.Problem(ex.Message, statusCode: 503); }
    catch (SqlException ex) { DiagnosticLog.Failure(app.Logger, "Handled API dependency failure", ex); return Results.Problem("Unable to resolve the phase in SQL.", statusCode: 502); }
    catch (HttpRequestException ex) { DiagnosticLog.Failure(app.Logger, "Handled API dependency failure", ex); return Results.Problem(
        "Unable to list SharePoint documents.", statusCode: ex.StatusCode == HttpStatusCode.Forbidden ? 403 : 502); }
});
routes.MapPut("/packets/{id:int}/phases/{phaseId:int}/attachments/{fileName}",
    async (int id, int phaseId, string fileName, HttpRequest request,
        SurveyDocumentLibrary library, SurveySqlStore sql, CancellationToken ct) =>
{
    try { return Results.Ok(await sql.WithDocumentMutation(id,
        token => library.UploadAttachment(id, phaseId, fileName, request.Body, request.ContentLength, token), ct)); }
    catch (ArgumentException ex) { return Results.BadRequest(new { error = ex.Message }); }
    catch (InvalidOperationException ex) { DiagnosticLog.Failure(app.Logger, "Handled API dependency failure", ex); return Results.Problem(ex.Message, statusCode: 503); }
    catch (SqlException ex) { DiagnosticLog.Failure(app.Logger, "Handled API dependency failure", ex); return Results.Problem("Unable to resolve the phase in SQL.", statusCode: 502); }
    catch (HttpRequestException ex) { DiagnosticLog.Failure(app.Logger, "Handled API dependency failure", ex); return Results.Problem(
        "SharePoint document upload failed. Verify Graph write access and the PhaseID library column.",
        statusCode: ex.StatusCode == HttpStatusCode.Forbidden ? 403 : 502); }
});
routes.MapDelete("/packets/{id:int}/phases/{phaseId:int}/attachments/{fileId}",
    async (int id, int phaseId, string fileId, SurveyDocumentLibrary library, SurveySqlStore sql, CancellationToken ct) =>
{
    try
    {
        await sql.WithDocumentMutation(id, async token =>
        {
            await library.DeleteAttachment(id, phaseId, fileId, token);
            return true;
        }, ct);
        return Results.NoContent();
    }
    catch (ArgumentException ex) { return Results.BadRequest(new { error = ex.Message }); }
    catch (InvalidOperationException ex) { DiagnosticLog.Failure(app.Logger, "Handled API dependency failure", ex); return Results.Problem(ex.Message, statusCode: 503); }
    catch (SqlException ex) { DiagnosticLog.Failure(app.Logger, "Handled API dependency failure", ex); return Results.Problem("Unable to resolve the phase in SQL.", statusCode: 502); }
    catch (HttpRequestException ex) { DiagnosticLog.Failure(app.Logger, "Handled API dependency failure", ex); return Results.Problem(
        "SharePoint document deletion failed.", statusCode: ex.StatusCode == HttpStatusCode.Forbidden ? 403 : 502); }
});
routes.MapGet("/people", async (string? search, ProjectLookup lookup, CancellationToken ct) =>
{
    try { return Results.Ok(await lookup.SearchEmployees(search, ct)); }
    catch (SqlException ex) { DiagnosticLog.Failure(app.Logger, "Handled API dependency failure", ex); return Results.Problem("Unable to query the employee database.", statusCode: 502); }
    catch (InvalidOperationException ex) { DiagnosticLog.Failure(app.Logger, "Handled API dependency failure", ex); return Results.Problem("Employee lookup configuration is missing.", statusCode: 503); }
});
routes.MapGet("/projects", async (string? search, ProjectLookup lookup, CancellationToken ct) =>
{
    try { return Results.Ok(await lookup.Search(search, ct)); }
    catch (SqlException ex) { DiagnosticLog.Failure(app.Logger, "Handled API dependency failure", ex); return Results.Problem("Unable to query the project database.", statusCode: 502); }
    catch (InvalidOperationException ex) { DiagnosticLog.Failure(app.Logger, "Handled API dependency failure", ex); return Results.Problem("Project lookup configuration is missing.", statusCode: 503); }
});
app.MapFallbackToFile("index.html");
app.Run();

sealed class ChecklistNotEditableException(string message) : Exception(message);
sealed class PhaseDocumentCleanupException(string message, Exception inner) : Exception(message, inner);

record TaskWrite(string Type, string SubType, string Notes);
record PhaseWrite(int PhaseId, string Phase, string? DueDate, List<TaskWrite>? Tasks, string? PhaseOther = null, string? Task = null);
record PersonWrite(int Id, string? DisplayName, string? Email, string? Number = null);
record PacketWrite(string JobNames, string JobNumbers, string? SiteAccess, string? Comments, List<PhaseWrite> Phases,
    PersonWrite? ProjectManager, List<PersonWrite>? Techs, PersonWrite? SecondaryApprover, string? Region = null,
    List<int>? RemovedPhaseIds = null, string? Location = null);

sealed class ProjectLookup(IConfiguration config)
{
    public async Task<object> SearchEmployees(string? search, CancellationToken ct)
    {
        var term = (search ?? "").Trim();
        if (term.Length < 2) return Array.Empty<object>();
        if (term.Length > 100) term = term[..100];
        var connectionInfo = new SqlConnectionStringBuilder
        {
            DataSource = config["ProjectSql:Server"] ?? throw new InvalidOperationException("SQL server missing."),
            InitialCatalog = config["ProjectSql:Database"] ?? throw new InvalidOperationException("SQL database missing."),
            UserID = config["bgeazrpowerapps:Username"] ?? throw new InvalidOperationException("SQL username missing."),
            Password = config["bgeazrpowerapps:Password"] ?? throw new InvalidOperationException("SQL password missing."),
            Encrypt = true, TrustServerCertificate = false, ConnectTimeout = Math.Clamp(config.GetValue<int?>("ProjectSql:ConnectTimeoutSeconds") ?? 15, 5, 120)
        };
        var matches = new List<object>();
        await using var connection = new SqlConnection(connectionInfo.ConnectionString);
        await connection.OpenAsync(ct);
        await using var command = connection.CreateCommand();
        command.CommandText = """
            SELECT DISTINCT TOP (50)
                CONVERT(NVARCHAR(50), [number]) AS EmployeeNumber,
                LTRIM(RTRIM(email)) AS Email,
                LTRIM(RTRIM(fullName)) AS DisplayName
            FROM [ukg].[Employee]
            WHERE employmentStatus = 'A'
              AND [number] IS NOT NULL
              AND NULLIF(LTRIM(RTRIM(email)), '') IS NOT NULL
              AND NULLIF(LTRIM(RTRIM(fullName)), '') IS NOT NULL
              AND (fullName LIKE @contains OR email LIKE @contains OR
                   CONVERT(NVARCHAR(50), [number]) LIKE @contains)
            ORDER BY DisplayName, Email, EmployeeNumber
            """;
        command.Parameters.Add("@contains", System.Data.SqlDbType.NVarChar, 220).Value = "%" + term + "%";
        await using var reader = await command.ExecuteReaderAsync(ct);
        while (await reader.ReadAsync(ct))
            matches.Add(new { id = 0, number = reader.GetString(0), email = reader.GetString(1), displayName = reader.GetString(2) });
        return matches;
    }

    public async Task<object> Search(string? search, CancellationToken ct)
    {
        var server = config["ProjectSql:Server"] ?? throw new InvalidOperationException("Project SQL server missing.");
        var database = config["ProjectSql:Database"] ?? throw new InvalidOperationException("Project SQL database missing.");
        // Key Vault names: bgeazrpowerapps--Username / bgeazrpowerapps--Password
        var username = config["bgeazrpowerapps:Username"] ?? throw new InvalidOperationException("Project SQL username missing.");
        var password = config["bgeazrpowerapps:Password"] ?? throw new InvalidOperationException("Project SQL password missing.");
        var builder = new SqlConnectionStringBuilder
        {
            DataSource = server,
            InitialCatalog = database,
            UserID = username,
            Password = password,
            Encrypt = true,
            TrustServerCertificate = false,
            ConnectTimeout = Math.Clamp(config.GetValue<int?>("ProjectSql:ConnectTimeoutSeconds") ?? 15, 5, 120)
        };
        var projects = new List<object>();
        await using var connection = new SqlConnection(builder.ConnectionString);
        await connection.OpenAsync(ct);
        await using var command = connection.CreateCommand();
        command.CommandText = """
            SELECT TOP (50) WBS1, Name
            FROM [ldw].[DimProjectHeader]
            WHERE Status = 'Active'
              AND (@search = '' OR WBS1 LIKE @prefix OR Name LIKE @contains)
            ORDER BY WBS1
            """;
        var query = (search ?? "").Trim();
        if (query.Length > 100) query = query[..100];
        command.Parameters.Add("@search", System.Data.SqlDbType.NVarChar, 100).Value = query;
        command.Parameters.Add("@prefix", System.Data.SqlDbType.NVarChar, 110).Value = query + "%";
        command.Parameters.Add("@contains", System.Data.SqlDbType.NVarChar, 210).Value = "%" + query + "%";
        await using var reader = await command.ExecuteReaderAsync(ct);
        while (await reader.ReadAsync(ct))
            projects.Add(new
            {
                projectNumber = reader.IsDBNull(0) ? "" : reader.GetValue(0).ToString(),
                projectName = reader.IsDBNull(1) ? "" : reader.GetValue(1).ToString()
            });
        return projects;
    }
}
