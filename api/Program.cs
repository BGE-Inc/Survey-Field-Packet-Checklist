using System.Net;
using System.Net.Http.Headers;
using System.Text.Json;
using Azure.Core;
using Azure.Identity;
using Microsoft.AspNetCore.Authentication.JwtBearer;
using Microsoft.Identity.Web;
using Microsoft.Data.SqlClient;

var builder = WebApplication.CreateBuilder(args);

// Load Graph credentials from Key Vault using Visual Studio/Azure CLI locally
// or managed identity when hosted. No client secrets belong in source control.
var keyVaultUri = builder.Configuration["KeyVault:Uri"];
if (!string.IsNullOrWhiteSpace(keyVaultUri))
{
    builder.Configuration.AddAzureKeyVault(new Uri(keyVaultUri), new DefaultAzureCredential());
}
else if (builder.Environment.IsDevelopment())
{
    throw new InvalidOperationException("KeyVault:Uri is required in development configuration.");
}
builder.Services.AddAuthentication(JwtBearerDefaults.AuthenticationScheme)
    .AddMicrosoftIdentityWebApi(builder.Configuration.GetSection("AzureAd"))
    .EnableTokenAcquisitionToCallDownstreamApi()
    .AddInMemoryTokenCaches();
builder.Services.AddAuthorization();
builder.Services.AddHttpClient("graph", client =>
{
    client.BaseAddress = new Uri("https://graph.microsoft.com/v1.0/");
    client.Timeout = TimeSpan.FromSeconds(30);
});
builder.Services.AddHttpContextAccessor();
builder.Services.AddScoped<SurveySqlStore>();
builder.Services.AddScoped<SurveyDocumentLibrary>();
builder.Services.AddHttpClient("sharepoint", client => client.Timeout = TimeSpan.FromMinutes(3));
builder.Services.AddSingleton<ProjectLookup>();
var app = builder.Build();
app.UseDefaultFiles();
app.UseStaticFiles();
app.UseAuthentication();
app.UseAuthorization();
app.MapGet("/health", () => Results.Ok(new { status = "ok" }));
var routes = app.MapGroup("/api").RequireAuthorization().RequireScope("access_as_user");
routes.MapGet("/me", (System.Security.Claims.ClaimsPrincipal user) =>
    Results.Ok(new { name = user.Identity?.Name, authenticated = true }));
routes.MapGet("/packets", async (SurveySqlStore sql, CancellationToken ct) =>
{
    try { return Results.Json(await sql.ReadPackets(ct)); }
    catch (SqlException) { return Results.Problem("Unable to load survey checklists from SQL.", statusCode: 502); }
    catch (InvalidOperationException ex) { return Results.Problem(ex.Message, statusCode: 503); }
});
routes.MapGet("/packets/{id:int}", async (int id, SurveySqlStore sql, CancellationToken ct) =>
{
    try
    {
        var item = await sql.ReadPacket(id, ct);
        return item is null ? Results.NotFound(new { error = "Checklist not found." }) :
            Results.Json(new { item });
    }
    catch (SqlException) { return Results.Problem("Unable to load checklist from SQL.", statusCode: 502); }
    catch (InvalidOperationException ex) { return Results.Problem(ex.Message, statusCode: 503); }
});
routes.MapGet("/packets/{id:int}/phases", async (int id, SurveySqlStore sql, CancellationToken ct) =>
{
    try { return Results.Json(await sql.ReadPhases(id, ct)); }
    catch (SqlException) { return Results.Problem("Unable to load phases from SQL.", statusCode: 502); }
    catch (InvalidOperationException ex) { return Results.Problem(ex.Message, statusCode: 503); }
});
routes.MapGet("/survey-task-options", async (SurveySqlStore sql, CancellationToken ct) =>
{
    try { return Results.Ok(await sql.ReadTaskOptions(ct)); }
    catch (SqlException) { return Results.Problem("Unable to load survey task catalog from SQL.", statusCode: 502); }
    catch (InvalidOperationException ex) { return Results.Problem(ex.Message, statusCode: 503); }
});
routes.MapPost("/packets", async (PacketWrite payload, SurveySqlStore sql, CancellationToken ct) =>
{
    try { return Results.Json(await sql.SavePacket(null, payload, ct)); }
    catch (ArgumentException ex) { return Results.BadRequest(new { error = ex.Message }); }
    catch (InvalidOperationException ex) { return Results.Problem(ex.Message, statusCode: 503); }
    catch (SqlException) { return Results.Problem("SQL rejected the checklist save.", statusCode: 502); }
});
routes.MapPut("/packets/{id:int}", async (int id, PacketWrite payload, SurveySqlStore sql, CancellationToken ct) =>
{
    try { return Results.Json(await sql.SavePacket(id, payload, ct)); }
    catch (ChecklistNotEditableException ex) { return Results.Conflict(new { error = ex.Message }); }
    catch (ArgumentException ex) { return Results.BadRequest(new { error = ex.Message }); }
    catch (InvalidOperationException ex) { return Results.Problem(ex.Message, statusCode: 503); }
    catch (SqlException) { return Results.Problem("SQL rejected the checklist save.", statusCode: 502); }
});
routes.MapGet("/attachments/ready", async (SurveyDocumentLibrary library, CancellationToken ct) =>
{
    try { await library.CheckReady(ct); return Results.Ok(new { ready = true }); }
    catch (InvalidOperationException ex) { return Results.Problem(ex.Message, statusCode: 503); }
    catch (HttpRequestException ex) { return Results.Problem(
        "Graph cannot access the configured SharePoint document library. Verify Graph site access and library settings.",
        statusCode: ex.StatusCode == HttpStatusCode.Forbidden ? 403 : 502); }
});
routes.MapGet("/packets/{id:int}/phases/{phaseId:int}/attachments",
    async (int id, int phaseId, SurveyDocumentLibrary library, CancellationToken ct) =>
{
    try { return Results.Ok(await library.ListAttachments(id, phaseId, ct)); }
    catch (ArgumentException ex) { return Results.BadRequest(new { error = ex.Message }); }
    catch (InvalidOperationException ex) { return Results.Problem(ex.Message, statusCode: 503); }
    catch (SqlException) { return Results.Problem("Unable to resolve the phase in SQL.", statusCode: 502); }
    catch (HttpRequestException ex) { return Results.Problem(
        "Unable to list SharePoint documents.", statusCode: ex.StatusCode == HttpStatusCode.Forbidden ? 403 : 502); }
});
routes.MapPut("/packets/{id:int}/phases/{phaseId:int}/attachments/{fileName}",
    async (int id, int phaseId, string fileName, HttpRequest request,
        SurveyDocumentLibrary library, CancellationToken ct) =>
{
    try { return Results.Ok(await library.UploadAttachment(id, phaseId, fileName, request.Body, request.ContentLength, ct)); }
    catch (ArgumentException ex) { return Results.BadRequest(new { error = ex.Message }); }
    catch (InvalidOperationException ex) { return Results.Problem(ex.Message, statusCode: 503); }
    catch (SqlException) { return Results.Problem("Unable to resolve the phase in SQL.", statusCode: 502); }
    catch (HttpRequestException ex) { return Results.Problem(
        "SharePoint document upload failed. Verify Graph write access and the PhaseID library column.",
        statusCode: ex.StatusCode == HttpStatusCode.Forbidden ? 403 : 502); }
});
routes.MapDelete("/packets/{id:int}/phases/{phaseId:int}/attachments/{fileId}",
    async (int id, int phaseId, string fileId, SurveyDocumentLibrary library, CancellationToken ct) =>
{
    try { await library.DeleteAttachment(id, phaseId, fileId, ct); return Results.NoContent(); }
    catch (ArgumentException ex) { return Results.BadRequest(new { error = ex.Message }); }
    catch (InvalidOperationException ex) { return Results.Problem(ex.Message, statusCode: 503); }
    catch (SqlException) { return Results.Problem("Unable to resolve the phase in SQL.", statusCode: 502); }
    catch (HttpRequestException ex) { return Results.Problem(
        "SharePoint document deletion failed.", statusCode: ex.StatusCode == HttpStatusCode.Forbidden ? 403 : 502); }
});
routes.MapGet("/people", async (string? search, ProjectLookup lookup, CancellationToken ct) =>
{
    try { return Results.Ok(await lookup.SearchEmployees(search, ct)); }
    catch (SqlException) { return Results.Problem("Unable to query the employee database.", statusCode: 502); }
    catch (InvalidOperationException) { return Results.Problem("Employee lookup configuration is missing.", statusCode: 503); }
});
routes.MapGet("/projects", async (string? search, ProjectLookup lookup, CancellationToken ct) =>
{
    try { return Results.Ok(await lookup.Search(search, ct)); }
    catch (SqlException) { return Results.Problem("Unable to query the project database.", statusCode: 502); }
    catch (InvalidOperationException) { return Results.Problem("Project lookup configuration is missing.", statusCode: 503); }
});
app.MapFallbackToFile("index.html");
app.Run();

sealed class ChecklistNotEditableException(string message) : Exception(message);

record TaskWrite(string Type, string SubType, string Notes);
record PhaseWrite(int PhaseId, string Phase, string? DueDate, List<TaskWrite>? Tasks);
record PersonWrite(int Id, string? DisplayName, string? Email, string? Number = null);
record PacketWrite(string JobNames, string JobNumbers, string? SiteAccess, string? Comments, List<PhaseWrite> Phases,
    PersonWrite? ProjectManager, List<PersonWrite>? Techs, PersonWrite? SecondaryApprover);

sealed class GraphLists(IConfiguration config, IHttpClientFactory factory,
    ITokenAcquisition tokenAcquisition, IHttpContextAccessor httpContextAccessor,
    ProjectLookup projectLookup)
{
    private readonly HttpClient _client = factory.CreateClient("graph");
    private readonly ClientSecretCredential _credential = new(
        Required(config, "Graph:TenantId"),
        Required(config, "Graph:ClientId"),
        Required(config, "Graph:ClientSecret"));

    private static string Required(IConfiguration cfg, string key) =>
        !string.IsNullOrWhiteSpace(cfg[key]) ? cfg[key]! :
        throw new InvalidOperationException($"Missing configuration: {key}");

    private string? _siteId;
    private string? _checklistListId;
    private string? _phasesListId;
    private readonly SemaphoreSlim _discoveryLock = new(1, 1);

    private async Task<(string SiteId, string ChecklistListId, string PhasesListId)> ResolveLists(CancellationToken ct)
    {
        if (_siteId is not null && _checklistListId is not null && _phasesListId is not null)
            return (_siteId, _checklistListId, _phasesListId);

        await _discoveryLock.WaitAsync(ct);
        try
        {
            if (_siteId is not null && _checklistListId is not null && _phasesListId is not null)
                return (_siteId, _checklistListId, _phasesListId);

            var hostname = Required(config, "SharePoint:Hostname").Trim();
            var sitePath = Required(config, "SharePoint:SitePath").Trim().Trim('/');
            var checklistName = Required(config, "SharePoint:ChecklistListName").Trim();
            var phasesName = Required(config, "SharePoint:PhasesListName").Trim();

            if (!Uri.CheckHostName(hostname).Equals(UriHostNameType.Dns) ||
                sitePath.Split('/').Any(segment => segment is "." or ".." or ""))
                throw new InvalidOperationException("Invalid SharePoint hostname or site path.");

            var site = await Get($"sites/{hostname}:/{string.Join("/", sitePath.Split('/').Select(Uri.EscapeDataString))}", ct);
            var siteId = site.GetProperty("id").GetString()
                ?? throw new InvalidOperationException("Graph did not return a SharePoint site ID.");

            string? checklistId = null;
            string? phasesId = null;
            string? next = $"sites/{Uri.EscapeDataString(siteId)}/lists?$select=id,displayName&$top=200";
            while (next is not null)
            {
                var page = await Get(next, ct);
                foreach (var list in page.GetProperty("value").EnumerateArray())
                {
                    var name = list.GetProperty("displayName").GetString();
                    if (string.Equals(name, checklistName, StringComparison.OrdinalIgnoreCase))
                        checklistId = list.GetProperty("id").GetString();
                    if (string.Equals(name, phasesName, StringComparison.OrdinalIgnoreCase))
                        phasesId = list.GetProperty("id").GetString();
                }
                next = page.TryGetProperty("@odata.nextLink", out var link) ? link.GetString() : null;
                if (next is not null && !next.StartsWith("https://graph.microsoft.com/v1.0/", StringComparison.OrdinalIgnoreCase))
                    throw new InvalidOperationException("Unexpected Graph pagination URL.");
            }

            if (checklistId is null || phasesId is null)
                throw new InvalidOperationException(
                    $"Could not locate configured SharePoint lists. Checklist found: {checklistId is not null}; Phases found: {phasesId is not null}.");

            _siteId = siteId;
            _checklistListId = checklistId;
            _phasesListId = phasesId;
            return (siteId, checklistId, phasesId);
        }
        finally { _discoveryLock.Release(); }
    }

    private async Task<string> ListPath(CancellationToken ct)
    {
        var (siteId, checklistId, _) = await ResolveLists(ct);
        return $"sites/{Uri.EscapeDataString(siteId)}/lists/{Uri.EscapeDataString(checklistId)}/items";
    }

    private async Task<JsonElement> Get(string path, CancellationToken ct)
    {
        var token = await _credential.GetTokenAsync(
            new TokenRequestContext(["https://graph.microsoft.com/.default"]), ct);
        using var request = new HttpRequestMessage(HttpMethod.Get, path);
        request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token.Token);
        using var response = await _client.SendAsync(request, ct);
        response.EnsureSuccessStatusCode();
        using var json = await JsonDocument.ParseAsync(await response.Content.ReadAsStreamAsync(ct), cancellationToken: ct);
        return json.RootElement.Clone();
    }

    public async Task<object> ReadPackets(CancellationToken ct)
    {
        var items = new List<JsonElement>();
        string? next = await ListPath(ct) + "?$expand=fields&$top=100";
        for (var page = 0; next is not null && page < 20; page++)
        {
            var json = await Get(next, ct);
            if (json.TryGetProperty("value", out var values))
                items.AddRange(values.EnumerateArray().Select(v => v.Clone()));
            next = json.TryGetProperty("@odata.nextLink", out var link) ? link.GetString() : null;
            if (next is not null && !next.StartsWith("https://graph.microsoft.com/v1.0/", StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("Unexpected Graph pagination URL.");
        }
        return new { items, count = items.Count, readOnly = true, users = await ReadSiteUsers(ct) };
    }

    public async Task<JsonElement> ReadPacket(int id, CancellationToken ct) =>
        await Get($"{await ListPath(ct)}/{id}?$expand=fields", ct);

    // Graph often returns only LookupId values by default, and multi-person
    // fields (such as Techs) may be absent unless explicitly selected.
    // Enrich only the display response; keep read/write validation unchanged.
    public async Task<JsonElement> ReadPacketForDisplay(int id, CancellationToken ct)
    {
        var item = await ReadPacket(id, ct);
        if (!item.TryGetProperty("fields", out var originalFields) ||
            originalFields.ValueKind != JsonValueKind.Object)
            return item;

        var listItemPath = $"{await ListPath(ct)}/{id}";
        var fields = new Dictionary<string, JsonElement>(StringComparer.OrdinalIgnoreCase);
        foreach (var field in originalFields.EnumerateObject())
            fields[field.Name] = field.Value.Clone();

        static bool IsLookupUnsupported(HttpRequestException ex) =>
            ex.StatusCode == HttpStatusCode.BadRequest ||
            ex.StatusCode == HttpStatusCode.Forbidden ||
            ex.StatusCode == HttpStatusCode.NotFound;

        async Task<bool> MergeLookupNames(string select)
        {
            try
            {
                var expanded = await Get(
                    $"{listItemPath}?$expand=fields($select={select})", ct);
                if (!expanded.TryGetProperty("fields", out var lookupFields) ||
                    lookupFields.ValueKind != JsonValueKind.Object)
                    return false;
                var added = false;
                foreach (var field in lookupFields.EnumerateObject())
                {
                    if (field.Value.ValueKind == JsonValueKind.Null) continue;
                    fields[field.Name] = field.Value.Clone();
                    added = true;
                }
                return added;
            }
            catch (HttpRequestException ex) when (IsLookupUnsupported(ex))
            {
                return false;
            }
        }

        // Graph can return display names for person columns when explicitly
        // selected. Some sites reject one invalid column in a combined
        // expansion, or return only some of the requested values. Retry every
        // absent display value independently, preserving the original IDs.
        var personFields = new[] { "User", "RPLSs", "SecondaryApprover", "Techs" };
        await MergeLookupNames(string.Join(',', personFields));
        foreach (var name in personFields)
        {
            if (!fields.TryGetValue(name, out var value) ||
                value.ValueKind == JsonValueKind.Null ||
                (value.ValueKind == JsonValueKind.String &&
                    (string.IsNullOrWhiteSpace(value.GetString()) ||
                     int.TryParse(value.GetString(), out _))))
                await MergeLookupNames(name);
        }

        var output = new Dictionary<string, JsonElement>(StringComparer.OrdinalIgnoreCase);
        foreach (var field in item.EnumerateObject())
            output[field.Name] = field.Value.Clone();
        output["fields"] = JsonSerializer.SerializeToElement(fields);
        return JsonSerializer.SerializeToElement(output);
    }

    // Number columns from SharePoint may be serialized by Graph as 39,
    // 39.0, "39", or "39.000000". int.TryParse incorrectly rejects
    // decimal-formatted whole numbers, hiding otherwise valid phases.
    private static int? SharePointWholeNumber(JsonElement value)
    {
        switch (value.ValueKind)
        {
            case JsonValueKind.Number:
                if (value.TryGetInt32(out var integer)) return integer;
                if (value.TryGetDecimal(out var decimalNumber) &&
                    decimalNumber == decimal.Truncate(decimalNumber) &&
                    decimalNumber >= int.MinValue && decimalNumber <= int.MaxValue)
                    return (int)decimalNumber;
                break;
            case JsonValueKind.String:
                var raw = value.GetString()?.Trim();
                if (int.TryParse(raw, System.Globalization.NumberStyles.Integer,
                        System.Globalization.CultureInfo.InvariantCulture, out var stringInteger))
                    return stringInteger;
                if (decimal.TryParse(raw, System.Globalization.NumberStyles.Float,
                        System.Globalization.CultureInfo.InvariantCulture, out var stringDecimal) &&
                    stringDecimal == decimal.Truncate(stringDecimal) &&
                    stringDecimal >= int.MinValue && stringDecimal <= int.MaxValue)
                    return (int)stringDecimal;
                break;
            case JsonValueKind.Object:
                foreach (var field in value.EnumerateObject())
                    if (field.Name.Equals("LookupId", StringComparison.OrdinalIgnoreCase) ||
                        field.Name.Equals("Id", StringComparison.OrdinalIgnoreCase))
                        return SharePointWholeNumber(field.Value);
                break;
        }
        return null;
    }

    private static int? SharePointFieldNumber(JsonElement fields, params string[] names)
    {
        if (fields.ValueKind != JsonValueKind.Object) return null;
        foreach (var field in fields.EnumerateObject())
            if (names.Any(name => field.Name.Equals(name, StringComparison.OrdinalIgnoreCase)))
                return SharePointWholeNumber(field.Value);
        return null;
    }

    public async Task<object> ReadPhases(int parentId, CancellationToken ct)
    {
        if (parentId <= 0)
            throw new ArgumentException("A positive checklist ID is required.");

        var (siteId, _, phasesListId) = await ResolveLists(ct);
        var listPath = $"sites/{Uri.EscapeDataString(siteId)}/lists/{Uri.EscapeDataString(phasesListId)}";
        var itemPath = $"{listPath}/items";
        var parentNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            { "ParentID", "ParentId", "ParentIDLookupId", "Parent_x0020_ID" };
        var phaseNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            { "PhaseID", "PhaseId" };

        // Graph's fieldValueSet uses INTERNAL column names, which may differ
        // from the names displayed in the SharePoint list. Resolve both.
        // If this application lacks permission to inspect column definitions,
        // continue using known internal names rather than blocking all reads.
        try
        {
            string? columnPage = $"{listPath}/columns?$select=name,displayName&$top=200";
            while (columnPage is not null)
            {
                var columns = await Get(columnPage, ct);
                foreach (var column in columns.GetProperty("value").EnumerateArray())
                {
                    var displayName = column.TryGetProperty("displayName", out var display)
                        ? display.GetString()?.Trim() : null;
                    var name = column.TryGetProperty("name", out var internalName)
                        ? internalName.GetString() : null;
                    if (string.IsNullOrWhiteSpace(name)) continue;
                    if (string.Equals(displayName, "ParentID", StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(displayName, "Parent ID", StringComparison.OrdinalIgnoreCase))
                        parentNames.Add(name);
                    if (string.Equals(displayName, "PhaseID", StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(displayName, "Phase ID", StringComparison.OrdinalIgnoreCase))
                        phaseNames.Add(name);
                }
                columnPage = columns.TryGetProperty("@odata.nextLink", out var link) ? link.GetString() : null;
                if (columnPage is not null && !columnPage.StartsWith(
                        "https://graph.microsoft.com/v1.0/", StringComparison.OrdinalIgnoreCase))
                    throw new InvalidOperationException("Unexpected Microsoft Graph column pagination URL.");
            }
    
        }
        catch (HttpRequestException ex) when (
            ex.StatusCode == HttpStatusCode.Forbidden ||
            ex.StatusCode == HttpStatusCode.BadRequest ||
            ex.StatusCode == HttpStatusCode.NotFound)
        {
            // ParentID / PhaseID are the expected internal names for DEV.
        }

        var matches = new List<JsonElement>();
        var scanned = 0;
        var unmapped = new List<string>();
        var observedParents = new HashSet<int>();
        string? next = $"{itemPath}?$expand=fields&$top=100";

        while (next is not null)
        {
            var page = await Get(next, ct);
            foreach (var item in page.GetProperty("value").EnumerateArray())
            {
                scanned++;
                var itemId = item.GetProperty("id").GetString();
                var expanded = item.TryGetProperty("fields", out var fields) &&
                    fields.ValueKind == JsonValueKind.Object;
                var parent = expanded ? SharePointFieldNumber(fields, parentNames.ToArray()) : null;

                // If the collection expansion omitted custom values, retrieve
                // the individual row's fields. Do the same for a matching row
                // whose Tasks/PhaseID were omitted, so the UI renders all tasks.
                var fetchFields = parent is null || (parent == parentId &&
                    (!expanded ||
                     !fields.TryGetProperty("Tasks", out _) ||
                     SharePointFieldNumber(fields, phaseNames.ToArray()) is null));
                var refreshed = false;
                if (fetchFields && !string.IsNullOrWhiteSpace(itemId))
                {
                    fields = await Get($"{itemPath}/{Uri.EscapeDataString(itemId)}/fields", ct);
                    parent = SharePointFieldNumber(fields, parentNames.ToArray());
                    refreshed = true;
                }

                if (parent is null)
                {
                    if (unmapped.Count < 10)
                        unmapped.Add(itemId ?? "(missing item id)");
                    continue;
                }
                observedParents.Add(parent.Value);
                if (parent != parentId) continue;
                matches.Add(refreshed
                    ? JsonSerializer.SerializeToElement(new { id = itemId, fields })
                    : item.Clone());
            }
            next = page.TryGetProperty("@odata.nextLink", out var link) ? link.GetString() : null;
            if (next is not null && !next.StartsWith(
                    "https://graph.microsoft.com/v1.0/", StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("Unexpected Microsoft Graph pagination URL.");
        }

        if (matches.Count == 0 && scanned > 0 && unmapped.Count == scanned)
            throw new InvalidOperationException(
                $"Scanned {scanned} phase list item(s), but at least {unmapped.Count} had " +
                "no readable ParentID. Verify the Phases list column's internal name.");

        return new {
            items = matches, count = matches.Count, parentId, readOnly = true,
            diagnostics = new {
                lookupVersion = "phase-schema-v2",
                scanned, matched = matches.Count,
                linkedChecklistIds = observedParents.OrderBy(x => x).ToArray(),
                unmappedPhaseItemIds = unmapped,
                parentColumns = parentNames.OrderBy(x => x).ToArray(),
                phasesListId
            }
        };
    }

    public async Task<object> ReadSurveyTaskOptions(CancellationToken ct)
    {
        // Survey types are maintained centrally in the DEV Task Catalog list, not inferred
        // from historical phase submissions. Never depend on the default Title column.
        var (siteId, _, _) = await ResolveLists(ct);
        var catalogName = Required(config, "SharePoint:TaskCatalogListName");
        string? listId = null;
        string? pageUrl = $"sites/{Uri.EscapeDataString(siteId)}/lists?$select=id,displayName&$top=200";
        while (pageUrl is not null)
        {
            var page = await Get(pageUrl, ct);
            foreach (var list in page.GetProperty("value").EnumerateArray())
            {
                if (string.Equals(list.GetProperty("displayName").GetString(), catalogName, StringComparison.OrdinalIgnoreCase))
                    listId = list.GetProperty("id").GetString();
            }
            pageUrl = page.TryGetProperty("@odata.nextLink", out var paging) ? paging.GetString() : null;
            if (pageUrl is not null && !pageUrl.StartsWith("https://graph.microsoft.com/v1.0/", StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("Unexpected Graph pagination URL.");
        }
        if (listId is null) throw new InvalidOperationException($"SharePoint task catalog '{catalogName}' was not found in the DEV site.");

        var types = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var subtypeByType = new Dictionary<string, HashSet<string>>(StringComparer.OrdinalIgnoreCase);
        pageUrl = $"sites/{Uri.EscapeDataString(siteId)}/lists/{Uri.EscapeDataString(listId)}/items?$expand=fields&$top=100";
        while (pageUrl is not null)
        {
            var page = await Get(pageUrl, ct);
            foreach (var item in page.GetProperty("value").EnumerateArray())
            {
                if (!item.TryGetProperty("fields", out var fields)) continue;

                // SharePoint may expose a Yes/No column as JSON boolean or a text
                // column containing "Yes", "True" or "1".
                if (fields.TryGetProperty("IsActive", out var active))
                {
                    var activeText = active.ToString().Trim();
                    if (!string.Equals(activeText, "true", StringComparison.OrdinalIgnoreCase) &&
                        !string.Equals(activeText, "yes", StringComparison.OrdinalIgnoreCase) &&
                        activeText != "1")
                        continue;
                }
                var type = fields.TryGetProperty("SurveyType", out var t) ? t.ToString().Trim() : "";
                var subType = fields.TryGetProperty("SurveySubType", out var s) ? s.ToString().Trim() : "";
                if (string.IsNullOrWhiteSpace(type) || string.IsNullOrWhiteSpace(subType)) continue;
                types.Add(type);
                if (!subtypeByType.TryGetValue(type, out var values))
                    subtypeByType[type] = values = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                values.Add(subType);
            }
            pageUrl = page.TryGetProperty("@odata.nextLink", out var paging) ? paging.GetString() : null;
            if (pageUrl is not null && !pageUrl.StartsWith("https://graph.microsoft.com/v1.0/", StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("Unexpected Graph pagination URL.");
        }

        return new {
            types = types.OrderBy(x => x, StringComparer.OrdinalIgnoreCase).ToArray(),
            subtypes = subtypeByType.ToDictionary(kvp => kvp.Key,
                kvp => kvp.Value.OrderBy(x => x, StringComparer.OrdinalIgnoreCase).ToArray())
        };
    }

    public async Task<int?> SavedPhaseItemId(int checklistId, int phaseId, CancellationToken ct)
    {
        if (checklistId <= 0 || phaseId <= 0) return null;
        var result = JsonSerializer.SerializeToElement(await ReadPhases(checklistId, ct));
        foreach (var item in result.GetProperty("items").EnumerateArray())
        {
            if (!item.TryGetProperty("fields", out var fields) ||
                SharePointFieldNumber(fields, "PhaseID", "PhaseId") != phaseId) continue;
            if (int.TryParse(item.GetProperty("id").ToString(), out var itemId)) return itemId;
        }
        return null;
    }

    // UKG employees are searched in SQL; site-local SharePoint person IDs are resolved at save time.
    private sealed record SitePerson(int Id, string DisplayName, string Email);

    private async Task<List<SitePerson>> SiteUserDirectory(CancellationToken ct)
    {
        var (siteId, _, _) = await ResolveLists(ct);
        var escapedSiteId = Uri.EscapeDataString(siteId);
        string? userListId = config["SharePoint:UserInformationListId"];

        if (string.IsNullOrWhiteSpace(userListId))
        {
            // Hidden system lists are excluded from ordinary Graph list discovery.
            // Explicitly selecting 'system' includes the User Information List.
            string? next = $"sites/{escapedSiteId}/lists?$select=id,name,displayName,system&$top=200";
            while (next is not null)
            {
                var page = await Get(next, ct);
                foreach (var list in page.GetProperty("value").EnumerateArray())
                {
                    var internalName = list.TryGetProperty("name", out var name) ? name.GetString() : null;
                    var displayName = list.TryGetProperty("displayName", out var display) ? display.GetString() : null;
                    if (string.Equals(internalName, "users", StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(displayName, "User Information List", StringComparison.OrdinalIgnoreCase))
                    {
                        userListId = list.GetProperty("id").GetString();
                        break;
                    }
                }
                if (!string.IsNullOrWhiteSpace(userListId)) break;
                next = page.TryGetProperty("@odata.nextLink", out var link) ? link.GetString() : null;
                if (next is not null && !next.StartsWith("https://graph.microsoft.com/v1.0/", StringComparison.OrdinalIgnoreCase))
                    throw new InvalidOperationException("Unexpected Microsoft Graph pagination URL.");
            }

            // A filtered Graph request can expose the hidden user list on tenants
            // where it remains omitted even from expanded system-list enumeration.
            if (string.IsNullOrWhiteSpace(userListId))
            {
                var filter = Uri.EscapeDataString("displayName eq 'User Information List'");
                var page = await Get($"sites/{escapedSiteId}/lists?$filter={filter}&$select=id,name,displayName,system", ct);
                foreach (var list in page.GetProperty("value").EnumerateArray())
                {
                    userListId = list.GetProperty("id").GetString();
                    if (!string.IsNullOrWhiteSpace(userListId)) break;
                }
            }
        }

        if (string.IsNullOrWhiteSpace(userListId))
            throw new InvalidOperationException(
                "Could not discover the DEV SharePoint User Information List using Microsoft Graph. " +
                "Its GUID can be configured as SharePoint:UserInformationListId if Graph cannot enumerate system lists.");

        var users = new Dictionary<int, SitePerson>();
        var userItemsPath = $"sites/{escapedSiteId}/lists/{Uri.EscapeDataString(userListId)}/items";
        // Explicit selection helps Graph return Title/EMail from this hidden
        // system list. Some tenants reject the selection; preserve the original
        // query as a compatibility fallback.
        var usingBasicQuery = false;
        string? itemsNext = $"{userItemsPath}?$expand=fields($select=Title,EMail,Name)&$top=200";
        while (itemsNext is not null)
        {
            JsonElement page;
            try { page = await Get(itemsNext, ct); }
            catch (HttpRequestException ex) when (
                ex.StatusCode == HttpStatusCode.BadRequest && !usingBasicQuery)
            {
                usingBasicQuery = true;
                itemsNext = $"{userItemsPath}?$expand=fields&$top=200";
                users.Clear();
                continue;
            }
            foreach (var item in page.GetProperty("value").EnumerateArray())
            {
                if (!item.TryGetProperty("fields", out var fields) || fields.ValueKind != JsonValueKind.Object) continue;
                if (!int.TryParse(item.GetProperty("id").ToString(), out var lookupId)) continue;

                var email = "";
                foreach (var fieldName in new[] { "EMail", "Email", "UserName", "Name" })
                {
                    if (!fields.TryGetProperty(fieldName, out var value)) continue;
                    var candidate = value.ToString().Trim();
                    const string prefix = "i:0#.f|membership|";
                    if (candidate.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
                        candidate = candidate[prefix.Length..];
                    if (candidate.Contains('@')) { email = candidate; break; }
                }

                var name = "";
                foreach (var fieldName in new[] { "Title", "FullName", "DisplayName" })
                {
                    if (!fields.TryGetProperty(fieldName, out var value)) continue;
                    var candidate = value.ToString().Trim();
                    if (!string.IsNullOrWhiteSpace(candidate)) { name = candidate; break; }
                }
                if (string.IsNullOrWhiteSpace(name))
                    name = !string.IsNullOrWhiteSpace(email) ? email : $"SharePoint user #{lookupId}";

                users[lookupId] = new SitePerson(lookupId, name, email);
            }
            itemsNext = page.TryGetProperty("@odata.nextLink", out var link) ? link.GetString() : null;
            if (itemsNext is not null && !itemsNext.StartsWith("https://graph.microsoft.com/v1.0/", StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("Unexpected Microsoft Graph pagination URL.");

            // Some tenants return HTTP 200 for an explicit fields selection but
            // silently omit person metadata. Retry the original fields expansion
            // rather than returning an empty directory and "Unknown user".
            if (itemsNext is null && !usingBasicQuery &&
                (users.Count == 0 || users.Values.All(person =>
                    string.IsNullOrWhiteSpace(person.Email) &&
                    person.DisplayName.StartsWith("SharePoint user #", StringComparison.OrdinalIgnoreCase))))
            {
                usingBasicQuery = true;
                itemsNext = $"{userItemsPath}?$expand=fields&$top=200";
                users.Clear();
            }
        }
        return users.Values.ToList();
    }

    public async Task<object> ReadSiteUsers(CancellationToken ct)
    {
        List<SitePerson> directory;
        try { directory = await SiteUserDirectory(ct); }
        catch (HttpRequestException ex) when (
            ex.StatusCode == HttpStatusCode.Forbidden ||
            ex.StatusCode == HttpStatusCode.NotFound)
        {
            // SharePoint person IDs are site-specific and cannot safely be
            // joined to SQL without first obtaining a corresponding email.
            return Array.Empty<SitePerson>();
        }

        // Use UKG fullName when available. Keep the email and SharePoint
        // lookup ID intact for editing / future person-field updates.
        // An unavailable SQL connection should not block viewing a checklist.
        try
        {
            var names = await projectLookup.ResolveEmployeeNamesByEmail(
                directory.Select(person => person.Email), ct);
            return directory.Select(person => names.TryGetValue(person.Email, out var name)
                ? person with { DisplayName = name }
                : person).ToArray();
        }
        catch (SqlException) { return directory; }
        catch (InvalidOperationException) { return directory; }
    }

    private async Task<Dictionary<string, int>> SiteUserIds(CancellationToken ct)
    {
        var users = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        foreach (var person in await SiteUserDirectory(ct))
            if (!string.IsNullOrWhiteSpace(person.Email))
                users[person.Email] = person.Id;
        return users;
    }

    private static int PersonId(PersonWrite person, IReadOnlyDictionary<string, int> siteUsers)
    {
        if (person.Id > 0 && string.IsNullOrWhiteSpace(person.Email)) return person.Id;
        if (string.IsNullOrWhiteSpace(person.Email) || !siteUsers.TryGetValue(person.Email.Trim(), out var id))
            throw new ArgumentException($"The selected employee {person.DisplayName ?? person.Email ?? "(unknown)"} is not present in the DEV SharePoint site user directory. Their SharePoint person lookup ID must be established before saving. No checklist changes were saved.");
        return id;
    }

    // In delegated mode SharePoint writes are attributed to the signed-in
    // employee. In the original app-only mode they are attributed to
    // "SharePoint App". Never spoof SharePoint's system-maintained audit fields.
    private async Task<string> WriteGraphToken(CancellationToken ct)
    {
        if (!config.GetValue<bool>("Graph:WriteAsSignedInUser"))
        {
            var appToken = await _credential.GetTokenAsync(
                new TokenRequestContext(["https://graph.microsoft.com/.default"]), ct);
            return appToken.Token;
        }

        if (string.IsNullOrWhiteSpace(config["AzureAd:ClientSecret"]))
            throw new InvalidOperationException(
                "Delegated SharePoint writes require the API app registration's client secret in " +
                "Key Vault (AzureAd--ClientSecret). No app-only write fallback will occur.");

        var user = httpContextAccessor.HttpContext?.User;
        if (user?.Identity?.IsAuthenticated != true)
            throw new InvalidOperationException(
                "A signed-in employee is required before writing to SharePoint.");

        var scope = Required(config, "Graph:DelegatedWriteScope");
        try
        {
            return await tokenAcquisition.GetAccessTokenForUserAsync(
                [scope], authenticationScheme: JwtBearerDefaults.AuthenticationScheme, user: user);
        }
        catch (MicrosoftIdentityWebChallengeUserException)
        {
            throw new InvalidOperationException(
                "Microsoft Graph requires user consent for delegated SharePoint writes. " +
                "Grant the API app registration " + scope +
                " and DEV site access before enabling Graph:WriteAsSignedInUser.");
        }
        catch (Microsoft.Identity.Client.MsalUiRequiredException)
        {
            throw new InvalidOperationException(
                "The API app registration needs consent for the delegated Microsoft Graph " +
                "permission " + scope + ", and write access to the DEV SharePoint site. " +
                "An administrator may need to approve this permission.");
        }
    }

    private async Task<JsonElement> SendJson(HttpMethod method, string path, object? body, CancellationToken ct)
    {
        var token = await WriteGraphToken(ct);
        using var request = new HttpRequestMessage(method, path);
        request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
        if (body is not null)
            request.Content = new StringContent(JsonSerializer.Serialize(body), System.Text.Encoding.UTF8, "application/json");
        using var response = await _client.SendAsync(request, ct);
        response.EnsureSuccessStatusCode();
        if (response.Content.Headers.ContentLength == 0) return default;
        using var json = await JsonDocument.ParseAsync(await response.Content.ReadAsStreamAsync(ct), cancellationToken: ct);
        return json.RootElement.Clone();
    }

    public async Task<object> SavePacket(int? id, PacketWrite input, CancellationToken ct)
    {
        if (id is <= 0) throw new ArgumentException("Invalid checklist ID.");
        if (string.IsNullOrWhiteSpace(input.JobNames) || string.IsNullOrWhiteSpace(input.JobNumbers))
            throw new ArgumentException("Job name and project number are required.");
        if (input.Phases is null || input.Phases.Any(p => p.PhaseId <= 0 || string.IsNullOrWhiteSpace(p.Phase)))
            throw new ArgumentException("Each phase requires a positive phase number and name.");
        if (input.Phases.Select(p => p.PhaseId).Distinct().Count() != input.Phases.Count)
            throw new ArgumentException("Phase numbers must be unique.");
        if (input.Phases.Any(p => (p.Tasks?.Count ?? 0) > 100 ||
            (p.Tasks ?? []).Any(t => string.IsNullOrWhiteSpace(t.Type) ||
                t.Type.Length > 200 || (t.SubType?.Length ?? 0) > 200 || (t.Notes?.Length ?? 0) > 4000)))
            throw new ArgumentException("Each survey row requires a Type; a phase can have up to 100 rows.");

        // Always check live SharePoint status before allowing edits.
        // Do not rely on the status cached in the web application.
        if (id.HasValue)
        {
            var live = await ReadPacket(id.Value, ct);
            var itemFields = live.GetProperty("fields");
            var currentStatus = itemFields.TryGetProperty("Status", out var statusValue)
                ? statusValue.ToString().Trim() : "";
            if (!string.Equals(currentStatus, "Pending Changes", StringComparison.OrdinalIgnoreCase))
                throw new ChecklistNotEditableException(
                    $"Checklist #{id.Value} has status '{currentStatus}'. Only 'Pending Changes' checklists can be edited.");
        }

        var (siteId, _, phaseListId) = await ResolveLists(ct);
        // Resolve all SQL-selected users before modifying the checklist.
        var people = new[] { input.ProjectManager, input.SecondaryApprover }
            .Where(p => p is not null).Cast<PersonWrite>()
            .Concat(input.Techs ?? []).ToArray();
        var requiresResolution = people.Any(p => p.Id <= 0 || !string.IsNullOrWhiteSpace(p.Email));
        var siteUsers = requiresResolution
            ? await SiteUserIds(ct)
            : new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        int? projectManagerId = input.ProjectManager is null ? null : PersonId(input.ProjectManager, siteUsers);
        int? secondaryApproverId = input.SecondaryApprover is null ? null : PersonId(input.SecondaryApprover, siteUsers);
        int[] techIds = (input.Techs ?? []).Select(p => PersonId(p, siteUsers)).Distinct().ToArray();
        var parentPath = await ListPath(ct);
        var fields = new Dictionary<string, object?>
        {
            ["JobNames"] = input.JobNames.Trim(),
            ["JobNumbers"] = input.JobNumbers.Trim(),
            ["SiteAccess"] = input.SiteAccess ?? "",
            ["Comments"] = input.Comments ?? "",
            ["RPLSsLookupId"] = projectManagerId,
            ["SecondaryApproverLookupId"] = secondaryApproverId,
            ["TechsLookupId@odata.type"] = "Collection(Edm.Int32)",
            ["TechsLookupId"] = techIds
        };
        JsonElement parent;
        if (id is null)
        {
            fields["Status"] = "Pending Approval";
            // 'User' is our SharePoint Person column representing the requester.
            // Record the authenticated web-app user for new checklists where that
            // account already exists in the DEV site's user directory. This does
            // not attempt to spoof SharePoint's system-maintained Created By.
            var principal = httpContextAccessor.HttpContext?.User;
            var userEmail = new[] {
                principal?.FindFirst("preferred_username")?.Value,
                principal?.FindFirst("upn")?.Value,
                principal?.FindFirst(System.Security.Claims.ClaimTypes.Email)?.Value,
                principal?.FindFirst("unique_name")?.Value
            }.FirstOrDefault(candidate => !string.IsNullOrWhiteSpace(candidate) && candidate.Contains('@'));
            if (!string.IsNullOrWhiteSpace(userEmail))
            {
                if (siteUsers.Count == 0)
                    siteUsers = await SiteUserIds(ct);
                if (siteUsers.TryGetValue(userEmail, out var requesterId))
                    fields["UserLookupId"] = requesterId;
            }
            parent = await SendJson(HttpMethod.Post, parentPath, new { fields }, ct);
            id = int.Parse(parent.GetProperty("id").GetString()!);
        }
        else
        {
            // Updating fields must use the list item's fields endpoint.
            await SendJson(HttpMethod.Patch, $"{parentPath}/{id}/fields", fields, ct);
        }

        var phasePath = $"sites/{Uri.EscapeDataString(siteId)}/lists/{Uri.EscapeDataString(phaseListId)}/items";
        var existing = await ReadPhases(id.Value, ct);
        // Existing items are fetched before changing any phases.
        var existingItems = ((IEnumerable<JsonElement>)existing.GetType().GetProperty("items")!.GetValue(existing)!)
            .ToDictionary(x => SharePointFieldNumber(x.GetProperty("fields"), "PhaseID", "PhaseId")
                ?? -int.Parse(x.GetProperty("id").GetString()!));
        foreach (var phase in input.Phases)
        {
            var phaseFields = new Dictionary<string, object?>
            {
                ["ParentID"] = id.Value,
                ["PhaseID"] = phase.PhaseId,
                ["Phase"] = phase.Phase,
                ["DueDate"] = string.IsNullOrWhiteSpace(phase.DueDate) ? null : phase.DueDate,
                ["Tasks"] = JsonSerializer.Serialize((phase.Tasks ?? []).Select(t => new { Type = t.Type.Trim(), SubType = (t.SubType ?? "").Trim(), Notes = t.Notes ?? "" }))
            };
            if (existingItems.TryGetValue(phase.PhaseId, out var old))
                await SendJson(HttpMethod.Patch, $"{phasePath}/{old.GetProperty("id").GetString()}/fields", phaseFields, ct);
            else
                await SendJson(HttpMethod.Post, phasePath, new { fields = phaseFields }, ct);
        }
        // Delete only after all requested phases have been saved successfully.
        foreach (var old in existingItems.Where(x => !input.Phases.Any(p => p.PhaseId == x.Key)))
            await SendJson(HttpMethod.Delete, $"{phasePath}/{old.Value.GetProperty("id").GetString()}", null, ct);
        return new { id, saved = true };
    }

}

sealed class ProjectLookup(IConfiguration config)
{
    // Match saved SharePoint person emails against UKG's employee directory.
    // Do not filter to active employees: older checklists can reference people
    // who have subsequently left the company.
    public async Task<Dictionary<string, string>> ResolveEmployeeNamesByEmail(
        IEnumerable<string> userEmails, CancellationToken ct)
    {
        var emails = userEmails
            .Select(email => email.Trim().ToLowerInvariant())
            .Where(email => email.Length is > 2 and <= 320 && email.Contains('@'))
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToArray();
        var names = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        if (emails.Length == 0) return names;

        var connectionInfo = new SqlConnectionStringBuilder
        {
            DataSource = config["ProjectSql:Server"] ?? throw new InvalidOperationException("SQL server missing."),
            InitialCatalog = config["ProjectSql:Database"] ?? throw new InvalidOperationException("SQL database missing."),
            UserID = config["bgeazrpowerapps:Username"] ?? throw new InvalidOperationException("SQL username missing."),
            Password = config["bgeazrpowerapps:Password"] ?? throw new InvalidOperationException("SQL password missing."),
            Encrypt = true, TrustServerCertificate = false, ConnectTimeout = 15
        };
        await using var connection = new SqlConnection(connectionInfo.ConnectionString);
        await connection.OpenAsync(ct);
        foreach (var batch in emails.Chunk(150))
        {
            await using var command = connection.CreateCommand();
            var parameters = new List<string>(batch.Length);
            for (var index = 0; index < batch.Length; index++)
            {
                var parameter = "@email" + index;
                parameters.Add(parameter);
                command.Parameters.Add(parameter, System.Data.SqlDbType.NVarChar, 320).Value = batch[index];
            }

            command.CommandText = $"""
                WITH EmployeeMatches AS (
                    SELECT LOWER(LTRIM(RTRIM(email))) AS Email,
                           LTRIM(RTRIM(fullName)) AS FullName,
                           ROW_NUMBER() OVER (
                               PARTITION BY LOWER(LTRIM(RTRIM(email)))
                               ORDER BY snapshotDate DESC
                           ) AS RowNum
                    FROM [ukg].[Employee]
                    WHERE LOWER(LTRIM(RTRIM(email))) IN ({string.Join(", ", parameters)})
                      AND NULLIF(LTRIM(RTRIM(fullName)), '') IS NOT NULL
                )
                SELECT Email, FullName
                FROM EmployeeMatches
                WHERE RowNum = 1
                """;
            await using var reader = await command.ExecuteReaderAsync(ct);
            while (await reader.ReadAsync(ct))
            {
                var email = reader.GetString(0);
                var name = reader.GetString(1);
                if (!string.IsNullOrWhiteSpace(name)) names[email] = name;
            }
        }
        return names;
    }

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
            Encrypt = true, TrustServerCertificate = false, ConnectTimeout = 15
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
            ConnectTimeout = 15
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
