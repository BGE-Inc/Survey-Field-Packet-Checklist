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
builder.Services.AddScoped<GraphLists>();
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
routes.MapGet("/packets", async (GraphLists graph, CancellationToken ct) =>
{
    try { return Results.Json(await graph.ReadPackets(ct)); }
    catch (InvalidOperationException ex) { return Results.Problem(ex.Message, statusCode: 503); }
    catch (HttpRequestException ex) { return Results.Problem("SharePoint request failed.", statusCode: ex.StatusCode == HttpStatusCode.Forbidden ? 403 : 502); }
});
routes.MapGet("/packets/{id:int}", async (int id, GraphLists graph, CancellationToken ct) =>
{
    try { return Results.Json(await graph.ReadPacket(id, ct)); }
    catch (InvalidOperationException ex) { return Results.Problem(ex.Message, statusCode: 503); }
    catch (HttpRequestException) { return Results.Problem("SharePoint request failed.", statusCode: 502); }
});
routes.MapGet("/packets/{id:int}/phases", async (int id, GraphLists graph, CancellationToken ct) =>
{
    try { return Results.Json(await graph.ReadPhases(id, ct)); }
    catch (InvalidOperationException ex) { return Results.Problem(ex.Message, statusCode: 503); }
    catch (HttpRequestException ex) { return Results.Problem("SharePoint phase request failed.", statusCode: ex.StatusCode == HttpStatusCode.Forbidden ? 403 : 502); }
});
routes.MapGet("/survey-task-options", async (GraphLists graph, CancellationToken ct) =>
{
    try { return Results.Ok(await graph.ReadSurveyTaskOptions(ct)); }
    catch (InvalidOperationException ex) { return Results.Problem(ex.Message, statusCode: 503); }
    catch (HttpRequestException ex) { return Results.Problem("Could not load survey type options from DEV SharePoint.", statusCode: ex.StatusCode == HttpStatusCode.Forbidden ? 403 : 502); }
});
routes.MapPost("/packets", async (PacketWrite payload, GraphLists graph, CancellationToken ct) =>
{
    try { return Results.Json(await graph.SavePacket(null, payload, ct)); }
    catch (ArgumentException ex) { return Results.BadRequest(new { error = ex.Message }); }
    catch (InvalidOperationException ex) { return Results.Problem(ex.Message, statusCode: 503); }
    catch (HttpRequestException ex) { return Results.Problem("SharePoint rejected the save operation.", statusCode: ex.StatusCode == HttpStatusCode.Forbidden ? 403 : 502); }
});
routes.MapPut("/packets/{id:int}", async (int id, PacketWrite payload, GraphLists graph, CancellationToken ct) =>
{
    try { return Results.Json(await graph.SavePacket(id, payload, ct)); }
    catch (ChecklistNotEditableException ex) { return Results.Conflict(new { error = ex.Message }); }
    catch (ArgumentException ex) { return Results.BadRequest(new { error = ex.Message }); }
    catch (InvalidOperationException ex) { return Results.Problem(ex.Message, statusCode: 503); }
    catch (HttpRequestException ex) { return Results.Problem("SharePoint rejected the save operation.", statusCode: ex.StatusCode == HttpStatusCode.Forbidden ? 403 : 502); }
});
routes.MapGet("/packets/{id:int}/phases/{phaseId:int}/attachments", async (int id, int phaseId, GraphLists graph, CancellationToken ct) =>
{
    try { return Results.Ok(await graph.ListAttachments(id, phaseId, ct)); }
    catch (ArgumentException ex) { return Results.BadRequest(new { error = ex.Message }); }
    catch (InvalidOperationException ex) { return Results.Problem(ex.Message, statusCode: 503); }
    catch (HttpRequestException ex) { return Results.Problem("Could not list phase attachments.", statusCode: ex.StatusCode == HttpStatusCode.Forbidden ? 403 : 502); }
});
routes.MapPut("/packets/{id:int}/phases/{phaseId:int}/attachments/{fileName}", async (int id, int phaseId, string fileName, HttpRequest request, GraphLists graph, CancellationToken ct) =>
{
    try { return Results.Ok(await graph.UploadAttachment(id, phaseId, fileName, request.Body, request.ContentLength, ct)); }
    catch (ArgumentException ex) { return Results.BadRequest(new { error = ex.Message }); }
    catch (InvalidOperationException ex) { return Results.Problem(ex.Message, statusCode: 503); }
    catch (HttpRequestException ex) { return Results.Problem("SharePoint rejected the attachment upload.", statusCode: ex.StatusCode == HttpStatusCode.Forbidden ? 403 : 502); }
});
routes.MapDelete("/packets/{id:int}/phases/{phaseId:int}/attachments/{fileId}", async (int id, int phaseId, string fileId, GraphLists graph, CancellationToken ct) =>
{
    try { await graph.DeleteAttachment(id, phaseId, fileId, ct); return Results.NoContent(); }
    catch (ArgumentException ex) { return Results.BadRequest(new { error = ex.Message }); }
    catch (InvalidOperationException ex) { return Results.Problem(ex.Message, statusCode: 503); }
    catch (HttpRequestException ex) { return Results.Problem("Could not delete phase attachment.", statusCode: ex.StatusCode == HttpStatusCode.Forbidden ? 403 : 502); }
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
record PersonWrite(int Id, string? DisplayName, string? Email);
record PacketWrite(string JobNames, string JobNumbers, string? SiteAccess, string? Comments, List<PhaseWrite> Phases,
    PersonWrite? ProjectManager, List<PersonWrite>? Techs, PersonWrite? SecondaryApprover);

sealed class GraphLists(IConfiguration config, IHttpClientFactory factory,
    ITokenAcquisition tokenAcquisition, IHttpContextAccessor httpContextAccessor)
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
        return new { items, count = items.Count, readOnly = true };
    }

    public async Task<JsonElement> ReadPacket(int id, CancellationToken ct) =>
        await Get($"{await ListPath(ct)}/{id}?$expand=fields", ct);
    public async Task<object> ReadPhases(int parentId, CancellationToken ct)
    {
        if (parentId <= 0)
            throw new InvalidOperationException("A positive packet ID is required.");

        var (siteId, _, phasesListId) = await ResolveLists(ct);
        var items = new List<JsonElement>();
        string? next = $"sites/{Uri.EscapeDataString(siteId)}/lists/{Uri.EscapeDataString(phasesListId)}/items?$expand=fields&$top=100";
        // Match locally until the SharePoint internal ParentID column name/type is verified.
        // Avoid an unindexed Graph filter or assuming the field is a lookup.
        while (next is not null)
        {
            var page = await Get(next, ct);
            foreach (var item in page.GetProperty("value").EnumerateArray())
            {
                if (!item.TryGetProperty("fields", out var fields)) continue;
                // SharePoint parent IDs are normally scalar Number fields.
                // Tolerate alternate casing and a LookupId representation for
                // migrated lists rather than silently hiding valid phases.
                var parentField = fields.EnumerateObject().FirstOrDefault(field =>
                    string.Equals(field.Name, "ParentID", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(field.Name, "ParentIDLookupId", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(field.Name, "ParentId", StringComparison.OrdinalIgnoreCase));
                if (parentField.Name is null) continue;
                var rawParent = parentField.Value;
                var value = rawParent.ValueKind switch
                {
                    JsonValueKind.Number or JsonValueKind.String => rawParent.ToString(),
                    JsonValueKind.Object when rawParent.TryGetProperty("LookupId", out var lookup)
                        => lookup.ToString(),
                    _ => null
                };
                if (int.TryParse(value, out var linkedId) && linkedId == parentId)
                    items.Add(item.Clone());
            }
            next = page.TryGetProperty("@odata.nextLink", out var link) ? link.GetString() : null;
            if (next is not null && !next.StartsWith("https://graph.microsoft.com/v1.0/", StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("Unexpected Graph pagination URL.");
        }
        return new { items, count = items.Count, parentId, readOnly = true };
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

    private async Task<int?> SavedPhaseItemId(int checklistId, int phaseId, CancellationToken ct)
    {
        if (checklistId <= 0 || phaseId <= 0) return null;
        var result = JsonSerializer.SerializeToElement(await ReadPhases(checklistId, ct));
        foreach (var item in result.GetProperty("items").EnumerateArray())
        {
            if (!item.TryGetProperty("fields", out var fields) ||
                !fields.TryGetProperty("PhaseID", out var phaseNumber) ||
                !int.TryParse(phaseNumber.ToString(), out var n) || n != phaseId) continue;
            if (int.TryParse(item.GetProperty("id").ToString(), out var itemId)) return itemId;
        }
        return null;
    }

    private async Task<JsonElement?> FindDriveItem(string path, CancellationToken ct)
    {
        try { return await Get(path, ct); }
        catch (HttpRequestException ex) when (ex.StatusCode == HttpStatusCode.NotFound) { return null; }
    }

    private async Task<(string SiteId, string FolderId)?> AttachmentFolder(int checklistId, int phaseId, bool create, CancellationToken ct)
    {
        var savedItemId = await SavedPhaseItemId(checklistId, phaseId, ct);
        if (savedItemId is null)
            throw new ArgumentException("Save this phase before managing attachments.");
        var (siteId, _, _) = await ResolveLists(ct);
        var drive = $"sites/{Uri.EscapeDataString(siteId)}/drive";
        var configuredRoot = Required(config, "SharePoint:DocumentFolderName");
        if (configuredRoot.Contains('/') || configuredRoot.Contains('\\'))
            throw new InvalidOperationException("DocumentFolderName must refer to a folder in Shared Documents.");
        var root = await FindDriveItem($"{drive}/root:/{Uri.EscapeDataString(configuredRoot)}", ct)
            ?? throw new InvalidOperationException("The configured DEV SharePoint document folder does not exist.");
        if (!root.TryGetProperty("folder", out _))
            throw new InvalidOperationException("Configured document location is not a folder.");
        var parent = root;
        foreach (var folderName in new[] { $"Checklist-{checklistId}", $"Phase-{savedItemId}" })
        {
            var parentId = parent.GetProperty("id").GetString()
                ?? throw new InvalidOperationException("Missing document folder ID.");
            var folder = await FindDriveItem($"{drive}/items/{Uri.EscapeDataString(parentId)}:/{Uri.EscapeDataString(folderName)}", ct);
            if (folder is null && !create) return null;
            if (folder is null)
            {
                try
                {
                    folder = await SendJson(HttpMethod.Post,
                        $"{drive}/items/{Uri.EscapeDataString(parentId)}/children",
                        new Dictionary<string, object> {
                            ["name"] = folderName,
                            ["folder"] = new { },
                            ["@microsoft.graph.conflictBehavior"] = "fail"
                        }, ct);
                }
                catch (HttpRequestException ex) when (ex.StatusCode == HttpStatusCode.Conflict)
                {
                    folder = await Get($"{drive}/items/{Uri.EscapeDataString(parentId)}:/{Uri.EscapeDataString(folderName)}", ct);
                }
            }
            if (!folder.Value.TryGetProperty("folder", out _))
                throw new InvalidOperationException("A file exists where the attachment folder should be.");
            parent = folder.Value;
        }
        return (siteId, parent.GetProperty("id").GetString()!);
    }

    public async Task<object> ListAttachments(int checklistId, int phaseId, CancellationToken ct)
    {
        var folder = await AttachmentFolder(checklistId, phaseId, false, ct);
        if (folder is null) return Array.Empty<object>();
        var items = new List<object>();
        string? next = $"sites/{Uri.EscapeDataString(folder.Value.SiteId)}/drive/items/{Uri.EscapeDataString(folder.Value.FolderId)}/children?$top=200";
        while (next is not null)
        {
            var page = await Get(next, ct);
            foreach (var item in page.GetProperty("value").EnumerateArray())
            {
                if (!item.TryGetProperty("file", out _)) continue;
                var name = item.GetProperty("name").GetString() ?? "";
                items.Add(new {
                    id = item.GetProperty("id").GetString(),
                    name = name.Length > 9 && name[8] == '_' ? name[9..] : name,
                    size = item.TryGetProperty("size", out var size) ? size.GetInt64() : 0,
                    url = item.TryGetProperty("webUrl", out var url) ? url.GetString() : ""
                });
            }
            next = page.TryGetProperty("@odata.nextLink", out var link) ? link.GetString() : null;
            if (next is not null && !next.StartsWith("https://graph.microsoft.com/v1.0/", StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("Unexpected Graph paging URL.");
        }
        return items;
    }

    public async Task<object> UploadAttachment(int checklistId, int phaseId, string fileName, Stream body, long? length, CancellationToken ct)
    {
        const int maxBytes = 25 * 1024 * 1024;
        if (string.IsNullOrWhiteSpace(fileName) || fileName.Length > 180 ||
            fileName.IndexOfAny(new[] { '/', '\\', ':', '*', '?', '"', '<', '>', '|', '#', '%' }) >= 0 ||
            fileName is "." or "..")
            throw new ArgumentException("Invalid attachment name.");
        if (length > maxBytes) throw new ArgumentException("Attachments cannot exceed 25 MB.");
        await using var buffer = new MemoryStream();
        var chunk = new byte[81920];
        int read;
        while ((read = await body.ReadAsync(chunk.AsMemory(), ct)) > 0)
        {
            if (buffer.Length + read > maxBytes) throw new ArgumentException("Attachments cannot exceed 25 MB.");
            buffer.Write(chunk, 0, read);
        }
        if (buffer.Length == 0) throw new ArgumentException("Attachment is empty.");
        var folder = await AttachmentFolder(checklistId, phaseId, true, ct)
            ?? throw new InvalidOperationException("Unable to create the phase folder.");
        var storedName = Guid.NewGuid().ToString("N")[..8] + "_" + fileName;
        var path = $"sites/{Uri.EscapeDataString(folder.SiteId)}/drive/items/{Uri.EscapeDataString(folder.FolderId)}:/{Uri.EscapeDataString(storedName)}:/content";
        var token = await WriteGraphToken(ct);
        using var request = new HttpRequestMessage(HttpMethod.Put, path);
        request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
        request.Content = new ByteArrayContent(buffer.ToArray());
        request.Content.Headers.ContentType = new System.Net.Http.Headers.MediaTypeHeaderValue("application/octet-stream");
        using var response = await _client.SendAsync(request, ct);
        response.EnsureSuccessStatusCode();
        using var json = await JsonDocument.ParseAsync(await response.Content.ReadAsStreamAsync(ct), cancellationToken: ct);
        return new {
            id = json.RootElement.GetProperty("id").GetString(), name = fileName,
            url = json.RootElement.GetProperty("webUrl").GetString(), size = buffer.Length
        };
    }

    public async Task DeleteAttachment(int checklistId, int phaseId, string fileId, CancellationToken ct)
    {
        if (string.IsNullOrWhiteSpace(fileId) || fileId.Length > 200) throw new ArgumentException("Invalid attachment ID.");
        var folder = await AttachmentFolder(checklistId, phaseId, false, ct)
            ?? throw new ArgumentException("No attachments found for this phase.");
        var files = JsonSerializer.SerializeToElement(await ListAttachments(checklistId, phaseId, ct));
        if (!files.EnumerateArray().Any(f => f.GetProperty("id").GetString() == fileId))
            throw new ArgumentException("Attachment does not belong to this phase.");
        await SendJson(HttpMethod.Delete,
            $"sites/{Uri.EscapeDataString(folder.SiteId)}/drive/items/{Uri.EscapeDataString(fileId)}", null, ct);
    }

    // UKG employees are searched in SQL; site-local SharePoint person IDs are resolved at save time.
    private async Task<Dictionary<string, int>> SiteUserIds(CancellationToken ct)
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

        var users = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        string? itemsNext = $"sites/{escapedSiteId}/lists/{Uri.EscapeDataString(userListId)}/items?$expand=fields&$top=200";
        while (itemsNext is not null)
        {
            var page = await Get(itemsNext, ct);
            foreach (var item in page.GetProperty("value").EnumerateArray())
            {
                if (!item.TryGetProperty("fields", out var fields)) continue;
                if (!int.TryParse(item.GetProperty("id").ToString(), out var lookupId)) continue;

                // SharePoint's internal user list typically uses EMail. Some sites
                // also return Email or login claims in the Name / UserName fields.
                foreach (var fieldName in new[] { "EMail", "Email", "UserName", "Name" })
                {
                    if (!fields.TryGetProperty(fieldName, out var value)) continue;
                    var email = value.ToString().Trim();
                    var membership = "i:0#.f|membership|";
                    if (email.StartsWith(membership, StringComparison.OrdinalIgnoreCase))
                        email = email[membership.Length..];
                    if (!string.IsNullOrWhiteSpace(email) && email.Contains('@'))
                        users[email] = lookupId;
                }
            }
            itemsNext = page.TryGetProperty("@odata.nextLink", out var link) ? link.GetString() : null;
            if (itemsNext is not null && !itemsNext.StartsWith("https://graph.microsoft.com/v1.0/", StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("Unexpected Microsoft Graph pagination URL.");
        }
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
            .ToDictionary(x => int.TryParse(x.GetProperty("fields").GetProperty("PhaseID").ToString(), out var number) ? number : -int.Parse(x.GetProperty("id").GetString()!));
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
            SELECT DISTINCT TOP (50) LTRIM(RTRIM(email)) AS Email,
                LTRIM(RTRIM(fullName)) AS DisplayName
            FROM [ukg].[Employee]
            WHERE employmentStatus = 'A'
              AND NULLIF(LTRIM(RTRIM(email)), '') IS NOT NULL
              AND NULLIF(LTRIM(RTRIM(fullName)), '') IS NOT NULL
              AND (fullName LIKE @contains OR email LIKE @contains)
            ORDER BY DisplayName, Email
            """;
        command.Parameters.Add("@contains", System.Data.SqlDbType.NVarChar, 220).Value = "%" + term + "%";
        await using var reader = await command.ExecuteReaderAsync(ct);
        while (await reader.ReadAsync(ct))
            matches.Add(new { id = 0, email = reader.GetString(0), displayName = reader.GetString(1) });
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
