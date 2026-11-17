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
    .AddMicrosoftIdentityWebApi(builder.Configuration.GetSection("AzureAd"));
builder.Services.AddAuthorization();
builder.Services.AddHttpClient("graph", client =>
{
    client.BaseAddress = new Uri("https://graph.microsoft.com/v1.0/");
    client.Timeout = TimeSpan.FromSeconds(30);
});
builder.Services.AddSingleton<GraphLists>();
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
routes.MapPost("/packets", async (PacketWrite payload, GraphLists graph, CancellationToken ct) =>
{
    try { return Results.Json(await graph.SavePacket(null, payload, ct)); }
    catch (ArgumentException ex) { return Results.BadRequest(new { error = ex.Message }); }
    catch (HttpRequestException ex) { return Results.Problem("SharePoint rejected the save operation.", statusCode: ex.StatusCode == HttpStatusCode.Forbidden ? 403 : 502); }
});
routes.MapPut("/packets/{id:int}", async (int id, PacketWrite payload, GraphLists graph, CancellationToken ct) =>
{
    try { return Results.Json(await graph.SavePacket(id, payload, ct)); }
    catch (ArgumentException ex) { return Results.BadRequest(new { error = ex.Message }); }
    catch (HttpRequestException ex) { return Results.Problem("SharePoint rejected the save operation.", statusCode: ex.StatusCode == HttpStatusCode.Forbidden ? 403 : 502); }
});
routes.MapGet("/people", async (string? search, GraphLists graph, CancellationToken ct) =>
{
    try { return Results.Ok(await graph.SearchPeople(search, ct)); }
    catch (HttpRequestException ex) { return Results.Problem("Microsoft Graph people search failed. Verify User.Read.All application permission and admin consent.", statusCode: ex.StatusCode == HttpStatusCode.Forbidden ? 403 : 502); }
});
routes.MapGet("/projects", async (string? search, ProjectLookup lookup, CancellationToken ct) =>
{
    try { return Results.Ok(await lookup.Search(search, ct)); }
    catch (SqlException) { return Results.Problem("Unable to query the project database.", statusCode: 502); }
    catch (InvalidOperationException) { return Results.Problem("Project lookup configuration is missing.", statusCode: 503); }
});
app.MapFallbackToFile("index.html");
app.Run();

record PhaseWrite(int PhaseId, string Phase, string? DueDate);
record PersonWrite(int Id, string? DisplayName, string? Email);
record PacketWrite(string JobNames, string JobNumbers, string? SiteAccess, string? Comments, List<PhaseWrite> Phases,
    PersonWrite? ProjectManager, List<PersonWrite>? Techs, PersonWrite? SecondaryApprover);

sealed class GraphLists(IConfiguration config, IHttpClientFactory factory)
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
                if (!item.TryGetProperty("fields", out var fields) ||
                    !fields.TryGetProperty("ParentID", out var parentField))
                    continue;
                var value = parentField.ValueKind switch
                {
                    JsonValueKind.Number => parentField.ToString(),
                    JsonValueKind.String => parentField.GetString(),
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


    public async Task<object> SearchPeople(string? search, CancellationToken ct)
    {
        var term = (search ?? "").Trim();
        if (term.Length < 2) return Array.Empty<object>();
        if (term.Length > 80) term = term[..80];
        // Graph users are directory identities; their Entra IDs are NOT SharePoint person lookup IDs.
        // Return site lookup IDs by joining the site's User Information List on email.
        var (siteId, _, _) = await ResolveLists(ct);
        var escaped = term.Replace("'", "''");
        var filter = Uri.EscapeDataString($"startswith(displayName,'{escaped}') or startswith(mail,'{escaped}') or startswith(userPrincipalName,'{escaped}')");
        var directory = await Get($"users?$select=id,displayName,mail,userPrincipalName&$filter={filter}&$top=30", ct);
        var siteUsers = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        // Site user information list may be hidden from Graph list enumeration in some tenants.
        var lists = await Get($"sites/{Uri.EscapeDataString(siteId)}/lists?$select=id,displayName&$top=200", ct);
        var userList = lists.GetProperty("value").EnumerateArray().FirstOrDefault(x =>
            string.Equals(x.GetProperty("displayName").GetString(), "User Information List", StringComparison.OrdinalIgnoreCase));
        if (userList.ValueKind != JsonValueKind.Object) return Array.Empty<object>();
        var listId = userList.GetProperty("id").GetString();
        string? next = $"sites/{Uri.EscapeDataString(siteId)}/lists/{Uri.EscapeDataString(listId!)}/items?$expand=fields&$top=200";
        while (next is not null)
        {
            var page = await Get(next, ct);
            foreach (var item in page.GetProperty("value").EnumerateArray())
            {
                var fields = item.GetProperty("fields");
                var email = fields.TryGetProperty("EMail", out var em) ? em.ToString() :
                    fields.TryGetProperty("Email", out em) ? em.ToString() : "";
                if (!string.IsNullOrWhiteSpace(email) && int.TryParse(item.GetProperty("id").GetString(), out var lookupId))
                    siteUsers[email] = lookupId;
            }
            next = page.TryGetProperty("@odata.nextLink", out var link) ? link.GetString() : null;
            if (next is not null && !next.StartsWith("https://graph.microsoft.com/v1.0/", StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("Unexpected Graph pagination URL.");
        }
        return directory.GetProperty("value").EnumerateArray().Select(x =>
        {
            var email = x.TryGetProperty("mail", out var mail) && mail.ValueKind == JsonValueKind.String
                ? mail.GetString() : null;
            email ??= x.GetProperty("userPrincipalName").GetString();
            return new { id = email is not null && siteUsers.TryGetValue(email, out var id) ? id : 0,
                displayName = x.GetProperty("displayName").GetString(), email };
        }).Where(x => x.id > 0).ToArray();
    }
    private async Task<JsonElement> SendJson(HttpMethod method, string path, object? body, CancellationToken ct)
    {
        var token = await _credential.GetTokenAsync(
            new TokenRequestContext(["https://graph.microsoft.com/.default"]), ct);
        using var request = new HttpRequestMessage(method, path);
        request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token.Token);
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

        var (siteId, _, phaseListId) = await ResolveLists(ct);
        var parentPath = await ListPath(ct);
        var fields = new Dictionary<string, object?>
        {
            ["JobNames"] = input.JobNames.Trim(),
            ["JobNumbers"] = input.JobNumbers.Trim(),
            ["SiteAccess"] = input.SiteAccess ?? "",
            ["Comments"] = input.Comments ?? "",
            ["RPLSsLookupId"] = input.ProjectManager?.Id,
            ["SecondaryApproverLookupId"] = input.SecondaryApprover?.Id,
            ["TechsLookupId@odata.type"] = "Collection(Edm.Int32)",
            ["TechsLookupId"] = (input.Techs ?? []).Select(x => x.Id).ToArray()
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
                ["DueDate"] = string.IsNullOrWhiteSpace(phase.DueDate) ? null : phase.DueDate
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
