using System.Net;
using System.Net.Http.Headers;
using System.Text.Json;
using Azure.Core;
using Azure.Identity;
using Microsoft.AspNetCore.Authentication.JwtBearer;
using Microsoft.Identity.Web;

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
routes.MapPost("/packets", () => Results.Problem("Writes disabled pending SharePoint field mapping and authorization review.", statusCode: 503));
routes.MapPut("/packets/{id:int}", (int id) => Results.Problem("Writes disabled pending SharePoint field mapping and authorization review.", statusCode: 503));
routes.MapGet("/people", () => Results.StatusCode(501));
routes.MapGet("/projects", () => Results.StatusCode(501));
app.MapFallbackToFile("index.html");
app.Run();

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

}
