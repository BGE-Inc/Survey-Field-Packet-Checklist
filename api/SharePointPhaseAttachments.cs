using System.Net.Http.Headers;
using System.Text.Json;
using Microsoft.AspNetCore.Authentication.JwtBearer;
using Microsoft.Identity.Web;

// Microsoft Graph does not expose classic SharePoint list-item attachments.
// Use SharePoint REST for files, while Graph continues to own checklist/phase
// metadata. This service never writes files into the document library.
sealed class SharePointPhaseAttachments(
    IConfiguration config,
    IHttpClientFactory httpClients,
    ITokenAcquisition tokenAcquisition,
    IHttpContextAccessor httpContextAccessor,
    GraphLists graph)
{
    private readonly HttpClient _client = httpClients.CreateClient("sharepoint");
    private readonly Uri _siteUrl = CreateSiteUrl(config);
    private readonly string _listName = Required(config, "SharePoint:PhasesListName");

    private static string Required(IConfiguration cfg, string key) =>
        !string.IsNullOrWhiteSpace(cfg[key]) ? cfg[key]! :
        throw new InvalidOperationException($"Missing configuration: {key}");

    private static Uri CreateSiteUrl(IConfiguration config)
    {
        var hostname = Required(config, "SharePoint:Hostname").Trim();
        var sitePath = Required(config, "SharePoint:SitePath").Trim().Trim('/');
        if (Uri.CheckHostName(hostname) != UriHostNameType.Dns ||
            sitePath.Split('/').Any(p => p.Length == 0 || p is "." or ".."))
            throw new InvalidOperationException("Invalid SharePoint site configuration.");
        return new Uri($"https://{hostname}/{string.Join("/", sitePath.Split('/').Select(Uri.EscapeDataString))}/");
    }

    // The API registration requires delegated 'AllSites.Write' permission on
    // the SharePoint Online resource and a client secret for the OBO exchange.
    // An app-only token acquired with a client secret is not accepted by
    // SharePoint Online REST. We intentionally never fall back to that token.
    private async Task<string> SharePointAccessToken()
    {
        if (string.IsNullOrWhiteSpace(config["AzureAd:ClientSecret"]))
            throw new InvalidOperationException(
                "SharePoint list attachments require the API registration client secret. " +
                "Save it in Key Vault as AzureAd--ClientSecret and consent to " +
                "SharePoint Online delegated AllSites.Write.");

        var user = httpContextAccessor.HttpContext?.User;
        if (user?.Identity?.IsAuthenticated != true)
            throw new InvalidOperationException("Sign in to upload or view phase attachments.");

        var scope = config["SharePoint:AttachmentDelegatedScope"]?.Trim();
        if (string.IsNullOrWhiteSpace(scope))
            scope = $"https://{_siteUrl.Host}/AllSites.Write";

        try
        {
            return await tokenAcquisition.GetAccessTokenForUserAsync(
                [scope], authenticationScheme: JwtBearerDefaults.AuthenticationScheme, user: user);
        }
        catch (MicrosoftIdentityWebChallengeUserException)
        {
            throw new InvalidOperationException(
                $"SharePoint Online delegated permission {scope} requires consent on the API app registration.");
        }
        catch (Microsoft.Identity.Client.MsalUiRequiredException)
        {
            throw new InvalidOperationException(
                $"SharePoint Online delegated permission {scope} requires admin/user consent.");
        }
        catch (Microsoft.Identity.Client.MsalServiceException ex) when (
            string.Equals(ex.ErrorCode, "invalid_client", StringComparison.OrdinalIgnoreCase))
        {
            throw new InvalidOperationException(
                "The API app registration client credential was rejected. " +
                "Verify the AzureAd--ClientSecret VALUE in Key Vault and the API app client ID.");
        }
    }

    private string AttachmentPath(int itemId) =>
        $"_api/web/lists/getbytitle('{Uri.EscapeDataString(_listName.Replace("'", "''"))}')/items({itemId})/AttachmentFiles";

    private static string EscapedName(string fileName) =>
        Uri.EscapeDataString(fileName.Replace("'", "''"));

    private static void ValidateFileName(string name)
    {
        if (string.IsNullOrWhiteSpace(name) || name.Length > 180 ||
            name is "." or ".." ||
            name.IndexOfAny(['/', '\\', ':', '*', '?', '"', '<', '>', '|', '#', '%']) >= 0)
            throw new ArgumentException("Invalid attachment name.");
    }

    private async Task<int> PhaseItemId(int checklistId, int phaseId, CancellationToken ct) =>
        await graph.SavedPhaseItemId(checklistId, phaseId, ct)
            ?? throw new ArgumentException("This phase is not saved under the selected checklist.");

    private HttpRequestMessage Request(HttpMethod method, string path, string token)
    {
        var request = new HttpRequestMessage(method, new Uri(_siteUrl, path));
        request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
        request.Headers.TryAddWithoutValidation("Accept", "application/json;odata=nometadata");
        return request;
    }

    private async Task CheckResponse(HttpResponseMessage response, CancellationToken ct)
    {
        if (response.IsSuccessStatusCode) return;
        // Don't expose upstream response bodies (which may contain user or site data).
        throw new HttpRequestException(
            $"SharePoint list attachment operation failed (HTTP {(int)response.StatusCode}).",
            null, response.StatusCode);
    }

    private async Task<JsonElement> JsonResponse(HttpResponseMessage response, CancellationToken ct)
    {
        await CheckResponse(response, ct);
        await using var content = await response.Content.ReadAsStreamAsync(ct);
        using var document = await JsonDocument.ParseAsync(content, cancellationToken: ct);
        return document.RootElement.Clone();
    }

    private async Task<string> RequestDigest(string token, CancellationToken ct)
    {
        using var request = Request(HttpMethod.Post, "_api/contextinfo", token);
        request.Content = new ByteArrayContent([]);
        using var response = await _client.SendAsync(request, ct);
        var root = await JsonResponse(response, ct);
        if (root.TryGetProperty("FormDigestValue", out var digest))
            return digest.GetString() ?? "";
        if (root.TryGetProperty("d", out var d) &&
            d.TryGetProperty("GetContextWebInformation", out var info) &&
            info.TryGetProperty("FormDigestValue", out digest))
            return digest.GetString() ?? "";
        throw new InvalidOperationException("SharePoint did not return a valid request digest.");
    }

    private static string DisplayName(string storedName)
    {
        if (storedName.Length > 9 && storedName[8] == '_' &&
            storedName[..8].All(Uri.IsHexDigit))
            return storedName[9..];
        return storedName;
    }

    private record PhaseAttachment(string id, string name, long size, string url);

    private async Task<List<PhaseAttachment>> ListForItem(int itemId, string token, CancellationToken ct)
    {
        var attachments = new List<PhaseAttachment>();
        // A single phase should have far fewer than 200 files, but honor paging.
        string? next = AttachmentPath(itemId) + "?$select=FileName,ServerRelativeUrl&$top=200";
        while (next is not null)
        {
            using var request = Request(HttpMethod.Get, next, token);
            using var response = await _client.SendAsync(request, ct);
            var root = await JsonResponse(response, ct);
            if (!root.TryGetProperty("value", out var rows) || rows.ValueKind != JsonValueKind.Array)
                throw new InvalidOperationException("Unexpected SharePoint attachment list response.");

            foreach (var attachment in rows.EnumerateArray())
            {
                var storedName = attachment.GetProperty("FileName").GetString() ?? "";
                var relativeUrl = attachment.GetProperty("ServerRelativeUrl").GetString() ?? "";
                if (storedName.Length == 0 || relativeUrl.Length == 0) continue;
                attachments.Add(new PhaseAttachment(
                    storedName, DisplayName(storedName), 0,
                    new Uri(new Uri(_siteUrl.GetLeftPart(UriPartial.Authority)), relativeUrl).AbsoluteUri));
            }
            next = root.TryGetProperty("odata.nextLink", out var link) ? link.GetString()
                : root.TryGetProperty("@odata.nextLink", out link) ? link.GetString() : null;
            if (next is not null && !next.StartsWith(_siteUrl.GetLeftPart(UriPartial.Authority) + "/", StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("Unexpected SharePoint attachment pagination URL.");
        }
        return attachments;
    }

    // Validate the employee's SharePoint REST token and DEV list access before
    // the frontend creates a new checklist with queued files.
    public async Task CheckReady(CancellationToken ct)
    {
        var token = await SharePointAccessToken();
        using var request = Request(HttpMethod.Get,
            $"_api/web/lists/getbytitle('{Uri.EscapeDataString(_listName.Replace("'", "''"))}')?$select=Id", token);
        using var response = await _client.SendAsync(request, ct);
        await CheckResponse(response, ct);
    }

    public async Task<object> ListAttachments(int checklistId, int phaseId, CancellationToken ct)
    {
        var itemId = await PhaseItemId(checklistId, phaseId, ct);
        var token = await SharePointAccessToken();
        return await ListForItem(itemId, token, ct);
    }

    public async Task<object> UploadAttachment(
        int checklistId, int phaseId, string fileName,
        Stream source, long? length, CancellationToken ct)
    {
        const int maxBytes = 25 * 1024 * 1024;
        ValidateFileName(fileName);
        if (length > maxBytes) throw new ArgumentException("Attachments cannot exceed 25 MB.");
        // Verify the phase belongs to the checklist BEFORE any list-item operation.
        var itemId = await PhaseItemId(checklistId, phaseId, ct);
        var token = await SharePointAccessToken();

        await using var data = new MemoryStream();
        var buffer = new byte[81920];
        int count;
        while ((count = await source.ReadAsync(buffer.AsMemory(), ct)) > 0)
        {
            if (data.Length + count > maxBytes)
                throw new ArgumentException("Attachments cannot exceed 25 MB.");
            await data.WriteAsync(buffer.AsMemory(0, count), ct);
        }
        if (data.Length == 0) throw new ArgumentException("Attachment is empty.");

        var storedName = Guid.NewGuid().ToString("N")[..8] + "_" + fileName;
        var path = AttachmentPath(itemId) + $"/add(FileName='{EscapedName(storedName)}')";
        var digest = await RequestDigest(token, ct);
        using var request = Request(HttpMethod.Post, path, token);
        request.Headers.TryAddWithoutValidation("X-RequestDigest", digest);
        request.Content = new ByteArrayContent(data.ToArray());
        request.Content.Headers.ContentType = new MediaTypeHeaderValue("application/octet-stream");
        using var response = await _client.SendAsync(request, ct);
        var uploaded = await JsonResponse(response, ct);
        // SharePoint REST normally returns the uploaded attachment's canonical
        // URL; don't report upload failure just because it isn't listed yet.
        var relative = uploaded.TryGetProperty("ServerRelativeUrl", out var location)
            ? location.GetString() : null;
        var url = relative is null ? "" :
            new Uri(new Uri(_siteUrl.GetLeftPart(UriPartial.Authority)), relative).AbsoluteUri;
        return new PhaseAttachment(storedName, fileName, data.Length, url);
    }

    public async Task DeleteAttachment(int checklistId, int phaseId, string fileId, CancellationToken ct)
    {
        ValidateFileName(fileId);
        var itemId = await PhaseItemId(checklistId, phaseId, ct);
        var token = await SharePointAccessToken();
        var files = await ListForItem(itemId, token, ct);
        if (!files.Any(file => string.Equals(file.id, fileId, StringComparison.Ordinal)))
            throw new ArgumentException("The attachment does not belong to this phase.");

        var digest = await RequestDigest(token, ct);
        using var request = Request(HttpMethod.Delete,
            AttachmentPath(itemId) + $"('{EscapedName(fileId)}')", token);
        request.Headers.TryAddWithoutValidation("X-RequestDigest", digest);
        request.Headers.TryAddWithoutValidation("If-Match", "*");
        using var response = await _client.SendAsync(request, ct);
        await CheckResponse(response, ct);
    }
}
