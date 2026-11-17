using System.Net;
using System.Net.Http.Headers;
using System.Text.Json;
using Azure.Core;
using Azure.Identity;

// Files belong to the SQL phase row ID, stored in the document library's
// numeric PhaseID column. No SharePoint checklist or phase lists are used.
sealed class SurveyDocumentLibrary(
    IConfiguration config, IHttpClientFactory factory, SurveySqlStore store)
{
    private readonly HttpClient _client = factory.CreateClient("graph");
    private readonly ClientSecretCredential _credential = new(
        Required(config, "Graph:TenantId"),
        Required(config, "Graph:ClientId"),
        Required(config, "Graph:ClientSecret"));

    private readonly string _folderName =
        config["SharePoint:DocumentFolderName"]?.Trim() is { Length: > 0 } folder
            ? folder : "Survey Field Packet Checklist";
    private Library? _cachedLibrary;

    private sealed record Library(string SiteId, string ListId, string DriveId, string PhaseColumn);
    private sealed record StoredFile(string id, string name, long size, string url);
    private sealed record PhaseLocation(int RowId, Library Library, string FolderId);

    private static string Required(IConfiguration settings, string name) =>
        !string.IsNullOrWhiteSpace(settings[name]) ? settings[name]! :
            throw new InvalidOperationException($"Missing configuration: {name}");

    private async Task<HttpRequestMessage> Authorized(HttpMethod method, string path, CancellationToken ct)
    {
        var token = await _credential.GetTokenAsync(
            new TokenRequestContext(["https://graph.microsoft.com/.default"]), ct);
        var request = new HttpRequestMessage(method, path);
        request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token.Token);
        return request;
    }

    private async Task<JsonElement> Json(HttpMethod method, string path, object? body, CancellationToken ct)
    {
        using var request = await Authorized(method, path, ct);
        if (body is not null)
        {
            request.Content = new StringContent(
                JsonSerializer.Serialize(body), System.Text.Encoding.UTF8, "application/json");
        }
        using var response = await _client.SendAsync(request, ct);
        response.EnsureSuccessStatusCode();
        if (response.Content.Headers.ContentLength == 0)
            return JsonSerializer.SerializeToElement(new { });
        await using var stream = await response.Content.ReadAsStreamAsync(ct);
        if (response.StatusCode == HttpStatusCode.NoContent)
            return JsonSerializer.SerializeToElement(new { });
        using var json = await JsonDocument.ParseAsync(stream, cancellationToken: ct);
        return json.RootElement.Clone();
    }

    private Task<JsonElement> Get(string path, CancellationToken ct) =>
        Json(HttpMethod.Get, path, null, ct);

    private static string? Text(JsonElement value, string name) =>
        value.ValueKind == JsonValueKind.Object &&
        value.TryGetProperty(name, out var property) &&
        property.ValueKind == JsonValueKind.String ? property.GetString() : null;

    private async Task<Library> ResolveLibrary(CancellationToken ct)
    {
        if (_cachedLibrary is not null) return _cachedLibrary;
        var hostname = Required(config, "SharePoint:Hostname").Trim();
        var sitePath = Required(config, "SharePoint:SitePath").Trim().Trim('/');
        var name = config["SharePoint:DocumentLibraryName"]?.Trim();
        if (string.IsNullOrWhiteSpace(name)) name = "Documents";
        if (Uri.CheckHostName(hostname) != UriHostNameType.Dns ||
            sitePath.Split('/').Any(piece => piece.Length == 0 || piece is "." or ".."))
            throw new InvalidOperationException("Invalid SharePoint site configuration.");

        var site = await Get(
            $"sites/{hostname}:/{string.Join("/", sitePath.Split('/').Select(Uri.EscapeDataString))}", ct);
        var siteId = Text(site, "id")
            ?? throw new InvalidOperationException("SharePoint site was not returned by Graph.");
        string? listId = null;
        string? next = $"sites/{Uri.EscapeDataString(siteId)}/lists?$select=id,displayName,name,list&$top=200";
        while (next is not null)
        {
            var page = await Get(next, ct);
            foreach (var item in page.GetProperty("value").EnumerateArray())
            {
                if (string.Equals(Text(item, "displayName"), name, StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(Text(item, "name"), name, StringComparison.OrdinalIgnoreCase) ||
                    (string.Equals(name, "Documents", StringComparison.OrdinalIgnoreCase) &&
                     string.Equals(Text(item, "name"), "Shared Documents", StringComparison.OrdinalIgnoreCase)))
                {
                    listId = Text(item, "id");
                    break;
                }
            }
            if (listId is not null) break;
            next = Text(page, "@odata.nextLink");
            if (next is not null && !next.StartsWith("https://graph.microsoft.com/v1.0/", StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("Unexpected Graph list pagination URL.");
        }
        if (listId is null)
            throw new InvalidOperationException(
                $"SharePoint document library '{name}' was not found on the configured site. " +
                "Set SharePoint:DocumentLibraryName to the library's actual display name.");

        var listPath = $"sites/{Uri.EscapeDataString(siteId)}/lists/{Uri.EscapeDataString(listId)}";
        var drive = await Get($"{listPath}/drive", ct);
        var driveId = Text(drive, "id")
            ?? throw new InvalidOperationException("The configured SharePoint list is not a document library.");

        // Use the INTERNAL column name when PATCHing the file's list item.
        // SharePoint display names are not guaranteed to equal internal names.
        string? phaseColumn = null;
        string? columnNext = $"{listPath}/columns?$select=name,displayName,number&$top=200";
        while (columnNext is not null)
        {
            var columns = await Get(columnNext, ct);
            foreach (var column in columns.GetProperty("value").EnumerateArray())
            {
                if (string.Equals(Text(column, "displayName"), "PhaseID", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(Text(column, "name"), "PhaseID", StringComparison.OrdinalIgnoreCase))
                {
                    phaseColumn = Text(column, "name");
                    if (!column.TryGetProperty("number", out var numberFacet) ||
                        numberFacet.ValueKind == JsonValueKind.Null)
                        throw new InvalidOperationException(
                            "SharePoint document-library PhaseID must be a Number column.");
                    break;
                }
            }
            if (phaseColumn is not null) break;
            columnNext = Text(columns, "@odata.nextLink");
            if (columnNext is not null && !columnNext.StartsWith("https://graph.microsoft.com/v1.0/", StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("Unexpected Graph column pagination URL.");
        }
        if (phaseColumn is null)
            throw new InvalidOperationException("The configured document library is missing the Number column PhaseID.");

        return _cachedLibrary = new Library(siteId, listId, driveId, phaseColumn);
    }

    private static string Drive(Library library) =>
        $"drives/{Uri.EscapeDataString(library.DriveId)}";

    private async Task<JsonElement?> GetFolder(string path, CancellationToken ct)
    {
        try { return await Get(path, ct); }
        catch (HttpRequestException ex) when (ex.StatusCode == HttpStatusCode.NotFound)
        {
            return null;
        }
    }

    private async Task<JsonElement> Folder(Library library, string folderName, string? parentId,
        bool create, CancellationToken ct)
    {
        var drive = Drive(library);
        var escaped = Uri.EscapeDataString(folderName);
        var path = parentId is null ? $"{drive}/root:/{escaped}"
            : $"{drive}/items/{Uri.EscapeDataString(parentId)}:/{escaped}";
        var existing = await GetFolder(path, ct);
        if (existing is not null) return existing.Value;
        if (!create) throw new FileNotFoundException("Document folder was not found.", folderName);
        var parent = parentId is null ? $"{drive}/root/children"
            : $"{drive}/items/{Uri.EscapeDataString(parentId)}/children";
        try
        {
            return await Json(HttpMethod.Post, parent,
                new Dictionary<string, object>
                {
                    ["name"] = folderName,
                    ["folder"] = new { },
                    ["@microsoft.graph.conflictBehavior"] = "fail"
                }, ct);
        }
        catch (HttpRequestException ex) when (ex.StatusCode == HttpStatusCode.Conflict)
        {
            return await Get(path, ct);
        }
    }

    private static string PhaseFolder(int rowId) => $"phase-{rowId}";

    private async Task<PhaseLocation?> Location(int checklistId, int phaseId, bool create, CancellationToken ct)
    {
        var rowId = await store.PhaseRowId(checklistId, phaseId, ct);
        if (rowId is null) return null;
        var library = await ResolveLibrary(ct);
        JsonElement root;
        try { root = await Folder(library, _folderName, null, create, ct); }
        catch (FileNotFoundException) when (!create) { return null; }
        JsonElement phase;
        try { phase = await Folder(library, PhaseFolder(rowId.Value),
            Text(root, "id") ?? throw new InvalidOperationException("Document folder ID missing."),
            create, ct); }
        catch (FileNotFoundException) when (!create) { return null; }
        var phaseFolderId = Text(phase, "id")
            ?? throw new InvalidOperationException("Phase folder ID missing.");
        // This writes the library PhaseID on the phase folder itself (which is
        // what users see in the Documents view), including existing folders.
        await EnsurePhaseMetadata(library, phaseFolderId, rowId.Value, ct);
        return new PhaseLocation(rowId.Value, library, phaseFolderId);
    }

    private static bool MatchingPhase(JsonElement item, string field, int rowId)
    {
        if (!item.TryGetProperty("fields", out var fields) ||
            fields.ValueKind != JsonValueKind.Object ||
            !fields.TryGetProperty(field, out var value))
            return false;
        return (value.ValueKind == JsonValueKind.Number &&
                value.TryGetDecimal(out var numeric) && numeric == rowId) ||
               (value.ValueKind == JsonValueKind.String &&
                decimal.TryParse(value.GetString(), System.Globalization.NumberStyles.Number,
                    System.Globalization.CultureInfo.InvariantCulture, out var parsed) &&
                parsed == rowId);
    }

    private async Task<JsonElement> FileListItem(Library library, string driveItemId, CancellationToken ct)
    {
        var path = $"{Drive(library)}/items/{Uri.EscapeDataString(driveItemId)}/listItem?$expand=fields";
        for (var attempt = 0; ; attempt++)
        {
            try { return await Get(path, ct); }
            catch (HttpRequestException ex) when (
                ex.StatusCode == HttpStatusCode.NotFound && attempt < 3)
            {
                // The list-item metadata can lag briefly behind a Graph upload.
                await Task.Delay(250 * (attempt + 1), ct);
            }
        }
    }

    // Both a phase folder and every file are SharePoint library list items.
    // Link each to the unique SQL Survey_FieldPacketPhases.ID (not the
    // per-checklist phase sequence number), using the column's internal name.
    // This also repairs older phase folders created before this metadata was
    // written to folders.
    private async Task EnsurePhaseMetadata(
        Library library, string driveItemId, int sqlPhaseRowId, CancellationToken ct)
    {
        var listItem = await FileListItem(library, driveItemId, ct);
        if (MatchingPhase(listItem, library.PhaseColumn, sqlPhaseRowId))
            return;

        // Do not accidentally reassign documents belonging to a different
        // SQL phase. A populated but mismatched PhaseID is a data error.
        if (listItem.TryGetProperty("fields", out var fields) &&
            fields.ValueKind == JsonValueKind.Object &&
            fields.TryGetProperty(library.PhaseColumn, out var existing) &&
            existing.ValueKind is not (JsonValueKind.Null or JsonValueKind.Undefined) &&
            !string.IsNullOrWhiteSpace(existing.ToString()))
            throw new InvalidOperationException(
                $"SharePoint item is already linked to a different PhaseID. Expected {sqlPhaseRowId}.");

        var listItemId = Text(listItem, "id")
            ?? throw new InvalidOperationException("Document-library item ID missing.");
        var patchPath =
            $"sites/{Uri.EscapeDataString(library.SiteId)}/lists/{Uri.EscapeDataString(library.ListId)}" +
            $"/items/{Uri.EscapeDataString(listItemId)}/fields";
        await Json(HttpMethod.Patch, patchPath,
            new Dictionary<string, object> { [library.PhaseColumn] = sqlPhaseRowId }, ct);

        for (var attempt = 0; attempt < 4; attempt++)
        {
            var verified = await FileListItem(library, driveItemId, ct);
            if (MatchingPhase(verified, library.PhaseColumn, sqlPhaseRowId))
                return;
            if (attempt < 3) await Task.Delay(250 * (attempt + 1), ct);
        }
        throw new InvalidOperationException(
            $"SharePoint document-library PhaseID could not be verified for SQL phase {sqlPhaseRowId}.");
    }

    private async Task<List<StoredFile>> ListForLocation(PhaseLocation location, CancellationToken ct)
    {
        var results = new List<StoredFile>();
        string? next = $"{Drive(location.Library)}/items/{Uri.EscapeDataString(location.FolderId)}/children?$top=200";
        while (next is not null)
        {
            var items = await Get(next, ct);
            foreach (var item in items.GetProperty("value").EnumerateArray())
            {
                if (!item.TryGetProperty("file", out _)) continue;
                var itemId = Text(item, "id");
                if (string.IsNullOrEmpty(itemId)) continue;
                var listItem = await FileListItem(location.Library, itemId, ct);
                if (!MatchingPhase(listItem, location.Library.PhaseColumn, location.RowId)) continue;
                var storedName = Text(item, "name") ?? "";
                var original = storedName.Length > 33 && storedName[32] == '_'
                    ? storedName[33..] : storedName;
                results.Add(new StoredFile(itemId, original,
                    item.TryGetProperty("size", out var size) && size.TryGetInt64(out var bytes) ? bytes : 0,
                    Text(item, "webUrl") ?? ""));
            }
            next = Text(items, "@odata.nextLink");
            if (next is not null && !next.StartsWith("https://graph.microsoft.com/v1.0/", StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("Unexpected Graph folder pagination URL.");
        }
        return results;
    }

    public async Task<bool> PhaseHasDocuments(int sqlPhaseRowId, CancellationToken ct)
    {
        var library = await ResolveLibrary(ct);
        var drive = Drive(library);
        var parent = await GetFolder(
            $"{drive}/root:/{Uri.EscapeDataString(_folderName)}", ct);
        if (parent is null) return false;
        var parentId = Text(parent.Value, "id")
            ?? throw new InvalidOperationException("Document folder is missing an ID.");
        var phaseFolder = await GetFolder(
            $"{drive}/items/{Uri.EscapeDataString(parentId)}:/{Uri.EscapeDataString(PhaseFolder(sqlPhaseRowId))}", ct);
        if (phaseFolder is null) return false;
        var folderId = Text(phaseFolder.Value, "id")
            ?? throw new InvalidOperationException("Phase document folder is missing an ID.");
        var children = await Get(
            $"{drive}/items/{Uri.EscapeDataString(folderId)}/children?$top=1", ct);
        return children.TryGetProperty("value", out var files) &&
            files.ValueKind == JsonValueKind.Array && files.GetArrayLength() > 0;
    }

    public async Task CheckReady(CancellationToken ct)
    {
        var library = await ResolveLibrary(ct);
        await Get($"{Drive(library)}/root", ct);
    }

    public async Task<object> ListAttachments(int checklistId, int phaseId, CancellationToken ct)
    {
        if (await store.PhaseRowId(checklistId, phaseId, ct) is null)
            throw new ArgumentException("Phase does not exist for this checklist.");
        var location = await Location(checklistId, phaseId, false, ct);
        return location is null ? Array.Empty<StoredFile>() : await ListForLocation(location, ct);
    }

    private static void ValidateName(string name)
    {
        if (string.IsNullOrWhiteSpace(name) || name.Length > 180 ||
            name is "." or ".." || name.IndexOfAny(['/', '\\', ':', '*', '?', '"', '<', '>', '|', '#', '%']) >= 0)
            throw new ArgumentException("Invalid attachment filename.");
    }

    public async Task<object> UploadAttachment(
        int checklistId, int phaseId, string fileName,
        Stream source, long? length, CancellationToken ct)
    {
        const int maximum = 25 * 1024 * 1024;
        ValidateName(fileName);
        if (length > maximum) throw new ArgumentException("Files cannot exceed 25 MB.");
        var location = await Location(checklistId, phaseId, true, ct)
            ?? throw new ArgumentException("Phase does not exist for this checklist.");

        await using var buffer = new MemoryStream();
        var data = new byte[81920];
        int bytesRead;
        while ((bytesRead = await source.ReadAsync(data.AsMemory(), ct)) > 0)
        {
            if (buffer.Length + bytesRead > maximum)
                throw new ArgumentException("Files cannot exceed 25 MB.");
            await buffer.WriteAsync(data.AsMemory(0, bytesRead), ct);
        }
        if (buffer.Length == 0) throw new ArgumentException("Attachment is empty.");

        var storedName = Guid.NewGuid().ToString("N") + "_" + fileName;
        var drive = Drive(location.Library);
        var uploadPath = $"{drive}/items/{Uri.EscapeDataString(location.FolderId)}:/{Uri.EscapeDataString(storedName)}:/content";
        JsonElement uploaded;
        using (var request = await Authorized(HttpMethod.Put, uploadPath, ct))
        {
            request.Content = new ByteArrayContent(buffer.ToArray());
            request.Content.Headers.ContentType = new MediaTypeHeaderValue("application/octet-stream");
            using var response = await _client.SendAsync(request, ct);
            response.EnsureSuccessStatusCode();
            await using var stream = await response.Content.ReadAsStreamAsync(ct);
            using var document = await JsonDocument.ParseAsync(stream, cancellationToken: ct);
            uploaded = document.RootElement.Clone();
        }

        var driveItemId = Text(uploaded, "id")
            ?? throw new InvalidOperationException("SharePoint did not return the uploaded file ID.");
        try
        {
            await EnsurePhaseMetadata(location.Library, driveItemId, location.RowId, ct);
        }
        catch
        {
            // Never leave an unlinked file in the library when writing PhaseID
            // fails. The frontend keeps the file queued so it can be retried.
            try { await Json(HttpMethod.Delete, $"{drive}/items/{Uri.EscapeDataString(driveItemId)}", null, ct); }
            catch { /* Best-effort cleanup; preserve original error. */ }
            throw;
        }
        return new StoredFile(driveItemId, fileName, buffer.Length, Text(uploaded, "webUrl") ?? "");
    }

    public async Task DeleteAttachment(int checklistId, int phaseId, string fileId, CancellationToken ct)
    {
        if (string.IsNullOrWhiteSpace(fileId)) throw new ArgumentException("File ID is required.");
        var location = await Location(checklistId, phaseId, false, ct)
            ?? throw new ArgumentException("This phase has no document folder.");
        var owned = (await ListForLocation(location, ct))
            .Any(file => string.Equals(file.id, fileId, StringComparison.Ordinal));
        if (!owned) throw new ArgumentException("The file is not linked to this checklist phase.");
        await Json(HttpMethod.Delete, $"{Drive(location.Library)}/items/{Uri.EscapeDataString(fileId)}", null, ct);
    }
}
