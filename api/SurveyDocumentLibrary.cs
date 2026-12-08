using System.Net;
using System.Net.Http.Headers;
using System.Text.Json;
using Azure.Core;
using Azure.Identity;

// Files belong to the SQL phase row ID, stored in the document library's
// numeric PhaseID column. No SharePoint checklist or phase lists are used.
sealed class SurveyDocumentLibrary(
    IConfiguration config, IHttpClientFactory factory, SurveySqlStore store,
    ILogger<SurveyDocumentLibrary> logger)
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
        AccessToken token;
        try
        {
            token = await _credential.GetTokenAsync(
                new TokenRequestContext(["https://graph.microsoft.com/.default"]), ct);
        }
        catch (Exception ex) when (ex is not OperationCanceledException || !ct.IsCancellationRequested)
        {
            DiagnosticLog.Failure(logger, "Acquire Microsoft Graph access token", ex);
            throw;
        }
        var request = new HttpRequestMessage(method, path);
        request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token.Token);
        return request;
    }

    private async Task<JsonElement> Json(HttpMethod method, string path, object? body, CancellationToken ct,
        [System.Runtime.CompilerServices.CallerMemberName] string operation = "")
    {
        using var request = await Authorized(method, path, ct);
        if (body is not null)
        {
            request.Content = new StringContent(
                JsonSerializer.Serialize(body), System.Text.Encoding.UTF8, "application/json");
        }
        using var response = await _client.SendAsync(request, ct);
        LogGraphResponse(response, operation);
        response.EnsureSuccessStatusCode();
        if (response.Content.Headers.ContentLength == 0)
            return JsonSerializer.SerializeToElement(new { });
        await using var stream = await response.Content.ReadAsStreamAsync(ct);
        if (response.StatusCode == HttpStatusCode.NoContent)
            return JsonSerializer.SerializeToElement(new { });
        using var json = await JsonDocument.ParseAsync(stream, cancellationToken: ct);
        return json.RootElement.Clone();
    }

    private Task<JsonElement> Get(string path, CancellationToken ct,
        [System.Runtime.CompilerServices.CallerMemberName] string operation = "") =>
        Json(HttpMethod.Get, path, null, ct, operation);

    private void LogGraphResponse(HttpResponseMessage response, string operation)
    {
        if (response.IsSuccessStatusCode) return;
        string? requestId = null;
        if (response.Headers.TryGetValues("request-id", out var values) &&
            Guid.TryParse(values.FirstOrDefault(), out var parsed))
            requestId = parsed.ToString();
        // Missing folders/files and creation conflicts may be expected.
        var resolvingLibrary = operation is "Resolve SharePoint site" or "Find SharePoint document library"
            or "Resolve document library drive" or "Read document library columns" or "Check document library root";
        var level = !resolvingLibrary && (response.StatusCode is HttpStatusCode.NotFound or HttpStatusCode.Conflict)
            ? LogLevel.Debug : LogLevel.Error;
        logger.Log(level, "Graph operation {GraphOperation} returned HTTP {GraphStatus}; Graph request ID {GraphRequestId}; reference {CorrelationId}",
            operation, (int)response.StatusCode, requestId ?? "unavailable", DiagnosticLog.CorrelationId);
    }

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
            $"sites/{hostname}:/{string.Join("/", sitePath.Split('/').Select(Uri.EscapeDataString))}", ct, "Resolve SharePoint site");
        var siteId = Text(site, "id")
            ?? throw new InvalidOperationException("SharePoint site was not returned by Graph.");
        string? listId = null;
        string? next = $"sites/{Uri.EscapeDataString(siteId)}/lists?$select=id,displayName,name,list&$top=200";
        while (next is not null)
        {
            var page = await Get(next, ct, "Find SharePoint document library");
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
        var drive = await Get($"{listPath}/drive", ct, "Resolve document library drive");
        var driveId = Text(drive, "id")
            ?? throw new InvalidOperationException("The configured SharePoint list is not a document library.");

        // Use the INTERNAL column name when PATCHing the file's list item.
        // SharePoint display names are not guaranteed to equal internal names.
        string? phaseColumn = null;
        string? columnNext = $"{listPath}/columns?$select=name,displayName,number&$top=200";
        while (columnNext is not null)
        {
            var columns = await Get(columnNext, ct, "Read document library columns");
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

        logger.LogDebug("SharePoint site, document library and numeric PhaseID column resolved");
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

    // All new attachments live directly in the configured document folder.
    // SQL phase row ID is stored in the file's PhaseID metadata, not in its path.
    private async Task<PhaseLocation?> Location(int checklistId, int phaseId, bool create, CancellationToken ct)
    {
        var rowId = await store.PhaseRowId(checklistId, phaseId, ct);
        if (rowId is null) return null;
        var library = await ResolveLibrary(ct);
        JsonElement folder;
        try { folder = await Folder(library, _folderName, null, create, ct); }
        catch (FileNotFoundException) when (!create) { return null; }
        return new PhaseLocation(rowId.Value, library,
            Text(folder, "id") ?? throw new InvalidOperationException("Document folder ID missing."));
    }

    private async Task<string?> LegacyPhaseFolderId(PhaseLocation location, CancellationToken ct)
    {
        // Older builds placed attachments inside phase-<SQL row ID> folders.
        // Keep them readable/deletable without creating additional subfolders.
        var path = $"{Drive(location.Library)}/items/{Uri.EscapeDataString(location.FolderId)}:" +
            $"/{Uri.EscapeDataString(PhaseFolder(location.RowId))}";
        var legacy = await GetFolder(path, ct);
        return legacy is null ? null : Text(legacy.Value, "id");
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

    // Store the unique SQL Survey_FieldPacketPhases.ID (not the logical
    // phase sequence number) in each uploaded file's PhaseID number field.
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

    private async Task<List<StoredFile>> ListMatchingFiles(
        PhaseLocation location, string folderId, CancellationToken ct)
    {
        var results = new List<StoredFile>();
        string? next = $"{Drive(location.Library)}/items/{Uri.EscapeDataString(folderId)}/children?$top=200";
        while (next is not null)
        {
            var items = await Get(next, ct);
            foreach (var item in items.GetProperty("value").EnumerateArray())
            {
                // The top-level folder can also contain older phase-* folders.
                // Only files with the exact SQL PhaseID metadata belong here.
                if (!item.TryGetProperty("file", out _)) continue;
                var itemId = Text(item, "id");
                if (string.IsNullOrWhiteSpace(itemId)) continue;
                var listItem = await FileListItem(location.Library, itemId, ct);
                if (!MatchingPhase(listItem, location.Library.PhaseColumn, location.RowId)) continue;
                var storedName = Text(item, "name") ?? "";
                var original = DisplayAttachmentName(storedName, location.RowId);
                results.Add(new StoredFile(itemId, original,
                    item.TryGetProperty("size", out var size) && size.TryGetInt64(out var bytes) ? bytes : 0,
                    Text(item, "webUrl") ?? ""));
            }
            next = Text(items, "@odata.nextLink");
            if (next is not null &&
                !next.StartsWith("https://graph.microsoft.com/v1.0/", StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("Unexpected Graph folder pagination URL.");
        }
        return results;
    }

    private async Task<List<StoredFile>> ListForLocation(PhaseLocation location, CancellationToken ct)
    {
        // Filter documents by their SQL phase ID instead of deriving identity
        // from a per-phase directory. Include old phase folder files too.
        var result = await ListMatchingFiles(location, location.FolderId, ct);
        var legacyId = await LegacyPhaseFolderId(location, ct);
        if (legacyId is not null)
            result.AddRange(await ListMatchingFiles(location, legacyId, ct));
        return result;
    }

    // Called with the checklist SQL transaction holding parent/phase locks.
    // Resolve documents by the actual SQL row ID, not a client-supplied path.
    public async Task RemovePhaseDocuments(int sqlPhaseRowId, CancellationToken ct)
    {
        var library = await ResolveLibrary(ct);
        var drive = Drive(library);
        var parent = await GetFolder(
            $"{drive}/root:/{Uri.EscapeDataString(_folderName)}", ct);
        if (parent is null) return;
        var parentId = Text(parent.Value, "id")
            ?? throw new InvalidOperationException("Document folder is missing an ID.");
        var location = new PhaseLocation(sqlPhaseRowId, library, parentId);
        var files = await ListForLocation(location, ct);
        var legacyId = await LegacyPhaseFolderId(location, ct);
        // Do not delete a legacy folder containing unverified files or subfolders.
        if (legacyId is not null)
        {
            var verified = files.Select(file => file.id).ToHashSet(StringComparer.Ordinal);
            string? next = $"{drive}/items/{Uri.EscapeDataString(legacyId)}/children?$top=200";
            while (next is not null)
            {
                var page = await Get(next, ct);
                foreach (var item in page.GetProperty("value").EnumerateArray())
                    if (!item.TryGetProperty("file", out _) || Text(item, "id") is not { } id || !verified.Contains(id))
                        throw new InvalidOperationException(
                            $"Legacy phase folder {sqlPhaseRowId} contains unverified items. Ask an administrator to review them before deleting this phase.");
                next = Text(page, "@odata.nextLink");
                if (next is not null && !next.StartsWith("https://graph.microsoft.com/v1.0/", StringComparison.OrdinalIgnoreCase))
                    throw new InvalidOperationException("Unexpected Graph folder pagination URL.");
            }
        }
        foreach (var file in files.DistinctBy(file => file.id))
        {
            // A previous interrupted save may already have removed this item.
            try { await Json(HttpMethod.Delete, $"{drive}/items/{Uri.EscapeDataString(file.id)}", null, ct); }
            catch (HttpRequestException ex) when (ex.StatusCode == HttpStatusCode.NotFound) { }
        }
        if ((await ListForLocation(location, ct)).Count > 0)
            throw new InvalidOperationException($"SharePoint still contains documents for phase {sqlPhaseRowId}. Retry the save.");
        if (legacyId is not null)
        {
            var remaining = await GetFolder($"{drive}/items/{Uri.EscapeDataString(legacyId)}/children?$top=1", ct);
            if (remaining is not null)
            {
                if (remaining.Value.GetProperty("value").GetArrayLength() > 0)
                    throw new InvalidOperationException($"Legacy phase folder {sqlPhaseRowId} is not empty. Retry the save.");
                try { await Json(HttpMethod.Delete, $"{drive}/items/{Uri.EscapeDataString(legacyId)}", null, ct); }
                catch (HttpRequestException ex) when (ex.StatusCode == HttpStatusCode.NotFound) { }
            }
        }
    }

    public async Task CheckReady(CancellationToken ct)
    {
        logger.LogInformation("Checking SharePoint attachment storage readiness; reference {CorrelationId}", DiagnosticLog.CorrelationId);
        var library = await ResolveLibrary(ct);
        await Get($"{Drive(library)}/root", ct, "Check document library root");
        logger.LogInformation("SharePoint attachment storage is ready; reference {CorrelationId}", DiagnosticLog.CorrelationId);
    }

    public async Task<object> ListAttachments(int checklistId, int phaseId, CancellationToken ct)
    {
        if (await store.PhaseRowId(checklistId, phaseId, ct) is null)
            throw new ArgumentException("Phase does not exist for this checklist.");
        var location = await Location(checklistId, phaseId, false, ct);
        return location is null ? Array.Empty<StoredFile>() : await ListForLocation(location, ct);
    }

    private static string PhasePrefix(int rowId) =>
        rowId.ToString(System.Globalization.CultureInfo.InvariantCulture) + "_";

    private static string DisplayAttachmentName(string storedName, int rowId)
    {
        var prefix = PhasePrefix(rowId);
        if (storedName.StartsWith(prefix, StringComparison.Ordinal) && storedName.Length > prefix.Length)
            return storedName[prefix.Length..];
        // Legacy attachments retain their existing physical names and URLs.
        if (storedName.Length > 33 && storedName[32] == '_' &&
            Guid.TryParseExact(storedName[..32], "N", out _))
            return storedName[33..];
        return storedName;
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

        var storedName = PhasePrefix(location.RowId) + fileName;
        var drive = Drive(location.Library);
        // Graph defaults to replacing a file on PUT. Request a unique name
        // instead, so a second attachment with the same name cannot replace it.
        var uploadPath = $"{drive}/items/{Uri.EscapeDataString(location.FolderId)}:/{Uri.EscapeDataString(storedName)}:/content?@microsoft.graph.conflictBehavior=rename";
        JsonElement uploaded;
        using (var request = await Authorized(HttpMethod.Put, uploadPath, ct))
        {
            request.Content = new ByteArrayContent(buffer.ToArray());
            request.Content.Headers.ContentType = new MediaTypeHeaderValue("application/octet-stream");
            using var response = await _client.SendAsync(request, ct);
            LogGraphResponse(response, "Upload phase attachment");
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
            catch (Exception cleanupError) { DiagnosticLog.Failure(logger, "Compensating SharePoint upload cleanup", cleanupError); }
            throw;
        }
        return new StoredFile(driveItemId,
            DisplayAttachmentName(Text(uploaded, "name") ?? storedName, location.RowId),
            buffer.Length, Text(uploaded, "webUrl") ?? "");
    }

    public async Task DeleteAttachment(int checklistId, int phaseId, string fileId, CancellationToken ct)
    {
        if (string.IsNullOrWhiteSpace(fileId)) throw new ArgumentException("File ID is required.");
        var location = await Location(checklistId, phaseId, false, ct)
            ?? throw new ArgumentException("The document-library folder could not be found.");
        var owned = (await ListForLocation(location, ct))
            .Any(file => string.Equals(file.id, fileId, StringComparison.Ordinal));
        if (!owned) throw new ArgumentException("The file is not linked to this checklist phase.");
        await Json(HttpMethod.Delete, $"{Drive(location.Library)}/items/{Uri.EscapeDataString(fileId)}", null, ct);
    }
}
