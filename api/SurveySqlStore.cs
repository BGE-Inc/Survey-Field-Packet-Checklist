using System.Data;
using System.Security.Claims;
using System.Text.Json;
using Microsoft.Data.SqlClient;

// The three Survey_ tables are the system of record. SharePoint is used only
// for files, not checklist, phase, task-catalog, or employee data.
sealed partial class SurveySqlStore(IConfiguration config, IHttpContextAccessor contextAccessor)
{
    private SqlConnection Connection()
    {
        var builder = new SqlConnectionStringBuilder
        {
            DataSource = Required("ProjectSql:Server"),
            InitialCatalog = Required("ProjectSql:Database"),
            UserID = Required("bgeazrpowerapps:Username"),
            Password = Required("bgeazrpowerapps:Password"),
            Encrypt = true,
            TrustServerCertificate = false,
            ConnectTimeout = Math.Clamp(config.GetValue<int?>("ProjectSql:ConnectTimeoutSeconds") ?? 15, 5, 120)
        };
        return new SqlConnection(builder.ConnectionString);
    }

    private string Required(string name) =>
        !string.IsNullOrWhiteSpace(config[name]) ? config[name]! :
            throw new InvalidOperationException($"Missing configuration: {name}");

    private static string? DbString(SqlDataReader reader, int ordinal) =>
        reader.IsDBNull(ordinal) ? null : reader.GetValue(ordinal).ToString();

    private static object Db(string? text) =>
        string.IsNullOrWhiteSpace(text) ? DBNull.Value : text.Trim();

    private static readonly JsonSerializerOptions JsonOptions = new()
    {
        PropertyNameCaseInsensitive = true
    };

    private static List<string> ParseNumbers(string? json)
    {
        if (string.IsNullOrWhiteSpace(json)) return [];
        try
        {
            return (JsonSerializer.Deserialize<List<string>>(json, JsonOptions) ?? [])
                .Where(value => !string.IsNullOrWhiteSpace(value)).Distinct().ToList();
        }
        catch (JsonException) { return []; }
    }

    private sealed record StoredPacket(
        int Id, string JobName, string ProjectNumber, string Status,
        string? SiteAccess, string? Comments, string? ProjectManagerNumber,
        string? SecondaryApproverNumber, string? TechNumbersJson, string? CreatedByNumber,
        string? Region, string? ApproverComments, string? Location,
        DateTime? CreatedAtUtc, int PhaseCount, string? EarliestDueDate, string? LocationName, string? ApprovalDispatchStatus);

    // These values are taken only from the API's validated Entra access token.
    // The SPA's displayed username is not an authenticated API identity claim.
    private static string? AuthenticatedEmail(ClaimsPrincipal? principal) =>
        new[]
        {
            principal?.FindFirst("preferred_username")?.Value,
            principal?.FindFirst("upn")?.Value,
            principal?.FindFirst(ClaimTypes.Upn)?.Value,
            principal?.FindFirst("email")?.Value,
            principal?.FindFirst("emails")?.Value,
            principal?.FindFirst(ClaimTypes.Email)?.Value,
            principal?.FindFirst("unique_name")?.Value,
            principal?.Identity?.Name
        }
        .Where(candidate => !string.IsNullOrWhiteSpace(candidate))
        .Select(candidate => candidate!.Trim())
        .FirstOrDefault(candidate => candidate.Contains('@') &&
            !candidate.Contains(' ') && candidate.Length <= 320);

    private async Task<string> CurrentEmployeeNumber(SqlConnection connection, SqlTransaction? transaction, CancellationToken ct)
    {
        var principal = contextAccessor.HttpContext?.User;
        if (principal?.Identity?.IsAuthenticated != true)
            throw new SurveyAccessDeniedException("An authenticated employee identity is required.");

        var email = AuthenticatedEmail(principal);

        async Task<string?> FindUniqueEmployee(string candidate)
        {
            // A person may have multiple UKG snapshots. Accept the result only
            // when every matching snapshot resolves to the same employee number.
            await using var command = new SqlCommand("""
                SELECT DISTINCT LTRIM(RTRIM(CONVERT(NVARCHAR(50), e.[number])))
                FROM [ukg].[Employee] AS e
                WHERE LOWER(LTRIM(RTRIM(e.email))) = LOWER(@Email)
                  AND e.employmentStatus = 'A'
                  AND NULLIF(LTRIM(RTRIM(CONVERT(NVARCHAR(50), e.[number]))), '') IS NOT NULL
                  AND NOT EXISTS (
                      SELECT 1 FROM [ukg].[Employee] AS newer
                      WHERE newer.[number] = e.[number] AND newer.snapshotDate > e.snapshotDate
                  )
                """, connection, transaction);
            command.Parameters.Add("@Email", SqlDbType.NVarChar, 320).Value = candidate;
            var employeeNumbers = new List<string>();
            await using var reader = await command.ExecuteReaderAsync(ct);
            while (await reader.ReadAsync(ct))
                employeeNumbers.Add(reader.GetString(0));
            if (employeeNumbers.Count > 1)
                throw new SurveyAccessDeniedException("The signed-in identity matches more than one employee.");
            return employeeNumbers.Count == 1 ? employeeNumbers[0] : null;
        }

        string? employeeNumber = null;
        if (!string.IsNullOrWhiteSpace(email))
        {
            employeeNumber = await FindUniqueEmployee(email);
            if (!string.IsNullOrWhiteSpace(employeeNumber)) return employeeNumber;
        }

        // Some employees sign into the DEV app using a separate admin Entra
        // identity (e.g., ADM.First.Last@company) while UKG stores the
        // standard employee email. Apply this tenant-specific convention ONLY
        // when explicitly enabled, only for the configured prefix, and only
        // when UKG resolves the candidate to exactly one employee number.
        // Production installations should use a verified account-alias map.
        var prefix = config["EmployeeIdentity:AdminAccountPrefix"]?.Trim();
        var at = email?.IndexOf('@') ?? -1;
        if (!string.IsNullOrWhiteSpace(email) &&
            !string.IsNullOrWhiteSpace(prefix) && at > prefix.Length &&
            email[..at].StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
        {
            var standardEmail = email[prefix.Length..];
            employeeNumber = await FindUniqueEmployee(standardEmail);
            if (!string.IsNullOrWhiteSpace(employeeNumber)) return employeeNumber;
        }

        // Display names are not a security identifier. Fail closed rather than
        // granting employee or admin permissions based on a name match.
        throw new SurveyAccessDeniedException(
            "The signed-in account could not be matched to an active employee. Contact Technology Solutions.");
    }

    private async Task<string> ResolveWritePerson(SqlConnection connection, SqlTransaction transaction, PersonWrite person, CancellationToken ct)
    {
        if (!string.IsNullOrWhiteSpace(person.Number)) return person.Number.Trim();
        // Backward compatibility with an older frontend, which sent only email.
        if (!string.IsNullOrWhiteSpace(person.Email))
        {
            await using var cmd = new SqlCommand("""
                SELECT TOP (1) CONVERT(NVARCHAR(50), [number])
                FROM [ukg].[Employee]
                WHERE LOWER(LTRIM(RTRIM(email))) = LOWER(@Email)
                  AND [number] IS NOT NULL
                ORDER BY snapshotDate DESC
                """, connection, transaction);
            cmd.Parameters.Add("@Email", SqlDbType.NVarChar, 320).Value = person.Email.Trim();
            var number = (await cmd.ExecuteScalarAsync(ct))?.ToString();
            if (!string.IsNullOrWhiteSpace(number)) return number;
        }
        throw new ArgumentException("An employee number is required for every selected person. Re-select this employee.");
    }

    private async Task<Dictionary<string, SurveyPerson>> EmployeeDirectory(
        SqlConnection connection, IEnumerable<string?> numbers, CancellationToken ct)
    {
        var requested = numbers.Where(number => !string.IsNullOrWhiteSpace(number))
            .Select(number => number!.Trim()).Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
        var people = new Dictionary<string, SurveyPerson>(StringComparer.OrdinalIgnoreCase);
        foreach (var batch in requested.Chunk(150))
        {
            await using var cmd = connection.CreateCommand();
            var parameterNames = new List<string>();
            for (var i = 0; i < batch.Length; i++)
            {
                var parameterName = "@Number" + i;
                parameterNames.Add(parameterName);
                cmd.Parameters.Add(parameterName, SqlDbType.NVarChar, 50).Value = batch[i];
            }
            cmd.CommandText = $"""
                WITH Employees AS
                (
                    SELECT CONVERT(NVARCHAR(50), [number]) AS EmployeeNumber,
                           LTRIM(RTRIM(fullName)) AS DisplayName,
                           LTRIM(RTRIM(email)) AS Email,
                           ROW_NUMBER() OVER (
                               PARTITION BY CONVERT(NVARCHAR(50), [number])
                               ORDER BY snapshotDate DESC
                           ) AS RecordNumber
                    FROM [ukg].[Employee]
                    WHERE CONVERT(NVARCHAR(50), [number]) IN ({string.Join(", ", parameterNames)})
                )
                SELECT EmployeeNumber, DisplayName, Email
                FROM Employees
                WHERE RecordNumber = 1
                """;
            await using var reader = await cmd.ExecuteReaderAsync(ct);
            while (await reader.ReadAsync(ct))
            {
                var number = DbString(reader, 0) ?? "";
                var displayName = DbString(reader, 1);
                var email = DbString(reader, 2);
                people[number] = new SurveyPerson(0, number,
                    string.IsNullOrWhiteSpace(displayName) ? number : displayName, email ?? "");
            }
        }
        return people;
    }

    private static SurveyPerson? Person(string? number, Dictionary<string, SurveyPerson> directory)
    {
        if (string.IsNullOrWhiteSpace(number)) return null;
        return directory.TryGetValue(number, out var person)
            ? person : new SurveyPerson(0, number, number, "");
    }

    private static SurveyPacket AsPacket(StoredPacket row, Dictionary<string, SurveyPerson> people, SurveyAccess access)
    {
        var techNumbers = ParseNumbers(row.TechNumbersJson);
        var creator = Person(row.CreatedByNumber, people);
        return new SurveyPacket(
            row.Id, row.JobName, row.ProjectNumber, row.Status,
            creator?.DisplayName ?? "Not available",
            row.SiteAccess ?? "", row.Comments ?? "",
            Person(row.ProjectManagerNumber, people),
            techNumbers.Select(n => Person(n, people)!).ToArray(),
            Person(row.SecondaryApproverNumber, people),
            [], row.Region, row.ApproverComments, row.Location,
            row.CreatedAtUtc, row.PhaseCount, row.EarliestDueDate, row.LocationName,
            string.Equals(row.CreatedByNumber?.Trim(), access.EmployeeNumber, StringComparison.OrdinalIgnoreCase),
            CanManage(row, access) && string.Equals(row.Status.Trim(), "Pending Changes", StringComparison.OrdinalIgnoreCase),
            row.ApprovalDispatchStatus);
    }

    private const string PacketColumns = """
        c.ID, c.JobName, c.ProjectNumber, c.Status, c.SiteAccess, c.Comments,
        c.ProjectManagerNumber, c.SecondaryApproverNumber,
        c.TechNumbersJson, c.CreatedByNumber, c.Region, c.ApproverComments, c.[Location],
        c.CreatedAtUtc, phaseStats.PhaseCount,
        CONVERT(char(10), phaseStats.EarliestDueDate, 23) AS EarliestDueDate,
        loc.LocationName, c.ApprovalDispatchStatus
        """;

    private const string PacketSummaryJoins = """
        OUTER APPLY (
            SELECT COUNT(*) AS PhaseCount, MIN(p.DueDate) AS EarliestDueDate
            FROM dbo.Survey_FieldPacketPhases AS p
            WHERE p.ParentID = c.ID
        ) AS phaseStats
        OUTER APPLY (
            SELECT MAX(l.locationName) AS LocationName
            FROM ukg.Locations AS l
            WHERE c.Region = 'SE' AND l.code = c.[Location] AND l.regionCode = 'SE'
        ) AS loc
        """;

    private static StoredPacket ReadStoredPacket(SqlDataReader reader) =>
        new(reader.GetInt32(0), DbString(reader, 1) ?? "", DbString(reader, 2) ?? "",
            DbString(reader, 3) ?? "Unknown", DbString(reader, 4), DbString(reader, 5),
            DbString(reader, 6), DbString(reader, 7), DbString(reader, 8), DbString(reader, 9),
            DbString(reader, 10), DbString(reader, 11), DbString(reader, 12),
            reader.IsDBNull(13) ? null : DateTime.SpecifyKind(reader.GetDateTime(13), DateTimeKind.Utc),
            reader.GetInt32(14), DbString(reader, 15), DbString(reader, 16), DbString(reader, 17));

    private static async Task<List<StoredPacket>> ReadPacketRows(
        SqlConnection connection, int id, string employeeNumber, CancellationToken ct)
    {
        await using var cmd = connection.CreateCommand();
        cmd.CommandText = $"""
            SELECT {PacketColumns}
            FROM dbo.Survey_FieldPacketChecklists AS c
            {PacketSummaryJoins}
            WHERE c.ID = @ID AND {PacketAccess}
            """;
        cmd.Parameters.Add("@ID", SqlDbType.Int).Value = id;
        AddEmployeeParameter(cmd, employeeNumber);
        var result = new List<StoredPacket>();
        await using var reader = await cmd.ExecuteReaderAsync(ct);
        while (await reader.ReadAsync(ct)) result.Add(ReadStoredPacket(reader));
        return result;
    }

    private sealed record GalleryStatus(string Key, string Label, int Count);

    public async Task<object> ReadPackets(
        int page, int pageSize, string? search, string? createdBy, string? projectNumber,
        string? status, string? sort, bool myChecklists, string? region, string? location, CancellationToken ct)
    {
        page = Math.Max(1, page);
        pageSize = pageSize is 10 or 25 or 50 or 100 ? pageSize : 25;
        // Only this fixed, server-selected sort keyword is interpolated.
        var direction = string.Equals(sort, "oldest", StringComparison.OrdinalIgnoreCase) ? "ASC" : "DESC";
        await using var connection = Connection();
        await connection.OpenAsync(ct);
        var access = await LoadAccess(connection, null, ct);
        await using var cmd = connection.CreateCommand();
        // Materialize lightweight filter keys once. Counts and filter options
        // are computed over the same list; phase aggregates and employee
        // expansion are needed only for the requested page. Authorization is
        // applied before any counts, filter options, or paging are calculated.
        cmd.CommandText = $"""
            SET NOCOUNT ON;

            SELECT c.ID, c.CreatedAtUtc, c.JobName, c.ProjectNumber,
                   NULLIF(LTRIM(RTRIM(CONVERT(nvarchar(50), c.CreatedByNumber))), '') AS CreatedByNumber,
                   COALESCE(c.Status, 'Unknown') AS StatusLabel,
                   CASE LOWER(LTRIM(RTRIM(COALESCE(c.Status, 'Unknown'))))
                       WHEN 'pending approval' THEN 'pending'
                       WHEN 'pending changes' THEN 'changes'
                       WHEN 'approved' THEN 'approved'
                       WHEN 'complete' THEN 'complete'
                       WHEN 'completed' THEN 'complete'
                       ELSE CONCAT('other:', LOWER(LTRIM(RTRIM(COALESCE(c.Status, 'Unknown')))))
                   END AS StatusKey
            INTO #GalleryBase
            FROM dbo.Survey_FieldPacketChecklists AS c
            WHERE {PacketAccess}
              AND (@MyChecklists = 0 OR {PersonalAccess})
              AND (@Region = '' OR c.Region = @Region)
              AND (@Location = '' OR (c.Region = 'SE' AND c.[Location] = @Location));

            SELECT n.EmployeeNumber,
                   COALESCE(NULLIF(LTRIM(RTRIM(e.fullName)), ''), n.EmployeeNumber) AS CreatorName
            INTO #CreatorNames
            FROM (SELECT DISTINCT CreatedByNumber AS EmployeeNumber
                  FROM #GalleryBase WHERE CreatedByNumber IS NOT NULL) AS n
            OUTER APPLY (
                SELECT TOP (1) u.fullName
                FROM ukg.Employee AS u
                WHERE CONVERT(nvarchar(50), u.[number]) = n.EmployeeNumber
                ORDER BY u.snapshotDate DESC
            ) AS e;

            SELECT b.ID, b.CreatedAtUtc, b.StatusKey
            INTO #Matched
            FROM #GalleryBase AS b
            LEFT JOIN #CreatorNames AS n ON n.EmployeeNumber = b.CreatedByNumber
            WHERE (@Search = '' OR CHARINDEX(LOWER(@Search),
                       LOWER(CONCAT(COALESCE(b.JobName, ''), ' ', COALESCE(b.ProjectNumber, '')))) > 0)
              AND (@CreatedBy = '' OR COALESCE(n.CreatorName, 'Not available') = @CreatedBy)
              AND (@ProjectNumber = '' OR b.ProjectNumber = @ProjectNumber);

            DECLARE @MatchingCount int = (
                SELECT COUNT(*) FROM #Matched
                WHERE (@Status = '' AND StatusKey <> 'complete') OR (@Status <> '' AND StatusKey = @Status)
            );
            DECLARE @LastPage int = CASE WHEN @MatchingCount = 0 THEN 1 ELSE ((@MatchingCount - 1) / @PageSize) + 1 END;
            DECLARE @EffectivePage int = CASE WHEN @Page > @LastPage THEN @LastPage ELSE @Page END;
            DECLARE @Offset int = (@EffectivePage - 1) * @PageSize;

            SELECT @MatchingCount AS MatchingCount, @EffectivePage AS Page,
                   (SELECT COUNT(*) FROM #GalleryBase WHERE StatusKey <> 'complete') AS OpenTotal,
                   (SELECT COUNT(*) FROM #GalleryBase WHERE StatusKey = 'complete') AS CompleteTotal;

            SELECT b.StatusKey, MIN(b.StatusLabel) AS StatusLabel,
                   SUM(CASE WHEN m.ID IS NULL THEN 0 ELSE 1 END) AS MatchingCount
            FROM #GalleryBase AS b LEFT JOIN #Matched AS m ON m.ID = b.ID
            GROUP BY b.StatusKey
            ORDER BY b.StatusKey;

            SELECT DISTINCT COALESCE(n.CreatorName, 'Not available') AS CreatorName
            FROM #GalleryBase AS b
            LEFT JOIN #CreatorNames AS n ON n.EmployeeNumber = b.CreatedByNumber
            ORDER BY CreatorName;

            SELECT DISTINCT ProjectNumber FROM #GalleryBase
            WHERE NULLIF(LTRIM(RTRIM(ProjectNumber)), '') IS NOT NULL
            ORDER BY ProjectNumber;

            ;WITH PageIds AS (
                SELECT ID, CreatedAtUtc FROM #Matched
                WHERE (@Status = '' AND StatusKey <> 'complete') OR (@Status <> '' AND StatusKey = @Status)
                ORDER BY CASE WHEN CreatedAtUtc IS NULL THEN 1 ELSE 0 END,
                         CreatedAtUtc {direction}, ID {direction}
                OFFSET @Offset ROWS FETCH NEXT @PageSize ROWS ONLY
            )
            SELECT {PacketColumns}
            FROM PageIds AS pg
            INNER JOIN dbo.Survey_FieldPacketChecklists AS c ON c.ID = pg.ID
            {PacketSummaryJoins}
            ORDER BY CASE WHEN pg.CreatedAtUtc IS NULL THEN 1 ELSE 0 END,
                     pg.CreatedAtUtc {direction}, pg.ID {direction};
            """;
        cmd.Parameters.Add("@Page", SqlDbType.Int).Value = page;
        cmd.Parameters.Add("@PageSize", SqlDbType.Int).Value = pageSize;
        cmd.Parameters.Add("@Search", SqlDbType.NVarChar, -1).Value = search ?? "";
        cmd.Parameters.Add("@CreatedBy", SqlDbType.NVarChar, -1).Value = createdBy ?? "";
        cmd.Parameters.Add("@ProjectNumber", SqlDbType.NVarChar, -1).Value = projectNumber ?? "";
        cmd.Parameters.Add("@Status", SqlDbType.NVarChar, -1).Value = status?.Trim().ToLowerInvariant() ?? "";
        cmd.Parameters.Add("@MyChecklists", SqlDbType.Bit).Value = myChecklists;
        AddEmployeeParameter(cmd, access.EmployeeNumber);
        cmd.Parameters.Add("@Region", SqlDbType.NVarChar, 50).Value = region?.Trim().ToUpperInvariant() ?? "";
        cmd.Parameters.Add("@Location", SqlDbType.NVarChar, 50).Value = location?.Trim().ToUpperInvariant() ?? "";

        int total, effectivePage, openTotal, completeTotal;
        var statuses = new List<GalleryStatus>();
        var creators = new List<string>();
        var projects = new List<string>();
        var rows = new List<StoredPacket>();
        await using (var reader = await cmd.ExecuteReaderAsync(ct))
        {
            if (!await reader.ReadAsync(ct)) throw new InvalidOperationException("The checklist gallery did not return pagination metadata.");
            total = reader.GetInt32(0);
            effectivePage = reader.GetInt32(1);
            openTotal = reader.GetInt32(2);
            completeTotal = reader.GetInt32(3);
            await reader.NextResultAsync(ct);
            while (await reader.ReadAsync(ct))
                statuses.Add(new GalleryStatus(reader.GetString(0), DbString(reader, 1)?.Trim() ?? "Unknown status", reader.GetInt32(2)));
            await reader.NextResultAsync(ct);
            while (await reader.ReadAsync(ct)) creators.Add(reader.GetString(0));
            await reader.NextResultAsync(ct);
            while (await reader.ReadAsync(ct)) projects.Add(reader.GetString(0));
            await reader.NextResultAsync(ct);
            while (await reader.ReadAsync(ct)) rows.Add(ReadStoredPacket(reader));
        }

        var numbers = rows.SelectMany(row =>
            new[] { row.CreatedByNumber, row.ProjectManagerNumber, row.SecondaryApproverNumber }
                .Concat(ParseNumbers(row.TechNumbersJson)));
        var people = await EmployeeDirectory(connection, numbers, ct);
        var packets = rows.Select(row => AsPacket(row, people, access)).ToArray();
        return new {
            items = packets, count = packets.Length, total, page = effectivePage, pageSize,
            openTotal, completeTotal, statuses, creators, projects,
            personalFilterAvailable = true, access, readOnly = true
        };
    }

    public async Task<SurveyPacket?> ReadPacket(int id, CancellationToken ct)
    {
        await using var connection = Connection();
        await connection.OpenAsync(ct);
        var access = await LoadAccess(connection, null, ct);
        var rows = await ReadPacketRows(connection, id, access.EmployeeNumber, ct);
        if (rows.Count == 0) return null;
        var row = rows[0];
        var people = await EmployeeDirectory(connection,
            new[] { row.CreatedByNumber, row.ProjectManagerNumber, row.SecondaryApproverNumber }
                .Concat(ParseNumbers(row.TechNumbersJson)), ct);
        return AsPacket(row, people, access);
    }

    public async Task<object> ReadPhases(int checklistId, CancellationToken ct)
    {
        await using var connection = Connection();
        await connection.OpenAsync(ct);
        await using var cmd = connection.CreateCommand();
        var employeeNumber = await CurrentEmployeeNumber(connection, null, ct);
        await RequirePacketAccess(connection, null, checklistId, employeeNumber, false, ct);
        cmd.CommandText = $"""
            SELECT p.PhaseID, p.Phase, p.DueDate, p.Tasks, p.PhaseOther, p.[Task]
            FROM dbo.Survey_FieldPacketPhases AS p
            INNER JOIN dbo.Survey_FieldPacketChecklists AS c ON c.ID = p.ParentID
            WHERE p.ParentID = @ParentID AND {PacketAccess}
            ORDER BY p.PhaseID
            """;
        cmd.Parameters.Add("@ParentID", SqlDbType.Int).Value = checklistId;
        AddEmployeeParameter(cmd, employeeNumber);
        var phases = new List<SurveyPhase>();
        await using var reader = await cmd.ExecuteReaderAsync(ct);
        while (await reader.ReadAsync(ct))
        {
            var rawTasks = DbString(reader, 3);
            List<TaskWrite> parsed;
            try { parsed = JsonSerializer.Deserialize<List<TaskWrite>>(rawTasks ?? "[]", JsonOptions) ?? []; }
            catch (JsonException) { parsed = []; }
            var tasks = parsed.Select((task, i) =>
                new SurveyTask("task-" + i, task.Type ?? "", task.SubType ?? "", task.Notes ?? "")).ToArray();
            phases.Add(new SurveyPhase(
                reader.GetInt32(0), DbString(reader, 1) ?? "",
                reader.IsDBNull(2) ? "" : reader.GetDateTime(2).ToString("yyyy-MM-dd"),
                tasks, DbString(reader, 4), DbString(reader, 5)));
        }
        return new { items = phases, count = phases.Count, readOnly = true };
    }

    public async Task<int?> PhaseRowId(int checklistId, int phaseId, CancellationToken ct)
    {
        await using var connection = Connection();
        await connection.OpenAsync(ct);
        await using var cmd = connection.CreateCommand();
        var employeeNumber = await CurrentEmployeeNumber(connection, null, ct);
        cmd.CommandText = $"""
            SELECT TOP (1) p.ID FROM dbo.Survey_FieldPacketPhases AS p
            INNER JOIN dbo.Survey_FieldPacketChecklists AS c ON c.ID = p.ParentID
            WHERE p.ParentID = @ParentID AND p.PhaseID = @PhaseID AND {PacketAccess}
            """;
        AddEmployeeParameter(cmd, employeeNumber);
        cmd.Parameters.Add("@ParentID", SqlDbType.Int).Value = checklistId;
        cmd.Parameters.Add("@PhaseID", SqlDbType.Int).Value = phaseId;
        var id = await cmd.ExecuteScalarAsync(ct);
        return id is null ? null : Convert.ToInt32(id);
    }

    // Serialize app-driven attachment writes with checklist saves and approval
    // claims using the same SQL parent row lock, including across API instances.
    public async Task<T> WithDocumentMutation<T>(int checklistId,
        Func<CancellationToken, Task<T>> action, CancellationToken ct)
    {
        await using var connection = Connection();
        await connection.OpenAsync(ct);
        await using var transaction = (SqlTransaction)await connection.BeginTransactionAsync(ct);
        var employeeNumber = await CurrentEmployeeNumber(connection, transaction, ct);
        await using var command = new SqlCommand($"""
            SELECT c.ID FROM dbo.Survey_FieldPacketChecklists AS c WITH (UPDLOCK, HOLDLOCK)
            WHERE c.ID = @ID AND {ManageAccess}
              AND (c.Status = N'Pending Changes'
                   OR (c.Status = N'Pending Approval' AND c.ApprovalDispatchStatus = N'NotStarted'))
            """, connection, transaction);
        command.Parameters.Add("@ID", SqlDbType.Int).Value = checklistId;
        AddEmployeeParameter(command, employeeNumber);
        if (await command.ExecuteScalarAsync(ct) is null)
            throw new SurveyAccessDeniedException("Checklist is not accessible or attachments are locked by its status.");
        var result = await action(ct);
        await transaction.CommitAsync(ct);
        return result;
    }

    // Available request regions come from BGE's region mapping, not
    // a duplicated set of labels in the React application.
    public async Task<object> ReadRegions(CancellationToken ct)
    {
        await using var connection = Connection();
        await connection.OpenAsync(ct);
        await using var command = new SqlCommand("""
            SELECT UPPER(LTRIM(RTRIM(RegionCode))) AS Code,
                   COALESCE(
                       MAX(NULLIF(LTRIM(RTRIM(RegionName)), '')),
                       UPPER(LTRIM(RTRIM(RegionCode)))) AS Name
            FROM [vp].[OrgMapping]
            WHERE UPPER(LTRIM(RTRIM(RegionCode))) IN ('TXH', 'TXN', 'TXC', 'SE')
            GROUP BY UPPER(LTRIM(RTRIM(RegionCode)))
            ORDER BY Code
            """, connection);
        var regions = new List<object>();
        await using var reader = await command.ExecuteReaderAsync(ct);
        while (await reader.ReadAsync(ct))
            regions.Add(new { code = reader.GetString(0), name = reader.GetString(1) });
        return regions;
    }

    // Save the combined phase code and name as a display snapshot for PDFs
    // and emails. The internal PhaseID and SQL row ID remain unrelated.
    public async Task<object> ReadProjectPhases(string? project, CancellationToken ct)
    {
        var number = project?.Trim();
        if (string.IsNullOrWhiteSpace(number) || number.Length > 50)
            throw new ArgumentException("A valid project number is required.");
        await using var connection = Connection();
        await connection.OpenAsync(ct);
        await using var command = new SqlCommand("""
            SELECT DISTINCT
                CONCAT(LTRIM(RTRIM(CONVERT(NVARCHAR(255), [Phase]))),
                    CASE WHEN NULLIF(LTRIM(RTRIM([ProjectName])), '') IS NULL
                         THEN N''
                         ELSE CONCAT(N' - ', LTRIM(RTRIM([ProjectName])))
                    END) AS Phase
            FROM [dbo].[PhaseSummary]
            WHERE [Project] = @Project
              AND NULLIF(LTRIM(RTRIM(CONVERT(NVARCHAR(255), [Phase]))), '') IS NOT NULL
            ORDER BY Phase
            """, connection);
        command.Parameters.Add("@Project", SqlDbType.NVarChar, 50).Value = number;
        var phases = new List<string>();
        await using var reader = await command.ExecuteReaderAsync(ct);
        while (await reader.ReadAsync(ct))
            phases.Add(reader.GetString(0));
        return phases;
    }

    // The Vantagepoint task catalog is separate from the survey task JSON.
    private const string ProjectTaskQuery = """
        SELECT DISTINCT LTRIM(RTRIM(CONVERT(NVARCHAR(255), [Phase]))) AS PhaseCode,
            CONCAT(LTRIM(RTRIM(CONVERT(NVARCHAR(255), [Task]))),
                CASE WHEN NULLIF(LTRIM(RTRIM([ProjectName])), '') IS NULL
                     THEN N''
                     ELSE CONCAT(N' - ', LTRIM(RTRIM([ProjectName])))
                END) AS TaskLabel
        FROM [dbo].[TaskSummary]
        WHERE [Project] = @Project
          AND NULLIF(LTRIM(RTRIM(CONVERT(NVARCHAR(255), [Phase]))), '') IS NOT NULL
          AND NULLIF(LTRIM(RTRIM(CONVERT(NVARCHAR(255), [Task]))), '') IS NOT NULL
        ORDER BY PhaseCode, TaskLabel
        """;

    private sealed record ProjectTaskOption(string PhaseCode, string Task);

    private static async Task<List<ProjectTaskOption>> LoadProjectTasks(
        SqlConnection connection, SqlTransaction? transaction, string project, CancellationToken ct)
    {
        await using var command = new SqlCommand(ProjectTaskQuery, connection, transaction);
        command.Parameters.Add("@Project", SqlDbType.NVarChar, 50).Value = project;
        var tasks = new List<ProjectTaskOption>();
        await using var reader = await command.ExecuteReaderAsync(ct);
        while (await reader.ReadAsync(ct))
            tasks.Add(new ProjectTaskOption(reader.GetString(0), reader.GetString(1)));
        return tasks;
    }

    public async Task<object> ReadProjectTasks(string? project, CancellationToken ct)
    {
        var number = project?.Trim();
        if (string.IsNullOrWhiteSpace(number) || number.Length > 50)
            throw new ArgumentException("A valid project number is required.");
        await using var connection = Connection();
        await connection.OpenAsync(ct);
        return await LoadProjectTasks(connection, null, number, ct);
    }

    public async Task<object> ReadLocations(CancellationToken ct)
    {
        await using var connection = Connection();
        await connection.OpenAsync(ct);
        await using var command = new SqlCommand("""
            SELECT UPPER(LTRIM(RTRIM([code]))) AS Code,
                   MAX(LTRIM(RTRIM([locationName]))) AS Name
            FROM [ukg].[Locations]
            WHERE UPPER(LTRIM(RTRIM([regionCode]))) = N'SE'
              AND NULLIF(LTRIM(RTRIM([code])), '') IS NOT NULL
              AND NULLIF(LTRIM(RTRIM([locationName])), '') IS NOT NULL
            GROUP BY UPPER(LTRIM(RTRIM([code])))
            ORDER BY Name, Code
            """, connection);
        var locations = new List<object>();
        await using var reader = await command.ExecuteReaderAsync(ct);
        while (await reader.ReadAsync(ct))
            locations.Add(new { code = reader.GetString(0), name = reader.GetString(1) });
        return locations;
    }

    // Compare-and-swap claim: only the original requester can submit or
    // resubmit a rejected checklist. Never reset an ambiguous dispatch.
    // The database marker prevents duplicate requests on concurrent calls.
    public async Task<(string? Region, string EventType)> BeginApprovalDispatch(int checklistId, Guid dispatchId, CancellationToken ct)
    {
        await using var connection = Connection();
        await connection.OpenAsync(ct);
        var requesterNumber = await CurrentEmployeeNumber(connection, null, ct);
        await RequirePacketAccess(connection, null, checklistId, requesterNumber, true, ct);
        await using var command = new SqlCommand($"""
            UPDATE c WITH (UPDLOCK)
            SET Status = N'Pending Approval',
                SubmittedAtUtc = SYSUTCDATETIME(),
                ApprovalDispatchStatus = N'Starting',
                ApprovalDispatchId = @DispatchId,
                ApprovalDispatchStartedAtUtc = SYSUTCDATETIME()
            OUTPUT INSERTED.Region,
                   CASE WHEN DELETED.Status = N'Pending Changes' THEN N'Update' ELSE N'New' END
            FROM dbo.Survey_FieldPacketChecklists AS c
            WHERE c.ID = @ID AND {ManageAccess}
              AND ((Status = N'Pending Approval' AND ApprovalDispatchStatus = N'NotStarted')
                   OR (Status = N'Pending Changes' AND ApprovalDispatchStatus IN (N'Sent', N'NotStarted')))
            """, connection);
        command.Parameters.Add("@ID", SqlDbType.Int).Value = checklistId;
        AddEmployeeParameter(command, requesterNumber);
        command.Parameters.Add("@DispatchId", SqlDbType.UniqueIdentifier).Value = dispatchId;
        await using var reader = await command.ExecuteReaderAsync(ct);
        if (!await reader.ReadAsync(ct))
            throw new ChecklistNotEditableException(
                "Approval has already been requested, is being processed, or this checklist " +
                "is not eligible for submission or resubmission by the signed-in employee.");
        return (DbString(reader, 0), reader.GetString(1));
    }

    public async Task CompleteApprovalDispatch(
        int checklistId, Guid dispatchId, bool accepted, CancellationToken ct)
    {
        await using var connection = Connection();
        await connection.OpenAsync(ct);
        await using var command = new SqlCommand("""
            UPDATE dbo.Survey_FieldPacketChecklists
            SET ApprovalDispatchStatus = @State
            WHERE ID = @ID
              AND ApprovalDispatchId = @DispatchId
              AND ApprovalDispatchStatus = N'Starting'
            """, connection);
        command.Parameters.Add("@State", SqlDbType.NVarChar, 20).Value =
            accepted ? "Sent" : "NeedsReview";
        command.Parameters.Add("@ID", SqlDbType.Int).Value = checklistId;
        command.Parameters.Add("@DispatchId", SqlDbType.UniqueIdentifier).Value = dispatchId;
        if (await command.ExecuteNonQueryAsync(ct) != 1)
            throw new InvalidOperationException(
                "Approval dispatch could not be recorded in SQL; check the checklist's dispatch state.");
    }

    public async Task<object> ReadTaskOptions(CancellationToken ct)
    {
        await using var connection = Connection();
        await connection.OpenAsync(ct);
        await using var cmd = new SqlCommand("""
            SELECT SurveyType, SurveySubType
            FROM dbo.Survey_FieldPacketTaskCatalog
            WHERE IsActive = 1
            ORDER BY SurveyType, SurveySubType
            """, connection);
        var values = new SortedDictionary<string, SortedSet<string>>(StringComparer.OrdinalIgnoreCase);
        await using var reader = await cmd.ExecuteReaderAsync(ct);
        while (await reader.ReadAsync(ct))
        {
            var surveyType = DbString(reader, 0)?.Trim();
            var subtype = DbString(reader, 1)?.Trim();
            if (string.IsNullOrWhiteSpace(surveyType)) continue;
            if (!values.TryGetValue(surveyType, out var subtypes))
                values[surveyType] = subtypes = new SortedSet<string>(StringComparer.OrdinalIgnoreCase);
            if (!string.IsNullOrWhiteSpace(subtype)) subtypes.Add(subtype);
        }
        return new
        {
            types = values.Keys.ToArray(),
            subtypes = values.ToDictionary(
                entry => entry.Key, entry => entry.Value.ToArray(), StringComparer.OrdinalIgnoreCase)
        };
    }

    public async Task<object> SavePacket(int? id, PacketWrite input, CancellationToken ct,
        Func<int, CancellationToken, Task>? removePhaseDocuments = null)
    {
        if (id is <= 0) throw new ArgumentException("Invalid checklist ID.");
        if (string.IsNullOrWhiteSpace(input.JobNames) || string.IsNullOrWhiteSpace(input.JobNumbers))
            throw new ArgumentException("Job name and project number are required.");
        if (input.JobNames.Length > 255 || input.JobNumbers.Length > 50)
            throw new ArgumentException("Job name or project number exceeds the SQL field length.");
        if (!new[] { "TXH", "TXN", "TXC", "SE" }.Contains(input.Region?.Trim().ToUpperInvariant()))
            throw new ArgumentException("Select a region: TXH, TXN, TXC, or SE.");
        var location = string.Equals(input.Region?.Trim(), "SE", StringComparison.OrdinalIgnoreCase)
            ? input.Location?.Trim().ToUpperInvariant() : null;
        if (string.Equals(input.Region?.Trim(), "SE", StringComparison.OrdinalIgnoreCase) &&
            (string.IsNullOrWhiteSpace(location) || location.Length > 50))
            throw new ArgumentException("Select a Southeast location.");
        if (input.Phases is null || input.Phases.Count == 0 ||
            input.Phases.Any(phase => phase.PhaseId <= 0 ||
                string.IsNullOrWhiteSpace(phase.Phase) || phase.Phase.Length > 255))
            throw new ArgumentException("At least one named phase is required.");
        if (input.Phases.Any(phase => (phase.PhaseOther?.Length ?? 0) > 255 ||
            (string.Equals(phase.Phase.Trim(), "Other", StringComparison.OrdinalIgnoreCase) && string.IsNullOrWhiteSpace(phase.PhaseOther))))
            throw new ArgumentException("Enter a custom phase name (up to 255 characters) when Other is selected.");
        if (input.Phases.Any(phase => (phase.Task?.Length ?? 0) > 255 ||
            (string.Equals(phase.Phase.Trim(), "Other", StringComparison.OrdinalIgnoreCase) && !string.IsNullOrWhiteSpace(phase.Task))))
            throw new ArgumentException("Select a valid project task (up to 255 characters). Other phases cannot have a project task.");
        if (input.Phases.Select(phase => phase.PhaseId).Distinct().Count() != input.Phases.Count)
            throw new ArgumentException("Phase numbers must be unique.");
        if (input.Phases.Any(phase => (phase.Tasks?.Count ?? 0) > 100 ||
            (phase.Tasks ?? []).Any(task => string.IsNullOrWhiteSpace(task.Type) ||
                task.Type.Length > 200 || (task.SubType?.Length ?? 0) > 200 ||
                (task.Notes?.Length ?? 0) > 4000)))
            throw new ArgumentException("Each survey row requires a Type; at most 100 rows per phase.");
        if (input.ProjectManager is null || input.Techs is not { Count: > 0 })
            throw new ArgumentException("A project manager and at least one tech are required.");

        await using var connection = Connection();
        await connection.OpenAsync(ct);
        await using var transaction = (SqlTransaction)await connection.BeginTransactionAsync(ct);
        try
        {
            var actor = await CurrentEmployeeNumber(connection, transaction, ct);
            if (location is not null)
            {
                await using var locationCommand = new SqlCommand("""
                    SELECT TOP (1) 1 FROM [ukg].[Locations]
                    WHERE UPPER(LTRIM(RTRIM([regionCode]))) = N'SE'
                      AND UPPER(LTRIM(RTRIM([code]))) = @Location
                      AND NULLIF(LTRIM(RTRIM([locationName])), '') IS NOT NULL
                    """, connection, transaction);
                locationCommand.Parameters.Add("@Location", SqlDbType.NVarChar, 50).Value = location;
                if (await locationCommand.ExecuteScalarAsync(ct) is null)
                    throw new ArgumentException("Select a valid Southeast location.");
            }
            var selectedTasks = input.Phases.Where(phase => !string.IsNullOrWhiteSpace(phase.Task)).ToArray();
            if (selectedTasks.Length > 0)
            {
                var catalog = await LoadProjectTasks(connection, transaction, input.JobNumbers.Trim(), ct);
                foreach (var phase in selectedTasks)
                {
                    var phaseCode = phase.Phase.Trim().Split(' ', 2)[0];
                    if (!catalog.Any(option => option.PhaseCode == phaseCode &&
                        option.Task == phase.Task!.Trim()))
                        throw new ArgumentException("Select a task belonging to the selected project and phase.");
                }
            }
            var manager = await ResolveWritePerson(connection, transaction, input.ProjectManager, ct);
            var approver = input.SecondaryApprover is null ? null :
                await ResolveWritePerson(connection, transaction, input.SecondaryApprover, ct);
            var techs = new List<string>();
            foreach (var person in input.Techs)
                techs.Add(await ResolveWritePerson(connection, transaction, person, ct));
            var techJson = JsonSerializer.Serialize(techs.Distinct().ToArray());

            int savedId;
            string? owner = null;
            if (id.HasValue)
            {
                await using var lockCommand = new SqlCommand($"""
                    SELECT c.Status, c.CreatedByNumber, c.Region, c.[Location]
                    FROM dbo.Survey_FieldPacketChecklists AS c WITH (UPDLOCK, HOLDLOCK)
                    WHERE c.ID = @ID AND {ManageAccess}
                    """, connection, transaction);
                lockCommand.Parameters.Add("@ID", SqlDbType.Int).Value = id.Value;
                AddEmployeeParameter(lockCommand, actor);
                string? status = null;
                string? savedRegion = null;
                string? savedLocation = null;
                await using (var reader = await lockCommand.ExecuteReaderAsync(ct))
                {
                    if (await reader.ReadAsync(ct))
                    {
                        status = DbString(reader, 0);
                        owner = DbString(reader, 1);
                        savedRegion = DbString(reader, 2);
                        savedLocation = DbString(reader, 3);
                    }
                }
                if (status is null)
                    throw new SurveyAccessDeniedException("Checklist is not accessible.");
                // A regional administrator must not move another employee's
                // checklist outside their assigned region or Southeast location.
                var scopeChanged = !string.Equals(savedRegion?.Trim(), input.Region?.Trim(), StringComparison.OrdinalIgnoreCase) ||
                    !string.Equals(savedLocation?.Trim(), location, StringComparison.OrdinalIgnoreCase);
                if (scopeChanged && !string.Equals(owner?.Trim(), actor, StringComparison.OrdinalIgnoreCase))
                {
                    var access = await LoadAccess(connection, transaction, ct, actor);
                    if (!AdministersScope(access, input.Region, location))
                        throw new SurveyAccessDeniedException("You cannot move this checklist outside your administered regions or locations.");
                }
                if (!string.Equals(status, "Pending Changes", StringComparison.OrdinalIgnoreCase))
                    throw new ChecklistNotEditableException(
                        $"Checklist #{id.Value} has status '{status}'. Only Pending Changes checklists can be edited.");

                await using var cmd = new SqlCommand("""
                    UPDATE dbo.Survey_FieldPacketChecklists
                    SET JobName = @Name, ProjectNumber = @Project, Region = @Region, [Location] = @Location,
                        ProjectManagerNumber = @Manager, SecondaryApproverNumber = @Approver,
                        TechNumbersJson = @Techs, SiteAccess = @SiteAccess, Comments = @Comments,
                        ModifiedByNumber = @Actor, ModifiedAtUtc = SYSUTCDATETIME()
                    WHERE ID = @ID
                    """, connection, transaction);
                cmd.Parameters.Add("@ID", SqlDbType.Int).Value = id.Value;
                AddPacketValues(cmd, input, manager, approver, techJson, actor, location);
                await cmd.ExecuteNonQueryAsync(ct);
                savedId = id.Value;
            }
            else
            {
                await using var cmd = new SqlCommand("""
                    INSERT dbo.Survey_FieldPacketChecklists
                        (JobName, ProjectNumber, Region, [Location], ProjectManagerNumber, SecondaryApproverNumber,
                         TechNumbersJson, SiteAccess, Comments, Status, SubmittedAtUtc,
                         CreatedByNumber, ModifiedByNumber)
                    OUTPUT INSERTED.ID
                    VALUES (@Name, @Project, @Region, @Location, @Manager, @Approver,
                            @Techs, @SiteAccess, @Comments, 'Pending Approval',
                            SYSUTCDATETIME(), @Actor, @Actor)
                    """, connection, transaction);
                AddPacketValues(cmd, input, manager, approver, techJson, actor, location);
                savedId = Convert.ToInt32(await cmd.ExecuteScalarAsync(ct));
            }

            var oldPhases = new Dictionary<int, int>();
            await using (var cmd = new SqlCommand("""
                SELECT ID, PhaseID FROM dbo.Survey_FieldPacketPhases WITH (UPDLOCK, HOLDLOCK)
                WHERE ParentID = @ID
                """, connection, transaction))
            {
                cmd.Parameters.Add("@ID", SqlDbType.Int).Value = savedId;
                await using var reader = await cmd.ExecuteReaderAsync(ct);
                while (await reader.ReadAsync(ct))
                    oldPhases[reader.GetInt32(1)] = reader.GetInt32(0);
            }

            var removed = oldPhases.Where(phase => !input.Phases.Any(current => current.PhaseId == phase.Key)).ToArray();
            var confirmed = (input.RemovedPhaseIds ?? []).ToHashSet();
            if (confirmed.Overlaps(input.Phases.Select(phase => phase.PhaseId)) || removed.Any(phase => !confirmed.Contains(phase.Key)))
                throw new ChecklistNotEditableException("The phase list changed or a deletion was not confirmed. Reopen the checklist and try again.");
            if (removed.Length > 0 && removePhaseDocuments is null)
                throw new InvalidOperationException("Document cleanup is required for saved phase deletion.");

            foreach (var phase in input.Phases)
            {
                var tasks = JsonSerializer.Serialize((phase.Tasks ?? [])
                    .Select(task => new { Type = task.Type.Trim(), SubType = task.SubType ?? "", Notes = task.Notes ?? "" }));
                await using var cmd = connection.CreateCommand();
                cmd.Transaction = transaction;
                var exists = oldPhases.TryGetValue(phase.PhaseId, out var phaseRowId);
                cmd.CommandText = exists ? """
                    UPDATE dbo.Survey_FieldPacketPhases
                    SET Phase = @Phase, PhaseOther = @PhaseOther, [Task] = @Task, DueDate = @DueDate, Tasks = @Tasks,
                        ModifiedByNumber = @Actor, ModifiedAtUtc = SYSUTCDATETIME()
                    WHERE ID = @RowID AND ParentID = @ParentID
                    """ : """
                    INSERT dbo.Survey_FieldPacketPhases
                        (ParentID, PhaseID, Phase, PhaseOther, [Task], DueDate, Tasks, CreatedByNumber, ModifiedByNumber)
                    VALUES (@ParentID, @PhaseID, @Phase, @PhaseOther, @Task, @DueDate, @Tasks, @Actor, @Actor)
                    """;
                cmd.Parameters.Add("@ParentID", SqlDbType.Int).Value = savedId;
                cmd.Parameters.Add("@Phase", SqlDbType.NVarChar, 255).Value = phase.Phase.Trim();
                cmd.Parameters.Add("@PhaseOther", SqlDbType.NVarChar, 255).Value =
                    string.Equals(phase.Phase.Trim(), "Other", StringComparison.OrdinalIgnoreCase) ? Db(phase.PhaseOther) : DBNull.Value;
                cmd.Parameters.Add("@Task", SqlDbType.NVarChar, 255).Value = Db(phase.Task);
                cmd.Parameters.Add("@Tasks", SqlDbType.NVarChar, -1).Value = tasks;
                cmd.Parameters.Add("@Actor", SqlDbType.NVarChar, 50).Value = actor;
                object dueDate = DBNull.Value;
                if (!string.IsNullOrWhiteSpace(phase.DueDate))
                {
                    if (!DateTime.TryParseExact(phase.DueDate, "yyyy-MM-dd",
                        System.Globalization.CultureInfo.InvariantCulture,
                        System.Globalization.DateTimeStyles.None, out var parsedDate))
                        throw new ArgumentException("Phase due dates must be yyyy-MM-dd.");
                    dueDate = parsedDate;
                }
                cmd.Parameters.Add("@DueDate", SqlDbType.Date).Value = dueDate;
                if (exists) cmd.Parameters.Add("@RowID", SqlDbType.Int).Value = phaseRowId;
                else cmd.Parameters.Add("@PhaseID", SqlDbType.Int).Value = phase.PhaseId;
                await cmd.ExecuteNonQueryAsync(ct);
            }

            // Validate and stage SQL changes first. Delete linked documents before
            // removing their SQL rows; on failure SQL rolls back and a retry finds
            // only remaining documents. SharePoint deletions cannot be rolled back by SQL.
            foreach (var old in removed)
            {
                try { await removePhaseDocuments!(old.Value, ct); }
                catch (Exception ex) when (ex is not OperationCanceledException)
                {
                    throw new PhaseDocumentCleanupException("Could not finish removing attachments for phase " + old.Key +
                        ". SQL phase changes were not saved. Some files may already be in the SharePoint recycle bin. " +
                        "Retry the save, or ask an administrator to review the files if the problem persists.", ex);
                }
                await using var cmd = new SqlCommand("""
                    DELETE FROM dbo.Survey_FieldPacketPhases WHERE ID = @ID AND ParentID = @ParentID
                    """, connection, transaction);
                cmd.Parameters.Add("@ID", SqlDbType.Int).Value = old.Value;
                cmd.Parameters.Add("@ParentID", SqlDbType.Int).Value = savedId;
                await cmd.ExecuteNonQueryAsync(ct);
            }
            await transaction.CommitAsync(ct);
            return new { id = savedId, saved = true };
        }
        catch
        {
            await transaction.RollbackAsync(CancellationToken.None);
            throw;
        }
    }

    private static void AddPacketValues(
        SqlCommand cmd, PacketWrite input, string manager, string? approver,
        string techsJson, string actor, string? location)
    {
        cmd.Parameters.Add("@Name", SqlDbType.NVarChar, 255).Value = input.JobNames.Trim();
        cmd.Parameters.Add("@Project", SqlDbType.NVarChar, 50).Value = input.JobNumbers.Trim();
        cmd.Parameters.Add("@Region", SqlDbType.NVarChar, 100).Value = input.Region!.Trim().ToUpperInvariant();
        cmd.Parameters.Add("@Location", SqlDbType.NVarChar, 50).Value = Db(location);
        cmd.Parameters.Add("@Manager", SqlDbType.NVarChar, 50).Value = manager;
        cmd.Parameters.Add("@Approver", SqlDbType.NVarChar, 50).Value = Db(approver);
        cmd.Parameters.Add("@Techs", SqlDbType.NVarChar, -1).Value = techsJson;
        cmd.Parameters.Add("@SiteAccess", SqlDbType.NVarChar, -1).Value = Db(input.SiteAccess);
        cmd.Parameters.Add("@Comments", SqlDbType.NVarChar, -1).Value = Db(input.Comments);
        cmd.Parameters.Add("@Actor", SqlDbType.NVarChar, 50).Value = actor;
    }
}

sealed record SurveyPerson(int Id, string Number, string DisplayName, string Email);
sealed record SurveyTask(string Id, string Type, string SubType, string Notes);
sealed record SurveyPhase(int PhaseId, string Phase, string DueDate, SurveyTask[] Tasks, string? PhaseOther = null, string? Task = null);
sealed record SurveyPacket(int Id, string JobNames, string JobNumbers, string Status,
    string CreatedBy, string SiteAccess, string Comments,
    SurveyPerson? ProjectManager, SurveyPerson[] Techs, SurveyPerson? SecondaryApprover,
    SurveyPhase[] Phases, string? Region, string? ApproverComments, string? Location,
    DateTime? CreatedAtUtc, int PhaseCount, string? EarliestDueDate, string? LocationName, bool? IsMine, bool CanEdit, string? ApprovalDispatchStatus);
