using System.Data;
using Microsoft.Data.SqlClient;

sealed class SurveyAccessDeniedException(string message) : Exception(message);
sealed class SurveyAdminConflictException(string message) : Exception(message);
sealed record SurveyAccess(string EmployeeNumber, bool IsGlobalAdmin, string[] AdminRegions)
{
    public string Role => IsGlobalAdmin ? "GlobalAdmin" : AdminRegions.Length > 0 ? "RegionAdmin" : "StandardUser";
}
sealed record SurveyAdminWrite(string EmployeeNumber, string Role, string? Region, bool IsActive);

sealed partial class SurveySqlStore
{
    // All predicates use the authenticated employee number, never a request
    // parameter. Alias c consistently refers to the persisted checklist.
    private const string PersonalAccess = """
        (c.CreatedByNumber = @EmployeeNumber
         OR c.ProjectManagerNumber = @EmployeeNumber
         OR EXISTS (
             SELECT 1 FROM OPENJSON(
                 CASE WHEN ISJSON(c.TechNumbersJson) = 1 THEN c.TechNumbersJson ELSE N'[]' END
             ) AS tech
             WHERE tech.[type] = 1 AND tech.[value] = @EmployeeNumber
         ))
        """;
    private const string AdminAccess = """
        EXISTS (
            SELECT 1 FROM dbo.Survey_FieldPacketAdmins AS a
            WHERE a.EmployeeNumber = @EmployeeNumber AND a.IsActive = 1
              AND (a.[Role] = 'GlobalAdmin'
                   OR (a.[Role] = 'RegionAdmin' AND a.Region = c.Region))
        )
        """;
    private const string PacketAccess = "(" + PersonalAccess + " OR " + AdminAccess + ")";
    // Standard users can see their PM/technician assignments. Only the
    // requester or an administrator of the persisted checklist may edit it.
    private const string ManageAccess = "(c.CreatedByNumber = @EmployeeNumber OR " + AdminAccess + ")";

    private static void AddEmployeeParameter(SqlCommand cmd, string employeeNumber) =>
        cmd.Parameters.Add("@EmployeeNumber", SqlDbType.NVarChar, 50).Value = employeeNumber;

    private static bool CanManage(StoredPacket row, SurveyAccess access) =>
        access.IsGlobalAdmin ||
        string.Equals(row.CreatedByNumber?.Trim(), access.EmployeeNumber, StringComparison.OrdinalIgnoreCase) ||
        (row.Region is not null && access.AdminRegions.Contains(row.Region.Trim(), StringComparer.OrdinalIgnoreCase));

    private async Task<SurveyAccess> LoadAccess(SqlConnection connection, SqlTransaction? transaction,
        CancellationToken ct, string? employeeNumber = null)
    {
        employeeNumber ??= await CurrentEmployeeNumber(connection, transaction, ct);
        await using var cmd = new SqlCommand("""
            SELECT [Role], Region FROM dbo.Survey_FieldPacketAdmins
            WHERE EmployeeNumber = @EmployeeNumber AND IsActive = 1
            """, connection, transaction);
        AddEmployeeParameter(cmd, employeeNumber);
        bool global = false;
        var regions = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        await using var reader = await cmd.ExecuteReaderAsync(ct);
        while (await reader.ReadAsync(ct))
        {
            var role = DbString(reader, 0);
            var region = DbString(reader, 1)?.Trim().ToUpperInvariant();
            if (string.Equals(role, "GlobalAdmin", StringComparison.OrdinalIgnoreCase)) global = true;
            else if (string.Equals(role, "RegionAdmin", StringComparison.OrdinalIgnoreCase) &&
                     !string.IsNullOrEmpty(region)) regions.Add(region);
        }
        return new SurveyAccess(employeeNumber, global, regions.OrderBy(value => value).ToArray());
    }

    public async Task<SurveyAccess> ReadAccess(CancellationToken ct)
    {
        await using var connection = Connection();
        await connection.OpenAsync(ct);
        return await LoadAccess(connection, null, ct);
    }

    private static async Task RequirePacketAccess(SqlConnection connection, SqlTransaction? transaction,
        int id, string employeeNumber, bool manage, CancellationToken ct)
    {
        var predicate = manage ? ManageAccess : PacketAccess;
        await using var cmd = new SqlCommand($"""
            SELECT 1 FROM dbo.Survey_FieldPacketChecklists AS c
            WHERE c.ID = @ID AND {predicate}
            """, connection, transaction);
        cmd.Parameters.Add("@ID", SqlDbType.Int).Value = id;
        AddEmployeeParameter(cmd, employeeNumber);
        if (await cmd.ExecuteScalarAsync(ct) is null)
            throw new SurveyAccessDeniedException("Checklist is not accessible.");
    }

    public async Task EnsurePacketManage(int id, CancellationToken ct)
    {
        await using var connection = Connection();
        await connection.OpenAsync(ct);
        var employeeNumber = await CurrentEmployeeNumber(connection, null, ct);
        await RequirePacketAccess(connection, null, id, employeeNumber, true, ct);
    }

    private sealed record AdminRow(int Id, string EmployeeNumber, string Role, string? Region,
        bool IsActive, string CreatedBy, DateTime CreatedDate, string? ModifiedBy, DateTime? ModifiedDate);

    public async Task<object> ReadAdmins(CancellationToken ct)
    {
        await using var connection = Connection();
        await connection.OpenAsync(ct);
        var access = await LoadAccess(connection, null, ct);
        if (!access.IsGlobalAdmin) throw new SurveyAccessDeniedException("Global Admin access is required.");
        var rows = new List<AdminRow>();
        await using (var cmd = new SqlCommand("""
            SELECT ID, EmployeeNumber, [Role], Region, IsActive, CreatedBy, CreatedDate, ModifiedBy, ModifiedDate
            FROM dbo.Survey_FieldPacketAdmins
            WHERE EXISTS (SELECT 1 FROM dbo.Survey_FieldPacketAdmins
                          WHERE EmployeeNumber = @EmployeeNumber AND [Role] = 'GlobalAdmin' AND IsActive = 1)
            ORDER BY IsActive DESC, [Role], EmployeeNumber, Region
            """, connection))
        {
            AddEmployeeParameter(cmd, access.EmployeeNumber);
            await using var reader = await cmd.ExecuteReaderAsync(ct);
            while (await reader.ReadAsync(ct))
                rows.Add(new AdminRow(reader.GetInt32(0), DbString(reader, 1)!, DbString(reader, 2)!,
                    DbString(reader, 3), reader.GetBoolean(4), DbString(reader, 5)!,
                    DateTime.SpecifyKind(reader.GetDateTime(6), DateTimeKind.Utc), DbString(reader, 7),
                    reader.IsDBNull(8) ? null : DateTime.SpecifyKind(reader.GetDateTime(8), DateTimeKind.Utc)));
        }
        var people = await EmployeeDirectory(connection, rows.Select(row => row.EmployeeNumber), ct);
        return rows.Select(row => new
        {
            row.Id, row.EmployeeNumber, row.Role, row.Region, row.IsActive, row.CreatedBy,
            row.CreatedDate, row.ModifiedBy, row.ModifiedDate,
            displayName = Person(row.EmployeeNumber, people)?.DisplayName ?? row.EmployeeNumber
        }).ToArray();
    }

    public async Task<object> SaveAdmin(int? id, SurveyAdminWrite input, CancellationToken ct)
    {
        var employee = input.EmployeeNumber?.Trim();
        var role = input.Role?.Trim();
        var region = string.IsNullOrWhiteSpace(input.Region) ? null : input.Region.Trim().ToUpperInvariant();
        if (id is <= 0 || string.IsNullOrWhiteSpace(employee) || employee.Length > 50)
            throw new ArgumentException("A valid employee number is required.");
        if (role is not ("GlobalAdmin" or "RegionAdmin"))
            throw new ArgumentException("Select Global Admin or Region Admin.");
        if (role == "GlobalAdmin" && region is not null ||
            role == "RegionAdmin" && region is not ("TXH" or "TXN" or "TXC" or "SE"))
            throw new ArgumentException("Global Admins have no region; Regional Admins require a valid region.");

        await using var connection = Connection();
        await connection.OpenAsync(ct);
        var actor = await CurrentEmployeeNumber(connection, null, ct);
        // Check before acquiring an exclusive lock, and recheck inside the
        // transaction. Serialize admin changes to protect the final Global Admin.
        if (!(await LoadAccess(connection, null, ct, actor)).IsGlobalAdmin)
            throw new SurveyAccessDeniedException("Global Admin access is required.");
        await using var tx = (SqlTransaction)await connection.BeginTransactionAsync(IsolationLevel.Serializable, ct);
        await using (var lockCommand = new SqlCommand(
            "SELECT COUNT_BIG(*) FROM dbo.Survey_FieldPacketAdmins WITH (TABLOCKX, HOLDLOCK)", connection, tx))
            await lockCommand.ExecuteScalarAsync(ct);
        if (!(await LoadAccess(connection, tx, ct, actor)).IsGlobalAdmin)
            throw new SurveyAccessDeniedException("Global Admin access is required.");

        if (input.IsActive)
        {
            await using var check = new SqlCommand("""
                SELECT TOP (1) employmentStatus
                FROM ukg.Employee
                WHERE LTRIM(RTRIM(CONVERT(nvarchar(50), [number]))) = @Target
                ORDER BY snapshotDate DESC
                """, connection, tx);
            check.Parameters.Add("@Target", SqlDbType.NVarChar, 50).Value = employee;
            if (!string.Equals((await check.ExecuteScalarAsync(ct))?.ToString()?.Trim(), "A", StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException("Select an active BGE employee.");
        }

        int? matchingId;
        await using (var duplicate = new SqlCommand("""
            SELECT ID FROM dbo.Survey_FieldPacketAdmins
            WHERE EmployeeNumber = @Target AND [Role] = @Role
              AND (Region = @Region OR (Region IS NULL AND @Region IS NULL))
            """, connection, tx))
        {
            duplicate.Parameters.Add("@Target", SqlDbType.VarChar, 50).Value = employee;
            duplicate.Parameters.Add("@Role", SqlDbType.VarChar, 20).Value = role;
            duplicate.Parameters.Add("@Region", SqlDbType.VarChar, 50).Value = Db(region);
            var match = await duplicate.ExecuteScalarAsync(ct);
            matchingId = match is null ? null : Convert.ToInt32(match);
        }
        if (id.HasValue && matchingId.HasValue && matchingId != id)
            throw new SurveyAdminConflictException("This assignment already exists. Edit that assignment instead.");
        // Add reactivates a previously inactive identical assignment rather
        // than creating a duplicate. Updating cannot transfer an assignment
        // to another employee; deactivate and create a new assignment instead.
        var targetId = id ?? matchingId;

        // Protect the last active Global Admin before attempting a downgrade
        // or deactivation. The exclusive table lock above makes this check
        // safe even when two administrators try to revoke access concurrently.
        if (targetId.HasValue && (role != "GlobalAdmin" || !input.IsActive))
        {
            await using var protectedAssignment = new SqlCommand("""
                SELECT 1
                FROM dbo.Survey_FieldPacketAdmins AS currentAdmin
                WHERE currentAdmin.ID = @ID
                  AND currentAdmin.[Role] = 'GlobalAdmin'
                  AND currentAdmin.IsActive = 1
                  AND NOT EXISTS (
                      SELECT 1 FROM dbo.Survey_FieldPacketAdmins AS otherAdmin
                      WHERE otherAdmin.[Role] = 'GlobalAdmin'
                        AND otherAdmin.IsActive = 1
                        AND otherAdmin.EmployeeNumber <> currentAdmin.EmployeeNumber
                  )
                """, connection, tx);
            protectedAssignment.Parameters.Add("@ID", SqlDbType.Int).Value = targetId.Value;
            if (await protectedAssignment.ExecuteScalarAsync(ct) is not null)
                throw new SurveyAdminConflictException(
                    "The last active Global Admin cannot be deactivated or changed to another role. " +
                    "Add or activate another Global Admin first.");
        }

        await using var save = new SqlCommand(targetId.HasValue ? """
            UPDATE dbo.Survey_FieldPacketAdmins
            SET [Role] = @Role, Region = @Region, IsActive = @Active,
                ModifiedBy = @Actor, ModifiedDate = SYSUTCDATETIME()
            WHERE ID = @ID AND EmployeeNumber = @Target;
            SELECT @@ROWCOUNT;
            """ : """
            INSERT INTO dbo.Survey_FieldPacketAdmins
                (EmployeeNumber, [Role], Region, IsActive, CreatedBy, CreatedDate)
            VALUES (@Target, @Role, @Region, @Active, @Actor, SYSUTCDATETIME());
            SELECT CONVERT(int, SCOPE_IDENTITY());
            """, connection, tx);
        save.Parameters.Add("@Target", SqlDbType.VarChar, 50).Value = employee;
        save.Parameters.Add("@Role", SqlDbType.VarChar, 20).Value = role;
        save.Parameters.Add("@Region", SqlDbType.VarChar, 50).Value = Db(region);
        save.Parameters.Add("@Active", SqlDbType.Bit).Value = input.IsActive;
        save.Parameters.Add("@Actor", SqlDbType.VarChar, 50).Value = actor;
        if (targetId.HasValue) save.Parameters.Add("@ID", SqlDbType.Int).Value = targetId.Value;
        var result = Convert.ToInt32(await save.ExecuteScalarAsync(ct));
        if (targetId.HasValue && result != 1)
            throw new SurveyAdminConflictException("The assignment no longer exists or its employee was changed.");

        await using var remaining = new SqlCommand("""
            SELECT COUNT(*) FROM dbo.Survey_FieldPacketAdmins
            WHERE [Role] = 'GlobalAdmin' AND IsActive = 1
            """, connection, tx);
        if (Convert.ToInt32(await remaining.ExecuteScalarAsync(ct)) < 1)
            throw new SurveyAdminConflictException("At least one active Global Admin must remain. Add or activate another Global Admin first.");
        await tx.CommitAsync(ct);
        return new { id = targetId ?? result, saved = true };
    }
}
