using System.Text.RegularExpressions;
using Microsoft.Data.SqlClient;

// Log allowlisted diagnostic facts, never raw exception messages, request
// content, tokens, SQL statements/parameters, or signed dependency URLs.
internal static class DiagnosticLog
{
    private sealed record RequestContext(string CorrelationId, string Route);
    private static readonly AsyncLocal<RequestContext?> Current = new();
    private sealed class RestoreContext(RequestContext? previous) : IDisposable
    {
        public void Dispose() => Current.Value = previous;
    }
    public static IDisposable BeginRequest(string correlationId, string route)
    {
        var previous = Current.Value;
        Current.Value = new RequestContext(correlationId, route);
        return new RestoreContext(previous);
    }
    public static string CorrelationId => Current.Value?.CorrelationId ?? "startup/background";

    private static readonly string[] RequiredSettings =
    [
        "AzureAd:TenantId", "AzureAd:ClientId", "Graph:TenantId", "Graph:ClientId",
        "Graph:ClientSecret", "ProjectSql:Server", "ProjectSql:Database",
        "bgeazrpowerapps:Username", "bgeazrpowerapps:Password", "SharePoint:Hostname",
        "SharePoint:SitePath", "KeyVault:Uri", "ApprovalWorkflow:TriggerUrl"
    ];

    public static void ConfigurationSummary(ILogger logger, IConfiguration config)
    {
        foreach (var key in RequiredSettings)
        {
            var value = config[key];
            var state = string.IsNullOrWhiteSpace(value) ? "missing" :
                value.StartsWith("@Microsoft.KeyVault(", StringComparison.OrdinalIgnoreCase) ?
                "unresolved Key Vault reference" : "present";
            // A missing approval URL is acceptable when the workflow is disabled.
            var optional = key == "ApprovalWorkflow:TriggerUrl" &&
                !config.GetValue<bool>("ApprovalWorkflow:Enabled");
            var level = state == "present" || optional ? LogLevel.Information : LogLevel.Warning;
            logger.Log(level, "Startup setting {ConfigurationKey}: {ConfigurationState}", key, state);
        }
        logger.LogInformation("Approval workflow enabled: {ApprovalEnabled}",
            config.GetValue<bool>("ApprovalWorkflow:Enabled"));
    }

    public static string? ProviderCode(string? value) =>
        value is not null && Regex.IsMatch(value, @"\A[A-Za-z][A-Za-z0-9_.-]{0,63}\z")
            ? value : null;

    public static void Failure(ILogger logger, string operation, Exception exception)
    {
        var types = new List<string>();
        var aadCodes = new HashSet<string>(StringComparer.Ordinal);
        var keys = new HashSet<string>(StringComparer.Ordinal);
        int? sqlNumber = null, sqlState = null, status = null;
        string? sqlConnectionId = null;
        string? configurationHint = null;
        for (Exception? current = exception; current is not null && types.Count < 8; current = current.InnerException)
        {
            types.Add(current.GetType().Name);
            foreach (Match match in Regex.Matches(current.Message, @"\bAADSTS[0-9]{5,8}\b"))
                aadCodes.Add(match.Value);
            foreach (var key in RequiredSettings)
                if (current.Message.Contains(key, StringComparison.OrdinalIgnoreCase))
                    keys.Add(key);
            if (current is SqlException sql)
            {
                sqlNumber = sql.Number;
                sqlState = sql.State;
                sqlConnectionId = sql.ClientConnectionId.ToString();
            }
            if (current is HttpRequestException http && http.StatusCode is { } code)
                status = (int)code;
            if (current is Azure.RequestFailedException azure)
                status = azure.Status;
            if (current.Message.Contains("missing the Number column PhaseID", StringComparison.OrdinalIgnoreCase))
                configurationHint = "Missing numeric PhaseID column";
            else if (current.Message.Contains("PhaseID must be a Number column", StringComparison.OrdinalIgnoreCase))
                configurationHint = "PhaseID column type is not Number";
            else if (current.Message.Contains("document library", StringComparison.OrdinalIgnoreCase) &&
                     current.Message.Contains("was not found", StringComparison.OrdinalIgnoreCase))
                configurationHint = "Configured document library not found";
        }
        logger.LogError("Operation {OperationName} failed; exception {ExceptionTypes}; identity codes {IdentityCodes}; " +
            "SQL number {SqlNumber}, state {SqlState}, connection {SqlConnectionId}; dependency HTTP {DependencyStatus}; " +
            "configuration keys {ConfigurationKeys}; hint {ConfigurationHint}; source {SourceMethod}; route {Route}; reference {CorrelationId}",
            operation, string.Join(" -> ", types),
            aadCodes.Count == 0 ? "none" : string.Join(",", aadCodes), sqlNumber, sqlState, sqlConnectionId,
            status, keys.Count == 0 ? "none" : string.Join(",", keys), configurationHint,
            exception.TargetSite?.Name ?? "unknown", Current.Value?.Route ?? "none", CorrelationId);
    }
}
