using System.Net.Http.Headers;
using System.Net.Http.Json;
using System.Text.Json;
using Azure.Core;
using Azure.Identity;

// Called ONLY by the API, never the SPA. The flow URL is loaded from Key Vault,
// and the flow trigger should allow only this application's service principal.
// The Response action in the flow must precede any long-running approval wait.
sealed class SurveyApprovalWorkflow(
    IConfiguration config,
    IHttpClientFactory httpFactory,
    ILogger<SurveyApprovalWorkflow> logger)
{
    public bool Enabled =>
        config.GetValue<bool>("ApprovalWorkflow:Enabled") &&
        !string.IsNullOrWhiteSpace(config["ApprovalWorkflow:TriggerUrl"]);

    public async Task TriggerAsync(int checklistId, string? region, Guid dispatchId, string eventType, CancellationToken ct)
    {
        if (!Enabled)
            throw new InvalidOperationException("Power Automate approval workflow is not configured.");

        var triggerUrl = config["ApprovalWorkflow:TriggerUrl"]!;
        if (!Uri.TryCreate(triggerUrl, UriKind.Absolute, out var uri) ||
            uri.Scheme != Uri.UriSchemeHttps || uri.UserInfo.Length > 0)
            throw new InvalidOperationException("ApprovalWorkflow:TriggerUrl must be a valid HTTPS flow trigger URL.");

        var tenantId = Required("Graph:TenantId");
        var clientId = Required("Graph:ClientId");
        var secret = Required("Graph:ClientSecret");

        logger.LogInformation("Starting approval handoff for checklist {ChecklistId}, dispatch {DispatchId}", checklistId, dispatchId);
        var credential = new ClientSecretCredential(tenantId, clientId, secret);
        // The Flow audience MUST include the trailing slash. Per the Microsoft
        // identity platform scope syntax, that requires // before .default.
        // A scope without the double slash returns a token for the wrong aud,
        // which the Entra-protected HTTP trigger rejects with HTTP 403.
        AccessToken token;
        try
        {
            token = await credential.GetTokenAsync(
                new TokenRequestContext(["https://service.flow.microsoft.com//.default"]), ct);
        }
        catch (Exception ex) when (ex is not OperationCanceledException || !ct.IsCancellationRequested)
        {
            DiagnosticLog.Failure(logger, "Acquire Power Automate access token", ex);
            throw;
        }

        using var request = new HttpRequestMessage(HttpMethod.Post, uri);
        request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token.Token);
        request.Content = JsonContent.Create(new
        {
            eventType,
            checklistId,
            region,
            dispatchId
        });
        using var client = httpFactory.CreateClient("approvalFlow");
        using var response = await client.SendAsync(request, HttpCompletionOption.ResponseHeadersRead, ct);
        if (!response.IsSuccessStatusCode)
        {
            // Log only the provider's error code. Never log authorization
            // headers, access tokens, or the signed Flow trigger URL.
            string? errorCode = null;
            try
            {
                var errorBody = await response.Content.ReadAsStringAsync(ct);
                using var json = JsonDocument.Parse(errorBody);
                if (json.RootElement.TryGetProperty("error", out var error) &&
                    error.TryGetProperty("code", out var code) &&
                    code.ValueKind == JsonValueKind.String)
                    errorCode = DiagnosticLog.ProviderCode(code.GetString());
            }
            catch (JsonException) { /* Some failures have non-JSON bodies. */ }
            logger.LogError(
                "Approval flow rejected checklist {ChecklistId}, status {HttpStatus}, error code {ErrorCode}",
                checklistId, (int)response.StatusCode, errorCode ?? "not supplied");
            throw new HttpRequestException(
                $"Power Automate did not accept the approval request (HTTP {(int)response.StatusCode}; " +
                $"code: {errorCode ?? "not supplied"}).",
                null, response.StatusCode);
        }

        logger.LogInformation("Approval flow accepted checklist {ChecklistId} dispatch {DispatchId}",
            checklistId, dispatchId);
    }

    private string Required(string name) =>
        !string.IsNullOrWhiteSpace(config[name])
            ? config[name]!
            : throw new InvalidOperationException(
                $"Approval workflow needs the server-side Key Vault configuration '{name}'.");
}
