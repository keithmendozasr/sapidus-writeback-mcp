using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.Mvc;
using Microsoft.AspNetCore.WebUtilities;
using Microsoft.Azure.Functions.Worker;
using Microsoft.Extensions.Logging;
using OutlookWriteback.OAuth;
using Sapidus.Writeback.Shared.OAuth;

namespace OutlookWriteback.Functions;

/// <summary>
/// Token endpoint for the connector app. Easy Auth does not check this path at all, so nothing about
/// the caller is trusted, including any Authorization: Bearer header it sends.
/// </summary>
public sealed partial class OAuthTokenFunction(
    OAuthProxyOptions options,
    EntraTokenForwarder forwarder,
    ILogger<OAuthTokenFunction> logger)
{
    private const int MaxBodyBytes = 64 * 1024;

    [Function(nameof(OAuthTokenFunction))]
    public async Task<IActionResult> RunAsync(
        [HttpTrigger(AuthorizationLevel.Anonymous, "post", Route = "oauth/token")] HttpRequest request)
    {
        if (options.ConnectorClientId is not { } allowedClientId)
        {
            logger.LogError("oauth_token: OUTLOOK_WRITEBACK_CONNECTOR_CLIENT_ID is not set; refusing all token requests.");

            return OAuthError(503, "temporarily_unavailable");
        }

        var (parameters, unreadableReason) = await ReadFormAsync(request);

        if (parameters is null)
        {
            return Refuse(new TokenRequestDecision.Refuse(400, "invalid_request", unreadableReason!), grantType: null);
        }

        var grantType = parameters.FirstOrDefault(p => p.Key.Equals("grant_type", StringComparison.OrdinalIgnoreCase)).Value;
        var basicCredentials = GetBasicCredentials(request);
        var basicClientId = basicCredentials is null ? null : DecodeClientId(basicCredentials);

        if (basicCredentials is not null && basicClientId is null)
        {
            request.HttpContext.Response.Headers.WWWAuthenticate = "Basic";

            return Refuse(new TokenRequestDecision.Refuse(401, "invalid_client", "malformed-basic-credentials"), grantType);
        }

        var decision = TokenRequestRules.Evaluate(
            parameters,
            basicClientId,
            allowedClientId,
            options.InjectionEnabled ? options.RefreshScope : null);

        if (decision is TokenRequestDecision.Refuse refusal)
        {
            if (refusal.StatusCode == 401 && basicCredentials is not null)
            {
                request.HttpContext.Response.Headers.WWWAuthenticate = "Basic";
            }

            return Refuse(refusal, grantType);
        }

        if (options.InjectionEnabled && options.RefreshScope is null)
        {
            logger.LogError("oauth_token: OUTLOOK_WRITEBACK_REFRESH_SCOPE is not set; forwarding without adding a scope.");
        }

        return await ForwardAsync(
            request.HttpContext.Response,
            (TokenRequestDecision.Forward)decision,
            basicCredentials,
            parameters,
            grantType);
    }

    private async Task<IActionResult> ForwardAsync(
        HttpResponse httpResponse,
        TokenRequestDecision.Forward decision,
        AuthenticationHeaderValue? basicCredentials,
        List<KeyValuePair<string, string>> parameters,
        string? grantType)
    {
        var result = await forwarder.ForwardAsync(decision.Fields, basicCredentials);

        if (result is EntraTokenResult.Unreachable unreachable)
        {
            logger.LogWarning(
                "oauth_token: outcome=upstream-unavailable reason={Reason} grant={Grant} scope-present={ScopePresent} resource-present={ResourcePresent} rewritten={Rewritten}",
                unreachable.Reason,
                LoggableGrant(grantType),
                HasValue(parameters, "scope"),
                HasValue(parameters, "resource"),
                decision.Rewritten);

            return OAuthError(503, "temporarily_unavailable");
        }

        var response = ((EntraTokenResult.Responded)result).Response;

        logger.LogInformation(
            "oauth_token: outcome=forwarded grant={Grant} scope-present={ScopePresent} resource-present={ResourcePresent} rewritten={Rewritten} status={Status} error={Error}",
            LoggableGrant(grantType),
            HasValue(parameters, "scope"),
            HasValue(parameters, "resource"),
            decision.Rewritten,
            response.StatusCode,
            response.StatusCode < 400 ? "none" : ExtractErrorCode(response.Body));

        foreach (var (name, value) in response.Headers)
        {
            httpResponse.Headers[name] = value;
        }

        return new ContentResult
        {
            StatusCode = response.StatusCode,
            Content = response.Body,
            ContentType = response.Headers.GetValueOrDefault("Content-Type"),
        };
    }

    private ContentResult Refuse(TokenRequestDecision.Refuse refusal, string? grantType)
    {
        logger.LogInformation(
            "oauth_token: outcome=refused reason={Reason} grant={Grant}",
            refusal.Reason,
            LoggableGrant(grantType));

        return OAuthError(refusal.StatusCode, refusal.Error);
    }

    private static async Task<(List<KeyValuePair<string, string>>? Parameters, string? UnreadableReason)> ReadFormAsync(HttpRequest request)
    {
        var isForm = MediaTypeHeaderValue.TryParse(request.ContentType, out var contentType)
            && string.Equals(contentType.MediaType, "application/x-www-form-urlencoded", StringComparison.OrdinalIgnoreCase);

        if (!isForm)
        {
            return (null, "wrong-content-type");
        }

        var buffer = new byte[MaxBodyBytes + 1];
        var length = await request.Body.ReadAtLeastAsync(buffer, buffer.Length, throwOnEndOfStream: false);

        if (length > MaxBodyBytes)
        {
            return (null, "body-too-large");
        }

        try
        {
            using var reader = new FormReader(Encoding.UTF8.GetString(buffer, 0, length));

            var parameters = reader.ReadForm()
                .SelectMany(field => field.Value.Select(value => KeyValuePair.Create(field.Key, value ?? "")))
                .ToList();

            return (parameters, null);
        }
        catch (InvalidDataException)
        {
            return (null, "malformed-form");
        }
    }

    private static AuthenticationHeaderValue? GetBasicCredentials(HttpRequest request) =>
        AuthenticationHeaderValue.TryParse(request.Headers.Authorization.ToString(), out var header)
            && header.Scheme.Equals("Basic", StringComparison.OrdinalIgnoreCase)
            ? header
            : null;

    private static string? DecodeClientId(AuthenticationHeaderValue basicCredentials)
    {
        try
        {
            var decoded = Encoding.UTF8.GetString(Convert.FromBase64String(basicCredentials.Parameter ?? ""));
            var separator = decoded.IndexOf(':');

            // RFC 6749 §2.3.1 form-encodes the client ID before it goes into the Basic header.
            return separator > 0 ? System.Net.WebUtility.UrlDecode(decoded[..separator]) : null;
        }
        catch (FormatException)
        {
            return null;
        }
    }

    private static bool HasValue(List<KeyValuePair<string, string>> parameters, string name) =>
        parameters.Any(p => p.Key.Equals(name, StringComparison.OrdinalIgnoreCase) && !string.IsNullOrWhiteSpace(p.Value));

    private static string LoggableGrant(string? grantType) =>
        TokenRequestRules.IsAllowedGrant(grantType) ? grantType! : "other";

    private static string ExtractErrorCode(string body)
    {
        try
        {
            using var document = JsonDocument.Parse(body);

            return document.RootElement.ValueKind == JsonValueKind.Object
                && document.RootElement.TryGetProperty("error", out var error)
                && error.ValueKind == JsonValueKind.String
                && ErrorCodePattern().IsMatch(error.GetString()!)
                ? error.GetString()!
                : "unrecognized";
        }
        catch (JsonException)
        {
            return "unrecognized";
        }
    }

    private static ContentResult OAuthError(int statusCode, string error) =>
        new()
        {
            StatusCode = statusCode,
            Content = JsonSerializer.Serialize(new { error }),
            ContentType = "application/json",
        };

    [GeneratedRegex(@"\A[a-z_]{1,64}\z")]
    private static partial Regex ErrorCodePattern();
}
