namespace OutlookWriteback.OAuth;

/// <summary>
/// Settings for the token proxy. A missing or invalid value loads as null or false instead of
/// throwing, so a proxy misconfiguration can't take the write tools down at startup.
/// </summary>
public sealed record OAuthProxyOptions(
    string TenantId,
    bool InjectionEnabled,
    string? RefreshScope,
    string? PublicBaseUrl,
    string? ConnectorClientId,
    IReadOnlyList<string> ResourceScopes)
{
    public static OAuthProxyOptions Load(string tenantId, Func<string, string?> getSetting) =>
        new(
            tenantId,
            string.Equals(getSetting("OUTLOOK_WRITEBACK_TOKEN_PROXY_ENABLED")?.Trim(), "true", StringComparison.OrdinalIgnoreCase),
            NullIfBlank(getSetting("OUTLOOK_WRITEBACK_REFRESH_SCOPE")),
            ParseBaseUrl(getSetting("OUTLOOK_WRITEBACK_PUBLIC_BASE_URL")),
            NullIfBlank(getSetting("OUTLOOK_WRITEBACK_CONNECTOR_CLIENT_ID")),
            ParseScopes(getSetting("WEBSITE_AUTH_PRM_DEFAULT_WITH_SCOPES")));

    private static string? NullIfBlank(string? value) => string.IsNullOrWhiteSpace(value) ? null : value.Trim();

    private static string? ParseBaseUrl(string? value)
    {
        var isUsable = Uri.TryCreate(value?.Trim(), UriKind.Absolute, out var uri)
            && uri.Scheme == Uri.UriSchemeHttps
            && uri.PathAndQuery == "/"
            && uri.Fragment.Length == 0
            && uri.UserInfo.Length == 0;

        return isUsable ? uri!.GetLeftPart(UriPartial.Authority) : null;
    }

    private static string[] ParseScopes(string? value) =>
        (value ?? "").Split([',', ' '], StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
}
