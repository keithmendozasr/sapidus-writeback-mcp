namespace DriveWriteback.OAuth;

public abstract record TokenRequestDecision
{
    private TokenRequestDecision()
    {
    }

    public sealed record Forward(IReadOnlyDictionary<string, string> Fields, bool Rewritten) : TokenRequestDecision;

    public sealed record Refuse(int StatusCode, string Error, string Reason) : TokenRequestDecision;
}

/// <summary>
/// Decides whether an anonymous token request may be relayed to the identity provider, and adds a
/// scope to a refresh that lacks one. Holds no server identity, so it can move to shared/ unchanged.
/// </summary>
public static class TokenRequestRules
{
    public const string AuthorizationCodeGrant = "authorization_code";
    public const string RefreshTokenGrant = "refresh_token";

    public static bool IsAllowedGrant(string? grantType) => grantType is AuthorizationCodeGrant or RefreshTokenGrant;

    public static TokenRequestDecision Evaluate(
        IEnumerable<KeyValuePair<string, string>> parameters,
        string? basicClientId,
        string allowedClientId,
        string? scopeToInject)
    {
        // Case-insensitive so a case variant can't slip a second value past these checks.
        var fields = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

        foreach (var (name, value) in parameters)
        {
            if (!fields.TryAdd(name, value))
            {
                return new TokenRequestDecision.Refuse(400, "invalid_request", "repeated-parameter");
            }
        }

        var grantType = fields.GetValueOrDefault("grant_type");

        if (!IsAllowedGrant(grantType))
        {
            return new TokenRequestDecision.Refuse(400, "unsupported_grant_type", "grant-not-allowed");
        }

        if (!IsAllowedClient(fields.GetValueOrDefault("client_id"), basicClientId, allowedClientId))
        {
            return new TokenRequestDecision.Refuse(401, "invalid_client", "client-not-allowed");
        }

        var needsScope = grantType == RefreshTokenGrant && string.IsNullOrWhiteSpace(fields.GetValueOrDefault("scope"));

        if (!needsScope || scopeToInject is null)
        {
            return new TokenRequestDecision.Forward(fields, Rewritten: false);
        }

        fields.Remove("scope");
        fields.Add("scope", scopeToInject);

        return new TokenRequestDecision.Forward(fields, Rewritten: true);
    }

    private static bool IsAllowedClient(string? bodyClientId, string? basicClientId, string allowedClientId)
    {
        string?[] presented = [bodyClientId, basicClientId];
        var present = presented.Where(id => id is not null).ToList();

        return present.Count > 0 && present.All(id => string.Equals(id, allowedClientId, StringComparison.OrdinalIgnoreCase));
    }
}
