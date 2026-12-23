using System.Text.Json.Serialization;
using Sapidus.Writeback.Shared.OAuth;

namespace DriveWriteback.OAuth;

public sealed record AuthorizationServerMetadata(
    [property: JsonPropertyName("issuer")] string Issuer,
    [property: JsonPropertyName("authorization_endpoint")] string AuthorizationEndpoint,
    [property: JsonPropertyName("token_endpoint")] string TokenEndpoint,
    [property: JsonPropertyName("response_types_supported")] IReadOnlyList<string> ResponseTypesSupported,
    [property: JsonPropertyName("grant_types_supported")] IReadOnlyList<string> GrantTypesSupported,
    [property: JsonPropertyName("code_challenge_methods_supported")] IReadOnlyList<string> CodeChallengeMethodsSupported,
    [property: JsonPropertyName("token_endpoint_auth_methods_supported")] IReadOnlyList<string> TokenEndpointAuthMethodsSupported,
    [property: JsonPropertyName("scopes_supported")] IReadOnlyList<string> ScopesSupported);

public sealed record ProtectedResourceMetadata(
    [property: JsonPropertyName("resource")] string Resource,
    [property: JsonPropertyName("authorization_servers")] IReadOnlyList<string> AuthorizationServers,
    [property: JsonPropertyName("scopes_supported")]
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    IReadOnlyList<string>? ScopesSupported);

/// <summary>
/// Builds the RFC 8414 and RFC 9728 documents that name this host as the authorization server while
/// sign-in stays on Entra. Holds no server identity, so it can move to shared/ unchanged.
/// </summary>
public sealed class OAuthMetadataBuilder(string issuer, string tenantId, IReadOnlyList<string> resourceScopes)
{
    public AuthorizationServerMetadata BuildAuthorizationServer() =>
        new(
            Issuer: issuer,
            AuthorizationEndpoint: $"https://login.microsoftonline.com/{Uri.EscapeDataString(tenantId)}/oauth2/v2.0/authorize",
            TokenEndpoint: $"{issuer}/oauth/token",
            ResponseTypesSupported: ["code"],
            GrantTypesSupported: [TokenRequestRules.AuthorizationCodeGrant, TokenRequestRules.RefreshTokenGrant],
            CodeChallengeMethodsSupported: ["S256"],
            TokenEndpointAuthMethodsSupported: ["client_secret_post", "client_secret_basic"],
            ScopesSupported: [.. resourceScopes, "offline_access"]);

    public ProtectedResourceMetadata BuildProtectedResource(string pathSuffix) =>
        new(
            Resource: $"{issuer}{pathSuffix}",
            AuthorizationServers: [issuer],
            ScopesSupported: resourceScopes.Count > 0 ? resourceScopes : null);
}
