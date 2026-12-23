using System.Text.Json;
using Sapidus.Writeback.Shared.OAuth;

namespace Sapidus.Writeback.Shared.Tests.OAuth;

[TestFixture]
[Category("Unit")]
public class OAuthMetadataBuilderTests
{
    private const string Issuer = "https://mcp.example.com";
    private const string Scope = "https://mcp.example.com/runtime/webhooks/mcp/access_as_user";

    private static OAuthMetadataBuilder CreateBuilder(params string[] scopes) =>
        new(Issuer, "tenant-id", scopes, ["client_secret_post", "client_secret_basic"]);

    private static JsonElement ToJson<T>(T document) => JsonSerializer.SerializeToElement(document);

    private static string[] Strings(JsonElement document, string name) =>
        document.GetProperty(name).EnumerateArray().Select(e => e.GetString()!).ToArray();

    [Test]
    public void BuildAuthorizationServer_names_this_host_for_tokens_and_entra_for_sign_in()
    {
        var json = ToJson(CreateBuilder(Scope).BuildAuthorizationServer());

        Assert.Multiple(() =>
        {
            Assert.That(json.GetProperty("issuer").GetString(), Is.EqualTo(Issuer));
            Assert.That(json.GetProperty("token_endpoint").GetString(), Is.EqualTo($"{Issuer}/oauth/token"));
            Assert.That(
                json.GetProperty("authorization_endpoint").GetString(),
                Is.EqualTo("https://login.microsoftonline.com/tenant-id/oauth2/v2.0/authorize"));
            Assert.That(json.TryGetProperty("registration_endpoint", out _), Is.False);
        });
    }

    [Test]
    public void BuildAuthorizationServer_lists_the_supported_capabilities()
    {
        var json = ToJson(CreateBuilder(Scope).BuildAuthorizationServer());

        Assert.Multiple(() =>
        {
            Assert.That(Strings(json, "response_types_supported"), Is.EqualTo(new[] { "code" }));
            Assert.That(Strings(json, "grant_types_supported"), Is.EqualTo(new[] { "authorization_code", "refresh_token" }));
            Assert.That(Strings(json, "code_challenge_methods_supported"), Is.EqualTo(new[] { "S256" }));
            Assert.That(
                Strings(json, "token_endpoint_auth_methods_supported"),
                Is.EqualTo(new[] { "client_secret_post", "client_secret_basic" }));
            Assert.That(Strings(json, "scopes_supported"), Is.EqualTo(new[] { Scope, "offline_access" }));
        });
    }

    [TestCase("client_secret_post")]
    [TestCase("client_secret_post", "client_secret_basic", "none")]
    public void BuildAuthorizationServer_advertises_exactly_the_auth_methods_it_is_given(params string[] authMethods)
    {
        var json = ToJson(new OAuthMetadataBuilder(Issuer, "tenant-id", [Scope], authMethods).BuildAuthorizationServer());

        Assert.That(Strings(json, "token_endpoint_auth_methods_supported"), Is.EqualTo(authMethods));
    }

    [TestCase("")]
    [TestCase("/runtime/webhooks/mcp")]
    public void BuildProtectedResource_appends_the_path_suffix_and_names_this_host_as_authorization_server(string pathSuffix)
    {
        var json = ToJson(CreateBuilder(Scope).BuildProtectedResource(pathSuffix));

        Assert.Multiple(() =>
        {
            Assert.That(json.GetProperty("resource").GetString(), Is.EqualTo(Issuer + pathSuffix));
            Assert.That(Strings(json, "authorization_servers"), Is.EqualTo(new[] { Issuer }));
            Assert.That(Strings(json, "scopes_supported"), Is.EqualTo(new[] { Scope }));
        });
    }

    [Test]
    public void BuildProtectedResource_omits_scopes_supported_when_no_scope_is_known()
    {
        var json = ToJson(CreateBuilder().BuildProtectedResource(""));

        Assert.That(json.TryGetProperty("scopes_supported", out _), Is.False);
    }
}
