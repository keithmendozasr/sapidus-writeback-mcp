using Microsoft.AspNetCore.Mvc;
using OutlookWriteback.Functions;
using OutlookWriteback.Graph.Tests.TestSupport;
using OutlookWriteback.OAuth;
using Sapidus.Writeback.Shared.OAuth;

namespace OutlookWriteback.Graph.Tests.Functions;

[TestFixture]
[Category("Unit")]
public class OAuthMetadataFunctionsTests
{
    private static readonly OAuthProxyOptions Options = new(
        "tenant-id",
        InjectionEnabled: false,
        RefreshScope: null,
        PublicBaseUrl: "https://outlook.example.com",
        ConnectorClientId: null,
        ResourceScopes: ["scope-a"]);

    private readonly RecordingLogger<OAuthMetadataFunctions> _logger = new();

    [SetUp]
    public void SetUp() => _logger.Messages.Clear();

    private OAuthMetadataFunctions CreateFunctions(OAuthProxyOptions options) => new(options, _logger);

    [Test]
    public void GetAuthorizationServer_serves_the_authorization_server_document()
    {
        var result = CreateFunctions(Options).GetAuthorizationServer(null!) as JsonResult;

        Assert.That((result?.Value as AuthorizationServerMetadata)?.Issuer, Is.EqualTo("https://outlook.example.com"));
    }

    [Test]
    public void GetAuthorizationServer_advertises_public_and_confidential_client_auth()
    {
        var result = CreateFunctions(Options).GetAuthorizationServer(null!) as JsonResult;

        Assert.That(
            (result?.Value as AuthorizationServerMetadata)?.TokenEndpointAuthMethodsSupported,
            Is.EqualTo(new[] { "client_secret_post", "client_secret_basic", "none" }));
    }

    [Test]
    public void Protected_resource_documents_name_the_path_they_describe()
    {
        var functions = CreateFunctions(Options);

        var root = functions.GetProtectedResource(null!) as JsonResult;
        var mcp = functions.GetMcpProtectedResource(null!) as JsonResult;

        Assert.Multiple(() =>
        {
            Assert.That((root?.Value as ProtectedResourceMetadata)?.Resource, Is.EqualTo("https://outlook.example.com"));
            Assert.That(
                (mcp?.Value as ProtectedResourceMetadata)?.Resource,
                Is.EqualTo("https://outlook.example.com/runtime/webhooks/mcp"));
        });
    }

    [Test]
    public void Every_document_returns_503_and_logs_an_error_without_a_base_url()
    {
        var functions = CreateFunctions(Options with { PublicBaseUrl = null });

        IActionResult[] results =
            [functions.GetAuthorizationServer(null!), functions.GetProtectedResource(null!), functions.GetMcpProtectedResource(null!)];

        Assert.Multiple(() =>
        {
            Assert.That(results.Select(r => (r as StatusCodeResult)?.StatusCode), Is.All.EqualTo(503));
            Assert.That(_logger.Messages, Has.Count.EqualTo(3).And.All.Contains("OUTLOOK_WRITEBACK_PUBLIC_BASE_URL"));
        });
    }

    [Test]
    public void Missing_resource_scopes_are_logged_but_the_document_is_still_served()
    {
        var result = CreateFunctions(Options with { ResourceScopes = [] }).GetProtectedResource(null!);

        Assert.Multiple(() =>
        {
            Assert.That(result, Is.InstanceOf<JsonResult>());
            Assert.That(_logger.Messages.Single(), Does.Contain("WEBSITE_AUTH_PRM_DEFAULT_WITH_SCOPES is not set"));
        });
    }
}
