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
}
