using Microsoft.AspNetCore.Mvc;
using DriveWriteback.Functions;
using DriveWriteback.Graph.Tests.TestSupport;
using DriveWriteback.OAuth;

namespace DriveWriteback.Graph.Tests.Functions;

[TestFixture]
[Category("Unit")]
public class OAuthMetadataFunctionsTests
{
    private static readonly OAuthProxyOptions Options = new(
        "tenant-id",
        InjectionEnabled: false,
        RefreshScope: null,
        PublicBaseUrl: "https://drive.example.com",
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

        Assert.That((result?.Value as AuthorizationServerMetadata)?.Issuer, Is.EqualTo("https://drive.example.com"));
    }

    [Test]
    public void Protected_resource_documents_name_the_path_they_describe()
    {
        var functions = CreateFunctions(Options);

        var root = functions.GetProtectedResource(null!) as JsonResult;
        var mcp = functions.GetMcpProtectedResource(null!) as JsonResult;

        Assert.Multiple(() =>
        {
            Assert.That((root?.Value as ProtectedResourceMetadata)?.Resource, Is.EqualTo("https://drive.example.com"));
            Assert.That(
                (mcp?.Value as ProtectedResourceMetadata)?.Resource,
                Is.EqualTo("https://drive.example.com/runtime/webhooks/mcp"));
        });
    }
}
