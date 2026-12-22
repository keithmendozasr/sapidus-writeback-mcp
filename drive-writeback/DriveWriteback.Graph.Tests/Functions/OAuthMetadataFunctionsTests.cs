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
}
