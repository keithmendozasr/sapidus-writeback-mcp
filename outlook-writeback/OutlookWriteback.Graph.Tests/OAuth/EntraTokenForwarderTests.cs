using System.Net;
using System.Net.Http.Headers;
using System.Text;
using OutlookWriteback.Graph.Tests.TestSupport;
using OutlookWriteback.OAuth;

namespace OutlookWriteback.Graph.Tests.OAuth;

[TestFixture]
[Category("Unit")]
public class EntraTokenForwarderTests
{
    private static readonly Dictionary<string, string> Fields = new()
    {
        ["grant_type"] = "refresh_token",
        ["scope"] = "https://outlook.example.com/access_as_user offline_access",
        ["client_secret"] = "a+b&c=d",
    };

    private static EntraTokenForwarder CreateForwarder(StubHttpMessageHandler handler) => new(new HttpClient(handler), "tenant-id");
}
