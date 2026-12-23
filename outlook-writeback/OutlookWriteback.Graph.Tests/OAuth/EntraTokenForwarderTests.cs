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

    [Test]
    public async Task ForwardAsync_posts_the_fields_to_the_tenant_token_endpoint()
    {
        string? form = null;
        var handler = new StubHttpMessageHandler(async request =>
        {
            form = await request.Content!.ReadAsStringAsync();

            return new HttpResponseMessage(HttpStatusCode.OK);
        });

        await CreateForwarder(handler).ForwardAsync(Fields, basicCredentials: null);

        Assert.Multiple(() =>
        {
            Assert.That(handler.LastRequest!.Method, Is.EqualTo(HttpMethod.Post));
            Assert.That(
                handler.LastRequest.RequestUri!.ToString(),
                Is.EqualTo("https://login.microsoftonline.com/tenant-id/oauth2/v2.0/token"));
            Assert.That(handler.LastRequest.Headers.Authorization, Is.Null);
            Assert.That(form, Does.Contain("client_secret=a%2Bb%26c%3Dd"));
            Assert.That(form, Does.Contain("access_as_user+offline_access"));
        });
    }

    [Test]
    public async Task ForwardAsync_sends_basic_credentials_when_given()
    {
        var handler = new StubHttpMessageHandler(_ => Task.FromResult(new HttpResponseMessage(HttpStatusCode.OK)));

        await CreateForwarder(handler).ForwardAsync(Fields, new AuthenticationHeaderValue("Basic", "abc"));

        Assert.That(handler.LastRequest!.Headers.Authorization!.ToString(), Is.EqualTo("Basic abc"));
    }
}
