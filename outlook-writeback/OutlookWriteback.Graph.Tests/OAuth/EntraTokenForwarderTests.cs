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

    [Test]
    public async Task ForwardAsync_returns_status_body_and_only_the_relayed_headers()
    {
        var handler = new StubHttpMessageHandler(_ =>
        {
            var response = new HttpResponseMessage(HttpStatusCode.TooManyRequests)
            {
                Content = new StringContent("""{"error":"temporarily_unavailable"}""", Encoding.UTF8, "application/json"),
            };

            response.Headers.TryAddWithoutValidation("Cache-Control", "no-store, no-cache");
            response.Headers.TryAddWithoutValidation("Pragma", "no-cache");
            response.Headers.TryAddWithoutValidation("Retry-After", "7");
            response.Headers.TryAddWithoutValidation("WWW-Authenticate", "Basic");
            response.Headers.TryAddWithoutValidation("Set-Cookie", "fpc=x");

            return Task.FromResult(response);
        });

        var result = await CreateForwarder(handler).ForwardAsync(Fields, basicCredentials: null);
        var response = ((EntraTokenResult.Responded)result).Response;

        Assert.Multiple(() =>
        {
            Assert.That(response.StatusCode, Is.EqualTo(429));
            Assert.That(response.Body, Is.EqualTo("""{"error":"temporarily_unavailable"}"""));
            Assert.That(
                response.Headers.Keys,
                Is.EquivalentTo(new[] { "Content-Type", "Cache-Control", "Pragma", "Retry-After", "WWW-Authenticate" }));
            Assert.That(response.Headers["Cache-Control"], Does.Contain("no-store"));
        });
    }

    private static readonly TestCaseData<Exception, string>[] UnreachableCases =
    [
        new(new TaskCanceledException(), "Timeout"),
        new(new HttpRequestException(HttpRequestError.NameResolutionError), "NameResolutionError"),
        new(new HttpRequestException(HttpRequestError.SecureConnectionError), "SecureConnectionError"),
    ];

    [TestCaseSource(nameof(UnreachableCases))]
    public async Task ForwardAsync_reports_why_entra_is_unreachable_after_one_attempt(Exception failure, string expectedReason)
    {
        var attempts = 0;
        var handler = new StubHttpMessageHandler(_ =>
        {
            attempts++;

            throw failure;
        });

        var result = await CreateForwarder(handler).ForwardAsync(Fields, basicCredentials: null);

        Assert.Multiple(() =>
        {
            Assert.That(result, Is.EqualTo(new EntraTokenResult.Unreachable(expectedReason)));
            Assert.That(attempts, Is.EqualTo(1));
        });
    }

    [Test]
    public void CreateHttpClient_times_out_after_15_seconds()
    {
        using var client = EntraTokenForwarder.CreateHttpClient();

        Assert.That(client.Timeout, Is.EqualTo(TimeSpan.FromSeconds(15)));
    }
}
