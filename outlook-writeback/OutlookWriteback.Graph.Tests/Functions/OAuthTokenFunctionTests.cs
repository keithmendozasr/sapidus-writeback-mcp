using System.Net;
using System.Text;
using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.Mvc;
using Microsoft.Extensions.Logging;
using OutlookWriteback.Functions;
using OutlookWriteback.Graph.Tests.TestSupport;
using OutlookWriteback.OAuth;

namespace OutlookWriteback.Graph.Tests.Functions;

[TestFixture]
[Category("Unit")]
public class OAuthTokenFunctionTests
{
    private const string ClientId = "11111111-1111-1111-1111-111111111111";
    private const string FormContentType = "application/x-www-form-urlencoded";
    private const string RefreshBody = $"grant_type=refresh_token&client_id={ClientId}&client_secret=s3cret&refresh_token=rt-value";

    private static readonly OAuthProxyOptions Options = new(
        "tenant-id",
        InjectionEnabled: true,
        RefreshScope: "injected offline_access",
        PublicBaseUrl: "https://outlook.example.com",
        ConnectorClientId: ClientId,
        ResourceScopes: []);

    private RecordingLogger<OAuthTokenFunction> _logger = null!;
    private List<string> _forwardedForms = null!;
    private StubHttpMessageHandler _entra = null!;

    [SetUp]
    public void SetUp()
    {
        _logger = new RecordingLogger<OAuthTokenFunction>();
        _forwardedForms = [];
        _entra = StubEntra(HttpStatusCode.OK, """{"access_token":"at-value"}""");
    }

    [TearDown]
    public void TearDown() => _entra.Dispose();

    private StubHttpMessageHandler StubEntra(HttpStatusCode status, string body) =>
        new(async request =>
        {
            _forwardedForms.Add(await request.Content!.ReadAsStringAsync());

            return new HttpResponseMessage(status)
            {
                Content = new StringContent(body, Encoding.UTF8, "application/json"),
            };
        });

    private async Task<(ContentResult Result, HttpResponse Response)> PostAsync(
        string body,
        OAuthProxyOptions? options = null,
        string contentType = FormContentType,
        string? authorization = null)
    {
        var context = new DefaultHttpContext();
        context.Request.Method = "POST";
        context.Request.ContentType = contentType;
        context.Request.Body = new MemoryStream(Encoding.UTF8.GetBytes(body));

        if (authorization is not null)
        {
            context.Request.Headers.Authorization = authorization;
        }

        var function = new OAuthTokenFunction(
            options ?? Options,
            new EntraTokenForwarder(new HttpClient(_entra), "tenant-id"),
            _logger);

        var result = await function.RunAsync(context.Request);

        return ((ContentResult)result, context.Response);
    }

    private static string Basic(string credentials) => "Basic " + Convert.ToBase64String(Encoding.UTF8.GetBytes(credentials));

    [Test]
    public async Task RunAsync_adds_the_scope_to_a_scopeless_refresh_and_returns_entras_response()
    {
        var (result, response) = await PostAsync(RefreshBody);

        Assert.Multiple(() =>
        {
            Assert.That(result.StatusCode, Is.EqualTo(200));
            Assert.That(result.Content, Is.EqualTo("""{"access_token":"at-value"}"""));
            Assert.That(response.ContentType, Does.StartWith("application/json"));
            Assert.That(_forwardedForms.Single(), Does.Contain("scope=injected+offline_access"));
            Assert.That(
                _logger.Messages.Single(),
                Does.Contain("outcome=forwarded grant=refresh_token scope-present=False resource-present=False rewritten=True status=200 error=none"));
        });
    }

    [Test]
    public async Task RunAsync_logs_entras_error_code_but_not_its_description()
    {
        _entra = StubEntra(HttpStatusCode.BadRequest, """{"error":"invalid_grant","error_description":"private detail"}""");

        var (result, _) = await PostAsync(RefreshBody);

        Assert.Multiple(() =>
        {
            Assert.That(result.StatusCode, Is.EqualTo(400));
            Assert.That(result.Content, Does.Contain("private detail"));
            Assert.That(_logger.Messages.Single(), Does.Contain("status=400 error=invalid_grant").And.Not.Contain("private detail"));
        });
    }

    [Test]
    public async Task RunAsync_never_logs_form_values_or_tokens()
    {
        await PostAsync(RefreshBody);
        await PostAsync(RefreshBody.Replace("refresh_token&", "sneaky-grant&"));
        await PostAsync(RefreshBody.Replace(ClientId, "wrong-client"));

        Assert.That(
            string.Join('\n', _logger.Messages),
            Does.Not.Contain("s3cret")
                .And.Not.Contain("rt-value")
                .And.Not.Contain("at-value")
                .And.Not.Contain("sneaky-grant")
                .And.Not.Contain("wrong-client")
                .And.Contain("grant=other"));
    }

    [Test]
    public async Task RunAsync_relays_basic_credentials()
    {
        var authorization = Basic($"{ClientId}:s3cret");

        var (result, _) = await PostAsync("grant_type=refresh_token&refresh_token=rt", authorization: authorization);

        Assert.Multiple(() =>
        {
            Assert.That(result.StatusCode, Is.EqualTo(200));
            Assert.That(_entra.LastRequest!.Headers.Authorization!.ToString(), Is.EqualTo(authorization));
        });
    }

    [Test]
    public async Task RunAsync_drops_a_bearer_header()
    {
        await PostAsync(RefreshBody, authorization: "Bearer not-a-token");

        Assert.That(_entra.LastRequest!.Headers.Authorization, Is.Null);
    }

    [TestCase("grant_type=authorization_code&code=auth-code&code_verifier=verifier")]
    [TestCase("grant_type=refresh_token&refresh_token=rt")]
    public async Task RunAsync_forwards_a_public_client_without_adding_a_credential(string body)
    {
        var (result, _) = await PostAsync($"{body}&client_id={ClientId}");

        Assert.Multiple(() =>
        {
            Assert.That(result.StatusCode, Is.EqualTo(200));
            Assert.That(_forwardedForms.Single(), Does.StartWith(body).And.Not.Contain("client_secret"));
            Assert.That(_entra.LastRequest!.Headers.Authorization, Is.Null);
        });
    }

    [TestCase("Basic")]
    [TestCase("Basic %%%")]
    [TestCase("Basic bm8tc2VwYXJhdG9y")]
    public async Task RunAsync_refuses_malformed_basic_credentials(string authorization)
    {
        var (result, response) = await PostAsync(RefreshBody, authorization: authorization);

        Assert.Multiple(() =>
        {
            Assert.That(result.StatusCode, Is.EqualTo(401));
            Assert.That(result.Content, Is.EqualTo("""{"error":"invalid_client"}"""));
            Assert.That(response.Headers.WWWAuthenticate.ToString(), Is.EqualTo("Basic"));
            Assert.That(_entra.LastRequest, Is.Null);
        });
    }

    [Test]
    public async Task RunAsync_refuses_disallowed_requests_without_calling_entra([Values] bool enabled)
    {
        var options = Options with { InjectionEnabled = enabled };

        var (badGrant, _) = await PostAsync($"grant_type=password&client_id={ClientId}", options);
        var (badClient, _) = await PostAsync("grant_type=refresh_token&client_id=other", options);
        var (repeated, _) = await PostAsync(RefreshBody + "&refresh_token=second", options);

        Assert.Multiple(() =>
        {
            Assert.That((badGrant.StatusCode, badGrant.Content), Is.EqualTo((400, """{"error":"unsupported_grant_type"}""")));
            Assert.That((badClient.StatusCode, badClient.Content), Is.EqualTo((401, """{"error":"invalid_client"}""")));
            Assert.That((repeated.StatusCode, repeated.Content), Is.EqualTo((400, """{"error":"invalid_request"}""")));
            Assert.That(_entra.LastRequest, Is.Null);
        });
    }

    [TestCase("application/json")]
    [TestCase("multipart/form-data; boundary=x")]
    [TestCase("")]
    public async Task RunAsync_refuses_a_body_that_is_not_form_encoded(string contentType)
    {
        var (result, _) = await PostAsync(RefreshBody, contentType: contentType);

        Assert.Multiple(() =>
        {
            Assert.That((result.StatusCode, result.Content), Is.EqualTo((400, """{"error":"invalid_request"}""")));
            Assert.That(_entra.LastRequest, Is.Null);
        });
    }

    [TestCase(64 * 1024, 200)]
    [TestCase(64 * 1024 + 1, 400)]
    public async Task RunAsync_accepts_a_body_up_to_64_KB(int length, int expectedStatus)
    {
        var (result, _) = await PostAsync((RefreshBody + "&padding=").PadRight(length, 'x'));

        Assert.That(result.StatusCode, Is.EqualTo(expectedStatus));
    }

    private static readonly TestCaseData<string, string, string>[] UnreadableBodyCases =
    [
        new(RefreshBody, "application/json", "wrong-content-type"),
        new(new string('x', 64 * 1024 + 1), FormContentType, "body-too-large"),
        new(string.Join('&', Enumerable.Range(0, 1025).Select(i => $"k{i}=v")), FormContentType, "malformed-form"),
    ];

    [TestCaseSource(nameof(UnreadableBodyCases))]
    public async Task RunAsync_logs_why_a_body_was_unreadable(string body, string contentType, string expectedReason)
    {
        var (result, _) = await PostAsync(body, contentType: contentType);

        Assert.Multiple(() =>
        {
            Assert.That((result.StatusCode, result.Content), Is.EqualTo((400, """{"error":"invalid_request"}""")));
            Assert.That(_logger.Messages.Single(), Does.Contain($"outcome=refused reason={expectedReason} "));
            Assert.That(_entra.LastRequest, Is.Null);
        });
    }

    [Test]
    public async Task RunAsync_forwards_without_a_rewrite_when_the_switch_is_off()
    {
        await PostAsync(RefreshBody, Options with { InjectionEnabled = false });

        Assert.That(_forwardedForms.Single(), Is.EqualTo(RefreshBody));
    }

    [Test]
    public async Task RunAsync_logs_an_error_and_forwards_without_a_rewrite_when_the_scope_is_missing()
    {
        await PostAsync(RefreshBody, Options with { RefreshScope = null });

        Assert.Multiple(() =>
        {
            Assert.That(_forwardedForms.Single(), Is.EqualTo(RefreshBody));
            Assert.That(_logger.Messages, Has.Some.Contains("OUTLOOK_WRITEBACK_REFRESH_SCOPE is not set"));
        });
    }

    [Test]
    public async Task RunAsync_returns_503_without_calling_entra_when_the_connector_client_id_is_missing()
    {
        var (result, _) = await PostAsync(RefreshBody, Options with { ConnectorClientId = null });

        Assert.Multiple(() =>
        {
            Assert.That(result.StatusCode, Is.EqualTo(503));
            Assert.That(_logger.Messages.Single(), Does.Contain("OUTLOOK_WRITEBACK_CONNECTOR_CLIENT_ID is not set"));
            Assert.That(_entra.LastRequest, Is.Null);
        });
    }

    [Test]
    public async Task RunAsync_returns_503_when_entra_times_out()
    {
        _entra = new StubHttpMessageHandler(_ => throw new TaskCanceledException());

        var (result, _) = await PostAsync(RefreshBody);

        Assert.Multiple(() =>
        {
            Assert.That((result.StatusCode, result.Content), Is.EqualTo((503, """{"error":"temporarily_unavailable"}""")));
            Assert.That(_logger.Messages.Single(), Does.Contain("outcome=upstream-unavailable reason=Timeout grant=refresh_token"));
            Assert.That(_logger.Levels.Single(), Is.EqualTo(LogLevel.Warning));
        });
    }
}
