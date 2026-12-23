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
}
