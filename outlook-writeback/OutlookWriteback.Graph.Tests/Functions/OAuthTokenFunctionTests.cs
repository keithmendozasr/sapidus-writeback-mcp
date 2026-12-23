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
}
