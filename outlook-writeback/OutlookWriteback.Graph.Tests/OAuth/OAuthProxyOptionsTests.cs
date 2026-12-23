using OutlookWriteback.OAuth;

namespace OutlookWriteback.Graph.Tests.OAuth;

[TestFixture]
[Category("Unit")]
public class OAuthProxyOptionsTests
{
    private static OAuthProxyOptions Load(params (string Name, string Value)[] settings) =>
        OAuthProxyOptions.Load("tenant-id", name => settings.FirstOrDefault(s => s.Name == name).Value);

    [Test]
    public void Load_leaves_every_missing_setting_off_or_null_instead_of_throwing()
    {
        var options = Load();

        Assert.Multiple(() =>
        {
            Assert.That(options.TenantId, Is.EqualTo("tenant-id"));
            Assert.That(options.InjectionEnabled, Is.False);
            Assert.That(options.RefreshScope, Is.Null);
            Assert.That(options.PublicBaseUrl, Is.Null);
            Assert.That(options.ConnectorClientId, Is.Null);
            Assert.That(options.ResourceScopes, Is.Empty);
        });
    }

    [Test]
    public void Load_reads_every_setting()
    {
        var options = Load(
            ("OUTLOOK_WRITEBACK_TOKEN_PROXY_ENABLED", "true"),
            ("OUTLOOK_WRITEBACK_REFRESH_SCOPE", "scope offline_access"),
            ("OUTLOOK_WRITEBACK_PUBLIC_BASE_URL", "https://outlook.example.com"),
            ("OUTLOOK_WRITEBACK_CONNECTOR_CLIENT_ID", "connector-id"),
            ("WEBSITE_AUTH_PRM_DEFAULT_WITH_SCOPES", "scope-a,scope-b"));

        Assert.Multiple(() =>
        {
            Assert.That(options.InjectionEnabled, Is.True);
            Assert.That(options.RefreshScope, Is.EqualTo("scope offline_access"));
            Assert.That(options.PublicBaseUrl, Is.EqualTo("https://outlook.example.com"));
            Assert.That(options.ConnectorClientId, Is.EqualTo("connector-id"));
            Assert.That(options.ResourceScopes, Is.EqualTo(new[] { "scope-a", "scope-b" }));
        });
    }

    [TestCase("false")]
    [TestCase("1")]
    [TestCase("yes")]
    [TestCase("")]
    public void Load_treats_anything_but_true_as_disabled(string value)
    {
        Assert.That(Load(("OUTLOOK_WRITEBACK_TOKEN_PROXY_ENABLED", value)).InjectionEnabled, Is.False);
    }

    [Test]
    public void Load_trims_a_trailing_slash_from_the_base_url()
    {
        Assert.That(
            Load(("OUTLOOK_WRITEBACK_PUBLIC_BASE_URL", "https://outlook.example.com/")).PublicBaseUrl,
            Is.EqualTo("https://outlook.example.com"));
    }

    [TestCase("")]
    [TestCase("outlook.example.com")]
    [TestCase("http://outlook.example.com")]
    [TestCase("https://outlook.example.com/path")]
    [TestCase("https://outlook.example.com/?q=1")]
    public void Load_treats_an_unusable_base_url_as_missing(string value)
    {
        Assert.That(Load(("OUTLOOK_WRITEBACK_PUBLIC_BASE_URL", value)).PublicBaseUrl, Is.Null);
    }
}
