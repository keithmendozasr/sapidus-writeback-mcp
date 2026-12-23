using OutlookWriteback.OAuth;

namespace OutlookWriteback.Graph.Tests.OAuth;

[TestFixture]
[Category("Unit")]
public class OAuthProxyOptionsTests
{
    private static OAuthProxyOptions Load(params (string Name, string Value)[] settings) =>
        OAuthProxyOptions.Load("tenant-id", name => settings.FirstOrDefault(s => s.Name == name).Value);
}
