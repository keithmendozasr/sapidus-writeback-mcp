using DriveWriteback.OAuth;

namespace DriveWriteback.Graph.Tests.OAuth;

[TestFixture]
[Category("Unit")]
public class TokenRequestRulesTests
{
    private const string ClientId = "11111111-1111-1111-1111-111111111111";
    private const string Scope = "https://drive.example.com/runtime/webhooks/mcp/access_as_user offline_access";

    private static TokenRequestDecision Evaluate(
        string? scopeToInject,
        string? basicClientId,
        params (string Name, string Value)[] parameters) =>
        TokenRequestRules.Evaluate(
            parameters.Select(p => KeyValuePair.Create(p.Name, p.Value)),
            basicClientId,
            ClientId,
            scopeToInject);

    [Test]
    public void Evaluate_injects_the_scope_when_a_refresh_has_none()
    {
        var decision = Evaluate(Scope, null, ("grant_type", "refresh_token"), ("client_id", ClientId), ("refresh_token", "rt"));

        var forward = decision as TokenRequestDecision.Forward;

        Assert.Multiple(() =>
        {
            Assert.That(forward?.Rewritten, Is.True);
            Assert.That(forward?.Fields["scope"], Is.EqualTo(Scope));
            Assert.That(forward?.Fields["refresh_token"], Is.EqualTo("rt"));
        });
    }

    [TestCase("scope", "")]
    [TestCase("scope", "   ")]
    [TestCase("Scope", "")]
    public void Evaluate_replaces_a_blank_scope(string name, string value)
    {
        var decision = Evaluate(Scope, null, ("grant_type", "refresh_token"), ("client_id", ClientId), (name, value));

        var forward = decision as TokenRequestDecision.Forward;

        Assert.Multiple(() =>
        {
            Assert.That(forward?.Rewritten, Is.True);
            Assert.That(forward?.Fields.Single(f => f.Key == "scope").Value, Is.EqualTo(Scope));
            Assert.That(forward?.Fields, Has.Count.EqualTo(3));
        });
    }
}
