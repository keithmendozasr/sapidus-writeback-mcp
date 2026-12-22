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

    [Test]
    public void Evaluate_leaves_a_present_scope_alone()
    {
        var decision = Evaluate(Scope, null, ("grant_type", "refresh_token"), ("client_id", ClientId), ("scope", "client/access_as_user"));

        var forward = decision as TokenRequestDecision.Forward;

        Assert.Multiple(() =>
        {
            Assert.That(forward?.Rewritten, Is.False);
            Assert.That(forward?.Fields["scope"], Is.EqualTo("client/access_as_user"));
        });
    }

    [Test]
    public void Evaluate_leaves_an_authorization_code_request_alone_and_keeps_its_resource()
    {
        var decision = Evaluate(Scope, null, ("grant_type", "authorization_code"), ("client_id", ClientId), ("resource", "https://r"));

        var forward = decision as TokenRequestDecision.Forward;

        Assert.Multiple(() =>
        {
            Assert.That(forward?.Rewritten, Is.False);
            Assert.That(forward?.Fields.Keys, Is.EquivalentTo(new[] { "grant_type", "client_id", "resource" }));
        });
    }

    [Test]
    public void Evaluate_forwards_a_scopeless_refresh_unchanged_when_there_is_no_scope_to_inject()
    {
        var decision = Evaluate(null, null, ("grant_type", "refresh_token"), ("client_id", ClientId));

        var forward = decision as TokenRequestDecision.Forward;

        Assert.Multiple(() =>
        {
            Assert.That(forward?.Rewritten, Is.False);
            Assert.That(forward?.Fields.ContainsKey("scope"), Is.False);
        });
    }

    [Test]
    public void Evaluate_accepts_a_client_id_presented_only_in_the_basic_header()
    {
        var decision = Evaluate(Scope, ClientId, ("grant_type", "refresh_token"));

        Assert.That(decision, Is.InstanceOf<TokenRequestDecision.Forward>());
    }
}
