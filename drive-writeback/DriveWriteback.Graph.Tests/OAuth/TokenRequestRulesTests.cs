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
}
