using System.Text.Json;
using DriveWriteback.OAuth;

namespace DriveWriteback.Graph.Tests.OAuth;

[TestFixture]
[Category("Unit")]
public class OAuthMetadataBuilderTests
{
    private const string Issuer = "https://drive.example.com";
    private const string Scope = "https://drive.example.com/runtime/webhooks/mcp/access_as_user";

    private static JsonElement ToJson<T>(T document) => JsonSerializer.SerializeToElement(document);

    private static string[] Strings(JsonElement document, string name) =>
        document.GetProperty(name).EnumerateArray().Select(e => e.GetString()!).ToArray();
}
