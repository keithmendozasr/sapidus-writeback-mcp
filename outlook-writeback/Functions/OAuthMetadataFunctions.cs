using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.Mvc;
using Microsoft.Azure.Functions.Worker;
using Microsoft.Extensions.Logging;
using OutlookWriteback.OAuth;
using Sapidus.Writeback.Shared.OAuth;

namespace OutlookWriteback.Functions;

public sealed class OAuthMetadataFunctions(OAuthProxyOptions options, ILogger<OAuthMetadataFunctions> logger)
{
    private const string McpPath = "/runtime/webhooks/mcp";

    // "none" is for public clients such as Claude Code CLI, which hold no client secret.
    private static readonly string[] TokenEndpointAuthMethods = ["client_secret_post", "client_secret_basic", "none"];

    [Function("OAuthAuthorizationServerMetadata")]
    public IActionResult GetAuthorizationServer(
        [HttpTrigger(AuthorizationLevel.Anonymous, "get", Route = ".well-known/oauth-authorization-server")] HttpRequest request) =>
        Respond(builder => builder.BuildAuthorizationServer());

    [Function("OAuthProtectedResourceMetadata")]
    public IActionResult GetProtectedResource(
        [HttpTrigger(AuthorizationLevel.Anonymous, "get", Route = ".well-known/oauth-protected-resource")] HttpRequest request) =>
        Respond(builder => builder.BuildProtectedResource(""));

    [Function("OAuthMcpProtectedResourceMetadata")]
    public IActionResult GetMcpProtectedResource(
        [HttpTrigger(AuthorizationLevel.Anonymous, "get", Route = ".well-known/oauth-protected-resource" + McpPath)] HttpRequest request) =>
        Respond(builder => builder.BuildProtectedResource(McpPath));

    private IActionResult Respond(Func<OAuthMetadataBuilder, object> build)
    {
        if (options.PublicBaseUrl is not { } publicBaseUrl)
        {
            logger.LogError("oauth_metadata: OUTLOOK_WRITEBACK_PUBLIC_BASE_URL is not set to an https origin; metadata is unavailable.");

            return new StatusCodeResult(503);
        }

        if (options.ResourceScopes.Count == 0)
        {
            logger.LogError("oauth_metadata: WEBSITE_AUTH_PRM_DEFAULT_WITH_SCOPES is not set; the metadata omits this server's scope.");
        }

        var builder = new OAuthMetadataBuilder(
            publicBaseUrl,
            options.TenantId,
            options.ResourceScopes,
            TokenEndpointAuthMethods);

        return new JsonResult(build(builder));
    }
}
