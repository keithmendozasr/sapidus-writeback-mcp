using Azure.Identity;
using Azure.Security.KeyVault.Secrets;
using Microsoft.Azure.Functions.Worker;
using Microsoft.Azure.Functions.Worker.Builder;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;
using OutlookWriteback.Auth;
using OutlookWriteback.Graph;
using OutlookWriteback.Graph.Auth;
using OutlookWriteback.Graph.Confirmation;
using OutlookWriteback.OAuth;
using Sapidus.Writeback.Shared.Confirmation;

var builder = FunctionsApplication.CreateBuilder(args);

builder.ConfigureFunctionsWebApplication();

builder.Services
    .AddApplicationInsightsTelemetryWorkerService()
    .ConfigureFunctionsApplicationInsights();

// The Application Insights SDK registers its own rule that drops everything below Warning,
// which would discard the audit log.
builder.Services.Configure<LoggerFilterOptions>(options =>
{
    var defaultRule = options.Rules.FirstOrDefault(rule =>
        rule.ProviderName == "Microsoft.Extensions.Logging.ApplicationInsights.ApplicationInsightsLoggerProvider");

    if (defaultRule is not null)
    {
        options.Rules.Remove(defaultRule);
    }
});

var tenantId = Environment.GetEnvironmentVariable("OUTLOOK_WRITEBACK_TENANT_ID")
    ?? throw new InvalidOperationException("OUTLOOK_WRITEBACK_TENANT_ID is not set.");

var clientId = Environment.GetEnvironmentVariable("OUTLOOK_WRITEBACK_CLIENT_ID")
    ?? throw new InvalidOperationException("OUTLOOK_WRITEBACK_CLIENT_ID is not set.");

var keyVaultUri = Environment.GetEnvironmentVariable("OUTLOOK_WRITEBACK_KEY_VAULT_URI")
    ?? throw new InvalidOperationException("OUTLOOK_WRITEBACK_KEY_VAULT_URI is not set.");

var confirmationSigningKey = Environment.GetEnvironmentVariable("OUTLOOK_WRITEBACK_CONFIRMATION_SIGNING_KEY")
    ?? throw new InvalidOperationException("OUTLOOK_WRITEBACK_CONFIRMATION_SIGNING_KEY is not set.");

builder.Services.AddSingleton<IRefreshTokenStore>(_ =>
    new KeyVaultRefreshTokenStore(new SecretClient(new Uri(keyVaultUri), new DefaultAzureCredential())));

builder.Services.AddSingleton(sp => OutlookGraphClient.CreateWithSilentRefreshAuth(
    tenantId,
    clientId,
    ["Mail.ReadWrite", "Calendars.ReadWrite"],
    sp.GetRequiredService<IRefreshTokenStore>()));

builder.Services.AddSingleton(new ConfirmationTokenService(Convert.FromBase64String(confirmationSigningKey)));

builder.Services.AddSingleton(sp => new EventDeletionService(
    sp.GetRequiredService<OutlookGraphClient>(),
    sp.GetRequiredService<ConfirmationTokenService>()));

builder.Services.AddSingleton(OAuthProxyOptions.Load(tenantId, Environment.GetEnvironmentVariable));
builder.Services.AddSingleton(new EntraTokenForwarder(EntraTokenForwarder.CreateHttpClient(), tenantId));

builder.Build().Run();
