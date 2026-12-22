using System.Net.Http.Headers;

namespace DriveWriteback.OAuth;

public sealed record EntraTokenResponse(int StatusCode, string Body, IReadOnlyDictionary<string, string> Headers);

/// <summary>
/// Relays one token request to Entra. Never retried: a second attempt could redeem a code or rotate
/// a refresh token twice.
/// </summary>
public sealed class EntraTokenForwarder(HttpClient httpClient, string tenantId)
{
    private static readonly string[] RelayedHeaders =
        ["Content-Type", "Cache-Control", "Pragma", "Retry-After", "WWW-Authenticate"];

    /// <summary>
    /// Redirects are off so credentials can't be resent elsewhere; cookies are off so nothing from
    /// one caller's response is replayed on another's request.
    /// </summary>
    public static HttpClient CreateHttpClient() =>
        new(new SocketsHttpHandler
        {
            AllowAutoRedirect = false,
            UseCookies = false,
            PooledConnectionLifetime = TimeSpan.FromMinutes(15),
        })
        {
            Timeout = TimeSpan.FromSeconds(15),
        };

    /// <returns>Entra's response, or null when Entra timed out or couldn't be reached.</returns>
    public async Task<EntraTokenResponse?> ForwardAsync(
        IReadOnlyDictionary<string, string> fields,
        AuthenticationHeaderValue? basicCredentials)
    {
        using var request = new HttpRequestMessage(
            HttpMethod.Post,
            $"https://login.microsoftonline.com/{Uri.EscapeDataString(tenantId)}/oauth2/v2.0/token");

        request.Content = new FormUrlEncodedContent(fields);
        request.Headers.Authorization = basicCredentials;

        try
        {
            using var response = await httpClient.SendAsync(request);
            var body = await response.Content.ReadAsStringAsync();

            return new EntraTokenResponse((int)response.StatusCode, body, CopyRelayedHeaders(response));
        }
        catch (Exception ex) when (ex is HttpRequestException or TaskCanceledException)
        {
            return null;
        }
    }

    private static Dictionary<string, string> CopyRelayedHeaders(HttpResponseMessage response)
    {
        var headers = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

        foreach (var name in RelayedHeaders)
        {
            if (response.Headers.TryGetValues(name, out var values) || response.Content.Headers.TryGetValues(name, out values))
            {
                headers[name] = string.Join(", ", values);
            }
        }

        return headers;
    }
}
