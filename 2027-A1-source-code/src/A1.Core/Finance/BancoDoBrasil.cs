using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;
using A1.Core.Invoicing;

namespace A1.Core.Finance;

/// <summary>Credentials and addresses of the Banco do Brasil "Cobranças" API, read from A1.cfg.</summary>
public sealed record BancoDoBrasilSettings(
    string ClientId, string ClientSecret, string AppKey, Uri Endpoint, Uri TokenEndpoint)
{
    /// <summary>Returns null when any of the BB_ keys is missing or empty.</summary>
    public static BancoDoBrasilSettings? From(IReadOnlyDictionary<string, string> values)
    {
        string Value(string key) => values.TryGetValue(key, out var value) ? value : "";

        var (id, secret, appKey) = (Value("BB_CLIENT_ID"), Value("BB_CLIENT_SECRET"), Value("BB_APP_KEY"));
        return id.Length > 0 && secret.Length > 0 && appKey.Length > 0
            && Uri.TryCreate(Value("BB_ENDPOINT").TrimEnd('/') + "/", UriKind.Absolute, out var endpoint)
            && Uri.TryCreate(Value("BB_TOKEN_ENDPOINT"), UriKind.Absolute, out var token)
            && endpoint.Scheme == Uri.UriSchemeHttps && token.Scheme == Uri.UriSchemeHttps
                ? new(id, secret, appKey, endpoint, token)
                : null;
    }

    // Keeps the credentials out of logs and error messages.
    public override string ToString() => $"Banco do Brasil: {Endpoint}";
}

/// <summary>Registers boletos at Banco do Brasil (formerly the separate BBConnectAPI program).</summary>
public sealed class BancoDoBrasilClient(HttpClient http, BancoDoBrasilSettings settings)
{
    private const string Scopes = "cobrancas.boletos-info cobrancas.boletos-requisicao";

    /// <summary>Sends the request built by <see cref="BoletoRules.RegistrationJson"/>.</summary>
    /// <exception cref="IssueException">The bank refused the credentials or the boleto.</exception>
    public async Task RegisterAsync(string json, CancellationToken cancellation = default)
    {
        var token = await TokenAsync(cancellation).ConfigureAwait(false);
        var address = new Uri(settings.Endpoint, $"boletos?gw-dev-app-key={Uri.EscapeDataString(settings.AppKey)}");
        using var request = new HttpRequestMessage(HttpMethod.Post, address)
        {
            Content = new StringContent(json, Encoding.UTF8, "application/json"),
        };
        request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
        await SendAsync(request, "O banco recusou o registro", cancellation).ConfigureAwait(false);
    }

    private async Task<string> TokenAsync(CancellationToken cancellation)
    {
        using var request = new HttpRequestMessage(HttpMethod.Post, settings.TokenEndpoint)
        {
            Content = new FormUrlEncodedContent(
                new Dictionary<string, string> { ["grant_type"] = "client_credentials", ["scope"] = Scopes }),
        };
        var basic = Convert.ToBase64String(Encoding.UTF8.GetBytes($"{settings.ClientId}:{settings.ClientSecret}"));
        request.Headers.Authorization = new AuthenticationHeaderValue("Basic", basic);
        var body = await SendAsync(request, "O banco recusou o acesso", cancellation).ConfigureAwait(false);
        try
        {
            using var document = JsonDocument.Parse(body);
            return document.RootElement.GetProperty("access_token").GetString()
                ?? throw new IssueException("O banco não devolveu o token de acesso.");
        }
        catch (Exception e) when (e is JsonException or KeyNotFoundException or InvalidOperationException)
        {
            throw new IssueException("O banco não devolveu o token de acesso.");
        }
    }

    private async Task<string> SendAsync(HttpRequestMessage request, string refusal, CancellationToken cancellation)
    {
        using var response = await http.SendAsync(request, cancellation).ConfigureAwait(false);
        var body = await response.Content.ReadAsStringAsync(cancellation).ConfigureAwait(false);
        return response.IsSuccessStatusCode
            ? body
            : throw new IssueException(
                $"{refusal} (HTTP {(int)response.StatusCode}):\n{body[..Math.Min(body.Length, 600)]}");
    }
}
