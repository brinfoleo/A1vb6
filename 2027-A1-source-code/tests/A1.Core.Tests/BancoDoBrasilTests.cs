using System.Net;
using A1.Core.Finance;
using A1.Core.Invoicing;

namespace A1.Core.Tests;

public class BancoDoBrasilTests
{
    private static readonly Dictionary<string, string> Keys = new()
    {
        ["BB_CLIENT_ID"] = "id",
        ["BB_CLIENT_SECRET"] = "secret",
        ["BB_APP_KEY"] = "key",
        ["BB_ENDPOINT"] = "https://bank.test/cobrancas/v2/",
        ["BB_TOKEN_ENDPOINT"] = "https://auth.test/oauth/token",
    };

    // Answers in order and records what was sent; nothing leaves the machine.
    private sealed class FakeBank(params (HttpStatusCode Status, string Body)[] answers) : HttpMessageHandler
    {
        public List<string> Sent { get; } = [];

        protected override async Task<HttpResponseMessage> SendAsync(
            HttpRequestMessage request, CancellationToken cancellation)
        {
            var body = await request.Content!.ReadAsStringAsync(cancellation);
            var (status, answer) = answers[Sent.Count];
            Sent.Add($"{request.RequestUri} {request.Headers.Authorization} {body}");
            return new HttpResponseMessage(status) { Content = new StringContent(answer) };
        }
    }

    private static BancoDoBrasilClient Client(FakeBank bank) =>
        new(new HttpClient(bank), BancoDoBrasilSettings.From(Keys)!);

    [Fact]
    public async Task ATokenIsObtainedAndThenTheBoletoIsSent()
    {
        var bank = new FakeBank((HttpStatusCode.OK, """{"access_token":"abc"}"""), (HttpStatusCode.Created, "{}"));

        await Client(bank).RegisterAsync("""{"numero":1}""");

        Assert.Equal(
            "https://auth.test/oauth/token Basic aWQ6c2VjcmV0 "
            + "grant_type=client_credentials&scope=cobrancas.boletos-info+cobrancas.boletos-requisicao",
            bank.Sent[0]);
        Assert.Equal(
            """https://bank.test/cobrancas/v2/boletos?gw-dev-app-key=key Bearer abc {"numero":1}""", bank.Sent[1]);
    }

    [Fact]
    public async Task ARefusedBoletoRaisesTheBanksMessage()
    {
        var bank = new FakeBank(
            (HttpStatusCode.OK, """{"access_token":"abc"}"""), (HttpStatusCode.BadRequest, "nosso numero repetido"));

        var error = await Assert.ThrowsAsync<IssueException>(() => Client(bank).RegisterAsync("{}"));

        Assert.Contains("nosso numero repetido", error.Message);
    }

    [Theory]
    [InlineData("BB_CLIENT_SECRET", "")]
    [InlineData("BB_ENDPOINT", "http://bank.test/")]
    public void IncompleteOrUnsafeSettingsAreRefused(string key, string value) =>
        Assert.Null(BancoDoBrasilSettings.From(new Dictionary<string, string>(Keys) { [key] = value }));

    [Fact]
    public void CredentialsAreNotPrinted() =>
        Assert.DoesNotContain("secret", BancoDoBrasilSettings.From(Keys)!.ToString());
}
