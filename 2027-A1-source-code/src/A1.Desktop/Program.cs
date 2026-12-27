using System.Globalization;
using A1.Core.Common;
using A1.Core.Finance;
using A1.Data;
using A1.Desktop.Common;
using A1.Desktop.Login;

namespace A1.Desktop;

internal static class Program
{
    /// <summary>Optional argument: --cfg=path of the A1.cfg file (by default, next to the program).</summary>
    [STAThread]
    private static void Main(string[] args)
    {
        var brazil = CultureInfo.GetCultureInfo("pt-BR");
        CultureInfo.DefaultThreadCurrentCulture = brazil;
        Thread.CurrentThread.CurrentCulture = brazil;

        ApplicationConfiguration.Initialize();
        Application.SetUnhandledExceptionMode(UnhandledExceptionMode.CatchException);
        Application.ThreadException += (_, e) => Report(e.Exception);
        AppDomain.CurrentDomain.UnhandledException += (_, e) => Log.Error("Unhandled", e.ExceptionObject as Exception);
        Log.Info($"Start, version {Application.ProductVersion}, {Environment.OSVersion}");

        try
        {
            var path = args.FirstOrDefault(a => a.StartsWith("--cfg=", StringComparison.Ordinal))?[6..]
                ?? Path.Combine(AppContext.BaseDirectory, "A1.cfg");
            var config = ConfigFile.Load(path);
            var bank = BancoDoBrasilSettings.From(config);
            var database = new Database(DatabaseSettings.Parse(config))
            {
                Problem = (message, error) => Log.Error(message, error),
            };
            var users = new UserRepository(database);

            using var login = new LoginForm(users);
            if (login.ShowDialog() != DialogResult.OK || login.User is not { } user)
            {
                return;
            }

            if (user.MustChangePassword)
            {
                using var change = new ChangePasswordForm(users, login.CompanyId, user.Id);
                if (change.ShowDialog() != DialogResult.OK)
                {
                    return;
                }
            }

            var session = new Session(login.CompanyId, user.Id);
            var main = new MainForm(new Services(database, session, bank));
            Log.SetUser(session, () => main.ActiveMdiChild?.Name ?? "");
            Log.Info("Signed in");
            Application.Run(main);
        }
        catch (Exception e)
        {
            Report(e);
        }
    }

    private static void Report(Exception error)
    {
        Log.Error("Unexpected error", error);
        Messages.Error($"{error.Message}\n\nOs detalhes foram gravados em:\n{Log.CurrentFile}");
    }
}
