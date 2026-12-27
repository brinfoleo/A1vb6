using System.Globalization;
using A1.Core.Common;
using A1.Core.Finance;
using A1.Data;
using A1.Desktop.Common;
using A1.Desktop.Login;

namespace A1.Desktop;

internal static class Program
{
    /// <summary>
    /// Optional arguments: --cfg=path of the A1.cfg file (by default, next to the program); as in VB6, "backup"
    /// makes a backup and leaves, and "reparar" repairs the tables before the sign-in.
    /// </summary>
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
            var backup = new BackupService(database);
            if (args.Contains("backup", StringComparer.OrdinalIgnoreCase))
            {
                var file = Path.Combine(backup.Folder(), BackupService.FileName(DateTime.Now));
                backup.Backup(file, data: true, _ => { });
                Log.Info("Backup written to " + file);
                return;
            }

            using var splash = new SplashForm();
            splash.Say("Abrindo o sistema...");
            if (args.Contains("reparar", StringComparer.OrdinalIgnoreCase))
            {
                backup.Repair(table => splash.Say("Reparando " + table));
            }

            splash.Say("Conectando ao banco de dados...");
            var users = new UserRepository(database);
            using var login = new LoginForm(users);
            // Long enough to be seen, as the VB6 splash.
            Thread.Sleep(1200);
            splash.Hide();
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
            splash.Say("Entrada de Empresa/Usuário...");
            var services = new Services(database, session, bank);
            if (services.Station.UnderMaintenance())
            {
                Messages.Info("Sistema temporariamente indisponível para manutenção! Tente novamente em alguns minutos.");
                return;
            }

            var main = new MainForm(services);
            main.Shown += (_, _) => splash.Close();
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
