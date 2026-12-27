using A1.Core.Common;
using A1.Data;
using A1.Desktop.Common;

namespace A1.Desktop.Admin;

/// <summary>The VB6 formBackup: make a backup, restore one and repair the tables.</summary>
internal sealed class BackupForm : Form
{
    private readonly CheckBox _data = new() { Text = "Incluir dados", Checked = true, Location = new Point(12, 14), AutoSize = true };
    private readonly ListBox _log = new() { Bounds = new Rectangle(8, 76, 604, 260), HorizontalScrollbar = true };

    public BackupForm(BackupService backup, Permissions permissions)
    {
        Text = "Backup";
        Font = new Font("Microsoft Sans Serif", 8.25F);
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        ClientSize = new Size(620, 344);

        var make = Grids.Button("&Iniciar Backup", 8, 40, () => Run(() =>
        {
            using var dialog = new SaveFileDialog
            {
                Filter = "Arquivo SQL (*.sql)|*.sql", InitialDirectory = Existing(backup.Folder()),
                FileName = BackupService.FileName(DateTime.Now),
            };
            if (dialog.ShowDialog(this) == DialogResult.OK)
            {
                backup.Backup(dialog.FileName, _data.Checked, table => Say("Tabela " + table));
                Say("Backup gravado em " + dialog.FileName);
            }
        }), 120);
        var restore = Grids.Button("&Restaurar Backup", 136, 40, () => Run(() =>
        {
            if (!permissions.Create)
            {
                Messages.Error("Acesso NEGADO!");
                return;
            }

            using var dialog = new OpenFileDialog { Filter = "Arquivo SQL (*.sql)|*.sql", InitialDirectory = Existing(backup.Folder()) };
            if (dialog.ShowDialog(this) == DialogResult.OK
                && Messages.Confirm(
                    $"RESTAURAR {Path.GetFileName(dialog.FileName)}?\n\nOs dados atuais do banco serão APAGADOS e " +
                    "substituídos pelos do arquivo. Não é possível desfazer. Feche o programa nas outras estações antes.")
                && Messages.Confirm("Confirma novamente a substituição de TODOS os dados atuais?"))
            {
                backup.Restore(dialog.FileName, Say);
                Say("Restauração concluída. Feche e abra o programa.");
            }
        }), 120);
        var repair = Grids.Button("&Manutenção na Base", 264, 40, () => Run(() =>
        {
            if (Messages.Confirm("Reparar todas as tabelas? Feche o programa nas outras estações antes."))
            {
                backup.Repair(table => Say("Reparando " + table));
                Say("Manutenção concluída.");
            }
        }), 140);
        Controls.AddRange([_data, make, restore, repair, _log]);
        Shown += (_, _) =>
        {
            if (!permissions.View)
            {
                Messages.Error("Acesso NEGADO!");
                Close();
            }
        };
    }

    private static string Existing(string folder)
    {
        try
        {
            return Directory.CreateDirectory(folder).FullName;
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException or ArgumentException)
        {
            return AppContext.BaseDirectory;
        }
    }

    private void Say(string message)
    {
        _log.TopIndex = _log.Items.Add(message);
        _log.Update();
    }

    private void Run(Action action)
    {
        UseWaitCursor = true;
        try
        {
            action();
        }
        catch (Exception problem)
        {
            Say("ERRO: " + problem.Message);
            Messages.Error(problem.Message);
        }
        finally
        {
            UseWaitCursor = false;
        }
    }
}
