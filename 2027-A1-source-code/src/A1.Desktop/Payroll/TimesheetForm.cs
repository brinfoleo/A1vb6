using System.Drawing.Printing;
using System.Globalization;
using A1.Core.Payroll;
using A1.Desktop.Common;

namespace A1.Desktop.Payroll;

/// <summary>Prints the monthly timesheets of the employees marked for it (VB6 formRHFuncionarioFolhaPonto).</summary>
internal sealed class TimesheetForm : Form
{
    private static readonly CultureInfo Brazil = CultureInfo.GetCultureInfo("pt-BR");

    public TimesheetForm(Services services)
    {
        var permissions = services.Permissions.For("formRHFuncionarioFolhaPonto");
        Text = "RH - Folha de Ponto";
        Font = new Font("Microsoft Sans Serif", 8.25F);
        AutoScaleDimensions = new SizeF(96F, 96F);
        AutoScaleMode = AutoScaleMode.Dpi;
        ClientSize = new Size(360, 90);

        var month = new ComboBox { Location = new Point(60, 12), Width = 130, DropDownStyle = ComboBoxStyle.DropDownList };
        month.Items.AddRange([.. Brazil.DateTimeFormat.MonthNames.Take(12).Select(m => (object)m.ToUpper(Brazil))]);
        month.SelectedIndex = DateTime.Today.Month - 1;
        var year = new NumericUpDown
        {
            Location = new Point(240, 12), Width = 80, Minimum = 2000, Maximum = 2100, Value = DateTime.Today.Year,
        };

        void Print()
        {
            if (!permissions.Print)
            {
                Messages.Error("Acesso NEGADO!");
                return;
            }

            var employees = services.Payroll.Employees().Where(e => e.OnTimesheet).ToList();
            if (employees.Count == 0)
            {
                Messages.Info("Nenhuma folha de ponto selecionada.");
                return;
            }

            using var document = Document(employees, (int)year.Value, month.SelectedIndex + 1);
            using var preview = new PrintPreviewDialog { Document = document, Width = 900, Height = 800 };
            preview.ShowDialog(this);
        }

        Controls.AddRange(
        [
            Grids.Caption("Mês:", 12, 15), month, Grids.Caption("Ano:", 206, 15), year,
            Grids.Button("&Imprimir", 220, 50, Print),
        ]);
    }

    private static PrintDocument Document(IReadOnlyList<Employee> employees, int year, int month)
    {
        var document = new PrintDocument { DocumentName = $"FolhaPonto_{month:00}_{year}" };
        document.DefaultPageSettings.Margins = new Margins(40, 40, 40, 40);
        var next = 0;
        document.BeginPrint += (_, _) => next = 0;
        document.PrintPage += (_, e) =>
        {
            var graphics = e.Graphics!;
            var area = e.MarginBounds;
            using var font = new Font("Arial", 8);
            using var heading = new Font("Arial", 12, FontStyle.Bold);
            var employee = employees[next++];
            float y = area.Top;
            var period = new DateTime(year, month, 1).ToString("MMMM 'de' yyyy", Brazil).ToUpper(Brazil);
            graphics.DrawString($"FOLHA DE PONTO - {period}", heading, Brushes.Black, area.Left, y);
            y += 28;
            graphics.DrawString(
                $"Funcionário: {employee.Name}    CPF: {employee.TaxId}", font, Brushes.Black, area.Left, y);
            y += 16;
            graphics.DrawString(
                $"Cargo: {employee.Job}    Carga horária: {employee.WorkingHours}", font, Brushes.Black, area.Left, y);
            y += 24;
            (string Title, int Width)[] columns =
                [("Dia", 90), ("Entrada", 80), ("Saída almoço", 90), ("Retorno", 80), ("Saída", 80), ("Assinatura", 320)];
            var scale = (float)area.Width / columns.Sum(c => c.Width);
            const float Height = 26;

            void Line(IReadOnlyList<string> cells)
            {
                float x = area.Left;
                for (var i = 0; i < columns.Length; i++)
                {
                    var width = columns[i].Width * scale;
                    graphics.DrawRectangle(Pens.Black, x, y, width, Height);
                    graphics.DrawString(cells[i], font, Brushes.Black, x + 3, y + 6);
                    x += width;
                }

                y += Height;
            }

            Line([.. columns.Select(c => c.Title)]);
            for (var day = 1; day <= DateTime.DaysInMonth(year, month); day++)
            {
                var date = new DateTime(year, month, day);
                var rest = date.DayOfWeek is DayOfWeek.Saturday or DayOfWeek.Sunday
                    ? date.ToString("dddd", Brazil).ToUpper(Brazil) : "";
                Line([$"{day:00} {date.ToString("ddd", Brazil)}", "", "", "", "", rest]);
            }

            e.HasMorePages = next < employees.Count;
        };
        return document;
    }
}
