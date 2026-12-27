namespace A1.Core.Finance;

/// <summary>A payable or receivable that repeats every month (table financeirocontasprfixa).</summary>
public static class RecurringRules
{
    /// <summary>
    /// The due date in the month of <paramref name="month"/>: the chosen day, or the last one of a shorter
    /// month; optionally brought forward from a weekend to the Friday (VB6 CalcData).
    /// </summary>
    public static DateOnly DueDate(int day, bool bringForward, DateOnly month)
    {
        var due = new DateOnly(month.Year, month.Month,
            Math.Clamp(day, 1, DateTime.DaysInMonth(month.Year, month.Month)));
        return !bringForward
            ? due
            : due.DayOfWeek switch
            {
                DayOfWeek.Saturday => due.AddDays(-1),
                DayOfWeek.Sunday => due.AddDays(-2),
                _ => due,
            };
    }

    /// <summary>The months are stored as "/01/02/...".</summary>
    public static bool RunsIn(string months, int month) =>
        months.Split('/', StringSplitOptions.RemoveEmptyEntries)
            .Any(m => int.TryParse(m, out var number) && number == month);
}

public interface IRecurringRepository
{
    /// <summary>Creates the titles of the month that do not exist yet and returns how many.</summary>
    int Generate(DateOnly month);
}
