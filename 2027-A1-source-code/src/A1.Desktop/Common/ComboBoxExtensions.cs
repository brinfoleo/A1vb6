using A1.Core.Customers;

namespace A1.Desktop.Common;

internal static class ComboBoxExtensions
{
    /// <summary>Shows a single stored value; the full list is loaded when the user opens the box.</summary>
    public static void ShowOnly(this ComboBox combo, object? item)
    {
        combo.Items.Clear();
        if (item is not null && item.ToString() != "")
        {
            combo.Items.Add(item);
            combo.SelectedIndex = 0;
        }
        else
        {
            combo.Text = "";
        }
    }

    /// <summary>Replaces the list, keeping the current choice selected.</summary>
    public static void Reload<T>(this ComboBox combo, IEnumerable<T> items) where T : notnull
    {
        var current = combo.SelectedItem;
        combo.Items.Clear();
        combo.Items.AddRange([.. items.Cast<object>()]);
        if (current is not null)
        {
            var key = Key(current);
            combo.SelectedItem = combo.Items.Cast<object>()
                .FirstOrDefault(i => string.Equals(Key(i), key, StringComparison.OrdinalIgnoreCase));
        }
    }

    public static string Value(this ComboBox combo) => combo.SelectedItem?.ToString() ?? "";

    public static int LookupId(this ComboBox combo) => (combo.SelectedItem as LookupItem)?.Id ?? 0;

    /// <summary>Lookups are matched by identifier, including ones stored as "000001 - NAME".</summary>
    private static string Key(object item)
    {
        if (item is LookupItem lookup)
        {
            return lookup.Id.ToString();
        }

        var text = item.ToString()!;
        var dash = text.IndexOf(" - ", StringComparison.Ordinal);
        // Short codes such as "01", "C" or "000012" identify the entry whatever follows them.
        if (dash is <= 0 or > 7)
        {
            return text;
        }

        var code = text[..dash].Trim();
        return int.TryParse(code, out var id) ? id.ToString() : code;
    }
}
