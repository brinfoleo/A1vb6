using System.Text;

namespace A1.Core.Common;

/// <summary>
/// Text rules the VB6 application applies before writing to the database. Both applications share
/// the same data while the migration is in progress, so the new one must store text the same way.
/// </summary>
public static class LegacyText
{
    /// <summary>Rule applied by the VB6 <c>rc</c> function when a record is inserted.</summary>
    public static string ForInsert(string value)
    {
        var result = new StringBuilder(value.Length);
        foreach (var character in value.Replace("''", "\""))
        {
            var upper = char.ToUpperInvariant(character);
            result.Append(upper switch
            {
                'Á' or 'À' or 'Ã' or 'Â' or 'Ä' => "A",
                'É' or 'È' or 'Ê' or 'Ë' => "E",
                'Í' or 'Ì' or 'Î' or 'Ï' => "I",
                'Ó' or 'Ò' or 'Õ' or 'Ô' or 'Ö' => "O",
                'Ú' or 'Ù' or 'Û' or 'Ü' => "U",
                'Ç' => "C",
                'º' or '°' => ".o",
                'ª' => ".a",
                ';' => ",",
                '´' => "",
                '|' => "-",
                _ => upper.ToString(),
            });
        }

        return result.ToString();
    }

    /// <summary>Rule applied by the VB6 <c>RegistroAlterar</c> function when a record is updated.</summary>
    public static string ForUpdate(string value) => value.Replace('\'', '´');
}
