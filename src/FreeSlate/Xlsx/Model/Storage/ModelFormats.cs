using System.Globalization;
using System.Xml.Linq;

namespace FreeSlate.Xlsx.Model.Storage;

/// <summary>
/// Formats of measures and columns. The engine shows values by a text like "#,0.00"; beside it Excel keeps what was chosen in its dialogs, so
/// that they show it again.
/// </summary>
static class ModelFormats
{
    /// <summary>
    /// What Excel keeps for a format (measured with each of ModelFormatWholeNumber and the others): &lt;Format Format="NumberDecimal" Accuracy="2"
    /// ThousandSeparator="True"/&gt;; for a format none of its dialogs offers the general one.
    /// </summary>
    /// <param name="text">Whether it is that of a column of texts.</param>
    public static XElement Kept(string format, bool text = false)
    {
        switch (format)
        {
            case "":
                return Format(text ? "Text" : "General");
            case "General Date":
                return Format("DateTimeGeneral");
            case "Short Date":
                return Format("DateTimeShortDatePattern");
            case "\"TRUE\";\"TRUE\";\"FALSE\"":
                return Format("Boolean");
        }
        // "#,0.00 %;-#,0.00 %;#,0.00 %": numbers above zero, below, and zero itself.
        var parts = format.Split(';');
        var first = parts[0];
        if (parts.Length != 1 && (parts.Length != 3 || parts[1] != "-" + first || parts[2] != first))
            return Format("General");
        var thousands = first.StartsWith("#,0", StringComparison.Ordinal);
        if (!thousands && !first.StartsWith('0'))
            return Format("General");
        var at = thousands ? 3 : 1;
        var decimals = 0;
        if (at < first.Length && first[at] == '.')
        {
            while (at + 1 + decimals < first.Length && first[at + 1 + decimals] == '0')
                decimals++;
            at += decimals + 1;
        }
        var rest = first[at..];
        return rest switch
        {
            "" when parts.Length == 1 => Format(decimals > 0 ? "NumberDecimal" : "NumberWhole", decimals, thousands),
            " %" when parts.Length == 3 => Format("Percentage", decimals, thousands),
            "E+000" when parts.Length == 1 && !thousands => Format("Scientific", decimals),
            [' ', '"', .. var symbol, '"'] when parts.Length == 3 && symbol.Length > 0 && !symbol.Contains('"') => Money(symbol, decimals, thousands),
            _ => Format("General"),
        };
    }

    static XElement Format(string kind, int decimals = 0, bool thousands = false)
    {
        var format = new XElement("Format", new XAttribute("Format", kind));
        if (decimals > 0)
            format.Add(new XAttribute("Accuracy", decimals.ToString(CultureInfo.InvariantCulture)));
        if (thousands)
            format.Add(new XAttribute("ThousandSeparator", "True"));
        return format;
    }

    /// <summary>An amount of money with the sign behind it; 4096 stands for a currency of no country.</summary>
    static XElement Money(string symbol, int decimals, bool thousands)
    {
        var format = Format("Currency", decimals, thousands);
        format.Add(new XElement("Currency", new XAttribute("LCID", "4096"), new XAttribute("DisplayName", symbol), new XAttribute("Symbol", symbol), new XAttribute("PositivePattern", "3"), new XAttribute("NegativePattern", "8")));
        return format;
    }
}
