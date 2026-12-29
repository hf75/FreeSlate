using System.Globalization;
using System.Text;
using System.Xml.Linq;

namespace FreeSlate.Xlsx.Ods;

/// <summary>
/// The data styles of OpenDocument (number:number-style, currency, percentage, date, time, boolean and text styles)
/// as the number format codes of Excel, as Excel turns them into codes opening a file: each style a section, the
/// styles its conditions (style:map) apply sections before it, texts quoted, a time style that does not wrap its first
/// unit ([h]) in brackets.
/// </summary>
static class OdsNumberFormats
{
    /// <summary>The code of a data style; "General" for one that says nothing.</summary>
    public static string Code(OdsStyles styles, OdsDataStyle style)
    {
        // A boolean style is no format of Excel's: the cell shows TRUE and FALSE by itself (measured: General).
        if (style.Kind == "boolean")
            return "General";
        // The short date of the language (DD/MM/YYYY in automatic order) is Excel's short date (measured: m/d/yyyy;
        // other dates of automatic order keep their parts).
        if (style.Kind == "date" && (string?)style.Element.Attribute(OdsNs.XNumber + "automatic-order") == "true" && style.Maps.Count == 0 && ShortDate(style.Element))
            return "m/d/yyyy";
        // Conditions: value()>=0 and the like apply other styles; the style itself is the last section.
        var sections = new List<string>();
        var conditions = new List<string?>();
        var seen = new HashSet<string>(StringComparer.Ordinal) { style.Name };
        var colors = new List<string>();
        var languages = new List<string>();
        foreach (var map in style.Maps.Take(3))
        {
            if (styles.DataStyle(map.ApplyStyle) is not { } applied || !seen.Add(applied.Name))
                continue;
            var (color, language, body) = Section(applied);
            // A number style of nothing before the last is the general format (measured: [>0][h]:mm;[<1]General;), a text style of
            // nothing shows nothing (measured: General;General;;@).
            sections.Add(body.Length == 0 && applied.Kind != "text" ? "General" : body);
            colors.Add(color);
            languages.Add(language);
            conditions.Add(Condition(map.Condition));
        }
        var (mainColor, mainLanguage, main) = Section(style);
        if (sections.Count == 0)
            return main.Length == 0 ? "General" : mainColor + mainLanguage + main;
        // The usual conditions are the places of sections: positive (and zero) first, negative, zero; others are written out.
        // A text section after one condition writes it (measured: [>0]mm/dd/yy;@, but  * #,##0 ;-* #,##0 ; * -# ; @ ).
        var plain = conditions.Count switch
        {
            1 => conditions[0] is ">=0" || conditions[0] is ">0" && style.Kind != "text",
            2 => conditions[0] is ">0" && conditions[1] is "<0",
            3 => conditions[0] is ">0" && conditions[1] is "<0" && conditions[2] is "=0",
            _ => false,
        };
        // Each section: its color, its condition, its language, its parts (measured: [Green][>35][$-407]0).
        var code = new StringBuilder();
        for (var i = 0; i < sections.Count; i++)
        {
            if (i > 0)
                code.Append(';');
            code.Append(colors[i]);
            if (!plain && conditions[i] is { } condition)
                code.Append('[').Append(condition).Append(']');
            code.Append(languages[i]).Append(sections[i]);
        }
        code.Append(';').Append(mainColor).Append(mainLanguage).Append(main);
        return code.ToString();
    }

    /// <summary>Whether a date style is DD/MM/YYYY: a long day, a slash, a long month in digits, a slash, a long year.</summary>
    static bool ShortDate(XElement element)
    {
        var parts = element.Elements().Where(e => e.Name.Namespace == OdsNs.XNumber).ToList();
        return parts.Count == 5
               && parts[0].Name.LocalName == "day" && Long(parts[0])
               && parts[1].Name.LocalName == "text" && parts[1].Value == "/"
               && parts[2].Name.LocalName == "month" && Long(parts[2]) && (string?)parts[2].Attribute(OdsNs.XNumber + "textual") != "true"
               && parts[3].Name.LocalName == "text" && parts[3].Value == "/"
               && parts[4].Name.LocalName == "year" && Long(parts[4]);
    }

    /// <summary>A condition as a format code writes it: value()&gt;=0 is &gt;=0.</summary>
    static string? Condition(string condition)
    {
        var text = condition.Replace(" ", "", StringComparison.Ordinal);
        if (!text.StartsWith("value()", StringComparison.Ordinal))
            return null;
        text = text["value()".Length..];
        return text.Replace("!=", "<>", StringComparison.Ordinal);
    }

    /// <summary>
    /// One section of a code: its color, its language ([$-407], with the calendar its parts name: [$-10409] for
    /// gregorian; a currency's language goes with its symbol) and the parts of the data style in their order.
    /// </summary>
    static (string Color, string Language, string Body) Section(OdsDataStyle style)
    {
        var code = new StringBuilder();
        var element = style.Element;
        var colorName = element.Element(OdsNs.XStyle + "text-properties")?.Attribute(OdsNs.XFo + "color")?.Value is { } color && ColorName(color) is { } named
            ? "[" + named + "]" : "";
        var styleLanguage = (string?)element.Attribute(OdsNs.XNumber + "language");
        var styleCountry = (string?)element.Attribute(OdsNs.XNumber + "country");
        var prefix = "";
        if (style.Kind != "currency")
        {
            // The calendar a date's parts name goes before the language, also where there is none (measured: [$-10000]).
            var language = OdsLanguages.Number(styleLanguage, styleCountry);
            var calendar = style.Kind is "date" or "time"
                ? element.Elements().Select(e => OdsLanguages.Calendar((string?)e.Attribute(OdsNs.XNumber + "calendar"))).FirstOrDefault(c => c != 0) : 0;
            if (language > 0 || calendar > 0)
                prefix = "[$-" + OdsLanguages.Hex(calendar << 16 | language) + "]";
        }
        var elapsed = style.Kind == "time" && (string?)element.Attribute(OdsNs.XNumber + "truncate-on-overflow") == "false";
        var first = true;
        var parts = element.Elements().Where(e => e.Name.Namespace == OdsNs.XNumber).ToList();
        foreach (var part in parts)
        {
            switch (part.Name.LocalName)
            {
                case "number":
                    // A number of no decimals said is the general format (measured: min-integer-digits alone is General).
                    if (part.Attribute(OdsNs.XNumber + "decimal-places") == null && !part.Elements().Any())
                        code.Append("General");
                    else
                        Number(code, part);
                    break;
                case "scientific-number":
                    Scientific(code, part);
                    break;
                case "fraction":
                    Fraction(code, part);
                    break;
                case "text":
                    Literal(code, part.Value, style.Kind);
                    break;
                case "text-content":
                    code.Append('@');
                    break;
                case "fill-character":
                    if (part.Value.Length > 0)
                        code.Append('*').Append(part.Value[0]);
                    break;
                case "currency-symbol":
                    Currency(code, part, styleLanguage, styleCountry);
                    break;
                case "day":
                    code.Append(Long(part) ? "dd" : "d");
                    break;
                case "month":
                    code.Append(Textual(part) ? Long(part) ? "mmmm" : "mmm" : Long(part) ? "mm" : "m");
                    break;
                case "year":
                    // A year of the Japanese eras counts from the era's beginning (e).
                    if ((string?)part.Attribute(OdsNs.XNumber + "calendar") == "gengou")
                        code.Append(Long(part) ? "ee" : "e");
                    else
                        code.Append(Long(part) ? "yyyy" : "yy");
                    break;
                case "day-of-week":
                    code.Append(Long(part) ? "dddd" : "ddd");
                    break;
                case "era":
                    code.Append(Long(part) ? "ggg" : "g");
                    break;
                case "hours":
                    code.Append(Unit(Long(part) ? "hh" : "h", elapsed && first));
                    first = false;
                    break;
                case "minutes":
                    code.Append(Unit(Long(part) ? "mm" : "m", elapsed && first));
                    first = false;
                    break;
                case "seconds":
                    code.Append(Unit(Long(part) ? "ss" : "s", elapsed && first));
                    first = false;
                    if (Integer(part, "decimal-places") is > 0 and var places)
                        code.Append('.').Append('0', Math.Min(places, 3));
                    break;
                case "am-pm":
                    code.Append("AM/PM");
                    break;
            }
        }
        return (colorName, prefix, code.ToString());

        static string Unit(string unit, bool bracket) => bracket ? "[" + unit + "]" : unit;
    }

    static bool Long(XElement part) => (string?)part.Attribute(OdsNs.XNumber + "style") == "long";

    static bool Textual(XElement part) => (string?)part.Attribute(OdsNs.XNumber + "textual") == "true";

    static int? Integer(XElement part, string name) =>
        int.TryParse((string?)part.Attribute(OdsNs.XNumber + name), NumberStyles.Integer, CultureInfo.InvariantCulture, out var value) ? value : null;

    static int? Loext(XElement part, string name) =>
        int.TryParse((string?)part.Attribute(OdsNs.XLoext + name) ?? (string?)part.Attribute(OdsNs.XNumber + name), NumberStyles.Integer, CultureInfo.InvariantCulture, out var value) ? value : null;

    /// <summary>
    /// A number's digits: the integer digits shown always (0) and those shown where there are any (#), the separator
    /// of thousands, texts among the digits, the decimals shown always and those shown where there are any, the
    /// factor (a comma for each thousand). A text among the digits stands where its position says, counted in digits
    /// from the decimal point: 0 right after the last integer digit, 3 before the hundreds; one more digit stands
    /// before it (measured: position 3 with one digit shown always is #" "##0).
    /// </summary>
    static void Number(StringBuilder code, XElement part)
    {
        var integers = Math.Clamp(Integer(part, "min-integer-digits") ?? 1, 0, 30);
        var decimals = Math.Clamp(Integer(part, "decimal-places") ?? 0, 0, 30);
        var shown = Math.Clamp(Loext(part, "min-decimal-places") ?? decimals, 0, decimals);
        var grouping = (string?)part.Attribute(OdsNs.XNumber + "grouping") == "true";
        var texts = part.Elements(OdsNs.XNumber + "embedded-text")
            .Select(e => (Position: Math.Clamp(Integer(e, "position") ?? 0, 0, 30), Text: e.Value)).ToList();
        var places = grouping ? Math.Max(integers, 4) : Math.Max(integers, 1);
        // The places that stay blank where the number has no digit for them, as LibreOffice writes them.
        var blanks = Math.Clamp(Loext(part, "max-blank-integer-digits") ?? 0, 0, 30);
        places = Math.Max(places, blanks);
        foreach (var (position, _) in texts)
        {
            if (position > 0)
                places = Math.Max(places, position + 1);
        }
        // From the left: the place of each digit counted from the decimal point.
        for (var place = places; place >= 1; place--)
        {
            code.Append(place <= integers ? '0' : place <= blanks ? '?' : '#');
            if (grouping && place == 4)
                code.Append(',');
            foreach (var (position, text) in texts)
            {
                if (position == place - 1 && position > 0)
                    Literal(code, text, "number");
            }
        }
        foreach (var (position, text) in texts)
        {
            if (position == 0)
                Literal(code, text, "number");
        }
        if (decimals > 0)
            code.Append('.').Append('0', shown).Append('#', decimals - shown);
        if (double.TryParse((string?)part.Attribute(OdsNs.XNumber + "display-factor"), NumberStyles.Float, CultureInfo.InvariantCulture, out var factor) && factor > 1)
        {
            for (var f = factor; f >= 1000 && code.Length < 255; f /= 1000)
                code.Append(',');
        }
    }

    static void Scientific(StringBuilder code, XElement part)
    {
        var integers = Math.Clamp(Integer(part, "min-integer-digits") ?? 1, 0, 30);
        var decimals = Math.Clamp(Integer(part, "decimal-places") ?? 0, 0, 30);
        var shown = Math.Clamp(Loext(part, "min-decimal-places") ?? decimals, 0, decimals);
        var exponent = Math.Clamp(Integer(part, "min-exponent-digits") ?? 2, 1, 5);
        var interval = Math.Clamp(Integer(part, "exponent-interval") ?? 1, 1, 30);
        var grouping = (string?)part.Attribute(OdsNs.XNumber + "grouping") == "true";
        var digits = new StringBuilder();
        if (interval > integers)
            digits.Append('#', interval - Math.Max(integers, 1));
        digits.Append(integers == 0 ? "#" : new string('0', integers));
        if (grouping && digits.Length > 1)
            digits.Insert(digits.Length - 1, ",");
        code.Append(digits);
        if (decimals > 0)
            code.Append('.').Append('0', shown).Append('#', decimals - shown);
        code.Append((string?)part.Attribute(OdsNs.XNumber + "forced-exponent-sign") == "false" ? "E-" : "E+").Append('0', exponent);
    }

    /// <summary>A fraction: the integer part only where the style names its digits (none shown always: #), then numerator and denominator.</summary>
    static void Fraction(StringBuilder code, XElement part)
    {
        var integers = Integer(part, "min-integer-digits");
        var numerator = Math.Clamp(Integer(part, "min-numerator-digits") ?? 1, 1, 30);
        var denominator = Math.Clamp(Integer(part, "min-denominator-digits") ?? 1, 1, 30);
        if (integers is { } count)
            code.Append(count > 0 ? new string('0', Math.Min(count, 30)) : "#").Append(' ');
        code.Append('?', numerator).Append('/');
        if (Integer(part, "denominator-value") is > 0 and var value)
            code.Append(value.ToString(CultureInfo.InvariantCulture));
        else
            code.Append('?', denominator);
    }

    /// <summary>
    /// A currency symbol: with its language as Excel names a currency ([$€-407]), the style's where the symbol names
    /// none ([$USD-409]), the symbol alone where neither does.
    /// </summary>
    static void Currency(StringBuilder code, XElement part, string? styleLanguage, string? styleCountry)
    {
        var symbolLanguage = (string?)part.Attribute(OdsNs.XNumber + "language");
        var number = symbolLanguage != null
            ? OdsLanguages.Number(symbolLanguage, (string?)part.Attribute(OdsNs.XNumber + "country"))
            : OdsLanguages.Number(styleLanguage, styleCountry);
        code.Append("[$").Append(part.Value.Replace("]", "", StringComparison.Ordinal));
        if (number > 0)
            code.Append('-').Append(OdsLanguages.Hex(number));
        code.Append(']');
    }

    /// <summary>
    /// A text of a format as Excel writes it: quoted, but a percent sign of a percentage, a hyphen of a date or
    /// time (\-) and a slash of a date as they are.
    /// </summary>
    static void Literal(StringBuilder code, string text, string kind)
    {
        if (text.Length == 0)
            return;
        if (kind == "percentage" && text.IndexOf('%', StringComparison.Ordinal) is >= 0 and var sign && !Percents(code))
        {
            // " %" in languages that put a space before the sign.
            if (text[..sign] == " ")
                code.Append(' ');
            else
                Literal(code, text[..sign], "");
            code.Append('%');
            Literal(code, text[(sign + 1)..], "");
        }
        else if (text == "-" && kind is "date" or "time")
            code.Append("\\-");
        else if (text == "/" && kind is "date" or "time")
            code.Append('/');
        else
            code.Append('"').Append(text.Replace("\"", "\"\\\"\"", StringComparison.Ordinal)).Append('"');
    }

    /// <summary>Whether the section a code ends with has a percent sign that is none of its texts.</summary>
    static bool Percents(StringBuilder code)
    {
        var (quoted, found) = (false, false);
        for (var i = 0; i < code.Length; i++)
        {
            if (code[i] == '"')
                quoted = !quoted;
            else if (!quoted)
                found = code[i] == '%' || found && code[i] != ';';
        }
        return found;
    }

    /// <summary>The name of a section's color in a code where it is one of Excel's names; black and the others are left out (measured).</summary>
    static string? ColorName(string color) => color.ToLowerInvariant() switch
    {
        "#0000ff" => "Blue",
        "#00ffff" => "Cyan",
        "#00ff00" => "Green",
        "#ff00ff" => "Magenta",
        "#ff0000" => "Red",
        "#ffffff" => "White",
        "#ffff00" => "Yellow",
        _ => null,
    };
}
