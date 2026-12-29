using System.Globalization;
using System.Text;
using FreeSlate.Xlsx.Formats;
using FreeSlate.Xlsx.Styles;
using FreeSlate.Xlsx.Xlsb;

namespace FreeSlate.Xlsx.Ods;

/// <summary>
/// Number formats as the data styles of an OpenDocument file, written as Excel writes them (measured): the last
/// section of a code is the style itself, those before it are styles of their own which conditions apply (value()&gt;=0),
/// a section with days is a date style, one of hours alone a time style, one with a percent sign or a currency sign
/// a percentage or currency style.
/// </summary>
/// <param name="told">Whether the styles are called by what they say (see <see cref="OdsTold"/>).</param>
sealed class OdsNumberStyles(Markup output, Culture culture, Stylesheet styles, bool told = false)
{
    readonly Dictionary<string, (string Name, string Type)> known = new(StringComparer.Ordinal);

    /// <summary>The codes of dates in the order of the reader's language, where the workbook was read from a file that has such ones.</summary>
    public HashSet<string>? OfReader { get; init; }
    int count;

    /// <summary>The name of the data style of a format, and the type values shown by it have (float, percentage, currency, date, time).</summary>
    public (string Name, string Type) Style(NumberFormat format)
    {
        if (known.TryGetValue(format.Code, out var style))
            return style;
        if (told)
        {
            // Codes that differ only in what a data style cannot say are one.
            var piece = Markup.Piece();
            var type = new OdsNumberStyles(piece, culture, styles) { OfReader = OfReader }.Write("N@", format);
            var said = Encoding.UTF8.GetString(piece.Written);
            var called = OdsTold.Called("N", said);
            if (known.Values.All(k => k.Name != called))
                output.Raw(said.Replace("\"N@", "\"" + called, StringComparison.Ordinal));
            return known[format.Code] = (called, type);
        }
        var name = "N" + count++.ToString(CultureInfo.InvariantCulture);
        return known[format.Code] = (name, Write(name, format));
    }

    string Write(string name, NumberFormat format)
    {
        // The system's short date is one of automatic order, which every program shows as its language has it (both Excel and LibreOffice read it so; measured).
        if (format.Code.Equals("m/d/yyyy", StringComparison.OrdinalIgnoreCase))
        {
            output.Start("number:date-style").Attr("style:name", name).Attr("number:automatic-order", "true");
            foreach (var part in (ReadOnlySpan<string>)["day", "month", "year"])
            {
                if (part != "day")
                    output.Start("number:text").Text("/").End();
                output.Start("number:" + part).Attr("number:style", "long").End();
            }
            output.End();
            return "date";
        }
        if (OfReader?.Contains(format.Code) == true)
        {
            Section(name, "date-style", format.NumberSections[0], [], automatic: true);
            return "date";
        }
        var numbers = format.NumberSections.Select(Shown).ToList();
        // A section that shows a text as it is changes nothing.
        var text = format.TextSection is { } own && !(own.Tokens is [{ Kind: TokenKind.At }] && own.Color == 0) ? own : null;
        if (numbers.Count == 0)
        {
            Section(name, "text-style", format.TextSection ?? FormatSection.GeneralSection, []);
            return "float";
        }
        var type = Type(numbers[0]);
        if (numbers.Count == 1 && text == null && !numbers[0].HasCondition)
        {
            Section(name, Kind(numbers[0]), numbers[0], []);
            return type;
        }
        // The conditions sections have without saying so: numbers above zero, or from zero on, first; those below; the rest.
        var conditions = new List<string>();
        for (var i = 0; i < numbers.Count; i++)
        {
            var section = numbers[i];
            conditions.Add(section.HasCondition ? Condition(section)
                : i == 0 ? numbers.Count == 3 || numbers.Count == 2 && numbers[1].HasCondition ? "value()>0" : "value()>=0"
                : i == 1 ? "value()<0" : "value()=0");
        }
        if (text == null && numbers.Count == 1)
        {
            // One section with a condition: what it does not take shows as a number does.
            numbers.Add(FormatSection.GeneralSection);
            conditions.Add("");
        }
        var maps = new List<(string Condition, string Style)>();
        var last = text ?? numbers[^1];
        for (var i = 0; i < (text == null ? numbers.Count - 1 : numbers.Count); i++)
        {
            var part = name + "P" + i.ToString(CultureInfo.InvariantCulture);
            Section(part, Kind(numbers[i]), numbers[i], []);
            maps.Add((conditions[i], part));
        }
        if (text != null && numbers.Count == 1 && !numbers[0].HasCondition)
            maps.Add(("value()<0", maps[0].Style));
        Section(name, text != null ? "text-style" : Kind(last), last, maps);
        return type;
    }

    /// <summary>The section as the culture shows it: the system's long date and time stand for what they are there.</summary>
    FormatSection Shown(FormatSection section) => section.SystemDate || section.SystemTime
        ? NumberFormat.Parse(section.SystemDate ? culture.Words.LongDate : culture.Words.LongTime).NumberSections[0] : section;

    static string Condition(FormatSection section) => "value()" + section.Operator switch
    {
        ConditionOperator.Less => "<",
        ConditionOperator.LessOrEqual => "<=",
        ConditionOperator.Greater => ">",
        ConditionOperator.GreaterOrEqual => ">=",
        ConditionOperator.Equal => "=",
        _ => "!=",
    } + section.Operand.ToString("R", CultureInfo.InvariantCulture);

    static bool Has(FormatSection section, Func<FormatToken, bool> which) => section.Tokens.Any(which);

    static bool IsDay(FormatToken token) => token.Kind is TokenKind.Year or TokenKind.Month or TokenKind.Day or TokenKind.Era or TokenKind.EraYear or TokenKind.Buddhist;

    static string Kind(FormatSection section) => section.Kind switch
    {
        SectionKind.Date => Has(section, IsDay) ? "date-style" : "time-style",
        SectionKind.Text => "text-style",
        _ when Has(section, t => t.Kind == TokenKind.Currency) => "currency-style",
        _ when section.Percents > 0 => "percentage-style",
        SectionKind.General => "number-style",
        _ => section.HasDigits ? "number-style" : "text-style",
    };

    static string Type(FormatSection section) => Kind(section) switch
    {
        "date-style" => "date",
        "time-style" => "time",
        "percentage-style" => "percentage",
        "currency-style" => "currency",
        _ => "float",
    };

    void Section(string name, string kind, FormatSection section, List<(string Condition, string Style)> maps, bool automatic = false)
    {
        output.Start("number:" + kind).Attr("style:name", name);
        if (automatic)
            output.Attr("number:automatic-order", "true");
        var language = section.Language & 0xFFFF;
        if (language != 0 && OdsLanguages.Name(language) is { } spoken)
            output.Attr("number:language", spoken.Language).Attr("number:country", spoken.Country);
        else if (kind == "currency-style" && section.Tokens.FirstOrDefault(t => t.Kind == TokenKind.Currency) is var sign && CurrencyLanguage(sign) is { } of)
            output.Attr("number:language", of.Language).Attr("number:country", of.Country);
        if (section.HasElapsed)
            output.Attr("number:truncate-on-overflow", "false");
        if (section.Color > 0 && Color(section) is { } color)
            output.Start("style:text-properties").Attr("fo:color", color).End();
        if (section.Kind == SectionKind.Date)
            Dates(section);
        else
            Numbers(section);
        foreach (var (condition, style) in maps)
            output.Start("style:map").Attr("style:condition", condition).Attr("style:apply-style-name", style).End();
        output.End();
    }

    /// <summary>The color of a section: the eight with a name, or one of the workbook's numbered ones.</summary>
    string? Color(FormatSection section) => section.ColorNumbered
        ? styles.Resolve(StyleColor.FromPalette(section.Color + 7)) is { } rgb ? OdsWriter.Hex(rgb) : null
        : section.Color switch { 1 => "#000000", 2 => "#FFFFFF", 3 => "#FF0000", 4 => "#00FF00", 5 => "#0000FF", 6 => "#FFFF00", 7 => "#FF00FF", 8 => "#00FFFF", _ => null };

    readonly StringBuilder literal = new();

    /// <summary>Writes the text gathered from the pieces that show as they are.</summary>
    void Flush()
    {
        if (literal.Length == 0)
            return;
        output.Start("number:text").Text(literal.ToString()).End();
        literal.Clear();
    }

    static (string Language, string? Country)? CurrencyLanguage(FormatToken token)
    {
        // [$€-407]: the sign and the language it is written in.
        var dash = token.Raw.LastIndexOf('-');
        return dash > 0 && int.TryParse(token.Raw.AsSpan(dash + 1).TrimEnd(']'), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var number) ? OdsLanguages.Name(number & 0xFFFF) : null;
    }

    void Plain(in FormatToken token)
    {
        switch (token.Kind)
        {
            case TokenKind.Literal:
                literal.Append(token.Text);
                break;
            case TokenKind.Blank:
                // The room of a character is a blank there.
                literal.Append(' ');
                break;
            case TokenKind.Fill:
                Flush();
                output.Start("number:fill-character").Text(token.Text ?? " ").End();
                break;
            case TokenKind.Percent:
                literal.Append('%');
                break;
            case TokenKind.Slash:
                literal.Append('/');
                break;
            case TokenKind.Point:
                literal.Append(culture.DecimalSeparator);
                break;
            case TokenKind.Comma when token.Role == TokenRole.None:
                literal.Append(culture.GroupSeparator);
                break;
            case TokenKind.At:
                Flush();
                output.Start("number:text-content").End();
                break;
            case TokenKind.Currency:
                Flush();
                output.Start("number:currency-symbol");
                if (CurrencyLanguage(token) is { } of)
                    output.Attr("number:language", of.Language).Attr("number:country", of.Country);
                output.Text(token.Text is null or "$" && token.Raw == "$" ? culture.CurrencySymbol : token.Text ?? "").End();
                break;
        }
    }

    void Numbers(FormatSection section)
    {
        var tokens = section.Tokens;
        if (section.Kind == SectionKind.General)
        {
            foreach (var token in tokens)
            {
                if (token.Kind != TokenKind.General)
                {
                    Plain(token);
                    continue;
                }
                Flush();
                output.Start("number:number").Attr("number:min-integer-digits", 1).End();
            }
            if (tokens.Length == 0)
                output.Start("number:number").Attr("number:min-integer-digits", 1).End();
            Flush();
            return;
        }
        var first = Array.FindIndex(tokens, t => t.IsDigit || t.Kind == TokenKind.Point && section.HasDigits);
        var last = Array.FindLastIndex(tokens, t => t.IsDigit || t.Kind is TokenKind.Point or TokenKind.Exponent || t.Kind == TokenKind.Comma && t.Role is TokenRole.Scaling or TokenRole.Grouping
            || t.Role is TokenRole.FixedDenominator or TokenRole.Denominator);
        for (var i = 0; i < tokens.Length; i++)
        {
            if (first < 0 || i < first || i > last)
            {
                Plain(tokens[i]);
                continue;
            }
            Flush();
            Digits(section, tokens.AsSpan(first, last - first + 1));
            i = last;
        }
        Flush();
    }

    /// <summary>The digits of a number, a scientific number or a fraction from its first to its last place.</summary>
    void Digits(FormatSection section, ReadOnlySpan<FormatToken> tokens)
    {
        if (section.Fraction)
        {
            var whole = 0;
            var zeros = 0;
            foreach (var token in tokens)
            {
                if (!token.IsDigit || token.Role != TokenRole.Integer)
                    continue;
                whole++;
                zeros += token.Kind == TokenKind.Zero ? 1 : 0;
            }
            output.Start("number:fraction").Attr("number:min-integer-digits", whole > 0 ? zeros.ToString(CultureInfo.InvariantCulture) : null).Attr("number:min-numerator-digits", Math.Max(1, section.NumeratorDigits));
            if (section.FixedDenominator > 0)
                output.Attr("number:denominator-value", section.FixedDenominator);
            else
                output.Attr("number:min-denominator-digits", Math.Max(1, section.DenominatorDigits)).Attr("number:max-denominator-value", (int)Math.Pow(10, Math.Min(section.DenominatorDigits, 8)) - 1);
            output.End();
            return;
        }
        int integers = 0, decimals = 0, shown = 0, exponents = 0, placed = 0, blanks = 0;
        var forced = true;
        var after = new StringBuilder();
        var inside = new List<(int Digits, string Text)>();
        var point = false;
        foreach (var token in tokens)
        {
            if (token.Kind == TokenKind.Point)
                point = true;
            else if (token.Kind == TokenKind.Exponent)
                forced = !token.Raw.EndsWith('-');
            else if (token.IsDigit && token.Role == TokenRole.ExponentDigit)
                exponents++;
            else if (token.IsDigit && point)
            {
                decimals++;
                if (token.Kind == TokenKind.Zero)
                    shown = decimals;
            }
            else if (token.IsDigit)
            {
                placed++;
                // From the first zero on every place shows a digit.
                if (token.Kind == TokenKind.Zero || integers > 0)
                    integers++;
                if (token.Kind == TokenKind.Question || blanks > 0)
                    blanks++;
            }
            else if (token.Kind is TokenKind.Literal or TokenKind.Blank or TokenKind.Percent)
            {
                var piece = token.Kind == TokenKind.Blank ? " " : token.Kind == TokenKind.Percent ? "%" : token.Text ?? "";
                if (point || section.Scientific)
                    after.Append(piece);
                else
                    inside.Add((placed, piece));
            }
        }
        output.Start(section.Scientific ? "number:scientific-number" : "number:number").Attr("number:decimal-places", decimals).Attr("number:min-decimal-places", shown).Attr("number:min-integer-digits", integers);
        if (blanks > integers)
            output.Attr("loext:max-blank-integer-digits", blanks);
        if (section.Grouping)
            output.Attr("number:grouping", "true");
        if (section.Scientific)
            output.Attr("number:min-exponent-digits", Math.Max(1, exponents)).Attr("number:exponent-interval", Math.Max(1, placed)).Attr("number:forced-exponent-sign", forced ? "true" : "false");
        else if (section.Scaling > 0)
            output.Attr("number:display-factor", Math.Pow(1000, section.Scaling).ToString("0", CultureInfo.InvariantCulture));
        // A text between the digits stands so many of them before the decimal sign.
        foreach (var (digits, piece) in inside)
            output.Start("number:embedded-text").Attr("number:position", placed - digits).Text(piece).End();
        output.End();
        literal.Append(after);
    }

    void Dates(FormatSection section)
    {
        for (var i = 0; i < section.Tokens.Length; i++)
        {
            var token = section.Tokens[i];
            switch (token.Kind)
            {
                case TokenKind.Year or TokenKind.EraYear or TokenKind.Buddhist:
                    Part("year", token.Kind == TokenKind.EraYear ? token.Count > 1 : token.Count > 2, token.Kind == TokenKind.EraYear && ((section.Language & 0xFFFF) == 0x411 || Has(section, t => t.Kind == TokenKind.Era)) ? "gengou" : token.Kind == TokenKind.Buddhist ? "buddhist" : null);
                    break;
                case TokenKind.Month or TokenKind.MonthOrMinute:
                    Flush();
                    output.Start("number:month").Attr("number:style", token.Count is 2 or 4 ? "long" : null).Attr("number:textual", token.Count > 2 ? "true" : null).End();
                    break;
                case TokenKind.Day:
                    Part(token.Count > 2 ? "day-of-week" : "day", token.Count is 2 or > 3);
                    break;
                case TokenKind.Era:
                    Part("era", token.Count > 2);
                    break;
                case TokenKind.Hour or TokenKind.ElapsedHours:
                    Part("hours", token.Count > 1);
                    break;
                case TokenKind.Minute or TokenKind.ElapsedMinutes:
                    Part("minutes", token.Count > 1);
                    break;
                case TokenKind.Second or TokenKind.ElapsedSeconds:
                    Flush();
                    output.Start("number:seconds").Attr("number:style", token.Count > 1 ? "long" : null);
                    // The decimals of a second belong to it: ss.00.
                    var next = Array.FindIndex(section.Tokens, i + 1, t => t.Kind == TokenKind.SubSecond);
                    if (next > 0 && next <= i + 2)
                    {
                        output.Attr("number:decimal-places", section.Tokens[next].Count);
                        i = next;
                    }
                    output.End();
                    break;
                case TokenKind.SubSecond:
                    break;
                case TokenKind.AmPm:
                    Flush();
                    output.Start("number:am-pm").End();
                    break;
                case TokenKind.DateSeparator or TokenKind.Slash:
                    literal.Append(culture.Words.DateSeparator);
                    break;
                case TokenKind.TimeSeparator:
                    literal.Append(culture.Words.TimeSeparator);
                    break;
                case TokenKind.Point:
                    literal.Append('.');
                    break;
                case TokenKind.Comma:
                    literal.Append(',');
                    break;
                default:
                    Plain(token);
                    break;
            }
        }
        Flush();
    }

    void Part(string name, bool wide, string? calendar = null)
    {
        Flush();
        output.Start("number:" + name).Attr("number:style", wide ? "long" : null).Attr("number:calendar", calendar).End();
    }
}
