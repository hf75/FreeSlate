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
        script = format.NumberSections.Length > 0 ? OdsLanguages.Script(Numerals.Script(format.NumberSections[0], culture)) : null;
        if (OfReader?.Contains(format.Code) == true)
        {
            Section(name, "date-style", format.NumberSections[0], [], automatic: true);
            return "date";
        }
        var numbers = format.NumberSections.Select(Shown).ToList();
        // The system's long date is the one of the language to LibreOffice; what other programs show is written out.
        var system = format.NumberSections.Length == 1 && format.NumberSections[0].SystemDate;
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
            Section(name, Kind(numbers[0]), numbers[0], [], automatic: system, language: system);
            return type;
        }
        // The conditions sections have without saying so: numbers above zero, or from zero on, first; those below; the rest. A single one before a text's
        // is that of all numbers, as Excel writes it: with a second condition for those below zero they would lose their minus sign in LibreOffice (measured).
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

    /// <summary>Whether a piece is a currency's sign: the user's own, or one a tag names ([$€-407], [$USD]).</summary>
    static bool IsMoney(FormatToken token) => token.Kind == TokenKind.Currency || token is { Kind: TokenKind.Literal, Text.Length: > 0 } && token.Raw.StartsWith("[$", StringComparison.Ordinal);

    static string Kind(FormatSection section) => section.Kind switch
    {
        SectionKind.Date => Has(section, IsDay) ? "date-style" : "time-style",
        SectionKind.Text => "text-style",
        // A currency has a number of a fixed form beside its sign: no exponent, no fraction, not one in the general format, which LibreOffice shows with two decimals there.
        _ when section.Kind != SectionKind.General && !section.Scientific && !section.Fraction && Has(section, IsMoney) => "currency-style",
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

    void Section(string name, string kind, FormatSection section, List<(string Condition, string Style)> maps, bool automatic = false, bool language = false)
    {
        output.Start("number:" + kind).Attr("style:name", name).Attr("number:automatic-order", automatic ? "true" : null).Attr("number:format-source", language ? "language" : null);
        money = kind == "currency-style";
        // The language of a currency goes with its sign: at the style LibreOffice would take that language's separators (measured).
        var isDate = section.Kind == SectionKind.Date;
        var spoken = OdsLanguages.Name(!isDate && Has(section, IsMoney) ? Spoken(section) : section.Language);
        var digits = script;
        // Digits of another script go with their language, in all sections alike: LibreOffice mixes them up else (measured). A date's own names go before them.
        if (digits is { } of && !isDate)
            spoken = (of.Language, of.Country);
        else if (spoken != null && spoken.Value.Language != digits?.Language)
            digits = null;
        if (spoken is { } named)
            output.Attr("number:language", named.Language).Attr("number:country", named.Country);
        // Those of a date stand one by one, East Asian ones of a number in the general format in words: what Excel shows.
        if (digits is { } shown && kind != "text-style")
        {
            output.Attr("number:transliteration-format", shown.One.ToString()).Attr("number:transliteration-language", shown.Language).Attr("number:transliteration-country", shown.Country)
                .Attr("number:transliteration-style", section.Kind == SectionKind.General && shown.Language is "zh" or "ja" or "ko" ? "long" : "short");
        }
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

    /// <summary>The digits of another script the format being written has its numbers in; null for the common ones.</summary>
    (char One, string Language, string Country)? script;

    /// <summary>Whether the section being written is a currency's whose sign has not come yet.</summary>
    bool money;

    /// <summary>A text put together of pieces that show as they are, and the signs in whose widths it leaves room.</summary>
    sealed class Words
    {
        readonly StringBuilder text = new(), rooms = new();

        public void Add(string? piece) => text.Append(piece);

        /// <summary>
        /// The room of a sign (_x): blanks, as many as LibreOffice takes for it, and the sign with the place they begin at where that is not the text's beginning
        /// (measured: the rooms of ")", "0" and "%" one after the other are ")_01_%3").
        /// </summary>
        public void Room(string? sign)
        {
            if (sign is { Length: 1 })
            {
                rooms.Append(rooms.Length > 0 ? "_" : "").Append(sign);
                if (text.Length > 0)
                    rooms.Append(CultureInfo.InvariantCulture, $"{text.Length}");
            }
            text.Append(' ', SaidText.Room(sign));
        }

        /// <summary>Writes the text, where there is one, and begins a new one.</summary>
        /// <param name="position">Where it stands among the digits of a number, from the decimal sign on to the left, behind it below zero; null for one beside them.</param>
        public void Write(Markup output, int? position = null)
        {
            if (text.Length == 0)
                return;
            output.Start(position == null ? "number:text" : "number:embedded-text").Attr("number:position", position?.ToString(CultureInfo.InvariantCulture))
                .Attr("loext:blank-width-char", rooms.Length > 0 ? rooms.ToString() : null).Text(text.ToString()).End();
            text.Clear();
            rooms.Clear();
        }
    }

    readonly Words literal = new();

    /// <summary>Writes the text gathered from the pieces that show as they are.</summary>
    void Flush() => literal.Write(output);

    /// <summary>The number a tag names a language by ([$€-407], [$-409]); 0 for none.</summary>
    static int Tagged(FormatToken token)
    {
        var dash = token.Raw.LastIndexOf('-');
        return dash > 0 && uint.TryParse(token.Raw.AsSpan(dash + 1).TrimEnd(']'), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var number) ? (int)(number & 0xFFFF) : 0;
    }

    /// <summary>The language of a section with a currency that a tag of its own names ([$-409]); 0 for none.</summary>
    static int Spoken(FormatSection section) => section.Tokens.Where(t => t.Kind == TokenKind.Literal && t.Raw.StartsWith("[$-", StringComparison.Ordinal)).Select(Tagged).LastOrDefault();

    void Plain(in FormatToken token)
    {
        if (money && IsMoney(token))
        {
            literal.Write(output);
            output.Start("number:currency-symbol");
            // A tag for the euro in general ([$€-2]) names no language.
            if (Tagged(token) is >= 0x400 and var tagged && OdsLanguages.Name(tagged) is { } of)
                output.Attr("number:language", of.Language).Attr("number:country", of.Country);
            output.Text(token.Kind == TokenKind.Currency ? culture.CurrencySymbol : token.Text!).End();
            money = false;
            return;
        }
        switch (token.Kind)
        {
            case TokenKind.Literal:
                literal.Add(token.Text);
                break;
            case TokenKind.Currency:
                literal.Add(culture.CurrencySymbol);
                break;
            case TokenKind.Blank:
                literal.Room(token.Text);
                break;
            case TokenKind.Fill:
                Flush();
                output.Start("number:fill-character").Text(token.Text ?? " ").End();
                break;
            case TokenKind.Percent:
                literal.Add("%");
                break;
            case TokenKind.Slash:
                literal.Add("/");
                break;
            case TokenKind.Point:
                literal.Add(culture.DecimalSeparator.ToString());
                break;
            case TokenKind.Comma when token.Role == TokenRole.None:
                literal.Add(culture.GroupSeparator.ToString());
                break;
            case TokenKind.At:
                Flush();
                output.Start("number:text-content").End();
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
            Fraction(section, tokens);
            return;
        }
        int integers = 0, decimals = 0, shown = 0, exponents = 0, placed = 0, blanks = 0, gaps = 0;
        var forced = true;
        // The texts among the digits, each with how many stand before it, of the whole part or of the decimals.
        var inside = new List<(int Digits, bool Decimal, Words Text)>();
        var after = new List<FormatToken>();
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
                    (shown, gaps) = (decimals, 0);
                else if (token.Kind == TokenKind.Question)
                    gaps++;
            }
            else if (token.IsDigit)
            {
                placed++;
                // From the first zero on every place shows a digit.
                if (token.Kind == TokenKind.Zero || integers > 0)
                    integers++;
                if (token.Kind == TokenKind.Question)
                    blanks++;
            }
            else if (token.Kind is TokenKind.Literal or TokenKind.Blank or TokenKind.Percent or TokenKind.Currency)
            {
                if (section.Scientific)
                    after.Add(token);
                else
                {
                    var before = point ? decimals : placed;
                    if (inside.Count == 0 || inside[^1] is var last && (last.Digits != before || last.Decimal != point))
                        inside.Add((before, point, new Words()));
                    if (token.Kind == TokenKind.Blank)
                        inside[^1].Text.Room(token.Text);
                    else
                        inside[^1].Text.Add(token.Kind == TokenKind.Percent ? "%" : token.Kind == TokenKind.Currency ? culture.CurrencySymbol : token.Text);
                }
            }
        }
        output.Start(section.Scientific ? "number:scientific-number" : "number:number").Attr("number:decimal-places", decimals).Attr("number:min-decimal-places", shown);
        // What decimals a number does not have leave: blanks (?) or nothing (#).
        if (decimals > shown && !section.Scientific)
            output.Attr("number:decimal-replacement", gaps > 0 ? " " : shown == 0 ? "" : null);
        output.Attr("number:min-integer-digits", integers);
        // Places that stay blank. LibreOffice counts them among those of the attribute before, Excel does not know them: beside zeros they are left out, which would be too many or too few for one of both.
        if (blanks > 0 && integers == 0)
            output.Attr("loext:max-blank-integer-digits", blanks);
        if (section.Grouping)
            output.Attr("number:grouping", "true");
        if (section.Scientific)
            output.Attr("number:min-exponent-digits", Math.Max(1, exponents)).Attr("number:exponent-interval", Math.Max(1, placed)).Attr("number:forced-exponent-sign", forced ? "true" : "false");
        else if (section.Scaling > 0)
            output.Attr("number:display-factor", Math.Pow(1000, section.Scaling).ToString("0", CultureInfo.InvariantCulture));
        // A text between the digits stands so many of them before the decimal sign, one among the decimals below zero: -1 right behind the sign (measured).
        foreach (var (digits, isDecimal, text) in inside)
            text.Write(output, isDecimal ? -digits - 1 : placed - digits);
        output.End();
        foreach (var token in after)
            Plain(token);
    }

    /// <summary>
    /// A fraction. A style says how many places its numerator and denominator have at the least and the most (?/? and #?/#?), LibreOffice also from which on they show zeros,
    /// and what stands between the whole number and the fraction where that is not a blank (measured).
    /// </summary>
    void Fraction(FormatSection section, ReadOnlySpan<FormatToken> tokens)
    {
        // The places of each part: all, those from the first that is no number sign on, those from the first zero on.
        static void Count(ref (int All, int Least, int Zeros) part, TokenKind kind)
        {
            part.All++;
            part.Least += kind != TokenKind.Hash || part.Least > 0 ? 1 : 0;
            part.Zeros += kind == TokenKind.Zero || part.Zeros > 0 ? 1 : 0;
        }
        (int All, int Least, int Zeros) whole = default, above = default, below = default;
        var blanks = 0;
        var joint = new StringBuilder();
        foreach (var token in tokens)
        {
            if (token.IsDigit && token.Role == TokenRole.Integer)
            {
                Count(ref whole, token.Kind);
                blanks += token.Kind == TokenKind.Question ? 1 : 0;
            }
            else if (token.IsDigit && token.Role == TokenRole.Numerator)
                Count(ref above, token.Kind);
            else if (token.IsDigit && token.Role == TokenRole.Denominator)
                Count(ref below, token.Kind);
            else if (whole.All > 0 && above.All == 0)
                joint.Append(token.Kind == TokenKind.Blank ? " " : token.Kind == TokenKind.Literal ? token.Text : "");
        }
        output.Start("number:fraction").Attr("number:min-integer-digits", whole.All > 0 ? whole.Zeros.ToString(CultureInfo.InvariantCulture) : null);
        if (blanks > 0 && whole.Zeros == 0)
            output.Attr("loext:max-blank-integer-digits", blanks);
        output.Attr("number:grouping", section.Grouping ? "true" : null).Attr("loext:integer-fraction-delimiter", whole.All > 0 && joint.ToString() is not (" " or "") and var between ? between : null)
            .Attr("number:min-numerator-digits", Math.Max(1, above.Least)).Attr("loext:max-numerator-digits", Math.Max(1, above.All)).Attr("loext:zeros-numerator-digits", above.Zeros > 0 ? above.Zeros.ToString(CultureInfo.InvariantCulture) : null);
        if (section.FixedDenominator > 0)
            output.Attr("number:denominator-value", section.FixedDenominator);
        else
        {
            output.Attr("number:min-denominator-digits", Math.Max(1, below.Least)).Attr("number:max-denominator-value", (int)Math.Pow(10, Math.Clamp(below.All, 1, 8)) - 1)
                .Attr("loext:zeros-denominator-digits", below.Zeros > 0 ? below.Zeros.ToString(CultureInfo.InvariantCulture) : null);
        }
        output.End();
    }

    void Dates(FormatSection section)
    {
        // A calendar a tag names is that of all days, months and years.
        var calendar = OdsLanguages.CalendarName(section.CalendarInUse);
        for (var i = 0; i < section.Tokens.Length; i++)
        {
            var token = section.Tokens[i];
            switch (token.Kind)
            {
                case TokenKind.Year or TokenKind.EraYear or TokenKind.Buddhist:
                    Part("year", token.Kind == TokenKind.EraYear ? token.Count > 1 : token.Count > 2,
                        token.Kind == TokenKind.EraYear && (section.Language == 0x411 || Has(section, t => t.Kind == TokenKind.Era)) ? "gengou" : token.Kind == TokenKind.Buddhist ? "buddhist" : calendar);
                    break;
                case TokenKind.Month or TokenKind.MonthOrMinute:
                    Flush();
                    output.Start("number:month").Attr("number:style", token.Count is 2 or 4 ? "long" : null).Attr("number:textual", token.Count > 2 ? "true" : null).Attr("number:calendar", calendar).End();
                    break;
                case TokenKind.Day:
                    Part(token.Count > 2 ? "day-of-week" : "day", token.Count is 2 or > 3, calendar);
                    break;
                case TokenKind.Era:
                    Part("era", token.Count > 2, "gengou");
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
                    literal.Add(culture.Words.DateSeparator.ToString());
                    break;
                case TokenKind.TimeSeparator:
                    literal.Add(culture.Words.TimeSeparator.ToString());
                    break;
                case TokenKind.Point:
                    literal.Add(".");
                    break;
                case TokenKind.Comma:
                    literal.Add(",");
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
