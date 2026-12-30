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
        if (!styles.ByOthers)
            return Plain(styles, style);
        // A date beside a text, as Excel has them (mm/dd/yy;@), is a text style whose condition applies the date's.
        var applied = style.Maps.ConvertAll(map => styles.DataStyle(map.ApplyStyle));
        if ((style.Kind == "text" && applied.Count == 1 ? applied[0] : style) is { Kind: "date", Maps.Count: 0 } date && OfLanguage(styles, date) is { } own)
            return own;
        return style.Kind == "date" || applied.Exists(a => a?.Kind == "date") ? Fixed(Plain(styles, style)) : Plain(styles, style);
    }

    /// <summary>
    /// The dates in files of LibreOffice that stand in the order and with the signs of a language, their reader's or the one they name:
    /// those of automatic order whose parts are as long as in one of its own forms, and ones whose format comes from the language, which
    /// are its short or its long date whatever their parts (measured). Null for others, which keep their parts. Excel has a format only
    /// for one with the whole year: the others are told apart by a section for texts (";@"), and shown in the reader's order by
    /// <see cref="InOrder"/>.
    /// </summary>
    static string? OfLanguage(OdsStyles styles, OdsDataStyle style)
    {
        var element = style.Element;
        if ((string?)element.Attribute(OdsNs.XNumber + "automatic-order") != "true")
            return null;
        var parts = element.Elements().Where(e => e.Name.Namespace == OdsNs.XNumber && e.Name.LocalName != "text").ToList();
        XElement? Part(string name) => parts.Find(p => p.Name.LocalName == name);
        var textual = (string?)Part("month")?.Attribute(OdsNs.XNumber + "textual") == "true";
        // The parts by their letters, long ones by capitals; b is a month in letters.
        string Letter(string name, char letter) => Part(name) is { } part ? (Long(part) ? char.ToUpperInvariant(letter) : letter).ToString() : "";
        var (weekday, date) = (Letter("day-of-week", 'w'), Letter("day", 'd') + Letter("month", textual ? 'b' : 'm') + Letter("year", 'y'));
        var time = Part("hours") != null && Part("minutes") != null ? Part("seconds") != null ? 2 : 1 : 0;
        if (parts.Count != weekday.Length + date.Length + parts.Count(p => p.Name.LocalName is "hours" or "minutes" or "seconds" or "am-pm"))
            return null;
        var fromLanguage = date.Length == 3 && (string?)element.Attribute(OdsNs.XNumber + "format-source") == "language";
        var formed = time > 0 ? weekday.Length == 0 && date.Length == 3 && (time == 2 || date[2] == 'Y') : Forms.Contains(weekday + date);
        if (!fromLanguage && !formed)
            return null;
        // One that names its language has its parts as that one has them, unless they stand in the order of another.
        if ((string?)element.Attribute(OdsNs.XNumber + "language") is { Length: > 0 } language and not "none")
        {
            var country = (string?)element.Attribute(OdsNs.XNumber + "country");
            var region = country is { Length: > 0 } and not "none" ? language + "-" + country : language;
            var culture = Culture.Get(region);
            var code = !fromLanguage || weekday.Length > 0 || textual || time > 0
                ? null : ShortDates.Split('\n').FirstOrDefault(line => line.TrimEnd().Split(' ').AsSpan(1).Contains(region))?.Split(' ')[0].Replace('_', ' ');
            if (code == null)
            {
                if (textual || weekday.Length > 0 ? !formed : fromLanguage && time > 0)
                    return null;
                var order = parts.Where(p => p.Name.LocalName is "day" or "month" or "year").Select(p => p.Name.LocalName[0]).ToList();
                if (order.SequenceEqual(Order(culture, textual && time == 0).Where(order.Contains)))
                    return null;
                code = Fixed(InOrder(Plain(styles, style), culture), culture.Words.DateSeparator);
            }
            return (OdsLanguages.Number(language, country) is > 0 and var number ? "[$-" + OdsLanguages.Hex(number) + "]" : "") + Fixed(code);
        }
        if (fromLanguage)
            return weekday.Length > 0 ? LongDate : time > 0 ? "m/d/yyyy h:mm" : "m/d/yyyy";
        if (time == 1 || time == 0 && weekday + date == "DMY")
            return time > 0 ? "m/d/yyyy h:mm" : "m/d/yyyy";
        var own = Fixed(Plain(styles, style)) + ";@";
        styles.Dates.Add(own);
        return own;
    }

    /// <summary>The system's long date.</summary>
    const string LongDate = "[$-F800]dddd\\,\\ mmmm\\ dd\\,\\ yyyy";

    /// <summary>The forms of dates LibreOffice knows in every language (measured): their parts by their letters, long ones by capitals, b for a month in letters.</summary>
    static readonly HashSet<string> Forms = ["DMY", "DMy", "dBY", "dbY", "dby", "Db", "My", "wdby", "wdBY", "WdBY"];

    /// <summary>The short dates LibreOffice shows in languages (measured with version 26.8); a blank is written as _.</summary>
    const string ShortDates = """
        dd.mm.yy de-DE et-EE lb-LU nb-NO sr-RS tr-TR
        dd.mm.yyyy de-AT ro-RO
        d.mm.yy de-CH fr-CH hr-HR it-CH
        d.mm.yyyy is-IS
        d.m.yy bg-BG lv-LV mk-MK ru-RU sl-SI uk-UA
        d.m.yyyy fi-FI
        d._m._yyyy cs-CZ sk-SK
        dd/mm/yy en-GB en-IE en-IN ga-IE id-ID it-IT pt-BR
        dd/mm/yyyy fr-FR
        d/mm/yy ca-ES en-AU en-NZ es-AR es-ES es-MX fr-BE gl-ES nl-BE
        d/m/yy he-IL th-TH vi-VN
        d/m/yyyy el-GR
        m/d/yy en-US
        dd-mm-yy da-DK
        dd-mm-yyyy pt-PT
        d-mm-yy nl-NL
        yyyy-mm-dd lt-LT sv-SE
        yy-mm-dd en-ZA
        yy-m-d en-CA fr-CA pl-PL
        yyyy/mm/dd eu-ES
        yyyy/m/d zh-TW
        yy/m/d ja-JP
        yyyy._mm._dd. hu-HU
        yy"年"m"月"d"日" zh-CN
        yy"년"_m"월"_d"일" ko-KR
        """;

    /// <summary>The order day, month and year have in a language's short date, or in its long one, by their first letters.</summary>
    static IEnumerable<char> Order(Culture culture, bool longDate = false) =>
        (longDate ? string.Concat(Pieces(culture.Words.LongDate).Where(p => p[0] is 'm' or 'y' || p is "d" or "dd")) : culture.Words.BuiltIn[14]).Where(c => c is 'd' or 'm' or 'y').Distinct();

    /// <summary>The parts of a date's code: its days, months and years, and what stands between them.</summary>
    static List<string> Pieces(string date)
    {
        var pieces = new List<string>();
        for (var i = 0; i < date.Length;)
        {
            var from = i;
            if (date[i] is 'd' or 'm' or 'y')
            {
                while (i < date.Length && date[i] == date[from])
                    i++;
            }
            else
            {
                for (var quoted = false; i < date.Length && (quoted || date[i] is not ('d' or 'm' or 'y')); i++)
                {
                    quoted ^= date[i] == '"';
                    if (!quoted && date[i] == '\\')
                        i++;
                }
                i = Math.Min(i, date.Length);
            }
            pieces.Add(date[from..i]);
        }
        return pieces;
    }

    /// <summary>
    /// A date of a file (<see cref="OdsStyles.Dates"/>) as a language has it: in the order and with the signs of the short date, or, with the
    /// month in letters, of the long one, each part as long as the code has it. With a time of the day it is the short date with the whole
    /// year, whatever its parts.
    /// </summary>
    public static string InOrder(string code, Culture culture)
    {
        var own = Pieces(code);
        string? Part(char letter, bool weekday = false) => own.Find(p => p[0] == letter && p.Length > 2 == weekday);
        var clock = own.FindIndex(p => p[0] is not ('d' or 'm' or 'y') && p.Contains('h', StringComparison.Ordinal));
        if (clock >= 0)
            own.RemoveRange(clock, own.Count - clock);
        var (day, year, words) = (Part('d') != null, Part('y') ?? Part('y', true), own.Exists(p => p.StartsWith("mmm", StringComparison.Ordinal)));
        if (clock >= 0 || !words)
            return string.Join('/', Order(culture).Where(c => clock >= 0 || c == 'm' || (c == 'd' ? day : year != null)).Select(c => c == 'y' && (clock >= 0 || year!.Length > 2) ? "yyyy" : new string(c, 2)))
                + (clock < 0 ? "" : code.Contains('s', StringComparison.Ordinal) ? " hh:mm:ss" : " hh:mm");
        if (year == null)
            return Order(culture).First(c => c != 'y') == 'd' ? "dd/mmm" : "mmm dd";
        var pieces = Pieces(culture.Words.LongDate);
        var weekday = Part('d', true);
        // A weekday the date does not have goes with what stands between it and the date.
        if (pieces.FindIndex(p => p.StartsWith("ddd", StringComparison.Ordinal)) is >= 0 and var at && weekday == null)
            pieces.RemoveRange(at == 0 ? 0 : at - 1, Math.Min(2, pieces.Count));
        return string.Concat(pieces.Select(p => p[0] switch
        {
            'm' => own.Contains("mmmm") ? "mmmm" : "mmm",
            'y' => year,
            'd' when p.Length > 2 => weekday,
            _ => p,
        }));
    }

    const string Halves = "AM/PM";

    /// <summary>A code whose slashes are slashes, or another sign, and not what the reader's language has between the parts of its dates.</summary>
    static string Fixed(string code, char sign = '/')
    {
        if (!code.Contains('/', StringComparison.Ordinal))
            return code;
        var fixedCode = new StringBuilder();
        var quoted = false;
        for (var i = 0; i < code.Length; i++)
        {
            quoted ^= code[i] == '"';
            if (!quoted && string.CompareOrdinal(code, i, Halves, 0, Halves.Length) == 0)
            {
                fixedCode.Append(Halves);
                i += Halves.Length - 1;
            }
            else if (!quoted && code[i] is '\\' or '_' or '*' && i + 1 < code.Length)
                fixedCode.Append(code[i]).Append(code[++i]);
            else if (!quoted && code[i] == '/' && i > 0 && code[i - 1] is not ('?' or '#' or '0' or ' '))
                fixedCode.Append('\\').Append(sign);
            else
                fixedCode.Append(code[i]);
        }
        return fixedCode.ToString();
    }

    /// <summary>A language by Excel's number, by Windows' where Excel does not name it; 0 for none.</summary>
    static int Spoken(string? language, string? country) => OdsLanguages.Number(language, country) is > 0 and var known ? known : Region.Of(language + "-" + country)?.Number ?? 0;

    /// <summary>
    /// The language a currency style names, whose separators LibreOffice shows whatever the currency's own is; 0 for none and for all other styles. The code cannot say it: Excel
    /// opens no workbook with two languages in one section (measured).
    /// </summary>
    public static int Separators(OdsStyles styles, OdsDataStyle style)
    {
        foreach (var one in style.Maps.Take(3).Select(m => styles.DataStyle(m.ApplyStyle)).Prepend(style))
        {
            if (one is { Kind: "currency", Element: var element } && Spoken((string?)element.Attribute(OdsNs.XNumber + "language"), (string?)element.Attribute(OdsNs.XNumber + "country")) is > 0 and var number)
                return number;
        }
        return 0;
    }

    static string Plain(OdsStyles styles, OdsDataStyle style)
    {
        // A boolean style is no format of Excel's: the cell shows TRUE and FALSE by itself (measured: General). In LibreOffice it does so in the language of the style.
        if (style.Kind == "boolean")
            return (styles.ByOthers ? Section(style, true).Language : "") + "General";
        // The short date of the language (DD/MM/YYYY in automatic order) is Excel's short date (measured: m/d/yyyy;
        // other dates of automatic order keep their parts).
        if (!styles.ByOthers && style.Kind == "date" && (string?)style.Element.Attribute(OdsNs.XNumber + "automatic-order") == "true" && style.Maps.Count == 0)
        {
            if (ShortDate(style.Element))
                return "m/d/yyyy";
            if ((string?)style.Element.Attribute(OdsNs.XNumber + "format-source") == "language")
                return LongDate;
        }
        // Conditions: value()>=0 and the like apply other styles; the style itself is the last section.
        var sections = new List<string>();
        var conditions = new List<string?>();
        var seen = new HashSet<string>(StringComparer.Ordinal) { style.Name };
        var colors = new List<string>();
        var languages = new List<string>();
        foreach (var map in style.Maps.Take(3))
        {
            // Two conditions for one style are two sections to LibreOffice (measured); in the files this engine wrote for a while they are one, that of all numbers before a text's.
            if (styles.DataStyle(map.ApplyStyle) is not { } applied || !seen.Add(applied.Name) && (!styles.ByOthers || applied == style))
                continue;
            var (color, language, body) = Section(applied, styles.ByOthers);
            // A number style of nothing before the last is the general format to Excel (measured: [>0][h]:mm;[<1]General;), a text style of
            // nothing shows nothing (measured: General;General;;@). In LibreOffice both show nothing: so it writes 0;-0;;@.
            sections.Add(body.Length == 0 && applied.Kind != "text" && (!styles.ByOthers || applied.Kind == "boolean") ? "General" : body);
            colors.Add(color);
            languages.Add(language);
            conditions.Add(Condition(map.Condition));
        }
        var (mainColor, mainLanguage, main) = Section(style, styles.ByOthers);
        // Alone, one of nothing shows no number in LibreOffice, whatever its kind, but texts as they are (measured).
        if (sections.Count == 0)
            return main.Length > 0 ? mainColor + mainLanguage + main : styles.ByOthers ? ";;" : style.Kind == "text" ? Nothing : "General";
        // The usual conditions are the places of sections: positive (and zero) first, negative, zero; others are written out.
        // A text section after one condition writes it (measured: [>0]mm/dd/yy;@, but  * #,##0 ;-* #,##0 ; * -# ; @ ).
        var first = conditions[0] is ">0" or ">=0";
        var plain = conditions.Count switch
        {
            1 => first && (conditions[0] is ">=0" || style.Kind != "text"),
            2 => conditions[1] is "<0" && (conditions[0] is ">0" || first && style.Element.Element(OdsNs.XNumber + "text-content") != null),
            3 => conditions[0] is ">0" && conditions[1] is "<0" && conditions[2] is "=0",
            _ => false,
        };
        // Before a text's section the last one of LibreOffice is that of all other numbers, whatever its condition says: 0.0;@ has "<=1.79769313486232E+308" (measured).
        if (!plain && styles.ByOthers && style.Kind == "text")
        {
            conditions[^1] = null;
            plain = conditions.Count == 1 || conditions.Count == 2 && first;
        }
        // Each section: its color, its condition, its language, its parts (measured: [Green][>35][$-407]0).
        var code = new StringBuilder();
        for (var i = 0; i < sections.Count; i++)
        {
            if (i > 0)
                code.Append(';');
            var before = colors[i] + (!plain && conditions[i] is { } condition ? "[" + condition + "]" : "") + languages[i];
            code.Append(before).Append(Shown(before, sections[i]));
        }
        code.Append(';').Append(mainColor).Append(mainLanguage).Append(styles.ByOthers || style.Kind == "text" ? Shown(mainColor + mainLanguage, main) : main);
        return code.ToString();
    }

    /// <summary>What a section that shows nothing says where it would show something else without it.</summary>
    const string Nothing = "\"\"";

    /// <summary>A section's parts: one that is nothing but a color or a condition shows numbers as General does, so what shows nothing says so.</summary>
    static string Shown(string before, string body) => body.Length == 0 && before.Length > 0 ? Nothing : body;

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
    /// <param name="byOthers">Whether neither Excel nor this engine wrote the file: languages count then that Excel does not name.</param>
    static (string Color, string Language, string Body) Section(OdsDataStyle style, bool byOthers = false)
    {
        int Spoken(string? language, string? country) => byOthers ? OdsNumberFormats.Spoken(language, country) : Math.Max(0, OdsLanguages.Number(language, country));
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
            var language = Spoken(styleLanguage, styleCountry);
            var calendar = style.Kind is "date" or "time"
                ? element.Elements().Select(e => OdsLanguages.Calendar((string?)e.Attribute(OdsNs.XNumber + "calendar"))).FirstOrDefault(c => c != 0) : 0;
            // The digits of another script: East Asian ones beside their own language by [DBNum1] and the like, all others by the byte before the calendar.
            string? Digits(string what) => (string?)element.Attribute(OdsNs.XNumber + "transliteration-" + what);
            var script = style.Kind == "text" ? 0 : OdsLanguages.Script(Digits("format"), Digits("language"), Digits("country"));
            if (script > 0 && language == 0 && calendar == 0)
                language = OdsLanguages.Number(Digits("language"), Digits("country"));
            if (Formats.Numerals.Spelling(script, language) is > 0 and var spelling)
                (prefix, script) = (string.Create(CultureInfo.InvariantCulture, $"[DBNum{spelling}]"), 0);
            if (language > 0 || calendar > 0 || script > 0)
                prefix += "[$-" + OdsLanguages.Hex(script << 24 | calendar << 16 | language) + "]";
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
                    Text(code, part, style.Kind);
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
        // A section has one such sign, of a language or of a currency.
        return (colorName, code.ToString().Contains("[$", StringComparison.Ordinal) ? "" : prefix, code.ToString());

        static string Unit(string unit, bool bracket) => bracket ? "[" + unit + "]" : unit;
    }

    static bool Long(XElement part) => (string?)part.Attribute(OdsNs.XNumber + "style") == "long";

    static bool Textual(XElement part) => (string?)part.Attribute(OdsNs.XNumber + "textual") == "true";

    static int? Integer(XElement part, string name) =>
        int.TryParse((string?)part.Attribute(OdsNs.XNumber + name), NumberStyles.Integer, CultureInfo.InvariantCulture, out var value) ? value : null;

    static int? Loext(XElement part, string name) =>
        int.TryParse((string?)part.Attribute(OdsNs.XLoext + name) ?? (string?)part.Attribute(OdsNs.XNumber + name), NumberStyles.Integer, CultureInfo.InvariantCulture, out var value) ? value : null;

    /// <summary>
    /// The places of a number's whole part: those it shows at the least, and those among them, from the left, that stay blank where the number has no digit for them.
    /// LibreOffice counts them all for the least, and as many as are to stay blank where that is more (measured).
    /// </summary>
    static (int Least, int Blank) Wholes(XElement part, int least)
    {
        least = Math.Clamp(Integer(part, "min-integer-digits") ?? least, 0, 30);
        var blank = Math.Clamp(Loext(part, "max-blank-integer-digits") ?? 0, 0, 30);
        return (Math.Max(least, blank), blank);
    }

    /// <summary>
    /// A number's digits: the integer digits shown always (0) and those shown where there are any (#), the separator
    /// of thousands, texts among the digits, the decimals shown always and those shown where there are any (# or, where
    /// they leave blanks, ?), the factor (a comma for each thousand). A text among the digits stands where its position
    /// says, counted in digits from the decimal point: 0 right after the last integer digit, 3 before the hundreds; one
    /// more digit stands before it (measured: position 3 with one digit shown always is #" "##0). Below zero it stands
    /// among the decimals: -1 before the first of them.
    /// </summary>
    static void Number(StringBuilder code, XElement part)
    {
        var (integers, blanks) = Wholes(part, 1);
        var decimals = Math.Clamp(Integer(part, "decimal-places") ?? 0, 0, 30);
        // What stands in the place of decimals a number does not have: blanks, nothing, or for one without any a text Excel has no code for ("5.--"); others have them all then.
        var replacement = (string?)part.Attribute(OdsNs.XNumber + "decimal-replacement");
        var shown = replacement is null or "" or " " ? Math.Clamp(Loext(part, "min-decimal-places") ?? (replacement == null ? decimals : 0), 0, decimals) : decimals;
        var grouping = (string?)part.Attribute(OdsNs.XNumber + "grouping") == "true";
        var texts = part.Elements(OdsNs.XNumber + "embedded-text").Select(e => (Position: Math.Clamp(Integer(e, "position") ?? 0, -30, 30), Text: e)).ToList();
        var places = Math.Max(integers, grouping ? 4 : 1);
        foreach (var (position, _) in texts)
        {
            if (position > 0)
                places = Math.Max(places, position + 1);
        }
        void At(int position)
        {
            foreach (var (at, text) in texts)
            {
                if (at == position)
                    Text(code, text, "number");
            }
        }
        // From the left: the place of each digit counted from the decimal point.
        for (var place = places; place >= 1; place--)
        {
            code.Append(place > integers ? '#' : place > integers - blanks ? '?' : '0');
            if (grouping && place == 4)
                code.Append(',');
            At(place - 1);
        }
        if (decimals > 0)
        {
            code.Append('.');
            for (var place = 0; place < decimals; place++)
            {
                At(-place - 1);
                code.Append(place < shown ? '0' : replacement == " " ? '?' : '#');
            }
        }
        if (double.TryParse((string?)part.Attribute(OdsNs.XNumber + "display-factor"), NumberStyles.Float, CultureInfo.InvariantCulture, out var factor) && factor > 1)
        {
            for (var f = factor; f >= 1000 && code.Length < 255; f /= 1000)
                code.Append(',');
        }
    }

    static void Scientific(StringBuilder code, XElement part)
    {
        var (integers, blanks) = Wholes(part, 1);
        var decimals = Math.Clamp(Integer(part, "decimal-places") ?? 0, 0, 30);
        var shown = Math.Clamp(Loext(part, "min-decimal-places") ?? decimals, 0, decimals);
        var exponent = Math.Clamp(Integer(part, "min-exponent-digits") ?? 2, 1, 5);
        var interval = Math.Clamp(Loext(part, "exponent-interval") ?? 1, 1, 30);
        var grouping = (string?)part.Attribute(OdsNs.XNumber + "grouping") == "true";
        var digits = new StringBuilder();
        if (interval > integers)
            digits.Append('#', interval - Math.Max(integers, 1));
        digits.Append(integers == 0 ? "#" : new string('?', blanks) + new string('0', integers - blanks));
        if (grouping && digits.Length > 1)
            digits.Insert(digits.Length - 1, ",");
        code.Append(digits);
        if (decimals > 0)
            code.Append('.').Append('0', shown).Append('#', decimals - shown);
        code.Append(((string?)part.Attribute(OdsNs.XLoext + "forced-exponent-sign") ?? (string?)part.Attribute(OdsNs.XNumber + "forced-exponent-sign")) == "false" ? "E-" : "E+").Append('0', exponent);
    }

    /// <summary>
    /// A fraction: the integer part only where the style names its digits (none shown always: #), what stands behind it, then numerator and denominator, each with the
    /// places it can have at the most (#), those it has always (?), which stay blank or, as LibreOffice says of the last of them, show zeros (0).
    /// </summary>
    static void Fraction(StringBuilder code, XElement part)
    {
        void Places(int most, int least, int zeros)
        {
            least = Math.Clamp(least, 1, 30);
            zeros = Math.Clamp(zeros, 0, least);
            code.Append('#', Math.Clamp(most, least, 30) - least).Append('?', least - zeros).Append('0', zeros);
        }
        if (part.Attribute(OdsNs.XNumber + "min-integer-digits") != null)
        {
            var (integers, blanks) = Wholes(part, 0);
            var whole = integers == 0 ? "#" : new string('?', blanks) + new string('0', integers - blanks);
            if ((string?)part.Attribute(OdsNs.XNumber + "grouping") == "true")
                whole = whole.PadLeft(4, '#').Insert(Math.Max(1, whole.Length - 3), ",");
            code.Append(whole);
            var joint = (string?)part.Attribute(OdsNs.XLoext + "integer-fraction-delimiter") ?? (string?)part.Attribute(OdsNs.XNumber + "integer-fraction-delimiter");
            if (joint is null or " " or "")
                code.Append(' ');
            else
                Literal(code, joint, "number");
        }
        var numerator = Integer(part, "min-numerator-digits") ?? 1;
        Places(Loext(part, "max-numerator-digits") ?? 0, numerator, Loext(part, "zeros-numerator-digits") ?? 0);
        code.Append('/');
        if (Integer(part, "denominator-value") is > 0 and var value)
            code.Append(value.ToString(CultureInfo.InvariantCulture));
        else
        {
            // The largest denominator counts by its digits: 50 is as good as 99 (measured).
            Places(Loext(part, "max-denominator-value") is > 0 and var largest ? largest.ToString(CultureInfo.InvariantCulture).Length : 0, Integer(part, "min-denominator-digits") ?? 1, Loext(part, "zeros-denominator-digits") ?? 0);
        }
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
        // Excel opens no workbook with two such signs in one section (measured): a further one is a text.
        if (code.ToString().Contains("[$", StringComparison.Ordinal))
        {
            Literal(code, part.Value, "currency");
            return;
        }
        code.Append("[$").Append(part.Value.Replace("]", "", StringComparison.Ordinal));
        if (number > 0)
            code.Append('-').Append(OdsLanguages.Hex(number));
        code.Append(']');
    }

    /// <summary>
    /// A text with the signs in whose widths LibreOffice leaves room among it, each with the place its blanks begin at: they become Excel's _x, with as many
    /// blanks as that program takes for the sign, as far as they are there.
    /// </summary>
    static void Text(StringBuilder code, XElement part, string kind)
    {
        var (text, at) = (part.Value, 0);
        if ((string?)part.Attribute(OdsNs.XLoext + "blank-width-char") is { Length: > 0 } rooms)
        {
            for (var i = 0; i < rooms.Length;)
            {
                var sign = rooms[i++];
                var from = i;
                while (i < rooms.Length && char.IsAsciiDigit(rooms[i]))
                    i++;
                var place = int.TryParse(rooms.AsSpan(from, i - from), NumberStyles.None, CultureInfo.InvariantCulture, out var number) ? number : 0;
                // What parts it from the next one.
                i++;
                if (place < at || place >= text.Length || text[place] != ' ' || char.IsSurrogate(sign))
                    continue;
                Literal(code, text[at..place], kind);
                code.Append('_').Append(sign);
                at = place + 1;
                for (var blanks = Formats.SaidText.Room(sign.ToString()); blanks > 1 && at < text.Length && text[at] == ' '; blanks--)
                    at++;
            }
        }
        Literal(code, text[at..], kind);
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
