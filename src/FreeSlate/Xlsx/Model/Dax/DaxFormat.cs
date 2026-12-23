using System.Globalization;
using System.Text;

namespace FreeSlate.Xlsx.Model.Dax;

/// <summary>
/// The formats FORMAT writes values with, those of Visual Basic: some by name ("Currency", "Long Date"), the others built of signs. The first sign
/// that means something decides what the format is for: a number (0 # . , %), a date (c d w m q y h n s, ttttt, AM/PM) or a text (@ &amp; &lt; &gt; !).
/// Decimal point, separators, the names of days and months and the short and long date are the language's (measured for German,
/// tests/corpus/xlsx/questions/dax/23; those of other regions are what Windows says of them).
/// </summary>
static class DaxFormat
{
    public static string Write(in ModelValue value, string format, Culture culture)
    {
        // A blank gives an empty text, and a text stays as it is under every format, "@@@@@" and ">" too (measured).
        if (value.IsBlank)
            return "";
        if (value.Kind == ModelValue.TextKind)
            return value.Text;
        if (value.Kind == ModelValue.BinaryKind)
            throw new DaxException(DaxError.Value, "Bytes have no format.");
        // What is no number is written the same whatever the format (measured: FORMAT(1/0, "0.00") is "inf").
        if (format.Length == 0 || value.Kind == ModelValue.DecimalKind && !double.IsFinite(value.Number))
            return General(value, culture);
        if (Named(value, format, culture) is { } named)
            return named;
        return KindOf(format) switch
        {
            'd' => Date(Days(value), format, culture),
            's' => Text(General(value, culture), format, culture),
            _ => Number(value, format, culture),
        };
    }

    /// <summary>A value as a column with a format shows it: other than <see cref="Write"/> it knows the name General, and leaves what a format cannot write as it is.</summary>
    public static string Show(in ModelValue value, string format, Culture culture) =>
        value.Kind == ModelValue.BinaryKind ? Convert.ToHexString(value.Bytes) : Write(value, format.Equals("General", StringComparison.OrdinalIgnoreCase) ? "" : format, culture);

    /// <summary>A value without a format: a number with fifteen digits, a moment as the language writes it short, True and False.</summary>
    static string General(in ModelValue value, Culture culture) =>
        value.Kind == ModelValue.LogicalKind ? value.Logical ? "True" : "False" : Conversion.Text(value, culture);

    /// <summary>The number behind a value; for true it is -1, as in Visual Basic.</summary>
    static double Days(in ModelValue value) => value.Kind == ModelValue.LogicalKind ? -value.Whole : value.Number;

    // ---- Named formats

    static string? Named(in ModelValue value, string format, Culture culture)
    {
        var german = culture.Language.Name == "de";
        var names = culture.Words;
        switch (format.ToUpperInvariant())
        {
            case "GENERAL NUMBER":
                return value.Kind == ModelValue.LogicalKind ? value.Logical ? "-1" : "0" : value.Kind == ModelValue.DateKind ? Conversion.Text(value.Number, culture) : Conversion.Text(value, culture);
            case "CURRENCY":
                return Number(value, Money(culture), culture);
            case "FIXED":
                return Number(value, "0.00", culture);
            case "STANDARD":
                return Number(value, "#,##0.00", culture);
            case "PERCENT":
                return Number(value, "0.00%", culture);
            case "SCIENTIFIC":
                return Number(value, "0.00E+00", culture);
            case "YES/NO":
                return value.Number != 0 ? german ? "Ja" : "Yes" : german ? "Nein" : "No";
            case "TRUE/FALSE":
                return value.Number != 0 ? german ? "Wahr" : "True" : german ? "Falsch" : "False";
            case "ON/OFF":
                return value.Number != 0 ? german ? "Ein" : "On" : german ? "Aus" : "Off";
            case "GENERAL DATE":
                return DaxDates.Text(Days(value), culture);
            case "LONG DATE":
                return Date(Days(value), names.LongDate, culture);
            case "MEDIUM DATE":
                return Date(Days(value), german ? "dd. mmm. yy" : "dd-mmm-yy", culture);
            case "SHORT DATE":
                return Date(Days(value), "ddddd", culture);
            case "LONG TIME":
                return Date(Days(value), "ttttt", culture);
            case "MEDIUM TIME":
                return Date(Days(value), "hh:nn AMPM", culture);
            case "SHORT TIME":
                return Date(Days(value), "hh:nn", culture);
            default:
                return null;
        }
    }

    /// <summary>An amount as the region writes it; in English not measured, there a negative one stands in parentheses.</summary>
    static string Money(Culture culture)
    {
        if (culture.Region is not { } region)
            return culture.DayFirst ? "#,##0.00\\ \\€" : "\\$#,##0.00;(\\$#,##0.00)";
        var sign = string.Concat(region.Currency.Select(c => $"\\{c}"));
        return Written(region.Positive switch { 0 => "$n", 1 => "n$", 2 => "$ n", _ => "n $" }) + ";" + Written(region.Negative switch
        {
            0 => "($n)", 1 => "-$n", 2 => "$-n", 3 => "$n-", 4 => "(n$)", 5 => "-n$", 6 => "n-$", 7 => "n$-",
            8 => "-n $", 9 => "-$ n", 10 => "n $-", 11 => "$ n-", 12 => "$ -n", 13 => "n- $", 14 => "($ n)", _ => "(n $)",
        });

        string Written(string pattern) => pattern.Replace(" ", "\\ ", StringComparison.Ordinal).Replace("n", "#,##0.00", StringComparison.Ordinal).Replace("$", sign, StringComparison.Ordinal);
    }

    // ---- The signs

    /// <summary>
    /// What stands at a place of a format and means itself: a sign after a backslash, a text in quotes. Colours in brackets and what follows an
    /// asterisk are passed over.
    /// </summary>
    static bool IsLiteral(string format, ref int at, StringBuilder? into)
    {
        switch (format[at])
        {
            case '\\':
                if (++at < format.Length)
                {
                    into?.Append(format[at]);
                    at++;
                }
                return true;
            case '"':
                for (at++; at < format.Length && format[at] != '"'; at++)
                    into?.Append(format[at]);
                at++;
                return true;
            case '[' when format.IndexOf(']', at) is > 0 and var end:
                at = end + 1;
                return true;
            case '*':
                at += 2;
                return true;
            default:
                return false;
        }
    }

    /// <summary>What a format is for: n numbers, d dates, s texts; n too where nothing in it means anything.</summary>
    static char KindOf(string format)
    {
        for (var at = 0; at < format.Length;)
        {
            if (IsLiteral(format, ref at, null))
                continue;
            switch (format[at])
            {
                case '0' or '#' or '%' or '.':
                    return 'n';
                case '@' or '&' or '<' or '>' or '!':
                    return 's';
                case 'c' or 'C' or 'd' or 'D' or 'w' or 'W' or 'm' or 'M' or 'q' or 'Q' or 'y' or 'Y' or 'h' or 'H' or 'n' or 'N' or 's' or 'S':
                case 't' or 'T' when Run(format, at) >= 5:
                case 'a' or 'A' when HalfDay(format, at) > 0:
                    return 'd';
            }
            at++;
        }
        return 'n';
    }

    /// <summary>How many times a letter stands there, in either case.</summary>
    static int Run(string format, int at)
    {
        var letter = char.ToLowerInvariant(format[at]);
        var end = at;
        while (end < format.Length && char.ToLowerInvariant(format[end]) == letter)
            end++;
        return end - at;
    }

    /// <summary>The length of AM/PM, A/P or AMPM at a place; 0 where it is none.</summary>
    static int HalfDay(string format, int at)
    {
        foreach (var words in (ReadOnlySpan<string>)["AM/PM", "A/P", "AMPM"])
        {
            if (string.Compare(format, at, words, 0, words.Length, StringComparison.OrdinalIgnoreCase) == 0)
                return words.Length;
        }
        return 0;
    }

    // ---- Dates

    static string Date(double days, string format, Culture culture)
    {
        var (date, seconds) = DaxDates.Parts(days);
        var (hour, minute, second) = (seconds / 3600, seconds / 60 % 60, seconds % 60);
        var names = culture.Words.Names;
        // With AM or PM the hours are those of half a day, and beside a day some languages have another form of the month.
        var (halves, months, shortMonths) = (false, names.Months, names.ShortMonths);
        for (var i = 0; i < format.Length;)
        {
            if (IsLiteral(format, ref i, null))
                continue;
            halves |= HalfDay(format, i) > 0;
            var ofDay = format[i] is 'd' or 'D' ? Run(format, i) : 0;
            if (ofDay is 1 or 2)
                (months, shortMonths) = (names.MonthsOfDay, names.ShortMonthsOfDay);
            i += Math.Max(ofDay, 1);
        }
        var text = new StringBuilder();
        var afterHour = false;
        for (var at = 0; at < format.Length;)
        {
            if (IsLiteral(format, ref at, text))
                continue;
            if (format[at] == ';')
                break;
            var letter = char.ToLowerInvariant(format[at]);
            var run = Run(format, at);
            var hours = halves ? (hour + 11) % 12 + 1 : hour;
            var wasHour = afterHour;
            switch (letter)
            {
                case 'c':
                    text.Append(DaxDates.Text(days, culture));
                    at++;
                    break;
                case 'd':
                    at += run = Math.Min(run, 6);
                    text.Append(run switch
                    {
                        1 => Whole(date.Day),
                        2 => Two(date.Day),
                        3 => names.ShortDays[(int)date.DayOfWeek],
                        4 => names.Days[(int)date.DayOfWeek],
                        5 => DaxDates.Short(date, culture),
                        _ => Date(days, culture.Words.LongDate, culture),
                    });
                    break;
                case 'w':
                    at += run = Math.Min(run, 2);
                    text.Append(Whole(run == 1 ? WeekDay(date, culture) : Week(date, culture)));
                    break;
                case 'm':
                    at += run = Math.Min(run, 4);
                    // Right after the hours it is the minutes.
                    text.Append(run switch
                    {
                        1 => Whole(wasHour ? minute : date.Month),
                        2 => Two(wasHour ? minute : date.Month),
                        3 => shortMonths[date.Month - 1],
                        _ => months[date.Month - 1],
                    });
                    break;
                case 'q':
                    text.Append(Whole((date.Month + 2) / 3));
                    at++;
                    break;
                case 'y':
                    // yyy is the year in two digits and the day of the year (measured: 245 for 5 January 2024).
                    at += run = run >= 4 ? 4 : run >= 2 ? 2 : 1;
                    text.Append(run switch { 1 => Whole(date.DayOfYear), 2 => Two(date.Year % 100), _ => date.Year.ToString("0000", CultureInfo.InvariantCulture) });
                    break;
                case 'h':
                    at += run = Math.Min(run, 2);
                    text.Append(run == 1 ? Whole(hours) : Two(hours));
                    break;
                case 'n':
                    at += run = Math.Min(run, 2);
                    text.Append(run == 1 ? Whole(minute) : Two(minute));
                    break;
                case 's':
                    at += run = Math.Min(run, 2);
                    text.Append(run == 1 ? Whole(second) : Two(second));
                    break;
                case 't' when run >= 5:
                    at += 5;
                    text.Append(DaxDates.Clock(seconds, culture));
                    break;
                case 'a' when HalfDay(format, at) is > 0 and var length:
                    var word = format.AsSpan(at, length);
                    at += length;
                    // AMPM stands for the language's words, which are empty in German; the others are written as they stand.
                    if (length == 4)
                        text.Append(ReferenceEquals(culture, Culture.DeDE) ? "" : hour < 12 ? names.Am : names.Pm);
                    else
                        text.Append(hour < 12 ? word[..(length / 2)] : word[(length / 2 + 1)..]);
                    break;
                case '/' or ':':
                    text.Append(letter == '/' ? culture.Words.DateSeparator : culture.Words.TimeSeparator);
                    at++;
                    // The minutes stand behind the hours over the colon.
                    if (letter == ':')
                        continue;
                    break;
                default:
                    text.Append(format[at++]);
                    continue;
            }
            afterHour = letter == 'h';
        }
        return text.ToString();
    }

    static string Whole(int number) => number.ToString(CultureInfo.InvariantCulture);

    static string Two(int number) => number.ToString("00", CultureInfo.InvariantCulture);

    /// <summary>The day of the week from 1 on: from Monday in German, from Sunday in English; elsewhere as where the day stands first in a date, or not (not measured).</summary>
    static int WeekDay(DateTime date, Culture culture) => culture.DayFirst ? ((int)date.DayOfWeek + 6) % 7 + 1 : (int)date.DayOfWeek + 1;

    /// <summary>The week of the year: in German the first with four days of it, in English the one of 1 January.</summary>
    static int Week(DateTime date, Culture culture) => culture.DayFirst ? ISOWeek.GetWeekOfYear(date)
        : (date.DayOfYear - 1 + (int)new DateTime(date.Year, 1, 1).DayOfWeek) / 7 + 1;

    // ---- Texts

    /// <summary>
    /// A text put into a format: an @ takes a character or shows a blank, an &amp; takes one or shows nothing, from the end on; what is left follows
    /// the format. After ! they are taken from the start on, and of a longer text the last ones.
    /// </summary>
    static string Text(string value, string format, Culture culture)
    {
        var (places, leftwards, upper, lower) = (0, true, false, false);
        for (var i = 0; i < format.Length;)
        {
            if (IsLiteral(format, ref i, null))
                continue;
            switch (format[i++])
            {
                case '@' or '&': places++; break;
                case '!': leftwards = false; break;
                case '>': (upper, lower) = (true, false); break;
                case '<': (upper, lower) = (false, true); break;
            }
        }
        if (upper || lower)
            value = string.Create(value.Length, (value, upper), static (span, state) =>
            {
                for (var i = 0; i < span.Length; i++)
                    span[i] = state.upper ? Casing.Upper(state.value[i]) : Casing.Lower(state.value[i]);
            });
        var text = new StringBuilder();
        // How many places come before the first character, or how many characters are left out.
        var missing = leftwards ? Math.Max(places - value.Length, 0) : 0;
        var next = leftwards ? 0 : Math.Max(value.Length - places, 0);
        for (var at = 0; at < format.Length;)
        {
            if (IsLiteral(format, ref at, text))
                continue;
            var c = format[at++];
            switch (c)
            {
                case '@' or '&':
                    if (missing > 0 || next >= value.Length)
                    {
                        missing--;
                        if (c == '@')
                            text.Append(' ');
                    }
                    else
                        text.Append(value[next++]);
                    break;
                case '!' or '<' or '>':
                    break;
                default:
                    text.Append(c);
                    break;
            }
        }
        return text.Append(value.AsSpan(Math.Min(next, value.Length))).ToString();
    }

    // ---- Numbers

    /// <summary>A part of a format for numbers: a place for a digit (0 or #), the decimal point, a percent sign, the exponent (E), or a text as it is (").</summary>
    readonly record struct Part(char Kind, string Text);

    /// <summary>One of the up to three formats between semicolons.</summary>
    sealed class Section
    {
        public readonly List<Part> Parts = [];

        /// <summary>How many places for digits there are before and after the point, for the exponent, and how often it is divided by 1000.</summary>
        public int Before, After, Exponent, Thousands, Percents;

        public bool HasPoint, HasExponent, ExponentSign, Grouped;
    }

    static List<Section> Sections(string format)
    {
        var sections = new List<Section>();
        var section = new Section();
        var literal = new StringBuilder();
        var commas = 0;
        for (var at = 0; at < format.Length;)
        {
            if (IsLiteral(format, ref at, literal))
                continue;
            var c = format[at];
            switch (c)
            {
                case '0' or '#':
                    Flush();
                    if (section.HasPoint)
                        section.After++;
                    else
                    {
                        section.Grouped |= commas > 0;
                        section.Before++;
                    }
                    commas = 0;
                    section.Parts.Add(new Part(c, ""));
                    at++;
                    break;
                case '.' when !section.HasPoint:
                    Flush();
                    section.Thousands = commas;
                    commas = 0;
                    section.HasPoint = true;
                    section.Parts.Add(new Part('.', ""));
                    at++;
                    break;
                case ',' when section.Before > 0 || section.HasPoint || section.Parts.Count > 0 || sections.Exists(s => s.Before > 0):
                    // Between digits it groups them by thousands, behind the last before the point it divides by a thousand, behind the point it
                    // says nothing. Before the first digit of all it is a sign like others (measured: -1234.5 as "0;\#,##0" is #1.235, 1234.5 as
                    // "\#,##0" is #,1235).
                    if (!section.HasPoint)
                        commas++;
                    at++;
                    break;
                case '%':
                    Flush();
                    section.Percents++;
                    section.Parts.Add(new Part('"', "%"));
                    at++;
                    break;
                case 'e' or 'E' when at + 1 < format.Length && format[at + 1] is '+' or '-' && !section.HasExponent && section.Before + section.After > 0:
                    Flush();
                    (section.HasExponent, section.ExponentSign) = (true, format[at + 1] == '+');
                    section.Parts.Add(new Part('E', format[at].ToString()));
                    for (at += 2; at < format.Length && format[at] is '0' or '#'; at++)
                        section.Exponent++;
                    break;
                case ';':
                    End();
                    at++;
                    break;
                default:
                    literal.Append(c);
                    at++;
                    break;
            }
        }
        End();
        return sections;

        void Flush()
        {
            if (literal.Length == 0)
                return;
            section.Parts.Add(new Part('"', literal.ToString()));
            literal.Clear();
        }

        void End()
        {
            Flush();
            if (!section.HasPoint)
                section.Thousands = commas;
            commas = 0;
            sections.Add(section);
            section = new Section();
        }
    }

    /// <summary>
    /// A number by a format of up to three parts: for numbers above zero, below it, and for zero. A part that is empty or missing is the first, with
    /// a minus sign for the numbers below zero; what the places round to zero is zero (measured: -0.4 as "0" is "0").
    /// </summary>
    static string Number(in ModelValue value, string format, Culture culture)
    {
        var sections = Sections(format);
        var digits = Digits.Of(value);
        var negative = digits.Negative;
        var first = sections[0];
        var used = digits.IsZero ? Third() : negative && sections.Count > 1 && sections[1].Parts.Count > 0 ? sections[1] : first;
        var written = Written(digits, used);
        if (!digits.IsZero && written.IsZero && used.Before + used.After > 0)
        {
            used = Third();
            digits = default;
            written = Written(digits, used);
        }
        var text = new StringBuilder();
        if (negative && !digits.IsZero && ReferenceEquals(used, first))
            text.Append('-');
        Put(text, used, written, culture);
        return text.ToString();

        Section Third() => sections.Count > 2 && sections[2].Parts.Count > 0 ? sections[2] : first;
    }

    /// <summary>A number as its digits: 0.d1d2d3… times ten to a power.</summary>
    readonly record struct Digits(string Text, int Point, bool Negative)
    {
        public bool IsZero => Text is null or "";

        public static Digits Of(in ModelValue value)
        {
            switch (value.Kind)
            {
                case ModelValue.LogicalKind:
                    return value.Logical ? new Digits("1", 1, true) : default;
                case ModelValue.MoneyKind or ModelValue.WholeKind:
                    {
                        var size = value.Whole.ToString(CultureInfo.InvariantCulture);
                        var negative = size[0] == '-';
                        if (negative)
                            size = size[1..];
                        if (size == "0")
                            return default;
                        return new Digits(size.TrimEnd('0'), size.Length - (value.Kind == ModelValue.MoneyKind ? 4 : 0), negative);
                    }
            }
            var number = value.Number;
            if (!double.IsFinite(number))
                throw new DaxException(DaxError.Value, "The number is infinite, or none.");
            if (number == 0)
                return default;
            // Fifteen digits count (measured).
            var written = Math.Abs(number).ToString("E14", CultureInfo.InvariantCulture);
            var at = written.IndexOf('E');
            return new Digits(string.Concat(written.AsSpan(0, 1), written.AsSpan(2, at - 2)).TrimEnd('0'), int.Parse(written.AsSpan(at + 1), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture) + 1, number < 0);
        }

        /// <summary>Rounded to a number of digits behind the point, halves away from zero.</summary>
        public Digits Rounded(int places)
        {
            var keep = Point + places;
            if (IsZero || keep >= Text.Length)
                return this;
            if (keep < 0 || keep == 0 && Text[0] < '5')
                return new Digits("", 0, Negative);
            var up = Text[keep] >= '5';
            var kept = Text[..keep].ToCharArray();
            if (up)
            {
                var i = keep - 1;
                while (i >= 0 && kept[i] == '9')
                    kept[i--] = '0';
                if (i < 0)
                    return new Digits("1", Point + 1, Negative);
                kept[i]++;
            }
            return new Digits(new string(kept).TrimEnd('0'), Point, Negative);
        }

        /// <summary>The digits before the point; empty for less than one.</summary>
        public string Whole => IsZero || Point <= 0 ? "" : Text.Length >= Point ? Text[..Point] : Text.PadRight(Point, '0');

        /// <summary>The digits behind the point, as many as are asked for.</summary>
        public string Fraction(int places)
        {
            if (IsZero)
                return new string('0', places);
            var text = Point <= 0 ? new string('0', Math.Min(-Point, places)) + Text : Text.Length > Point ? Text[Point..] : "";
            return text.Length >= places ? text[..places] : text.PadRight(places, '0');
        }
    }

    /// <summary>What a format makes of a number: its digits and the exponent.</summary>
    readonly record struct Result(string Whole, string Fraction, int Exponent, bool IsZero);

    static Result Written(Digits digits, Section section)
    {
        if (section.HasExponent)
        {
            if (digits.IsZero)
                return new Result(new string('0', section.Before), new string('0', section.After), 0, false);
            // As many digits stand before the point as there are places for them (measured: 1234.567 as "##0.0E+0" is 123,5E+1).
            var exponent = digits.Point - section.Before;
            var rounded = (digits with { Point = section.Before }).Rounded(section.After);
            if (rounded.Point > section.Before)
            {
                exponent++;
                rounded = rounded with { Point = section.Before };
            }
            return new Result(rounded.Whole, rounded.Fraction(section.After), exponent, false);
        }
        var shifted = (digits with { Point = digits.IsZero ? 0 : digits.Point + 2 * section.Percents - 3 * section.Thousands }).Rounded(section.After);
        return new Result(shifted.Whole, shifted.Fraction(section.After), 0, shifted.IsZero);
    }

    static void Put(StringBuilder text, Section section, Result number, Culture culture)
    {
        var (whole, fraction) = (number.Whole, number.Fraction);
        // Before a 0 behind the point a # writes zeros too (measured: 5 as "0.#0#" is 5,00).
        var (written, least) = (0, 0);
        foreach (var part in section.Parts.SkipWhile(p => p.Kind != '.'))
        {
            if (part.Kind is '0' or '#')
                written++;
            if (part.Kind == '0')
                least = written;
        }
        // Digits beyond the places stand at the first of them.
        var place = Math.Max(section.Before, whole.Length);
        var (after, begun, inFraction, zeros) = (0, false, false, false);
        var significant = fraction.TrimEnd('0').Length;
        foreach (var part in section.Parts)
        {
            switch (part.Kind)
            {
                case '0' or '#' when !inFraction:
                    var some = begun ? 1 : place - section.Before + 1;
                    // Behind a 0 a # writes zeros too (measured: 5 as "0##" is 005).
                    zeros |= part.Kind == '0';
                    for (begun = true; some > 0; some--)
                    {
                        place--;
                        var has = place < whole.Length;
                        if (!has && !zeros)
                            continue;
                        text.Append(has ? whole[whole.Length - 1 - place] : '0');
                        if (section.Grouped && place > 0 && place % 3 == 0)
                            text.Append(culture.GroupSeparator);
                    }
                    break;
                case '0' or '#':
                    if (after < least || after < significant)
                        text.Append(fraction[after]);
                    after++;
                    break;
                case '.':
                    if (section.Before == 0)
                        text.Append(whole);
                    text.Append(culture.DecimalSeparator);
                    inFraction = true;
                    break;
                case 'E':
                    text.Append(part.Text);
                    if (number.Exponent < 0)
                        text.Append('-');
                    else if (section.ExponentSign)
                        text.Append('+');
                    text.Append(Math.Abs(number.Exponent).ToString(CultureInfo.InvariantCulture).PadLeft(section.Exponent, '0'));
                    break;
                default:
                    text.Append(part.Text);
                    break;
            }
        }
    }
}
