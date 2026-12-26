using System.Globalization;
using System.Text;

namespace FreeSlate.Xlsx;

/// <summary>
/// The language and country a workbook is calculated and shown for. Files hold formulas and numbers the same for
/// every language; what differs is what a user sees and types: the decimal comma, the words for TRUE and FALSE, how a
/// text reads as a number or a date ("1,5" is one and a half in German and no number in English), and the order of
/// texts. Excel takes all this from the user's settings, so the same workbook calculates differently on two machines;
/// the engine takes it from <see cref="FreeSlate.Workbook.Culture"/>, English (United States) unless told otherwise.
/// <para>
/// Excel takes the words from its own language (the names of functions, error values, logical values) and the rest from
/// the region Windows is set to (separators, the currency, how dates and times are written, the names of months, the
/// notation of number formats). <see cref="Get(string)"/> gives both for one name, <see cref="Get(string, string)"/>
/// each for a name of its own.
/// </para>
/// </summary>
public sealed partial class Culture
{
    Culture(string name, string regionName, Language language, char decimalSeparator, char groupSeparator, char listSeparator, string currency, bool dayFirst, string[] months, string[] shortMonths)
    {
        DayFirst = dayFirst;
        Months = months;
        ShortMonths = shortMonths;
        Name = name;
        RegionName = regionName;
        Language = language;
        DecimalSeparator = decimalSeparator;
        GroupSeparator = groupSeparator;
        blankGroups = IsBlank(groupSeparator);
        ListSeparator = listSeparator;
        // Where the language separates the columns of an array by the region's decimal separator, a backslash stands in
        // (documented as the alternate array separator; not measured).
        ArrayColumnSeparator = language.ArrayColumns == decimalSeparator ? '\\' : language.ArrayColumns;
        CurrencySymbol = currency;
        try
        {
            compare = CultureInfo.GetCultureInfo(regionName).CompareInfo;
        }
        catch (CultureNotFoundException)
        {
            // A runtime without language data orders texts by their characters.
            compare = CultureInfo.InvariantCulture.CompareInfo;
        }
    }

    /// <summary>The culture of a region's settings and a language's words.</summary>
    Culture(string name, Region region, Language language)
        : this(name, region.Name, language, region.Decimal, region.Group, region.List, region.Currency, region.DayFirst, region.Names.Months, region.Names.ShortMonths)
    {
        Region = region;
    }

    /// <summary>The culture's name as the web names it: "en-US", "de-DE"; that of its language where the region is another.</summary>
    public string Name { get; }

    /// <summary>The name of the region whose separators, currency, dates and notation of formats the culture has: "de-CH".</summary>
    public string RegionName { get; }

    /// <summary>What Windows says of the region; null for the two regions measured from Excel, English (United States) and German (Germany).</summary>
    internal Region? Region { get; init; }

    /// <summary>The words of the culture's language.</summary>
    internal Language Language { get; }

    /// <summary>What separates a number's whole part from its fraction.</summary>
    public char DecimalSeparator { get; }

    /// <summary>What groups the digits of a large number by thousands.</summary>
    public char GroupSeparator { get; }

    readonly bool blankGroups;

    /// <summary>
    /// Whether a typed character groups thousands: the culture's separator, and every blank where that is one: a French
    /// Excel shows a narrow blank no keyboard has (not measured).
    /// </summary>
    internal bool Groups(char c) => c == GroupSeparator || blankGroups && IsBlank(c);

    /// <summary>What separates the arguments of a function as the user types them.</summary>
    public char ListSeparator { get; }

    /// <summary>The logical values as texts: what TRUE and FALSE become where a formula joins them to a text.</summary>
    public string TrueText => Language.True;

    public string FalseText => Language.False;

    /// <summary>Whether a typed word is the culture's logical value, whatever the case of its letters.</summary>
    internal bool IsTrue(ReadOnlySpan<char> word) => Language.Same(word, Language.True);

    internal bool IsFalse(ReadOnlySpan<char> word) => Language.Same(word, Language.False);

    public string CurrencySymbol { get; }

    /// <summary>
    /// English (United States) with other separators of numbers: how a macro's command reads texts where it leaves the separators to those of the user, or names its own.
    /// Commas separate arguments all the same, where they are no decimal ones (measured: "=SUM(1,2)" is the sum of 1.2 alone then).
    /// </summary>
    internal static Culture English(char point, char group) => point == EnUS.DecimalSeparator && group is ',' or '.' ? EnUS
        : new("en-US", "en-US", Language.English, point, group, ',', "$", false, EnUS.Months, EnUS.ShortMonths);

    /// <summary>English (United States): the notation files use.</summary>
    public static Culture EnUS { get; } = new("en-US", "en-US", Language.English, '.', ',', ',', "$", false,
        ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"],
        ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]);

    /// <summary>German (Germany).</summary>
    public static Culture DeDE { get; } = new("de-DE", "de-DE", Language.German, ',', '.', ';', "€", true,
        ["Januar", "Februar", "März", "April", "Mai", "Juni", "Juli", "August", "September", "Oktober", "November", "Dezember"],
        ["Jan", "Feb", "Mrz", "Apr", "Mai", "Jun", "Jul", "Aug", "Sep", "Okt", "Nov", "Dez"])
    {
        ParameterNames = GermanParameters(),
    };

    static readonly Dictionary<(string, string), Culture> known = [];

    /// <summary>
    /// The culture of a name ("fr-CA", "fr"): the words of the language and what Windows says of the region. A region
    /// unknown here is the main one of its language (<see cref="Regions"/> names those there are); English (United
    /// States) for a language the engine has no data for.
    /// </summary>
    public static Culture Get(string name)
    {
        ArgumentNullException.ThrowIfNull(name);
        return Get(name, name);
    }

    /// <summary>The culture of an Excel that speaks one language where Windows is set to the region of another: Get("en-US", "de-DE") calls SUM what it writes with a decimal comma.</summary>
    /// <param name="language">The name of the language, with a country or without: "en-US", "pt-BR", "fr".</param>
    /// <param name="region">The name of the region: "de-DE", "fr-CA".</param>
    public static Culture Get(string language, string region)
    {
        ArgumentNullException.ThrowIfNull(language);
        ArgumentNullException.ThrowIfNull(region);
        // The two everyone starts with, without the table of regions.
        if (Measured(language) is { } one && ReferenceEquals(one, Measured(region)))
            return one;
        var name = (Region.Nearest(language) ?? Region.Of("en-US")!).Name;
        var settings = Region.Nearest(region) ?? Region.Of("en-US")!;
        if (name == settings.Name && Measured(name) is { } own)
            return own;
        lock (known)
        {
            if (!known.TryGetValue((name, settings.Name), out var culture))
                known[(name, settings.Name)] = culture = new Culture(name, settings, Language.Of(name));
            return culture;
        }

        static Culture? Measured(string name) => name.ToLowerInvariant() switch
        {
            "en" or "en-us" => EnUS,
            "de" or "de-de" => DeDE,
            _ => null,
        };
    }

    /// <summary>The names of the regions the engine has data for, the main one of each language before its others: "en-US", "de-DE", "fr-CA".</summary>
    public static IReadOnlyList<string> Regions => Region.All;

    /// <summary>Whether a character is a blank a language groups thousands by: the plain one, the one that does not break, its narrow form.</summary>
    internal static bool IsBlank(char c) => c is ' ' or '\u00A0' or '\u202F';

    readonly CompareInfo compare;

    public override string ToString() => Name;

    /// <summary>
    /// A number as a formula makes a text of it (1/3 &amp; "" is "0.333333333333333"): fifteen significant digits,
    /// written out in full where that takes no more than twenty characters, else with an exponent ("1E+20"). A
    /// number written into a formula is shown the same way with room for one character more (100000000000000000000).
    /// </summary>
    internal string General(double value, int room = 20)
    {
        // A number too small to be a normal one has no digits to show.
        if (value is > -Smallest and < Smallest)
            return "0";
        Span<char> digits = stackalloc char[32];
        // d.ddddddddddddddE+XXX: fifteen digits and the exponent of the first.
        value.TryFormat(digits, out var written, "E14", CultureInfo.InvariantCulture);
        var text = digits[..written];
        var negative = text[0] == '-';
        if (negative)
            text = text[1..];
        var e = text.IndexOf('E');
        var exponent = int.Parse(text[(e + 1)..], NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture);
        Span<char> significant = stackalloc char[15];
        significant[0] = text[0];
        text.Slice(2, 14).CopyTo(significant[1..]);
        var count = 15;
        while (count > 1 && significant[count - 1] == '0')
            count--;
        var result = new StringBuilder(24);
        if (negative)
            result.Append('-');
        var length = exponent >= 0 ? Math.Max(exponent + 1, count + 1) : 1 - exponent + count;
        if (exponent >= 0 && count <= exponent + 1)
            length = exponent + 1;
        if (length <= room)
        {
            if (exponent >= 0)
            {
                for (var i = 0; i <= exponent; i++)
                    result.Append(i < count ? significant[i] : '0');
                if (count > exponent + 1)
                    result.Append(DecimalSeparator).Append(significant[(exponent + 1)..count]);
            }
            else
            {
                result.Append('0').Append(DecimalSeparator).Append('0', -exponent - 1).Append(significant[..count]);
            }
            return result.ToString();
        }
        result.Append(significant[0]);
        if (count > 1)
            result.Append(DecimalSeparator).Append(significant[1..count]);
        result.Append('E').Append(exponent < 0 ? '-' : '+');
        var size = Math.Abs(exponent);
        if (size < 10)
            result.Append('0');
        return result.Append(size.ToString(CultureInfo.InvariantCulture)).ToString();
    }

    /// <summary>A logical value as a text.</summary>
    internal string Logical(bool value) => value ? TrueText : FalseText;

    /// <summary>
    /// Reads a text as a number the way a formula does where it needs one ("5" + 1): digits with the culture's
    /// separators, a sign, an exponent, a percent sign, the culture's currency, parentheses for a negative number; a
    /// whole number with a fraction ("1 1/2"); and what reads as a date or a time, which makes the answer depend on
    /// how the workbook counts its days and, for a date without a year, on the year it is read in.
    /// Measured from Excel 16 in German; English follows the same rules with its own separators and month names.
    /// </summary>
    internal bool TryParseNumber(string text, bool date1904, int year, out double number)
    {
        number = 0;
        var span = text.AsSpan().Trim(' ');
        if (span.Length == 0 || span.Length > 255)
            return false;
        // What begins with a letter other than a month's name or the currency is no number: the common case, decided fast.
        var first = span[0];
        if (char.IsLetter(first) && !IsMonthStart(first) && !span.StartsWith(CurrencySymbol, StringComparison.Ordinal) && !HalfFirst)
            return false;
        span = OwnDigits(span);
        if (TryParsePlain(span, out number) || TryParseFraction(span, out number))
            return true;
        // A date or a time begins the text: after a blank it is none, though a number is one (" 5" + 1 is 6).
        return text[0] != ' ' && TryParseDate(span, date1904, year, out number);
    }

    /// <summary>
    /// Reads a text as a date, a time or both, the way DATEVALUE and TIMEVALUE do: blanks around it do not count, and a
    /// plain number is none.
    /// </summary>
    internal bool TryParseDateTime(string text, bool date1904, int year, out double number)
    {
        number = 0;
        var span = text.AsSpan().Trim(' ');
        return span.Length is > 0 and <= 255 && TryParseDate(OwnDigits(span), date1904, year, out number);
    }

    /// <summary>The zeros of the scripts whose digits Excel reads: Arabic (two), Devanagari, Bengali, Gurmukhi, Gujarati, Oriya, Tamil, Telugu, Kannada, Malayalam, Thai, Lao, Tibetan, Burmese, Khmer, Mongolian.</summary>
    const string Zeros = "\u0660\u06F0\u0966\u09E6\u0A66\u0AE6\u0B66\u0BE6\u0C66\u0CE6\u0D66\u0E50\u0ED0\u0F20\u1040\u17E0\u1810";

    /// <summary>
    /// A text with the digits of other scripts as 0 to 9, which is how Excel reads them wherever a text is a number,
    /// also mixed ("1\u0665" is 15; measured script by script: those of N'Ko, the wide ones of East Asian text and
    /// raised or lowered ones are no digits).
    /// </summary>
    static ReadOnlySpan<char> OwnDigits(ReadOnlySpan<char> text)
    {
        var at = text.IndexOfAnyInRange('\u0660', '\u1819');
        if (at < 0)
            return text;
        var own = text.ToArray();
        for (; at < own.Length; at++)
        {
            foreach (var zero in Zeros)
            {
                if (own[at] - zero is >= 0 and <= 9)
                {
                    own[at] = (char)('0' + own[at] - zero);
                    break;
                }
            }
        }
        return own;
    }

    /// <summary>The smallest number Excel keeps; what reads as less is zero.</summary>
    const double Smallest = 2.2250738585072014E-308;

    /// <summary>
    /// Takes the marks before the digits (a sign, the currency, a percent sign, each once, in any order, blanks
    /// between) or the one after them (the currency or a percent sign); false where one comes twice. Beside the
    /// culture's own currency the euro is one everywhere, before the digits and after them (measured: "€5" and "5 €" are 5 in American
    /// notation, where "£5" and "5$" are texts); <paramref name="euro"/> tells that it was it.
    /// </summary>
    bool TakeMarks(ref ReadOnlySpan<char> text, bool front, ref bool negative, ref bool signed, ref bool money, ref bool percent, out bool euro)
    {
        var currency = CurrencySymbol.AsSpan();
        euro = false;
        while (true)
        {
            text = front ? text.TrimStart(' ') : text.TrimEnd(' ');
            if (text.Length == 0)
                return false;
            var c = front ? text[0] : text[^1];
            if (front && c is '+' or '-')
            {
                if (signed || !front)
                    return !front;
                (negative, signed) = (c == '-', true);
                text = text[1..];
            }
            else if (c == '%')
            {
                if (percent)
                    return false;
                percent = true;
                text = front ? text[1..] : text[..^1].TrimEnd(' ');
                if (!front)
                    return true;
            }
            else if (front ? text.StartsWith(currency, StringComparison.Ordinal) : text.EndsWith(currency, StringComparison.Ordinal))
            {
                // "5$" is a text to a macro that gives it to a cell, whose notation is American (measured).
                if (!front && Name == "en-US")
                    return true;
                if (money)
                    return false;
                money = true;
                euro = currency is "€";
                text = front ? text[currency.Length..] : text[..^currency.Length].TrimEnd(' ');
                if (!front)
                    return true;
            }
            else if (c == '€')
            {
                if (money)
                    return false;
                (money, euro) = (true, true);
                text = front ? text[1..] : text[..^1].TrimEnd(' ');
                if (!front)
                    return true;
            }
            else
                return true;
        }
    }

    bool TryParsePlain(ReadOnlySpan<char> text, out double number) => TryParsePlain(text, out number, out _);

    /// <summary>
    /// A number of digits with marks around them; the format its notation brings where it is typed into a cell: an
    /// exponent, a percent sign, the currency where the culture writes it, separators of thousands, each with decimals
    /// or without. A number beyond what Excel keeps is none, though its exponent brings the scientific format (measured).
    /// </summary>
    bool TryParsePlain(ReadOnlySpan<char> text, out double number, out EntryShape shape, bool file = false)
    {
        number = 0;
        shape = EntryShape.None;
        var (negative, signed, money, percent) = (false, false, false, false);
        if (!TakeMarks(ref text, true, ref negative, ref signed, ref money, ref percent, out var euro))
            return false;
        // Where the currency stands: before the digits or after them.
        var moneyBefore = money;
        if (!TakeMarks(ref text, false, ref negative, ref signed, ref money, ref percent, out var euroAfter))
            return false;
        euro |= euroAfter;
        // Parentheses around the digits make the number negative; a sign beside or inside them is none. The currency
        // and the percent sign stand outside or inside, each once: "(5)%", "%(5)", "(5 €)", "€(5)".
        if (text.Length > 2 && text[0] == '(' && text[^1] == ')')
        {
            if (signed)
                return false;
            (negative, signed) = (true, true);
            text = text[1..^1];
            if (!TakeMarks(ref text, true, ref negative, ref signed, ref money, ref percent, out var euroInside))
                return false;
            moneyBefore = money;
            if (!TakeMarks(ref text, false, ref negative, ref signed, ref money, ref percent, out euroAfter))
                return false;
            euro |= euroInside | euroAfter;
        }
        // measured: a percentage is never an amount of money ("%5 €", "€%5" and "5%€" are texts), and the digits with
        // what they hold are at most 255 characters ("0…01" with 254 zeros is 1, with 255 none).
        if (text.Length == 0 || text.Length > 255 || percent && money)
            return false;

        // Digits, grouped or not, a fraction, an exponent. Excel keeps the first fifteen digits; the rest count as zeros.
        // The number is the kept digits as a whole number times ten to the power of shift.
        Span<char> kept = stackalloc char[24];
        var (count, shift, digits, sinceGroup, grouped, seenDecimal, exponent, anyGroup) = (0, 0, 0, 0, false, false, 0, false);
        var i = 0;
        for (; i < text.Length; i++)
        {
            var c = text[i];
            if (char.IsAsciiDigit(c))
            {
                digits++;
                sinceGroup++;
                if (count == 0 && c == '0')
                {
                    // A zero before the first other digit: behind the decimal separator it is a place.
                    if (seenDecimal)
                        shift--;
                }
                else if (count < 15)
                {
                    kept[count++] = c;
                    if (seenDecimal)
                        shift--;
                }
                else if (!seenDecimal)
                    shift++;
            }
            else if (!seenDecimal && Groups(c))
            {
                // A group separator stands after a digit that counts and before at least three more: "0.123" is no number in German.
                if (digits == 0 || count == 0 || grouped && sinceGroup < 3)
                    return false;
                (grouped, sinceGroup, anyGroup) = (true, 0, true);
            }
            else if (c == DecimalSeparator && !seenDecimal)
            {
                if (grouped && sinceGroup < 3)
                    return false;
                (seenDecimal, grouped) = (true, false);
            }
            else
                break;
        }
        if (digits == 0 || grouped && sinceGroup < 3)
            return false;
        var scientific = false;
        if (i < text.Length)
        {
            if (text[i] is not ('E' or 'e'))
                return false;
            var rest = text[(i + 1)..];
            var minus = rest.Length > 0 && rest[0] == '-';
            if (rest.Length > 0 && rest[0] is '+' or '-')
                rest = rest[1..];
            // measured: zeros before the exponent's digits count for nothing ("1E000003" is 1000).
            if (rest.Length == 0 || rest.ContainsAnyExceptInRange('0', '9'))
                return false;
            rest = rest.TrimStart('0');
            if (rest.Length > 5)
                return false;
            exponent = rest.Length == 0 ? 0 : int.Parse(rest, NumberStyles.None, CultureInfo.InvariantCulture);
            if (minus)
                exponent = -exponent;
            scientific = true;
        }
        // The format the notation brings: the exponent's before the percent's, the percent's before the currency's,
        // which only the currency brings where the culture writes it ("€1.234,56" brings none in German), then the
        // separators'. "5,0%" has decimals.
        shape = scientific ? EntryShape.Scientific
            : percent ? (seenDecimal ? EntryShape.PercentDecimals : EntryShape.Percent)
            : money ? MoneyShape(moneyBefore, euro, seenDecimal, file)
            : anyGroup ? (seenDecimal ? EntryShape.GroupedDecimals : EntryShape.Grouped)
            : EntryShape.None;
        // Read from a file, the culture's currency where it does not write it is no number ("5$" in English).
        if (money && file && !euro && moneyBefore == Words.CurrencyAfter)
            return false;
        // measured: nothing is nothing up to ten to the 308th either way, the places behind the decimal separator
        // counted ("0E308" and "0,0E309" are 0, "0E309" and "0E-309" none).
        if (count == 0)
            return shift + exponent is >= -308 and <= 308;
        // Excel reads what lies between E-309 and E+307 by the exponent the number has written as d.ddd, a percentage
        // a hundredth of it ("1E-309%" is none); a negative number beyond it brings no format (measured).
        shift += exponent;
        // A percentage is the digits a hundredth: "5,555%" is 0.05555 to the last bit.
        if (percent)
            shift -= 2;
        if (count - 1 + shift is > 307 or < -309)
        {
            if (negative)
                shape = EntryShape.None;
            return false;
        }
        kept[count++] = 'E';
        shift.TryFormat(kept[count..], out var written, default, CultureInfo.InvariantCulture);
        if (!double.TryParse(kept[..(count + written)], NumberStyles.Float, CultureInfo.InvariantCulture, out number) || !double.IsFinite(number))
            return false;
        if (Math.Abs(number) < Smallest)
            number = 0;
        if (negative && number != 0)
            number = -number;
        return true;
    }

    /// <summary>
    /// The format a currency brings: typed, the culture's where it stands as the culture writes it, none elsewhere and
    /// none for the euro of others; read from a file, the euro's of its place where the culture writes it otherwise (measured).
    /// </summary>
    EntryShape MoneyShape(bool before, bool euro, bool decimals, bool file)
    {
        if (file && euro && (before || !Words.CurrencyAfter))
            return before ? (decimals ? EntryShape.EuroBeforeDecimals : EntryShape.EuroBefore) : decimals ? EntryShape.EuroAfterDecimals : EntryShape.EuroAfter;
        if (euro && CurrencySymbol != "€")
            return EntryShape.None;
        return before == Words.CurrencyAfter ? EntryShape.None : decimals ? EntryShape.CurrencyDecimals : EntryShape.Currency;
    }

    bool TryParseFraction(ReadOnlySpan<char> text, out double number) => TryParseFraction(text, alone: false, out number, out _);

    /// <summary>
    /// A whole number and a fraction with one blank between, "1 1/2", the whole number with separators of thousands or
    /// without; the marks around it are those of other numbers ("+1 1/2", "€ -1 1/2", "% 1 1/2", "(1 1/2) €"), and
    /// neither part of the fraction is above 32767 nor has more than five digits. Typed into a cell it brings a
    /// fraction's format, of two digits where the fraction is below ten or more ("1 1/16"), or a percentage's with
    /// decimals (measured).
    /// </summary>
    bool TryParseFraction(ReadOnlySpan<char> text, bool alone, out double number, out EntryShape shape)
    {
        number = 0;
        shape = EntryShape.None;
        if (text.Length > 255 || !text.Contains('/'))
            return false;
        var (negative, signed, money, percent) = (false, false, false, false);
        if (!TakeMarks(ref text, true, ref negative, ref signed, ref money, ref percent, out _) || !TakeMarks(ref text, false, ref negative, ref signed, ref money, ref percent, out _))
            return false;
        // In parentheses the whole is negative: "(1 1/2)".
        if (text.Length > 2 && text[0] == '(' && text[^1] == ')')
        {
            if (signed)
                return false;
            (negative, signed) = (true, true);
            text = text[1..^1];
            if (!TakeMarks(ref text, true, ref negative, ref signed, ref money, ref percent, out _) || !TakeMarks(ref text, false, ref negative, ref signed, ref money, ref percent, out _))
                return false;
        }
        var slash = text.IndexOf('/');
        // Where blanks group thousands, the last one before the fraction parts it from the whole number: "1 000 1/2".
        var blank = alone || slash < 0 ? -1 : blankGroups ? text[..slash].LastIndexOf(' ') : text.IndexOf(' ');
        var whole = 0.0;
        if (percent && money || slash < 0 || !alone && (blank < 0 || blank > slash || !Whole(text[..blank], this, out whole))
            || !Part(text[(blank + 1)..slash], out var above) || !Part(text[(slash + 1)..], out var divisor) || divisor == 0 || alone && above == 0)
            return false;
        number = whole + above / divisor;
        if (percent)
            number /= 100;
        if (negative && number != 0)
            number = -number;
        shape = percent ? EntryShape.PercentDecimals : divisor >= 10 ? EntryShape.FractionWide : EntryShape.Fraction;
        return true;

        static bool Part(ReadOnlySpan<char> part, out double value)
        {
            value = 0;
            if (part.Length is 0 or > 5 || part.ContainsAnyExceptInRange('0', '9'))
                return false;
            value = double.Parse(part, NumberStyles.None, CultureInfo.InvariantCulture);
            return value <= short.MaxValue;
        }

        // Digits, with a separator of thousands before three or more of them ("1.000 1/2"); the first fifteen count.
        static bool Whole(ReadOnlySpan<char> part, Culture culture, out double value)
        {
            value = 0;
            Span<char> digits = stackalloc char[part.Length];
            var (count, since, grouped) = (0, 0, false);
            foreach (var c in part)
            {
                if (char.IsAsciiDigit(c))
                {
                    digits[count++] = c;
                    since++;
                }
                else if (culture.Groups(c) && count > 0 && (!grouped || since >= 3))
                    (since, grouped) = (0, true);
                else
                    return false;
            }
            if (count == 0 || grouped && since < 3)
                return false;
            digits = digits[..count].TrimStart('0');
            if (digits.Length > 15)
                digits[15..].Fill('0');
            value = digits.Length == 0 ? 0 : double.Parse(digits, NumberStyles.None, CultureInfo.InvariantCulture);
            return true;
        }
    }

    /// <summary>
    /// A fraction alone, "1/2", as a cell takes it whose format makes no date of it: with the same marks and limits,
    /// except that nothing above the stroke is none ("0/5" is a text, "1 0/5" is 1).
    /// </summary>
    bool TryParseSlash(ReadOnlySpan<char> text, out double number, out EntryShape shape) => TryParseFraction(text, alone: true, out number, out shape);

    /// <summary>
    /// Whether two texts are the same where formulas compare them (the = of a formula, the condition of COUNTIF, what
    /// UNIQUE and XMATCH take for one): see <see cref="Compare"/>.
    /// </summary>
    internal bool Same(string a, string b)
    {
        // Beyond the letters of ASCII, the system's own pairs of capital and small letters are not all Excel's (the micro sign is no Greek mu there).
        if (Ascii.IsValid(a) && Ascii.IsValid(b))
            return string.Equals(a, b, StringComparison.OrdinalIgnoreCase);
        return string.Equals(a, b, StringComparison.Ordinal) || Compare(a, b) == 0;
    }

    /// <summary>
    /// Whether an exact lookup (MATCH, VLOOKUP, HLOOKUP) takes two texts for the same: where formulas would, and
    /// the texts are of one length: "ss" does not find "ß" there, nor "é" the same letter written as two characters
    /// (measured).
    /// </summary>
    internal bool SameWritten(string a, string b) => a.Length == b.Length && Same(a, b);

    /// <summary>
    /// Whether two characters are the same where a text is searched: where they are the same as texts. The sharp s
    /// finds its capital there and "k" the Kelvin sign, though neither is the other's capital to UPPER.
    /// </summary>
    internal bool SameLetter(char a, char b)
    {
        if (a == b)
            return true;
        if (a < 0x80 && b < 0x80)
            return (a | 0x20) == (b | 0x20) && char.IsAsciiLetter(a);
        var key = a < b ? a << 16 | b : b << 16 | a;
        lock (letters)
        {
            if (!letters.TryGetValue(key, out var same))
                letters[key] = same = Compare(a.ToString(), b.ToString()) == 0;
            return same;
        }
    }

    readonly Dictionary<int, bool> letters = [];

    /// <summary>
    /// Whether two stretches of text of one length are the same where a text is searched (SEARCH, the wildcards of
    /// COUNTIF and MATCH): where they are the same as texts. "ßs" is found in "sß" (both are "sss"), "ss" is not found
    /// in "ß", being longer.
    /// </summary>
    internal bool SameStretch(ReadOnlySpan<char> a, ReadOnlySpan<char> b)
    {
        if (a.SequenceEqual(b))
            return true;
        if (Ascii.IsValid(a) && Ascii.IsValid(b))
            return a.Equals(b, StringComparison.OrdinalIgnoreCase);
        if (a.Length == 1 && b.Length == 1)
            return SameLetter(a[0], b[0]);
        return Compare(a.ToString(), b.ToString()) == 0;
    }

    /// <summary>Where a text is found in another, counted from zero: the first stretch of its length that is the same (see <see cref="SameStretch"/>); -1 where there is none.</summary>
    internal int IndexOf(string within, string find, int from)
    {
        if (Ascii.IsValid(within) && Ascii.IsValid(find))
            return within.IndexOf(find, from, StringComparison.OrdinalIgnoreCase);
        for (var at = from; at + find.Length <= within.Length; at++)
        {
            if (SameStretch(within.AsSpan(at, find.Length), find))
                return at;
        }
        return -1;
    }

    /// <summary>Characters that count for nothing where texts are compared (measured one by one): the soft hyphen, the joiners and marks of direction, the Arabic tatweel.</summary>
    static readonly System.Buffers.SearchValues<char> ignored =
        System.Buffers.SearchValues.Create("\u00AD\u034F\u0640\u200C\u200D\u200E\u200F\u2060\uFE00\uFE01\uFE02\uFE03\uFE04\uFE05\uFE06\uFE07\uFE08\uFE09\uFE0A\uFE0B\uFE0C\uFE0D\uFE0E\uFE0F\uFEFF\uFFFD");

    /// <summary>Letters that are two, and a sign that is another (measured one by one, with = against what they are).</summary>
    static readonly System.Buffers.SearchValues<char> joined =
        System.Buffers.SearchValues.Create("ßẞæÆœŒĳĲǆǅǄǉǈǇǌǋǊǳǲǱþÞﬀﬁﬂﬃﬄﬅﬆꜳꜲȸ㎏㎜㎝㎞ヿゟーｰゝゞヽヾ\u2024\u02C6");

    /// <summary>
    /// A text as it is compared: without the characters that count for nothing, the letters that stand for two
    /// written out ("ß" is "ss", "æ" is "ae", "þ" is "th", "ﬁ" is "fi") and those of Arabic without their forms.
    /// </summary>
    /// <param name="text">The text.</param>
    /// <param name="own">Which of æ and þ stay, being letters with a place in the region's alphabet (<see cref="OwnLetters"/>).</param>
    internal static string Written(string text, (bool Ash, bool Thorn) own = default)
    {
        var span = text.AsSpan();
        if (span.IndexOfAny(joined) < 0 && span.IndexOfAny(ignored) < 0 && !span.ContainsAnyInRange('\uFB50', '\uFEFC'))
            return text;
        var written = new System.Text.StringBuilder(text.Length + 4);
        foreach (var c in text)
        {
            switch (c)
            {
                case 'æ' or 'Æ' when own.Ash: written.Append(c); break;
                case 'þ' or 'Þ' when own.Thorn: written.Append(c); break;
                case 'ß': written.Append("ss"); break;
                case 'ẞ': written.Append("SS"); break;
                case 'æ': written.Append("ae"); break;
                case 'Æ': written.Append("AE"); break;
                case 'œ': written.Append("oe"); break;
                case 'Œ': written.Append("OE"); break;
                case 'ĳ': written.Append("ij"); break;
                case 'Ĳ': written.Append("IJ"); break;
                case 'ǆ': written.Append("dž"); break;
                case 'ǅ': written.Append("Dž"); break;
                case 'Ǆ': written.Append("DŽ"); break;
                case 'ǉ': written.Append("lj"); break;
                case 'ǈ': written.Append("Lj"); break;
                case 'Ǉ': written.Append("LJ"); break;
                case 'ǌ': written.Append("nj"); break;
                case 'ǋ': written.Append("Nj"); break;
                case 'Ǌ': written.Append("NJ"); break;
                case 'ǳ': written.Append("dz"); break;
                case 'ǲ': written.Append("Dz"); break;
                case 'Ǳ': written.Append("DZ"); break;
                case 'þ': written.Append("th"); break;
                case 'Þ': written.Append("TH"); break;
                case 'ﬀ': written.Append("ff"); break;
                case 'ﬁ': written.Append("fi"); break;
                case 'ﬂ': written.Append("fl"); break;
                case 'ﬃ': written.Append("ffi"); break;
                case 'ﬄ': written.Append("ffl"); break;
                case 'ﬅ': written.Append("ſt"); break;
                case 'ﬆ': written.Append("st"); break;
                case 'ꜳ': written.Append("aa"); break;
                case 'Ꜳ': written.Append("AA"); break;
                case 'ȸ': written.Append("db"); break;
                case '㎏': written.Append("kg"); break;
                case '㎜': written.Append("mm"); break;
                case '㎝': written.Append("cm"); break;
                case '㎞': written.Append("km"); break;
                case 'ー' or 'ｰ' or 'ゝ' or 'ゞ' or 'ヽ' or 'ヾ' when IsRepeated(written): written.Append(written[^1]); break;
                case 'ヿ': written.Append("コト"); break;
                case 'ゟ': written.Append("より"); break;
                case '\u2024': written.Append('.'); break;
                case '\u02C6': written.Append('^'); break;
                default:
                    if (OfForm(c) is { } letters)
                        written.Append(letters);
                    else if (!ignored.Contains(c))
                        written.Append(c);
                    break;
            }
        }
        return written.ToString();
    }

    /// <summary>
    /// The order of two texts where formulas compare them, which is the order Windows gives texts: by the alphabet,
    /// letters in either case alike, accents counting only between texts that are the same without them, and after
    /// those what else tells two characters apart (a digit set high comes after the digit, the wide form of a letter
    /// or a sign after it). Signs come before digits and letters, in Excel's order of them (<see cref="SignOrder"/>).
    /// A hyphen, a dash or an apostrophe counts last of all, between texts that are the same without them: the text
    /// without one comes first ("coop" before "co-op"), then the one whose mark stands later ("ab-" before "a-b"), at
    /// one place in the order of <see cref="MarkOrder"/>. Nothing but the empty text is the same as the empty text.
    /// All of it measured against Excel (tests/corpus/xlsx/questions/core/11, 28 to 30); the order of the characters
    /// that are neither letters nor digits nor measured signs is the system's here and Windows' own there.
    /// </summary>
    internal int Compare(string a, string b) => Compare(compare, a, b, false, !UsualOrder);

    /// <summary>The same with the case of letters counting too: between texts that are the same without it the small letter comes first.</summary>
    internal int Compare(string a, string b, bool matchCase) => Compare(compare, a, b, matchCase, !UsualOrder);

    /// <summary>
    /// The same by the words of any region, and with the case of letters counting too where that is asked for, as the
    /// comparers of Power Query do: between texts that are the same without it the small letter comes first. A region
    /// with letters of its own (ch in Czech, aa in Danish) has them where its alphabet has them.
    /// </summary>
    internal static int Compare(CompareInfo compare, string a, string b, bool matchCase, bool hasOwnLetters = false)
    {
        if (a.Length == 0 || b.Length == 0)
            return a.Length.CompareTo(b.Length);
        if (!hasOwnLetters && Simple(a) && Simple(b))
            return string.Compare(a, b, StringComparison.OrdinalIgnoreCase) is var simple && simple != 0 || !matchCase ? simple : string.CompareOrdinal(b, a);
        var own = OwnLetters(compare);
        (a, b) = (Written(a, own), Written(b, own));
        var (plainA, plainB) = (Plain(a), Plain(b));
        var order = ByAlphabet(compare, Ordered(plainA), Ordered(plainB));
        if (order != 0)
            return order;
        // Alike but for the case of their letters, as far as the system's order with the case left out tells: with
        // all letters in one case, what is left apart is apart for Excel too ("²" is not "2", the wide "！" not "!",
        // which the system orders after the narrow sign as Excel does).
        if (!string.Equals(plainA, plainB, StringComparison.Ordinal))
        {
            // Letters written in two ways (a letter with its accent, or the accent after the letter) are the same.
            var (oneA, oneB) = (Folded(Composed(plainA)), Folded(Composed(plainB)));
            order = Alphabet(compare).Compare(oneA, oneB, CompareOptions.None);
            if (order != 0)
                return order;
            // What the system's order passes over altogether (control characters, the blank without width) is
            // something to Excel: a text with such a character comes after the same text without it.
            if (!string.Equals(oneA, oneB, StringComparison.Ordinal))
                return oneA.Length != oneB.Length ? oneA.Length.CompareTo(oneB.Length) : string.CompareOrdinal(oneA, oneB);
            if (matchCase && ByCases(compare, Composed(plainA), Composed(plainB)) is var cased && cased != 0)
                return cased;
        }
        return ReferenceEquals(plainA, a) && ReferenceEquals(plainB, b) ? 0 : Marks(a, b);
    }

    /// <summary>What all texts share that are the same to <see cref="Compare(string, string)"/>, to find them by.</summary>
    internal static string Key(string text) => Folded(Composed(Plain(Written(text))));

    /// <summary>The same with hyphens and apostrophes in it, by the letters a region has, and with the case of letters where that counts: what a search looks for.</summary>
    internal static string Letters(CompareInfo compare, string text, bool ignoreCase) => Composed(Written(text, OwnLetters(compare))) is var letters && ignoreCase ? Folded(letters) : letters;

    static string Composed(string text)
    {
        try
        {
            return text.Normalize(System.Text.NormalizationForm.FormC);
        }
        catch (ArgumentException)
        {
            // Half a pair of surrogates: no text Unicode knows, and nothing to compose.
            return text;
        }
    }

    /// <summary>Letters of the Latin alphabet without accents, digits and blanks: their order by character is the alphabet's where <see cref="UsualOrder"/> says so.</summary>
    static bool Simple(string text)
    {
        foreach (var c in text)
        {
            if (!(char.IsAsciiLetterOrDigit(c) || c == ' '))
                return false;
        }
        return true;
    }

    bool? usualOrder;

    /// <summary>
    /// Whether the region orders the letters of the Latin alphabet as English does. Czech has "ch" behind "h", Danish "aa"
    /// behind "z", Estonian "z" behind "s": there even plain texts go by the region's alphabet, which Windows has it from
    /// and Excel asks (not measured).
    /// </summary>
    bool UsualOrder => usualOrder ??= Region == null || IsUsual(compare);

    static bool IsUsual(CompareInfo region)
    {
        var compare = Alphabet(region);
        // Every pair of letters has to stand behind the one before it: "cg", "ch", "ci".
        Span<char> before = ['a', 'a'], pair = ['a', 'a'];
        for (var first = 'a'; first <= 'z'; first++)
        {
            for (var second = 'a'; second <= 'z'; second++)
            {
                (pair[0], pair[1]) = (first, second);
                if (!(first == 'a' && second == 'a') && compare.Compare(before, pair, CompareOptions.IgnoreCase) >= 0)
                    return false;
                pair.CopyTo(before);
            }
        }
        return true;
    }

    /// <summary>
    /// The marks a text is first compared without, in the order Excel gives them where they stand at one place
    /// (measured): the apostrophe, its wide form, the hyphen (the small hyphen-minus is the hyphen), the wide
    /// hyphen-minus, the minus sign, the hyphens and dashes of Unicode, the apostrophe that is a letter.
    /// </summary>
    const string MarkOrder = "'\uFF07-\uFE63\uFF0D\u2212\u2010\u2011\u2012\u2013\u2014\u2015\u02BC";

    static readonly System.Buffers.SearchValues<char> marks = System.Buffers.SearchValues.Create(MarkOrder);

    static int MarkRank(char c) => c == '\uFE63' ? MarkOrder.IndexOf('-') : MarkOrder.IndexOf(c);

    /// <summary>A text without the hyphens, dashes and apostrophes in it: what the order of texts goes by first.</summary>
    internal static string Plain(string text)
    {
        if (text.AsSpan().IndexOfAny(marks) < 0)
            return text;
        var plain = new System.Text.StringBuilder(text.Length);
        foreach (var c in text)
        {
            if (!marks.Contains(c))
                plain.Append(c);
        }
        return plain.ToString();
    }

    /// <summary>
    /// The order of two texts that are the same but for their hyphens, dashes and apostrophes: mark by mark, the mark
    /// that stands later in its text first, at the same place in the order of <see cref="MarkOrder"/>; the text that
    /// runs out of marks comes first.
    /// </summary>
    static int Marks(string a, string b)
    {
        var (i, j) = (0, 0);
        var (placeA, placeB) = (0, 0);
        while (true)
        {
            // The next mark of each text, and how many other characters stand before it.
            while (i < a.Length && !marks.Contains(a[i]))
                (i, placeA) = (i + 1, placeA + 1);
            while (j < b.Length && !marks.Contains(b[j]))
                (j, placeB) = (j + 1, placeB + 1);
            if (i == a.Length || j == b.Length)
                return i == a.Length ? j == b.Length ? 0 : -1 : 1;
            if (placeA != placeB)
                return placeA > placeB ? -1 : 1;
            var (rankA, rankB) = (MarkRank(a[i]), MarkRank(b[j]));
            if (rankA != rankB)
                return rankA < rankB ? -1 : 1;
            (i, j) = (i + 1, j + 1);
        }
    }

    /// <summary>
    /// The signs in the order Excel gives them (measured with all signs of ASCII and Latin-1 and the common ones of
    /// Unicode's punctuation, arrows and marks): blanks, the signs of ASCII but + &lt; = &gt;, the inverted and spacing
    /// marks, quotes and primes, currencies, then + &lt; = &gt; and the signs of reckoning, then the rest; all before
    /// digits and letters. The characters of one entry are one sign in other forms (wide, or ≠ as a crossed =): they
    /// count apart only after all else, as the system counts such forms.
    /// </summary>
    static readonly string[] SignOrder =
    [
        " \u3000", "\u00A0", "!\uFF01", "\"\uFF02", "#\uFF03", "\uFE69", "$\uFF04", "%\uFF05", "&\uFF06", "(\uFF08",
        ")\uFF09", "*\uFF0A", ",\uFF0C", ".\uFF0E", "/\uFF0F", ":\uFF1A", ";\uFF1B", "?\uFF1F", "@\uFF20", "[\uFF3B",
        "\\\uFF3C", "]\uFF3D", "^\uFF3E", "_\uFF3F", "`\uFF40", "{\uFF5B", "|\uFF5C", "}\uFF5D", "~\uFF5E", "\u00A1",
        "\u00A6", "\u00A8", "\u00AF", "\u00B4", "\u00B8", "\u00BF", "\u02DC", "\u2018", "\u2019", "\u201A", "\u201C",
        "\u201D", "\u201E", "\u2032", "\u2033", "\u2039", "\u203A", "\u00A2\uFFE0", "\u00A3\uFFE1", "\u00A4",
        "\u00A5\uFFE5", "\u20AC", "\u20B9", "+\uFF0B", "\u2044", "\u2215", "\u2219", "<\uFF1C", "=\uFF1D\u2260",
        ">\uFF1E", "\u00B1", "\u00AB", "\u00BB", "\u00D7", "\u00F7", "\u221A", "\u2264", "\u2265", "\u2192", "\u2190",
        "\u00A7", "\u00A9", "\u00AC", "\u00AE", "\u00B0", "\u00B5", "\u00B6", "\u00B7", "\u2026", "\u2605", "\u2713",
        "\u2020", "\u2021", "\u2022", "\u2030",
    ];

    /// <summary>
    /// Characters Excel orders among the digits or after them (measured): the fractions by their value, between 0
    /// and 1 (⅛ before ¼ before ⅓ before ½), the sign of infinity after 9 and behind it the Roman numbers, before all
    /// letters. Each stands as a digit followed by the character the system orders last, and for a fraction the digits
    /// of its value.
    /// </summary>
    static readonly Dictionary<char, string> numbered = Numbered();

    static Dictionary<char, string> Numbered()
    {
        var numbers = new Dictionary<char, string>()
        {
            ['\u215B'] = "0\uFFFF125", ['\u00BC'] = "0\uFFFF25", ['\u2153'] = "0\uFFFF333333", ['\u00BD'] = "0\uFFFF5",
            ['\u00BE'] = "0\uFFFF75", ['\u221E'] = "9\uFFFF",
        };
        // Signs that are letters to Excel with a place of their own: № is behind all that begins with n, ㎡ beside m2.
        (numbers['№'], numbers['℡'], numbers['™'], numbers['㎡'], numbers['㎥']) = ("n\uFFFF", "t\uFFFF", "t\uFFFF\uFFFF", "m2", "m3");
        for (var i = 0; i < 16; i++)
            numbers[(char)('Ⅰ' + i)] = numbers[(char)('ⅰ' + i)] = "9\uFFFF" + (char)('a' + i);
        return numbers;
    }

    /// <summary>Each sign of <see cref="SignOrder"/> and the character that stands for it where texts are first compared.</summary>
    static readonly Dictionary<char, char> signs = Signs();

    static readonly System.Buffers.SearchValues<char> signed = System.Buffers.SearchValues.Create(string.Concat(SignOrder) + string.Concat(numbered.Keys));

    static Dictionary<char, char> Signs()
    {
        // The box-drawing characters: the system orders them one by one, by their code, after its own signs and
        // before digits and letters.
        var map = new Dictionary<char, char>();
        for (var i = 0; i < SignOrder.Length; i++)
        {
            foreach (var c in SignOrder[i])
                map[c] = (char)(0x2500 + i);
        }
        return map;
    }

    /// <summary>A text with its signs standing as characters the system orders as Excel orders the signs.</summary>
    static string Ordered(string text)
    {
        if (text.AsSpan().IndexOfAny(signed) < 0)
            return text;
        var ordered = new System.Text.StringBuilder(text.Length + 1);
        foreach (var c in text)
        {
            if (signs.TryGetValue(c, out var sign))
                ordered.Append(sign);
            else if (numbered.TryGetValue(c, out var number))
                ordered.Append(number);
            else
                ordered.Append(c);
        }
        return ordered.ToString();
    }
}
