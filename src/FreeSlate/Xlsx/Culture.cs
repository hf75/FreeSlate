using System.Globalization;
using System.Text;

namespace FreeSlate.Xlsx;

/// <summary>
/// The language and country a workbook is calculated and shown for. Files hold formulas and numbers the same for
/// every language; what differs is what a user sees and types: the decimal comma, the words for TRUE and FALSE, how a
/// text reads as a number or a date ("1,5" is one and a half in German and no number in English), and the order of
/// texts. Excel takes all this from the user's settings, so the same workbook calculates differently on two machines;
/// the engine takes it from <see cref="FreeSlate.Workbook.Culture"/>, English (United States) unless told otherwise.
/// </summary>
public sealed partial class Culture
{
    Culture(string name, char decimalSeparator, char groupSeparator, char listSeparator, string trueText, string falseText, string currency, bool dayFirst, string[] months, string[] shortMonths)
    {
        DayFirst = dayFirst;
        Months = months;
        ShortMonths = shortMonths;
        Name = name;
        DecimalSeparator = decimalSeparator;
        GroupSeparator = groupSeparator;
        ListSeparator = listSeparator;
        TrueText = trueText;
        FalseText = falseText;
        CurrencySymbol = currency;
        try
        {
            compare = CultureInfo.GetCultureInfo(name).CompareInfo;
        }
        catch (CultureNotFoundException)
        {
            // A runtime without language data orders texts by their characters.
            compare = CultureInfo.InvariantCulture.CompareInfo;
        }
    }

    /// <summary>The culture's name as the web names it: "en-US", "de-DE".</summary>
    public string Name { get; }

    /// <summary>What separates a number's whole part from its fraction.</summary>
    public char DecimalSeparator { get; }

    /// <summary>What groups the digits of a large number by thousands.</summary>
    public char GroupSeparator { get; }

    /// <summary>What separates the arguments of a function as the user types them.</summary>
    public char ListSeparator { get; }

    /// <summary>The logical values as texts: what TRUE and FALSE become where a formula joins them to a text.</summary>
    public string TrueText { get; }

    public string FalseText { get; }

    public string CurrencySymbol { get; }

    /// <summary>English (United States): the notation files use.</summary>
    public static Culture EnUS { get; } = new("en-US", '.', ',', ',', "TRUE", "FALSE", "$", false,
        ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"],
        ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]);

    /// <summary>German (Germany).</summary>
    public static Culture DeDE { get; } = new("de-DE", ',', '.', ';', "WAHR", "FALSCH", "€", true,
        ["Januar", "Februar", "März", "April", "Mai", "Juni", "Juli", "August", "September", "Oktober", "November", "Dezember"],
        ["Jan", "Feb", "Mrz", "Apr", "Mai", "Jun", "Jul", "Aug", "Sep", "Okt", "Nov", "Dez"]);

    /// <summary>The culture of a name ("de-DE", "de"); English (United States) for names the engine has no data for.</summary>
    public static Culture Get(string name)
    {
        ArgumentNullException.ThrowIfNull(name);
        return name.StartsWith("de", StringComparison.OrdinalIgnoreCase) ? DeDE : EnUS;
    }

    readonly CompareInfo compare;

    public override string ToString() => Name;

    /// <summary>
    /// A number as a formula makes a text of it (1/3 &amp; "" is "0.333333333333333"): fifteen significant digits,
    /// written out in full where that takes no more than twenty characters, else with an exponent ("1E+20").
    /// </summary>
    internal string General(double value)
    {
        if (value == 0)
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
        if (length <= 20)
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
        if (char.IsLetter(first) && !IsMonthStart(first) && !span.StartsWith(CurrencySymbol, StringComparison.Ordinal))
            return false;
        return TryParsePlain(span, out number) || TryParseFraction(span, out number) || TryParseDate(span, date1904, year, out number);
    }

    /// <summary>The smallest number Excel keeps; what reads as less is zero.</summary>
    const double Smallest = 2.2250738585072014E-308;

    /// <summary>
    /// Takes the marks before the digits (a sign, the currency, a percent sign, each once, in any order, blanks
    /// between) or the one after them (the currency or a percent sign); false where one comes twice.
    /// </summary>
    bool TakeMarks(ref ReadOnlySpan<char> text, bool front, ref bool negative, ref bool signed, ref bool money, ref bool percent)
    {
        var currency = CurrencySymbol.AsSpan();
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
                if (money)
                    return false;
                money = true;
                text = front ? text[currency.Length..] : text[..^currency.Length].TrimEnd(' ');
                if (!front)
                    return true;
            }
            else
                return true;
        }
    }

    bool TryParsePlain(ReadOnlySpan<char> text, out double number)
    {
        number = 0;
        var (negative, signed, money, percent) = (false, false, false, false);
        // Parentheses around the whole make it negative; a sign inside them is none.
        if (text.Length > 2 && text[0] == '(' && text[^1] == ')')
        {
            (negative, signed) = (true, true);
            text = text[1..^1];
        }
        if (!TakeMarks(ref text, true, ref negative, ref signed, ref money, ref percent)
            || !TakeMarks(ref text, false, ref negative, ref signed, ref money, ref percent)
            || text.Length == 0 || text.Length > 64)
            return false;

        // Digits, grouped or not, a fraction, an exponent. Excel keeps the first fifteen digits; the rest count as zeros.
        // The number is the kept digits as a whole number times ten to the power of shift.
        Span<char> kept = stackalloc char[24];
        var (count, shift, digits, sinceGroup, grouped, seenDecimal, exponent) = (0, 0, 0, 0, false, false, 0);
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
            else if (c == GroupSeparator && !seenDecimal)
            {
                // A group separator stands after a digit and before at least three more.
                if (digits == 0 || grouped && sinceGroup < 3)
                    return false;
                (grouped, sinceGroup) = (true, 0);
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
        if (i < text.Length)
        {
            if (text[i] is not ('E' or 'e'))
                return false;
            var rest = text[(i + 1)..];
            var minus = rest.Length > 0 && rest[0] == '-';
            if (rest.Length > 0 && rest[0] is '+' or '-')
                rest = rest[1..];
            if (rest.Length == 0 || rest.Length > 5 || rest.ContainsAnyExceptInRange('0', '9'))
                return false;
            exponent = int.Parse(rest, NumberStyles.None, CultureInfo.InvariantCulture);
            if (minus)
                exponent = -exponent;
        }
        if (count == 0)
            return true;
        // Excel reads what lies between E-308 and E+307 by the exponent the number has written as d.ddd.
        shift += exponent;
        if (count - 1 + shift is > 307 or < -308)
            return false;
        kept[count++] = 'E';
        shift.TryFormat(kept[count..], out var written, default, CultureInfo.InvariantCulture);
        if (!double.TryParse(kept[..(count + written)], NumberStyles.Float, CultureInfo.InvariantCulture, out number) || !double.IsFinite(number))
            return false;
        if (Math.Abs(number) < Smallest)
            number = 0;
        if (percent)
            number /= 100;
        if (negative)
            number = -number;
        return true;
    }

    /// <summary>A whole number and a fraction with a blank between, "1 1/2"; a percent sign may follow.</summary>
    static bool TryParseFraction(ReadOnlySpan<char> text, out double number)
    {
        number = 0;
        var slash = text.IndexOf('/');
        var blank = text.IndexOf(' ');
        if (slash < 0 || blank < 0 || blank > slash)
            return false;
        var negative = text[0] == '-';
        var whole = text[(negative ? 1 : 0)..blank];
        var above = text[(blank + 1)..slash];
        var below = text[(slash + 1)..];
        var percent = false;
        if (below.Length > 0 && below[^1] == '%')
        {
            percent = true;
            below = below[..^1].TrimEnd(' ');
        }
        if (!Digits(whole) || !Digits(above) || !Digits(below))
            return false;
        var divisor = double.Parse(below, NumberStyles.None, CultureInfo.InvariantCulture);
        if (divisor == 0)
            return false;
        number = double.Parse(whole, NumberStyles.None, CultureInfo.InvariantCulture) + double.Parse(above, NumberStyles.None, CultureInfo.InvariantCulture) / divisor;
        if (percent)
            number /= 100;
        if (negative)
            number = -number;
        return true;

        static bool Digits(ReadOnlySpan<char> part) => part.Length is > 0 and <= 15 && !part.ContainsAnyExceptInRange('0', '9');
    }

    /// <summary>Whether two texts are the same where formulas compare them: letters in either case, in the culture's understanding ("ß" is "ss" in German).</summary>
    internal bool Same(string a, string b)
    {
        if (string.Equals(a, b, StringComparison.OrdinalIgnoreCase))
            return true;
        if (Ascii.IsValid(a) && Ascii.IsValid(b))
            return false;
        return compare.Compare(a.Replace("ß", "ss", StringComparison.Ordinal), b.Replace("ß", "ss", StringComparison.Ordinal), Options) == 0;
    }

    const CompareOptions Options = CompareOptions.IgnoreCase | CompareOptions.IgnoreKanaType | CompareOptions.IgnoreWidth;

    /// <summary>
    /// The order of two texts where formulas compare them: by the culture's alphabet, letters in either case alike. A
    /// hyphen or an apostrophe inside a word counts only between texts that are the same without them ("coop" comes
    /// before "co-op", and that before "cop").
    /// </summary>
    internal int Compare(string a, string b)
    {
        if (Simple(a) && Simple(b))
            return string.Compare(a, b, StringComparison.OrdinalIgnoreCase);
        var (plainA, plainB) = (Plain(a), Plain(b));
        var order = compare.Compare(plainA, plainB, Options);
        if (order != 0 || ReferenceEquals(plainA, a) && ReferenceEquals(plainB, b))
            return order;
        // The same but for hyphens and apostrophes: the text with fewer of them first.
        return a.Length != b.Length ? a.Length.CompareTo(b.Length) : compare.Compare(a, b, Options);
    }

    /// <summary>Letters of the Latin alphabet without accents, digits and blanks: their order by character is the alphabet's.</summary>
    static bool Simple(string text)
    {
        foreach (var c in text)
        {
            if (!(char.IsAsciiLetterOrDigit(c) || c == ' '))
                return false;
        }
        return true;
    }

    /// <summary>A text without the hyphens and apostrophes inside it, the sharp s written out: what the order of texts goes by first.</summary>
    static string Plain(string text)
    {
        if (text.AsSpan().IndexOfAny('-', '\'', 'ß') < 0)
            return text;
        return text.Replace("-", "", StringComparison.Ordinal).Replace("'", "", StringComparison.Ordinal).Replace("ß", "ss", StringComparison.Ordinal);
    }
}
