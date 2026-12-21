using System.Globalization;
using System.Text;

namespace FreeSlate.Xlsx.Formats;

/// <summary>Writes a value as one section of a number format shows it.</summary>
struct FormatWriter(Culture culture)
{
    readonly StringBuilder text = new(24);
    readonly Culture culture = culture;

    /// <summary>Where the fill character repeats; -1 without one. Of several the last counts.</summary>
    public int FillAt = -1;

    public string? Fill;

    /// <summary>Whether a digit other than zero was shown: a negative number without one loses its minus sign.</summary>
    public bool NonZero;

    public override readonly string ToString() => text.ToString();

    /// <summary>What every kind of section shows the same way; false for the pieces that are the kind's own.</summary>
    bool Common(in FormatToken token)
    {
        switch (token.Kind)
        {
            case TokenKind.Literal:
                text.Append(token.Text);
                return true;
            case TokenKind.Currency:
                text.Append(culture.CurrencySymbol);
                return true;
            case TokenKind.Blank:
                text.Append(' ');
                return true;
            case TokenKind.Fill:
                (FillAt, Fill) = (text.Length, token.Text);
                return true;
            default:
                return false;
        }
    }

    /// <summary>A text through the section for texts: the text where the @ stands, the section's literals around it.</summary>
    public void Text(FormatSection section, string value)
    {
        foreach (ref readonly var token in section.Tokens.AsSpan())
        {
            if (token.Kind == TokenKind.At)
                text.Append(value);
            else
                Common(token);
        }
    }

    /// <summary>A number through a section; its sign is the caller's. False where the section cannot show it.</summary>
    public bool Number(FormatSection section, double value, bool date1904, int generalCells)
    {
        switch (section.Kind)
        {
            case SectionKind.Date:
                return Date(section, value, date1904);
            case SectionKind.General:
                var digits = Digits15.Of(value);
                foreach (ref readonly var token in section.Tokens.AsSpan())
                {
                    if (token.Kind != TokenKind.General)
                        Common(token);
                    else if (GeneralNumber.Text(digits, generalCells, culture.DecimalSeparator) is { } general)
                        text.Append(general);
                    else
                        return false;
                }
                return true;
            case SectionKind.Text:
                Text(section, "");
                return true;
            default:
                return Digits(section, Digits15.Of(value), Math.Abs(value));
        }
    }

    /// <summary>The digits of a number's whole part that fall on one of its places, counted from the left among so many places.</summary>
    void Whole(string digits, int places, int index, TokenKind kind, bool grouping)
    {
        var position = places - 1 - index;
        if (index == 0)
        {
            // The first place takes all the digits the places have no room for.
            for (var p = digits.Length - 1; p > position; p--)
                Digit(digits[digits.Length - 1 - p], p, grouping);
        }
        if (position < digits.Length)
            Digit(digits[digits.Length - 1 - position], position, grouping);
        else if (kind == TokenKind.Zero)
            Digit('0', position, grouping);
        else if (kind == TokenKind.Question)
            text.Append(' ');
    }

    void Digit(char digit, int position, bool grouping)
    {
        text.Append(digit);
        NonZero |= digit != '0';
        if (grouping && position > 0 && position % 3 == 0)
            text.Append(culture.GroupSeparator);
    }

    static int FloorDivide(int a, int b) => a >= 0 ? a / b : -((-a + b - 1) / b);

    bool Digits(FormatSection section, Digits15 number, double size)
    {
        if (section.Percents > 0)
            number = number.Shift(2 * section.Percents);
        if (section.Scaling > 0)
            number = number.Shift(-3 * section.Scaling);
        if (section.Fraction)
            return Fraction(section, number, section.Percents + section.Scaling == 0 ? size : number.ToDouble());
        string whole, fraction;
        var exponent = 0;
        if (!section.Scientific)
            number.Round(section.DecimalDigits, out whole, out fraction);
        else if (number.IsZero)
            (whole, fraction) = ("", new string('0', section.DecimalDigits));
        else
        {
            // The exponent is a multiple of the count of places before the point: ##0.0E+0 counts in thousands.
            var step = Math.Max(section.IntegerDigits, 1);
            exponent = section.IntegerDigits == 0 ? number.Exponent + 1 : FloorDivide(number.Exponent, step) * step;
            number.Shift(-exponent).Round(section.DecimalDigits, out whole, out fraction);
            if (whole.Length > section.IntegerDigits)
            {
                // Rounded up beyond its places: 9.996 is 1.00E+01.
                exponent += step;
                number.Shift(-exponent).Round(section.DecimalDigits, out whole, out fraction);
            }
        }
        var lastDecimal = fraction.AsSpan().LastIndexOfAnyExcept('0');
        var power = Math.Abs(exponent).ToString(CultureInfo.InvariantCulture);
        // A number shown with an exponent that is zero has zeros in all its places.
        var allZeros = section.Scientific && number.IsZero;
        foreach (ref readonly var token in section.Tokens.AsSpan())
        {
            switch (token.Kind)
            {
                case TokenKind.Zero or TokenKind.Hash or TokenKind.Question:
                    switch (token.Role)
                    {
                        case TokenRole.Integer:
                            Whole(whole, section.IntegerDigits, token.Count, allZeros ? TokenKind.Zero : token.Kind, section.Grouping);
                            break;
                        case TokenRole.Decimal:
                            if (token.Kind == TokenKind.Zero || token.Count <= lastDecimal)
                            {
                                text.Append(fraction[token.Count]);
                                NonZero |= fraction[token.Count] != '0';
                            }
                            else if (token.Kind == TokenKind.Question)
                                text.Append(' ');
                            break;
                        case TokenRole.ExponentDigit:
                            var nonZero = NonZero;
                            Whole(power, section.ExponentDigits, token.Count, token.Kind, false);
                            NonZero = nonZero;
                            break;
                    }
                    break;
                case TokenKind.Point:
                    // Without a place for it the whole part stands before the point all the same.
                    if (token.Role != TokenRole.ExtraPoint && section.IntegerDigits == 0 && whole.Length > 0)
                    {
                        text.Append(whole);
                        NonZero = true;
                    }
                    text.Append(culture.DecimalSeparator);
                    break;
                case TokenKind.Percent:
                    text.Append('%');
                    break;
                case TokenKind.Exponent:
                    text.Append('E');
                    if (exponent < 0)
                        text.Append('-');
                    else if (token.Text![1] == '+')
                        text.Append('+');
                    break;
                case TokenKind.Comma:
                    break;
                default:
                    Common(token);
                    break;
            }
        }
        return true;
    }

    /// <summary>
    /// A number as a whole number and a fraction (# ?/?), or as a fraction alone (?/?): the fraction with the largest
    /// denominator that fits the places and that the continued fraction of the number comes to, or the nearest count of
    /// a denominator the code names (?/8).
    /// </summary>
    bool Fraction(FormatSection section, Digits15 number, double size)
    {
        var mixed = section.IntegerDigits > 0;
        var limit = 1L;
        for (var i = 0; i < Math.Min(section.DenominatorDigits, 9); i++)
            limit *= 10;
        var whole = "";
        long numerator, denominator = section.FixedDenominator;
        if (mixed)
        {
            // The whole number, and what the binary number leaves beside it: 1.005 leaves a little less than 0.005,
            // 12345678.9 a little more than 0.9.
            var floor = Math.Floor(size);
            var rest = size - floor;
            Digits15.Of(floor).Round(0, out whole, out _);
            if (denominator > 0)
                numerator = Count(Digits15.Of(rest), denominator);
            else
                (numerator, denominator) = Approximate(rest, limit - 1);
            if (numerator >= denominator && numerator > 0)
            {
                // The fraction rounds to a whole.
                whole = Digits15.Increment(whole);
                numerator -= denominator;
            }
        }
        else
        {
            // A fraction alone has a numerator of no more than nine digits.
            var all = number.ToDouble();
            if (all >= MostNumerator)
                return false;
            if (denominator > 0)
                numerator = Count(number, denominator);
            else
                (numerator, denominator) = Approximate(all, limit - 1);
            if (numerator >= MostNumerator)
                return false;
        }
        // A whole number without a fraction: question marks leave blanks in the fraction's place, number signs leave
        // nothing, not even what stands between the two, and zeros show 0/1. Zero shows as 0 even where its place is a #.
        var none = mixed && numerator == 0;
        var blank = none && section.NumeratorStyle == TokenKind.Question;
        var gone = none && section.NumeratorStyle == TokenKind.Hash;
        var wholeText = whole.Length == 0 && none ? "0" : whole;
        var above = numerator.ToString(CultureInfo.InvariantCulture);
        var below = denominator.ToString(CultureInfo.InvariantCulture);
        var wholeAt = -1;
        foreach (ref readonly var token in section.Tokens.AsSpan())
        {
            switch (token.Role)
            {
                case TokenRole.Integer:
                    if (wholeAt < 0)
                        wholeAt = text.Length;
                    Whole(wholeText, section.IntegerDigits, token.Count, token.Kind, section.Grouping);
                    continue;
                case TokenRole.Joint:
                    // Number signs for the numerator: without a whole number or without a fraction there is nothing to join.
                    if (section.NumeratorStyle != TokenKind.Hash || !gone && text.Length > wholeAt)
                        Common(token);
                    continue;
                case TokenRole.Numerator:
                    if (blank)
                        text.Append(' ');
                    else if (!gone)
                        Whole(above, section.NumeratorDigits, token.Count, token.Kind, false);
                    continue;
                case TokenRole.Denominator:
                    // The denominator stands at the left of its places.
                    if (blank)
                        text.Append(' ');
                    else if (gone)
                        continue;
                    else if (token.Count < below.Length)
                        text.Append(token.Count == section.DenominatorDigits - 1 ? below.AsSpan(token.Count) : below.AsSpan(token.Count, 1));
                    else if (token.Kind == TokenKind.Question)
                        text.Append(' ');
                    continue;
                case TokenRole.FixedDenominator:
                    if (!gone)
                        text.Append(blank ? " " : token.Kind == TokenKind.Zero ? "0" : token.Text);
                    continue;
                case TokenRole.Trailing:
                    if (token.Kind != TokenKind.Hash)
                        text.Append(token.Kind == TokenKind.Zero ? '0' : ' ');
                    continue;
            }
            switch (token.Kind)
            {
                case TokenKind.Slash:
                    if (!gone)
                        text.Append(blank ? ' ' : '/');
                    break;
                case TokenKind.Percent:
                    text.Append('%');
                    break;
                case TokenKind.Comma or TokenKind.Point:
                    break;
                default:
                    Common(token);
                    break;
            }
        }
        // A whole number and a fraction keep the minus sign even where both are zero; a fraction alone loses it with a numerator of zero.
        NonZero = mixed || numerator != 0;
        return true;
    }

    /// <summary>How many of a denominator's parts a number is, rounded half away from zero on its fifteen digits.</summary>
    static long Count(Digits15 part, long denominator)
    {
        if (part.IsZero || part.Point < -12)
            return 0;
        var value = decimal.Parse(part.Digits, CultureInfo.InvariantCulture);
        for (var places = part.Digits.Length - part.Point; places != 0; places += places > 0 ? -1 : 1)
            value = places > 0 ? value / 10 : value * 10;
        return (long)Math.Round(value * denominator, MidpointRounding.AwayFromZero);
    }

    /// <summary>What a fraction's numerator stays below.</summary>
    const double MostNumerator = 1e9;

    /// <summary>The last fraction of a number's continued fraction whose denominator is no more than a limit.</summary>
    static (long Numerator, long Denominator) Approximate(double value, long limit)
    {
        long h0 = 0, h1 = 1, k0 = 1, k1 = 0;
        for (var i = 0; i < 64; i++)
        {
            var whole = Math.Floor(value);
            if (whole > 1e15)
                break;
            var a = (long)whole;
            var (h2, k2) = (a * h1 + h0, a * k1 + k0);
            if (k2 > limit)
                break;
            (h0, h1, k0, k1) = (h1, h2, k1, k2);
            var rest = value - whole;
            if (rest <= 0)
                break;
            value = 1 / rest;
        }
        return k1 == 0 ? (0, 1) : (h1, k1);
    }

    /// <summary>
    /// A number as a date and time. The time is rounded to the smallest part of a second the section shows, a whole
    /// second without one, and what that makes of the day counts; negative numbers and days beyond the year 9999 are no
    /// dates, but a section that only counts hours, minutes or seconds on shows a negative number with its sign.
    /// </summary>
    bool Date(FormatSection section, double value, bool date1904)
    {
        if (value < 0 && !section.ElapsedOnly)
            return false;
        value = Math.Abs(value);
        // Hours, minutes or seconds counted on and nothing else are a number, not a date: they have no last day.
        if (section.ElapsedOnly ? value >= 1e12 : value >= DateSerial.LastDay + 1)
            return false;
        var words = culture.Words;
        var names = section.Language != 0 ? LanguageDates.Of(section.Language) ?? words.Names : words.Names;
        if (section.SystemDate || section.SystemTime)
        {
            // The system's long date or time, whatever else the section says.
            var system = NumberFormat.Parse(section.SystemDate ? words.LongDate : words.LongTime);
            return system.SystemSection is { } own && Date(own, value, date1904);
        }
        var scale = section.SubSeconds switch { 0 => 1L, 1 => 10L, 2 => 100L, _ => 1000L };
        // Excel moves the time half of the last unit shown ahead, in days, and cuts what is below that unit (measured:
        // 1/24-1/172800 is 01:00:00 and 59.5 seconds are 00:00:59 by "hh:mm:ss", where rounding the seconds as the
        // processor holds them gives 00:59:59 and 00:00:59).
        var total = (long)Math.Floor((value + 0.5 / (86400.0 * scale)) * 86400 * scale);
        var day = total / (86400 * scale);
        var rest = total - day * 86400 * scale;
        var (seconds, part) = (rest / scale, rest % scale);
        if (day > DateSerial.LastDay && !section.ElapsedOnly)
            return false;
        var calendar = (int)Math.Min(day, DateSerial.LastDay);
        var (year, month, dayOfMonth) = DateSerial.ToDate(calendar, date1904);
        var weekday = DateSerial.DayOfWeek(calendar, date1904);
        var (hour, minute, second) = ((int)(seconds / 3600), (int)(seconds / 60 % 60), (int)(seconds % 60));
        var all = total / scale;
        foreach (ref readonly var token in section.Tokens.AsSpan())
        {
            switch (token.Kind)
            {
                case TokenKind.Year:
                    if (token.Count <= 2)
                        Padded(year % 100, 2);
                    else
                        Padded(year, 4);
                    break;
                case TokenKind.EraYear:
                    Padded(year, 4);
                    break;
                case TokenKind.Buddhist:
                    if (token.Count <= 2)
                        Padded((year + 543) % 100, 2);
                    else
                        Padded(year + 543, 4);
                    break;
                case TokenKind.Month:
                    switch (token.Count)
                    {
                        case 1 or 2:
                            Padded(month, token.Count);
                            break;
                        case 3:
                            text.Append(names.ShortMonths[month - 1]);
                            break;
                        case 5:
                            text.Append(names.Months[month - 1].AsSpan(0, char.IsHighSurrogate(names.Months[month - 1][0]) ? 2 : 1));
                            break;
                        default:
                            text.Append(names.Months[month - 1]);
                            break;
                    }
                    break;
                case TokenKind.Day:
                    if (token.Count <= 2)
                        Padded(dayOfMonth, token.Count);
                    else
                        text.Append(token.Count == 3 ? names.ShortDays[weekday] : names.Days[weekday]);
                    break;
                case TokenKind.Hour:
                    Padded(section.TwelveHours ? hour % 12 == 0 ? 12 : hour % 12 : hour, Math.Min(token.Count, 2));
                    break;
                case TokenKind.Minute:
                    Padded(minute, Math.Min(token.Count, 2));
                    break;
                case TokenKind.Second:
                    Padded(second, Math.Min(token.Count, 2));
                    break;
                case TokenKind.SubSecond:
                    text.Append(culture.DecimalSeparator);
                    var digits = part.ToString(CultureInfo.InvariantCulture).PadLeft(section.SubSeconds, '0');
                    text.Append(digits.AsSpan(0, Math.Min(token.Count, digits.Length)));
                    break;
                case TokenKind.ElapsedHours:
                    Padded(all / 3600, token.Count);
                    break;
                case TokenKind.ElapsedMinutes:
                    Padded(all / 60, token.Count);
                    break;
                case TokenKind.ElapsedSeconds:
                    Padded(all, token.Count);
                    break;
                case TokenKind.AmPm:
                    // AM/PM in the language's words, A/P in the letters the code wrote.
                    if (token.Text!.Length == 5)
                        text.Append(hour < 12 ? names.Am : names.Pm);
                    else
                        text.Append(token.Text[hour < 12 ? 0 : 2]);
                    break;
                case TokenKind.Era:
                    break;
                case TokenKind.DateSeparator:
                    text.Append(words.DateSeparator);
                    break;
                default:
                    Common(token);
                    break;
            }
        }
        return true;
    }

    void Padded(long number, int digits)
    {
        Span<char> buffer = stackalloc char[24];
        number.TryFormat(buffer, out var written, default, CultureInfo.InvariantCulture);
        if (written < digits)
            text.Append('0', digits - written);
        text.Append(buffer[..written]);
    }
}
