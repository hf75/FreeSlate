using System.Globalization;
using System.Text;

namespace FreeSlate.Xlsx.Formats;

/// <summary>Writes a value as one section of a number format shows it.</summary>
/// <param name="culture">Whose separators and names the text has.</param>
/// <param name="numerals">The digits the format writes numbers in; null for the common ones.</param>
/// <param name="said">Whether rooms and empty places are blanks as other programs of OpenDocument have them (see <see cref="SaidText"/>).</param>
/// <param name="language">The language of the format, which decides the separators in those programs; 0 for that of the culture.</param>
/// <param name="decimals">The most decimals a file of theirs has general numbers show; below zero where it says none.</param>
struct FormatWriter(Culture culture, Numerals? numerals = null, bool said = false, int language = 0, int decimals = -1)
{
    readonly (char Decimal, char Group, bool Pairs) signs = said && language != 0 ? SaidLanguage.Signs(language) : (culture.DecimalSeparator, culture.GroupSeparator, false);

    readonly StringBuilder text = new(24);
    readonly Culture culture = culture;

    readonly Numerals? numerals = numerals;

    /// <summary>What stands for a digit a number does not have (?).</summary>
    readonly char none = said ? SaidText.NoDigit : ' ';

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
                text.Append(' ', none == ' ' ? 1 : SaidText.Room(token.Text));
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
                    else if (said && numerals == null)
                    {
                        // In other programs it is a number like every other: of all its digits, and in hundredths where a percent sign stands beside.
                        var hundreds = section.Tokens.Count(t => t.Raw == "%");
                        text.Append(SaidText.Whole(digits.IsZero ? digits : digits.Shift(2 * hundreds), Math.Abs(value) * Math.Pow(100, hundreds), signs.Decimal, decimals));
                    }
                    else if (Numerals.WritesAll(section))
                    {
                        // All digits, as many as a text can have; a number with more is written the usual way and in the
                        // common digits (measured: 1E-253 has 255 characters, 1E-254 is "1E-254").
                        var all = GeneralNumber.All(digits, signs.Decimal);
                        if (all.Length <= 255 && numerals != null)
                            numerals.General(all, text);
                        else
                            text.Append(all.Length <= 255 ? all : GeneralNumber.Text(digits, GeneralNumber.MostCells, signs.Decimal));
                    }
                    else if (GeneralNumber.Text(digits, generalCells, signs.Decimal) is not { } general)
                        return false;
                    else if (numerals != null)
                        numerals.General(general, text);
                    else
                        text.Append(general);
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
        {
            // A blank for the digit, and one for the separator behind it (measured: "??.??" shows 1 as "    1").
            text.Append(none);
            if (grouping && position > 0 && position % 3 == 0)
                text.Append(' ');
        }
    }

    /// <summary>A digit in the numerals of the format.</summary>
    readonly void Put(char digit) => text.Append(numerals == null ? digit : numerals.Digit(digit));

    void Digit(char digit, int position, bool grouping)
    {
        Put(digit);
        NonZero |= digit != '0';
        if (grouping && (signs.Pairs ? position > 2 && position % 2 == 1 : position > 0 && position % 3 == 0))
            text.Append(signs.Group);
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
        // An exponent with separators in the places before the point has four of them at least, as Excel writes the
        // code anew (measured: "0,0E+0" is "#,#00E+0" and shows 1/3 as "3,333E-4", 1 as "01E+0").
        var places = section.Scientific && section.Grouping ? Math.Max(section.IntegerDigits, 4) : section.IntegerDigits;
        var pad = places - section.IntegerDigits;
        if (!section.Scientific)
            number.Round(section.DecimalDigits, out whole, out fraction);
        else if (number.IsZero)
            (whole, fraction) = ("", new string('0', section.DecimalDigits));
        else
        {
            // The exponent is a multiple of the count of places before the point: ##0.0E+0 counts in thousands.
            var step = Math.Max(places, 1);
            exponent = places == 0 ? number.Exponent + 1 : FloorDivide(number.Exponent, step) * step;
            number.Shift(-exponent).Round(section.DecimalDigits, out whole, out fraction);
            if (whole.Length > places)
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
        var sign = "";
        foreach (ref readonly var token in section.Tokens.AsSpan())
        {
            switch (token.Kind)
            {
                case TokenKind.Zero or TokenKind.Hash or TokenKind.Question:
                    switch (token.Role)
                    {
                        case TokenRole.Integer:
                            for (var p = 0; token.Count == 0 && p < pad; p++)
                                Whole(whole, places, p, allZeros ? TokenKind.Zero : TokenKind.Hash, section.Grouping);
                            Whole(whole, places, token.Count + pad, allZeros ? TokenKind.Zero : token.Kind, section.Grouping);
                            break;
                        case TokenRole.Decimal:
                            if (token.Kind == TokenKind.Zero || token.Count <= lastDecimal)
                            {
                                Put(fraction[token.Count]);
                                NonZero |= fraction[token.Count] != '0';
                            }
                            else if (token.Kind == TokenKind.Question)
                                text.Append(none);
                            break;
                        case TokenRole.ExponentDigit:
                            if (token.Count == 0)
                                text.Append(sign);
                            var nonZero = NonZero;
                            Whole(power, section.ExponentDigits, token.Count, token.Kind, false);
                            NonZero = nonZero;
                            break;
                        case TokenRole.ExponentDecimal:
                            if (token.Kind == TokenKind.Zero)
                                Put('0');
                            else if (token.Kind == TokenKind.Question)
                                text.Append(none);
                            break;
                    }
                    break;
                case TokenKind.Point:
                    // Without a place for it the whole part stands before the point all the same.
                    if (token.Role != TokenRole.ExtraPoint && section.IntegerDigits == 0 && whole.Length > 0)
                    {
                        foreach (var digit in whole)
                            Put(digit);
                        NonZero = true;
                    }
                    text.Append(signs.Decimal);
                    break;
                case TokenKind.Percent:
                    text.Append('%');
                    break;
                case TokenKind.Exponent:
                    // The sign stands right before the exponent's first place, behind what comes between them
                    // (measured: "0,0E+"x"0" shows 12345.6789 as "1,2Ex+4").
                    text.Append(token.Text![0]);
                    sign = exponent < 0 ? "-" : token.Text[1] == '+' ? "+" : "";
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
                (numerator, denominator) = Approximate(rest, limit - 1, none != ' ');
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
                (numerator, denominator) = Approximate(all, limit - 1, none != ' ');
            if (numerator >= MostNumerator)
                return false;
        }
        // A whole number without a fraction: zeros among the numerator's places show 0/1; else what stands from the
        // whole number to the last digit leaves blanks or nothing (see FormatSection.FractionBlanks), and the whole
        // number shows a zero even where its last place is a # (measured: "# ?/?" shows 0 as "0    ", "# #/#" as "0").
        // Other programs leave the blanks whatever the places are.
        var absent = mixed && numerator == 0;
        var zero = absent && section.NumeratorZero;
        var said = none != ' ';
        var fraction = !absent || zero ? Part.Shown : section.FractionBlanks || said ? Part.Blank : Part.Gone;
        var trailing = fraction == Part.Gone && section.TrailingBlanks ? Part.Blank : fraction;
        var joint = fraction;
        var wholeText = whole;
        if (mixed && whole.Length == 0)
        {
            if (!absent)
            {
                // A fraction below one: the whole number's places show what they show for no digits, and what joins it
                // to the numerator stands after a zero, leaves blanks next to a question mark and goes next to number
                // signs and a numerator of zeros (measured: "#\:?/?" shows 3/4 as " 3/4", "#\:#/#" as "3/4",
                // "?\:#/#" as "  3/4", "0\:#/#" as "0:3/4", "# 0/0" as "3/4").
                joint = section.LastIntegerKind == TokenKind.Zero ? Part.Shown
                    : section.LastIntegerKind == TokenKind.Question || section.FirstNumeratorKind == TokenKind.Question || said ? Part.Blank : Part.Gone;
            }
            else if (zero && section.LastIntegerKind == TokenKind.Hash && section.FirstNumeratorKind == TokenKind.Zero)
            {
                // Zero as 0/1: a number sign before a numerator that begins with a zero leaves the zero to the
                // numerator (measured: "# 0/0" shows "0/1", "# #0/??" "0 0/1 ", "? 0/0" "0 0/1").
                joint = Part.Gone;
            }
            else
                wholeText = "0";
        }
        var above = numerator.ToString(CultureInfo.InvariantCulture);
        var below = denominator.ToString(CultureInfo.InvariantCulture);
        var tokens = section.Tokens;
        var (jointAt, numeratorAt, endAt, trailingAt) = (-1, -1, -1, -1);
        var used = 0;
        for (var i = 0; i <= tokens.Length; i++)
        {
            if (i == section.JointFrom)
                jointAt = text.Length;
            if (i == section.NumeratorFrom)
                numeratorAt = text.Length;
            if (i == section.DenominatorTo)
                endAt = text.Length;
            if (i == section.TrailingTo)
                trailingAt = text.Length;
            if (i == tokens.Length)
                break;
            ref readonly var token = ref tokens[i];
            switch (token.Role)
            {
                case TokenRole.Integer:
                    Whole(wholeText, section.IntegerDigits, token.Count, token.Kind, section.Grouping);
                    // The zero a number sign shows here is a common digit whatever digits the code asks for (measured).
                    if (numerals != null && token.Kind == TokenKind.Hash && whole.Length == 0 && wholeText.Length == 1 && text.Length > 0 && text[^1] == numerals.Digit('0'))
                        text[^1] = '0';
                    continue;
                case TokenRole.Numerator:
                    Whole(above, section.NumeratorDigits, token.Count, token.Kind, false);
                    continue;
                case TokenRole.Denominator:
                    Denominator(below, section.DenominatorDigits - token.Count, ref used, token.Kind);
                    continue;
                case TokenRole.FixedDenominator:
                    if (token.Count < section.FixedLength - section.FixedZeros)
                        Put(token.Kind == TokenKind.Zero ? '0' : token.Text![0]);
                    else if (section.NumeratorQuestion)
                        text.Append(' ');
                    continue;
                case TokenRole.Trailing:
                    // Digits behind the denominator have no digits to show (measured: "# #/#=#" shows 3/4 as "3/4=0").
                    if (token.Kind == TokenKind.Question)
                        text.Append(' ');
                    else
                        Put('0');
                    continue;
            }
            switch (token.Kind)
            {
                case TokenKind.Slash:
                    text.Append('/');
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
        // From the end on, so that what is left of a part stays where it was.
        Apply(endAt, trailingAt, trailing);
        Apply(numeratorAt, endAt, fraction);
        Apply(jointAt, numeratorAt, joint);
        // A whole number and a fraction keep the minus sign even where both are zero; a fraction alone loses it with a numerator of zero.
        NonZero = mixed || numerator != 0;
        return true;
    }

    /// <summary>How a part of a fraction shows: as it is, as blanks of its length, or not at all.</summary>
    enum Part : byte
    {
        Shown,
        Blank,
        Gone,
    }

    void Apply(int from, int to, Part part)
    {
        if (part == Part.Shown || to <= from)
            return;
        if (part == Part.Blank)
        {
            for (var k = from; k < to; k++)
                text[k] = char.IsAsciiDigit(text[k]) || text[k] == none ? none : ' ';
            return;
        }
        text.Remove(from, to - from);
        if (FillAt >= to)
            FillAt -= to - from;
        else if (FillAt > from)
            FillAt = from;
    }

    /// <summary>
    /// One of a denominator's places, from the left, with so many places left: a question mark takes the next digit
    /// where there is one and is a blank else; a zero and a number sign take it only where the digits left fill the
    /// places left, and else are a zero or nothing (measured: 3/4 is "3/04" by "0/00", "3/4 " by "0/??", "3/40" by
    /// "0/?0", "3/4" by "0/#0", 3/25 "3/205" by "0/?00").
    /// </summary>
    void Denominator(string digits, int places, ref int used, TokenKind kind)
    {
        var left = digits.Length - used;
        if (places == 1 && left > 1)
        {
            while (used < digits.Length)
                Put(digits[used++]);
        }
        else if (kind == TokenKind.Question ? left > 0 : left >= places)
            Put(digits[used++]);
        else if (kind == TokenKind.Zero)
            Put('0');
        else if (kind == TokenKind.Question)
            text.Append(none);
    }

    /// <summary>How many of a denominator's parts a number is, rounded half away from zero on its fifteen digits.</summary>
    internal static long Count(Digits15 part, long denominator)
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
    /// <param name="nearest">Whether the fraction is the nearest of all with such denominators, as other programs show it (measured with LibreOffice: 0.1 by "?/?" is 1/9 there, 0 in Excel).</param>
    internal static (long Numerator, long Denominator) Approximate(double value, long limit, bool nearest = false)
    {
        var sought = value;
        long h0 = 0, h1 = 1, k0 = 1, k1 = 0;
        for (var i = 0; i < 64; i++)
        {
            var whole = Math.Floor(value);
            if (whole > 1e15)
                break;
            var a = (long)whole;
            var (h2, k2) = (a * h1 + h0, a * k1 + k0);
            if (k2 > limit)
            {
                // Between the last fraction and the next one lie others whose denominators are not too large; the last of them comes nearest.
                if (nearest && (limit - k0) / k1 is > 0 and var steps && (h0 + steps * h1, k0 + steps * k1) is var (h, k) && Math.Abs(sought - (double)h / k) < Math.Abs(sought - (double)h1 / k1))
                    return (h, k);
                break;
            }
            (h0, h1, k0, k1) = (h1, h2, k1, k2);
            var rest = value - whole;
            if (rest <= 0)
                break;
            value = 1 / rest;
        }
        return k1 == 0 ? (0, 1) : (h1, k1);
    }

    static readonly JulianCalendar Julian = new();

    /// <summary>
    /// A number as a date and time. The time is rounded to the smallest part of a second the section shows, a whole
    /// second without one, and what that makes of the day counts; negative numbers and days beyond the year 9999 are no
    /// dates, but a section that only counts hours, minutes or seconds on shows a negative number with its sign, and so
    /// does every section in a workbook that counts days from 1904 (measured: -1 is "-02.01.1904" there).
    /// </summary>
    /// <param name="system">The section is the system's long date or time ([$-F800]).</param>
    bool Date(FormatSection section, double value, bool date1904, bool system = false)
    {
        // The programs of OpenDocument show the days before 1900 too, and the time from the midnight before; only where hours, minutes or
        // seconds are counted on a number below zero has a sign there (measured with LibreOffice 26.8).
        var said = none != ' ';
        if (said ? value < -700000 && !section.HasElapsed : value < 0 && !section.ElapsedOnly && !date1904)
            return false;
        if (!said || section.HasElapsed)
            value = Math.Abs(value);
        // Hours, minutes or seconds counted on and nothing else are a number, not a date: they have no last day.
        if (section.ElapsedOnly ? value >= 1e12 : value >= DateSerial.LastDay + 1)
            return false;
        var words = culture.Words;
        var names = section.Language == 0 ? words.Names : (said ? SaidLanguage.Names(section.Language) : null) ?? LanguageDates.Of(section.Language) ?? words.Names;
        if (section.SystemDate || section.SystemTime)
        {
            // The system's long date or time, whatever else the section says.
            return NumberFormat.Parse(section.SystemDate ? words.LongDate : words.LongTime).SystemSection is { } own && Date(own, value, date1904, true);
        }
        var scale = section.SubSeconds switch { 0 => 1L, 1 => 10L, 2 => 100L, _ => 1000L };
        // Excel moves the time half of the last unit shown ahead, in days, and cuts what is below that unit (measured:
        // 1/24-1/172800 is 01:00:00 and 59.5 seconds are 00:00:59 by "hh:mm:ss", where rounding the seconds as the
        // processor holds them gives 00:59:59 and 00:00:59).
        var total = (long)Math.Floor((value + 0.5 / (86400.0 * scale)) * 86400 * scale);
        var day = total / (86400 * scale);
        var rest = total - day * 86400 * scale;
        if (rest < 0)
            (day, rest) = (day - 1, rest + 86400 * scale);
        var (seconds, part) = (rest / scale, rest % scale);
        if (day > DateSerial.LastDay && !section.ElapsedOnly)
            return false;
        var serial = (int)Math.Min(day, DateSerial.LastDay);
        // Before the first day of Excel the calendar's own days, the Julian one's before 15 October 1582.
        DateTime? early = null;
        if (said && serial < (date1904 ? 0 : 1))
        {
            var first = date1904 ? new DateTime(1904, 1, 1) : new DateTime(1899, 12, 30);
            if (serial < (DateTime.MinValue - first).TotalDays)
                return false;
            early = first.AddDays(serial);
        }
        var (year, month, dayOfMonth) = early is not { } old ? DateSerial.ToDate(serial, date1904)
            : old >= new DateTime(1582, 10, 15) ? (old.Year, old.Month, old.Day) : (Julian.GetYear(old), Julian.GetMonth(old), Julian.GetDayOfMonth(old));
        // Excel's own weekdays of January and February 1900 are one day behind.
        var weekday = early is { } known ? (int)known.DayOfWeek : said && !date1904 && serial < 60 ? serial % 7 : DateSerial.DayOfWeek(serial, date1904);
        // The Buddhist year counts from the common one, and in the calendars with days of their own from theirs; it is
        // that year itself beside a tag, but for the Thai calendar's (measured: "bbbb" is 2569, "[$-411]bbbb" 2026,
        // "[$-60401]bbbb" 1447).
        var buddhist = (section.Language | section.Calendar | section.Digits) == 0 || section.Calendar == Calendars.Thai ? 543 : 0;
        // The era counts beside Japanese and in Japan's calendar, whose years are the era's in every form.
        var calendar = section.CalendarInUse;
        var era = calendar == Calendars.Japanese || calendar == 0 && (section.Language & 0x3FF) == 0x11 ? Calendars.Era(year, month, dayOfMonth) : default;
        var nameOfMonth = month - 1;
        if (calendar > 1)
        {
            if (serial == 60 && !date1904 && Calendars.RefusesLeapDay(calendar))
                return false;
            names = Calendars.Names(calendar, section.Language, names, words.Names);
            if (Calendars.HasOwnDays(calendar))
            {
                // Before March of 1900 Excel's numbers stand for days one later than from then on, as it has a 29th of
                // February 1900; the day 0 is the first of January.
                if (Calendars.Find(calendar, early ?? (date1904 ? new DateTime(1904, 1, 1) : new DateTime(1899, 12, serial < 60 ? 31 : 30)).AddDays(date1904 ? serial : Math.Max(serial, 1))) is not { } found)
                    return false;
                (year, month, dayOfMonth) = (found.Year, found.Month, found.Day);
                nameOfMonth = Calendars.NameOf(found, names, section.Language);
                // B2 has the true day of the week where Excel's is wrong (measured: 1 is a Monday by "B2dddd").
                if (section.Calendar == 0 && !date1904 && serial < 60)
                    weekday = Math.Max(serial, 1) % 7;
            }
            else if (serial == 0 && !date1904 && Calendars.RefusesLeapDay(calendar))
                dayOfMonth = 1;
        }
        // The system's long date has the month in the form it has beside a day, where the language has one: "15 января 2026"; other programs have it behind every day.
        var months = (system ? Array.Exists(section.Tokens, t => t is { Kind: TokenKind.Day, Count: <= 2 }) : said && SaidLanguage.Beside(section.Tokens, section.Language)) ? names.MonthsOfDay : names.Months;
        var (hour, minute, second) = ((int)(seconds / 3600), (int)(seconds / 60 % 60), (int)(seconds % 60));
        var all = total / scale;
        // Behind another part of the date a count of time beyond its unit counts what Excel has left of the number by
        // then as days: the seconds within the minute, or the parts of a second within the second where the section
        // shows them, with half of one more (measured: "s [h]" shows 2:03:04 as "4 108", 3:23:53.376 as "53 1293";
        // "s,00 [h]" shows 3:23:53.376 as "53,38 914", "TT [s],00" as "03 3291840,38").
        var behind = false;
        var left = (value * 86400 * scale + 0.5) % (scale > 1 ? scale : 60);
        var leftAll = (long)Math.Floor(left * 86400 * scale + 0.5) / scale;
        foreach (ref readonly var token in section.Tokens.AsSpan())
        {
            var counted = token.Kind is TokenKind.ElapsedHours or TokenKind.ElapsedMinutes or TokenKind.ElapsedSeconds;
            if (counted && behind)
            {
                Padded(token.Kind == TokenKind.ElapsedHours ? leftAll / 3600 : token.Kind == TokenKind.ElapsedMinutes ? leftAll / 60 : leftAll, token.Count, true);
                continue;
            }
            behind |= token.IsDate && !counted;
            switch (token.Kind)
            {
                case TokenKind.Year:
                    // Taiwan's calendar has no years of its own in Excel, only all their digits.
                    var shown = year + calendar switch { Calendars.Korean => 2333, Calendars.Thai => 543, _ => 0 };
                    if (calendar == Calendars.Japanese)
                        Padded(era.Year, 2);
                    else if (token.Count <= 2 && calendar != Calendars.Taiwan)
                        Padded(shown % 100, 2);
                    else
                        Padded(shown, 4);
                    break;
                case TokenKind.EraYear:
                    if (words.Republic && era.Year == 0 && calendar == 0 && year >= 1912)
                        Padded(year - 1911, Math.Min(token.Count, 2));
                    else if (era.Year == 0)
                        Padded(year, 4);
                    else if (era.Year == 1 && token.Count == 1 && section.FirstYearNamed && Array.Exists(section.Tokens, t => t.Kind == TokenKind.Era))
                        text.Append('元');
                    else
                        Padded(era.Year, Math.Min(token.Count, 2));
                    break;
                case TokenKind.Buddhist:
                    if (token.Count <= 2)
                        Padded((year + buddhist) % 100, 2);
                    else
                        Padded(year + buddhist, 4);
                    break;
                case TokenKind.Month:
                    switch (token.Count)
                    {
                        case 1 or 2:
                            Padded(month, token.Count);
                            break;
                        case 3:
                            text.Append(said ? SaidLanguage.ShortMonth(Name(names.ShortMonths, nameOfMonth), Name(names.Months, nameOfMonth), section.Language, nameOfMonth) : Name(names.ShortMonths, nameOfMonth));
                            break;
                        case 5:
                            // The first letter; a blank for a month without a name, the whole name of a Hebrew one (measured).
                            var name = Name(names.Months, nameOfMonth);
                            text.Append(name.Length == 0 ? " " : names.Months.Length == 14 ? name : name[..(char.IsHighSurrogate(name[0]) ? 2 : 1)]);
                            break;
                        default:
                            text.Append(Name(months, nameOfMonth));
                            break;
                    }
                    break;
                case TokenKind.Day:
                    if (token.Count <= 2)
                        Padded(dayOfMonth, token.Count);
                    else
                        text.Append(token.Count != 3 ? names.Days[weekday] : said ? SaidLanguage.ShortDay(names.ShortDays[weekday], names.Days[weekday], section.Language) : names.ShortDays[weekday]);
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
                    text.Append(signs.Decimal);
                    var digits = part.ToString(CultureInfo.InvariantCulture).PadLeft(section.SubSeconds, '0');
                    foreach (var digit in digits.AsSpan(0, Math.Min(token.Count, digits.Length)))
                        Put(digit);
                    break;
                case TokenKind.ElapsedHours:
                    Padded(all / 3600, token.Count, true);
                    break;
                case TokenKind.ElapsedMinutes:
                    Padded(all / 60, token.Count, true);
                    break;
                case TokenKind.ElapsedSeconds:
                    Padded(all, token.Count, true);
                    break;
                case TokenKind.AmPm:
                    // AM/PM in the language's words, and so A/P beside a tag; without one A/P in the letters the code
                    // wrote (measured: "h a/p" shows "6 p", "[$-409]h a/p" "6 PM"). The Chinese words are the code's always.
                    if (!char.IsAscii(token.Text![0]))
                        text.Append(token.Text.AsSpan(hour < 12 ? 0 : 3, 2));
                    else if (token.Text.Length == 5 || section.Language != 0)
                        text.Append(hour < 12 ? names.Am : names.Pm);
                    else
                        text.Append(token.Text[hour < 12 ? 0 : 2]);
                    break;
                case TokenKind.Era:
                    if (era.Year > 0)
                        text.Append(token.Count == 1 ? era.Letter.ToString() : token.Count == 2 ? era.Name[..1] : era.Name);
                    else if (words.Republic && calendar == 0 && year >= 1912)
                        text.Append(token.Count <= 2 ? "民國" : "中華民國");
                    break;
                case TokenKind.CalendarSwitch:
                    break;
                case TokenKind.DateSeparator:
                    text.Append(words.DateSeparator);
                    break;
                case TokenKind.TimeSeparator:
                    text.Append(words.TimeSeparator);
                    break;
                default:
                    Common(token);
                    break;
            }
        }
        return true;
    }

    static string Name(string[] names, int at) => at < names.Length ? names[at] : "";

    /// <param name="counted">The number is a count of hours, minutes or seconds beyond their unit.</param>
    readonly void Padded(long number, int digits, bool counted = false)
    {
        Span<char> buffer = stackalloc char[24];
        number.TryFormat(buffer, out var written, default, CultureInfo.InvariantCulture);
        if (numerals != null)
        {
            numerals.Date(buffer[..written], digits, counted, text);
            return;
        }
        if (written < digits)
            text.Append('0', digits - written);
        text.Append(buffer[..written]);
    }
}
