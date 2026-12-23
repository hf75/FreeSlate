using System.Globalization;
using System.Text;

namespace FreeSlate.Vba.Library;

/// <summary>
/// What Format makes of a value, and FormatNumber and its relatives. The first sign of a format that belongs to numbers ("0", "#", "."), dates
/// ("d", "m", "h", "/" …) or texts ("@", "&amp;" …) decides what the format is one for; the signs of the others are themselves then: "0 abc" writes a number
/// and " abc". Measured: tests/corpus/xlsx/questions/vba/06-format.
/// </summary>
static class Formatting
{
    public static VbaValue Format(in VbaValue value, string format, int firstDay, int firstWeek, VbaRegion region)
    {
        switch (value.kind)
        {
            case VbaKind.Empty:
                return "";
            case VbaKind.Array when ((VbaArray)value.o!).Kind == VbaKind.Byte:
                return Format(region.ToText(value), format, firstDay, firstWeek, region);
            case VbaKind.Error or VbaKind.Array or VbaKind.Record or VbaKind.Object:
                throw VbaErrors.Mismatch();
        }
        if (format.Length == 0)
            return General(value, region);
        if (Named(value, format, region) is { } named)
            return named;
        switch (KindOf(format))
        {
            case 't':
                return Text(value.kind == VbaKind.Null ? "" : region.ToText(value), format, region);
            case 'd':
                if (value.kind == VbaKind.Null)
                    return "";
                if (value.kind == VbaKind.String)
                    return VbaDates.TryParse(value.Characters, region, out var date) ? Date(date, format, firstDay, firstWeek, region) : value;
                return Date(DateOf(value, region), format, firstDay, firstWeek, region);
            default:
                if (value.kind == VbaKind.Null)
                    return Sections(format) is { Count: > 3 } four ? new NumberFormat(four[3]).Write("", 0, region) : "";
                return value.kind == VbaKind.String && !region.TryParseDouble(value.Characters, out _) ? value : Number(value, format, region);
        }
    }

    /// <summary>Without a format: a date as "General Date", True and False in English, all else as CStr writes it.</summary>
    static VbaValue General(in VbaValue value, VbaRegion region) => value.kind switch
    {
        VbaKind.Null => "",
        VbaKind.Boolean => value.bits != 0 ? "True" : "False",
        _ => region.ToText(value),
    };

    static double DateOf(in VbaValue value, VbaRegion region)
    {
        var date = region.ToDouble(value);
        return date > VbaRegion.FirstDay - 1 && date < VbaRegion.LastDay + 1 ? date : throw VbaErrors.Overflowed();
    }

    // ---- Formats with names

    static VbaValue? Named(in VbaValue value, string format, VbaRegion region)
    {
        switch (format.ToUpperInvariant())
        {
            case "GENERAL NUMBER":
                return IsNumeric(value, region, out var plain) ? region.ToText(plain) : General(value, region);
            case "CURRENCY":
                return IsNumeric(value, region, out _) ? Money(value, 2, true, null, true, region) : General(value, region);
            case "FIXED":
                return IsNumeric(value, region, out _) ? Number(value, "0.00", region) : General(value, region);
            case "STANDARD":
                return IsNumeric(value, region, out _) ? Number(value, "#,##0.00", region) : General(value, region);
            case "PERCENT":
                return IsNumeric(value, region, out _) ? Number(value, "0.00%", region) : General(value, region);
            case "SCIENTIFIC":
                return IsNumeric(value, region, out _) ? Number(value, "0.00E+00", region) : General(value, region);
            case "YES/NO":
                return Word(value, region, region.IsGerman ? "Ja" : "Yes", region.IsGerman ? "Nein" : "No");
            case "TRUE/FALSE":
                return Word(value, region, region.Text(true), region.Text(false));
            case "ON/OFF":
                return Word(value, region, region.IsGerman ? "Ein" : "On", region.IsGerman ? "Aus" : "Off");
            case "GENERAL DATE":
                return When(value, region, date => VbaDates.Text(date, region));
            case "LONG DATE":
                return When(value, region, date => Date(date, "dddddd", 1, 1, region));
            case "MEDIUM DATE":
                return When(value, region, date => Date(date, region.IsGerman ? "dd. mmm. yy" : "dd-mmm-yy", 1, 1, region));
            case "SHORT DATE":
                return When(value, region, date => Date(date, "ddddd", 1, 1, region));
            case "LONG TIME":
                return When(value, region, date => Date(date, "ttttt", 1, 1, region));
            case "MEDIUM TIME":
                return When(value, region, date =>
                {
                    var (_, second) = VbaDates.Split(date);
                    var hour = second / 3600;
                    return $"{(hour + 11) % 12 + 1:00}:{second / 60 % 60:00} {region.Half(hour)}";
                });
            case "SHORT TIME":
                return When(value, region, date => Date(date, "hh:nn", 1, 1, region));
            default:
                return null;
        }

        static VbaValue Word(in VbaValue value, VbaRegion region, string yes, string no) =>
            IsNumeric(value, region, out var number) ? region.ToDouble(number) != 0 ? yes : no : General(value, region);

        static VbaValue When(in VbaValue value, VbaRegion region, Func<double, string> write)
        {
            if (value.kind == VbaKind.Null)
                return "";
            if (value.kind == VbaKind.String)
                return VbaDates.TryParse(value.Characters, region, out var date) ? write(date) : value;
            return write(DateOf(value, region));
        }
    }

    /// <summary>Whether a value is a number to a format: a text that reads as one is.</summary>
    static bool IsNumeric(in VbaValue value, VbaRegion region, out VbaValue number)
    {
        number = value;
        if (value.kind == VbaKind.Date)
            number = VbaValue.Double(value.Number);
        else if (value.kind == VbaKind.String)
        {
            if (!region.TryParseDouble(value.Characters, out var parsed))
                return false;
            number = VbaValue.Double(parsed);
        }
        return value.kind != VbaKind.Null;
    }

    // ---- What a format is for

    /// <summary>'n' for numbers, 'd' for dates, 't' for texts: what its first sign with a meaning says; 'n' where it has none.</summary>
    static char KindOf(string format)
    {
        for (var i = 0; i < format.Length; i++)
        {
            switch (format[i])
            {
                case '"':
                    i = format.IndexOf('"', i + 1);
                    if (i < 0)
                        return 'n';
                    break;
                case '\\' or '*':
                    i++;
                    break;
                case '[' when format.IndexOf(']', i) is var end and >= 0:
                    i = end;
                    break;
                case '0' or '#' or '.':
                    return 'n';
                case '@' or '&' or '<' or '>' or '!':
                    return 't';
                case '/' or ':':
                    return 'd';
                case 'c' or 'C' or 'd' or 'D' or 'm' or 'M' or 'y' or 'Y' or 'q' or 'Q' or 'w' or 'W' or 'h' or 'H' or 'n' or 'N' or 's' or 'S':
                    return 'd';
                case 't' or 'T' when Run(format, i) >= 5:
                    return 'd';
                case 'a' or 'A' when Half(format, i) > 0:
                    return 'd';
            }
        }
        return 'n';
    }

    static int Run(string format, int at)
    {
        var end = at + 1;
        while (end < format.Length && (format[end] | 0x20) == (format[at] | 0x20))
            end++;
        return end - at;
    }

    /// <summary>The length of a sign for the half of the day: "AM/PM", "A/P", "AMPM"; 0 where none stands.</summary>
    static int Half(string format, int at)
    {
        return Is("AM/PM") ? 5 : Is("A/P") ? 3 : Is("AMPM") ? 4 : 0;

        bool Is(string sign) => format.AsSpan(at).StartsWith(sign, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>The pieces of a format between semicolons.</summary>
    static List<string> Sections(string format)
    {
        var sections = new List<string>();
        var from = 0;
        for (var i = 0; i < format.Length; i++)
        {
            switch (format[i])
            {
                case '"':
                    i = format.IndexOf('"', i + 1);
                    if (i < 0)
                        i = format.Length;
                    break;
                case '\\' or '*':
                    i++;
                    break;
                case ';':
                    sections.Add(format[from..i]);
                    from = i + 1;
                    break;
            }
        }
        sections.Add(from <= format.Length ? format[from..] : "");
        return sections;
    }

    // ---- Texts

    static string Text(string text, string format, VbaRegion region)
    {
        var sections = Sections(format);
        if (text.Length == 0)
            return sections.Count > 1 ? Literal(sections[1]) : "";
        var pattern = sections[0];
        var places = new List<(char Sign, char Literal)>();
        var (count, fromLeft, letters) = (0, false, ' ');
        for (var i = 0; i < pattern.Length; i++)
        {
            var c = pattern[i];
            switch (c)
            {
                case '@' or '&':
                    places.Add((c, '\0'));
                    count++;
                    break;
                case '!':
                    fromLeft = true;
                    break;
                case '<' or '>':
                    letters = c;
                    break;
                case '"':
                    for (i++; i < pattern.Length && pattern[i] != '"'; i++)
                        places.Add(('\0', pattern[i]));
                    break;
                case '\\':
                    if (++i < pattern.Length)
                        places.Add(('\0', pattern[i]));
                    break;
                case '*':
                    i++;
                    break;
                default:
                    places.Add(('\0', c));
                    break;
            }
        }
        if (letters != ' ')
            text = letters == '>' ? region.Upper(text) : region.Lower(text);
        // Places are filled from the right, with "!" from the left; what is too long goes behind the format, with "!" it loses its beginning.
        var made = new StringBuilder();
        var next = 0;
        var blanks = 0;
        if (text.Length < count)
            blanks = fromLeft ? 0 : count - text.Length;
        else if (fromLeft)
            next = text.Length - count;
        foreach (var (sign, literal) in places)
        {
            if (sign == '\0')
                made.Append(literal);
            else if (blanks > 0)
            {
                blanks--;
                if (sign == '@')
                    made.Append(' ');
            }
            else if (next < text.Length)
                made.Append(text[next++]);
            else if (sign == '@')
                made.Append(' ');
        }
        return made.Append(text, next, text.Length - next).ToString();
    }

    static string Literal(string section)
    {
        var made = new StringBuilder();
        for (var i = 0; i < section.Length; i++)
        {
            if (section[i] == '"')
                continue;
            if (section[i] == '\\' && ++i >= section.Length)
                break;
            made.Append(section[i]);
        }
        return made.ToString();
    }

    // ---- Dates

    public static string Date(double date, string format, int firstDay, int firstWeek, VbaRegion region)
    {
        var (day, second) = VbaDates.Split(date);
        var (year, month, monthDay) = VbaDates.Parts(day);
        var (hour, minute, last) = (second / 3600, second / 60 % 60, second % 60);
        var names = region.Words.Names;
        var made = new StringBuilder();
        var half = false;
        for (var i = 0; i < format.Length; i++)
        {
            if (format[i] == '"')
                i = format.IndexOf('"', i + 1) is var end and >= 0 ? end : format.Length;
            else if (format[i] is '\\' or '*')
                i++;
            else if (Half(format, i) > 0)
                half = true;
        }
        // An "m" behind the hour is the minute.
        var before = ' ';
        for (var i = 0; i < format.Length; i++)
        {
            var c = format[i];
            var small = (char)(char.IsAsciiLetter(c) ? c | 0x20 : c);
            switch (small)
            {
                case ';':
                    return made.ToString();
                case '"':
                    for (i++; i < format.Length && format[i] != '"'; i++)
                        made.Append(format[i]);
                    continue;
                case '\\':
                    if (++i < format.Length)
                        made.Append(format[i]);
                    continue;
                case '*':
                    i++;
                    continue;
                case '[' when format.IndexOf(']', i) is var close and >= 0:
                    i = close;
                    continue;
                case '/':
                    made.Append(region.Words.DateSeparator);
                    continue;
                case ':':
                    made.Append(':');
                    continue;
                case 'a' when Half(format, i) is var length and > 0:
                    var text = length switch
                    {
                        4 => region.Half(hour),
                        3 => hour < 12 ? "A" : "P",
                        _ => hour < 12 ? "AM" : "PM",
                    };
                    made.Append(c == 'a' && length != 4 ? text.ToLowerInvariant() : text);
                    i += length - 1;
                    continue;
                case 'c' or 'd' or 'm' or 'y' or 'q' or 'w' or 'h' or 'n' or 's':
                    break;
                case 't' when Run(format, i) >= 5:
                    break;
                default:
                    made.Append(c);
                    continue;
            }
            var run = Run(format, i);
            var most = small switch { 'd' => 6, 'm' => 4, 'y' => run >= 4 ? 4 : 2, 'h' or 'n' or 's' or 'w' => 2, 't' => 5, _ => 1 };
            var count = Math.Min(run, most);
            i += count - 1;
            if (small == 'm' && before == 'h' && count <= 2)
                small = 'n';
            before = small;
            switch (small, count)
            {
                case ('c', _):
                    made.Append(VbaDates.Text(date, region));
                    break;
                case ('d', 1):
                    made.Append(monthDay);
                    break;
                case ('d', 2):
                    Two(monthDay);
                    break;
                case ('d', 3):
                    made.Append(names.ShortDays[VbaDates.Weekday(day)]);
                    break;
                case ('d', 4):
                    made.Append(names.Days[VbaDates.Weekday(day)]);
                    break;
                case ('d', 5):
                    made.Append(VbaDates.DayText(day, region));
                    break;
                case ('d', _):
                    made.Append(Date(day, region.Words.LongDate, 1, 1, region));
                    break;
                case ('m', 1):
                    made.Append(month);
                    break;
                case ('m', 2):
                    Two(month);
                    break;
                case ('m', 3):
                    made.Append(names.ShortMonths[month - 1]);
                    break;
                case ('m', _):
                    made.Append(names.Months[month - 1]);
                    break;
                case ('y', 1):
                    made.Append(day - VbaDates.Of(year, 1, 1) + 1);
                    break;
                case ('y', 2):
                    Two(year % 100);
                    break;
                case ('y', _):
                    made.Append(year.ToString("0000", CultureInfo.InvariantCulture));
                    break;
                case ('q', _):
                    made.Append((month + 2) / 3);
                    break;
                case ('w', 1):
                    made.Append(VbaDates.Weekday(day, VbaDates.FirstDay(firstDay, region)));
                    break;
                case ('w', _):
                    made.Append(VbaDates.Week(day, VbaDates.FirstDay(firstDay, region), VbaDates.FirstWeek(firstWeek, region)));
                    break;
                case ('h', _):
                    Two(half ? (hour + 11) % 12 + 1 : hour);
                    break;
                case ('n', _):
                    Two(minute);
                    break;
                case ('s', _):
                    Two(last);
                    break;
                default:
                    made.Append(VbaDates.TimeText(second, region));
                    break;
            }

            void Two(int number) => made.Append(number.ToString(count == 1 ? "0" : "00", CultureInfo.InvariantCulture));
        }
        return made.ToString();
    }

    /// <summary>FormatDateTime.</summary>
    public static string DateTime(double date, int kind, VbaRegion region) => kind switch
    {
        0 => VbaDates.Text(date, region),
        1 => Date(date, "dddddd", 1, 1, region),
        2 => Date(date, "ddddd", 1, 1, region),
        3 => Date(date, "ttttt", 1, 1, region),
        4 => Date(date, "hh:nn", 1, 1, region),
        _ => throw VbaErrors.Invalid(),
    };

    // ---- Numbers

    /// <summary>The digits of a number without zeros at either end, and how many of them stand before the point: 15 of a Double, 7 of a Single, all others exactly.</summary>
    static (bool Negative, string Digits, int Point) DigitsOf(in VbaValue value, VbaRegion region)
    {
        Span<char> text = stackalloc char[40];
        int written;
        switch (value.kind)
        {
            case VbaKind.Byte or VbaKind.Integer or VbaKind.Long or VbaKind.LongLong or VbaKind.Boolean:
                value.bits.TryFormat(text, out written, default, CultureInfo.InvariantCulture);
                break;
            case VbaKind.Currency or VbaKind.Decimal:
                region.ToDecimal(value).TryFormat(text, out written, default, CultureInfo.InvariantCulture);
                break;
            default:
                region.ToDouble(value).TryFormat(text, out written, value.kind == VbaKind.Single ? "E6" : "E14", CultureInfo.InvariantCulture);
                break;
        }
        ReadOnlySpan<char> all = text[..written];
        var negative = all[0] == '-';
        if (negative)
            all = all[1..];
        var exponent = 0;
        if (all.IndexOf('E') is var e and >= 0)
        {
            exponent = int.Parse(all[(e + 1)..], NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture);
            all = all[..e];
        }
        var dot = all.IndexOf('.');
        var point = (dot < 0 ? all.Length : dot) + exponent;
        var digits = new StringBuilder(all.Length);
        foreach (var c in all)
        {
            if (c != '.')
                digits.Append(c);
        }
        var plain = digits.ToString();
        var zeros = plain.Length - plain.TrimStart('0').Length;
        return (negative, plain[zeros..].TrimEnd('0'), plain.Length == zeros ? 0 : point - zeros);
    }

    /// <summary>Digits rounded to so many behind the point, a 5 away from zero.</summary>
    static (string Digits, int Point) Round(string digits, int point, int decimals)
    {
        var kept = Math.Min((long)point + decimals, digits.Length);
        if (kept < 0)
            return ("", 0);
        if (kept == digits.Length)
            return (digits, point);
        var up = digits[(int)kept] >= '5';
        var left = digits[..(int)kept].ToCharArray();
        if (!up)
            return Trimmed(left, point);
        for (var i = left.Length - 1; i >= 0; i--)
        {
            if (left[i] != '9')
            {
                left[i]++;
                return Trimmed(left, point);
            }
            left[i] = '0';
        }
        return ("1", point + 1);

        static (string, int) Trimmed(char[] digits, int point) => new string(digits).TrimEnd('0') is { Length: > 0 } text ? (text, point) : ("", 0);
    }

    static string Number(in VbaValue value, string format, VbaRegion region)
    {
        var (negative, digits, point) = DigitsOf(value.kind == VbaKind.String ? VbaValue.Double(region.ParseDouble(value.Characters)) : value, region);
        var sections = Sections(format);
        var first = new NumberFormat(sections[0]);
        // What the first section rounds to 0 is 0: "0.004" with "0;;zero" is "zero".
        if (first.Rounds(digits, point).Length == 0)
            return sections.Count > 2 && sections[2].Length > 0 ? new NumberFormat(sections[2]).Write("", 0, region) : first.Write("", 0, region);
        if (!negative)
            return first.Write(digits, point, region);
        if (sections.Count > 1 && sections[1].Length > 0)
            return new NumberFormat(sections[1]).Write(digits, point, region);
        return first.IsEmpty ? "" : "-" + first.Write(digits, point, region);
    }

    /// <summary>One section of a format for numbers.</summary>
    sealed class NumberFormat
    {
        /// <summary>The pieces: '0' and '#' for digits, '.', 'E' for the exponent (its text says how), and '"' for texts.</summary>
        readonly List<(char Sign, string Text)> pieces = [];

        /// <summary>Digits before the point and behind it, how many times a thousand and a hundred are taken off or put on.</summary>
        readonly int whole, decimals, thousands, hundreds;
        readonly bool groups, pointed, scientific;

        /// <summary>Whether it writes nothing whatever the number is, and so no sign either.</summary>
        public bool IsEmpty => pieces.Count == 0;

        public NumberFormat(string section)
        {
            // Commas since the last digit: they group digits where another follows before the point, else they take thousands off.
            var commas = 0;
            for (var i = 0; i < section.Length; i++)
            {
                var c = section[i];
                switch (c)
                {
                    case '0' or '#':
                        if (scientific)
                        {
                            pieces.Add(('"', c.ToString()));
                            break;
                        }
                        pieces.Add((c, ""));
                        if (pointed)
                            decimals++;
                        else
                        {
                            whole++;
                            groups |= commas > 0;
                            commas = 0;
                        }
                        break;
                    case '.':
                        if (pointed)
                            pieces.Add(('"', "."));
                        else
                            pieces.Add((c, ""));
                        pointed = true;
                        break;
                    case ',' when whole > 0 && !pointed:
                        commas++;
                        break;
                    case ',' when pointed || whole > 0:
                        break;
                    case '%' when whole + decimals > 0:
                        hundreds++;
                        pieces.Add(('"', "%"));
                        break;
                    case 'E' or 'e' when !scientific && whole + decimals > 0 && i + 2 < section.Length && section[i + 1] is '+' or '-' && section[i + 2] is '0' or '#':
                        scientific = true;
                        var from = i;
                        i += 2;
                        while (i + 1 < section.Length && section[i + 1] is '0' or '#')
                            i++;
                        pieces.Add(('E', section[from..(i + 1)]));
                        break;
                    case '"':
                        var end = section.IndexOf('"', i + 1);
                        if (end < 0)
                            end = section.Length;
                        pieces.Add(('"', section[(i + 1)..end]));
                        i = end;
                        break;
                    case '\\':
                        if (++i < section.Length)
                            pieces.Add(('"', section[i].ToString()));
                        break;
                    case '*':
                        i++;
                        break;
                    case '[' when section.IndexOf(']', i) is var close and >= 0:
                        i = close;
                        break;
                    default:
                        pieces.Add(('"', c.ToString()));
                        break;
                }
            }
            thousands = commas;
        }

        int Moved(int point) => point + 2 * hundreds - 3 * thousands;

        /// <summary>The digits that are left of a number: none where it is 0.</summary>
        public string Rounds(string digits, int point) =>
            digits.Length == 0 || scientific || whole + decimals == 0 && !pointed ? digits : Round(digits, Moved(point), decimals).Digits;

        public string Write(string digits, int point, VbaRegion region)
        {
            var exponent = 0;
            if (digits.Length > 0)
            {
                point = Moved(point);
                if (scientific)
                {
                    exponent = point - whole;
                    var (rounded, at) = Round(digits, whole, decimals);
                    exponent += at - whole;
                    (digits, point) = (rounded, whole);
                }
                else
                    (digits, point) = Round(digits, point, decimals);
            }
            var before = point <= 0 ? "" : digits.Length >= point ? digits[..point] : digits.PadRight(point, '0');
            var behind = point < 0 ? new string('0', Math.Min(-point, decimals)) + digits : digits.Length > point ? digits[Math.Max(0, point)..] : "";
            // The last digit behind the point that shows: up to the last "0" of the format, or as far as the number goes.
            var shown = Math.Min(behind.Length, decimals);
            for (var (i, place) = (0, 0); i < pieces.Count; i++)
            {
                if (pieces[i].Sign == '.')
                    place = 1;
                else if (place > 0 && pieces[i].Sign is '0' or '#')
                {
                    if (pieces[i].Sign == '0')
                        shown = Math.Max(shown, place);
                    place++;
                }
            }
            var made = new StringBuilder();
            var (left, zero, inDecimals, decimalPlace) = (whole, false, false, 0);
            foreach (var (sign, text) in pieces)
            {
                switch (sign)
                {
                    case '0' or '#' when !inDecimals:
                        // The first place takes all digits there are too many of.
                        if (left == whole)
                        {
                            for (var extra = before.Length; extra > whole; extra--)
                                Digit(before[^extra], extra);
                        }
                        zero |= sign == '0' || scientific;
                        if (left <= before.Length)
                            Digit(before[^left], left);
                        else if (zero)
                            Digit('0', left);
                        left--;
                        break;
                    case '0' or '#':
                        if (decimalPlace < shown)
                            made.Append(decimalPlace < behind.Length ? behind[decimalPlace] : '0');
                        decimalPlace++;
                        break;
                    case '.':
                        // Without a place for them the digits before the point stand there all the same.
                        if (whole == 0)
                            made.Append(before);
                        made.Append(region.Point);
                        inDecimals = true;
                        break;
                    case 'E':
                        made.Append(text[0]);
                        if (exponent < 0)
                            made.Append('-');
                        else if (text[1] == '+')
                            made.Append('+');
                        made.Append(Math.Abs(exponent).ToString(CultureInfo.InvariantCulture).PadLeft(text.AsSpan(2).Count('0'), '0'));
                        break;
                    default:
                        made.Append(text);
                        break;
                }
            }
            return made.ToString();

            void Digit(char digit, int behindIt)
            {
                made.Append(digit);
                if (groups && behindIt > 1 && (behindIt - 1) % 3 == 0)
                    made.Append(region.Group);
            }
        }
    }

    // ---- FormatNumber, FormatPercent, FormatCurrency

    /// <summary>
    /// What the three functions make of a number: <paramref name="kind"/> is N, P or C. Choices of -2 mean the region's own; the number of decimals is taken as a
    /// byte (256 is none, and the point stands there all the same), as in Excel.
    /// </summary>
    public static string Number(in VbaValue value, char kind, int decimals, int leading, int parentheses, int grouping, VbaRegion region)
    {
        if (value.kind is VbaKind.Null or VbaKind.Empty)
            return "";
        if (decimals < -1)
            throw VbaErrors.Invalid();
        var number = value.kind == VbaKind.String ? VbaValue.Double(region.ParseDouble(value.Characters)) : value.kind is VbaKind.Error or VbaKind.Array or VbaKind.Object ? throw VbaErrors.Mismatch() : value;
        if (kind == 'C')
            return Money(number, decimals, leading != 0, parentheses == -2 ? null : parentheses != 0, grouping != 0, region);
        var format = Pattern(decimals, leading != 0, grouping != 0) + (kind == 'P' ? "%" : "");
        return Number(number, parentheses is not (-2 or 0) ? format + ";(" + format + ")" : format, region);
    }

    static string Pattern(int decimals, bool leading, bool groups)
    {
        if (decimals < 0)
            decimals = 2;
        return (groups ? leading ? "#,##0" : "#,###" : leading ? "0" : "#") + (decimals == 0 ? "" : ".") + new string('0', decimals & 255);
    }

    /// <summary>An amount with the sign of the region's currency: "1.234,57 €", "$1,234.57"; a negative one in parentheses where the region or the caller wants it.</summary>
    static string Money(in VbaValue value, int decimals, bool leading, bool? parentheses, bool groups, VbaRegion region)
    {
        var sign = "\"" + region.Culture.CurrencySymbol + "\"";
        var amount = Pattern(decimals, leading, groups);
        var (positive, negative) = region.Words.CurrencyAfter ? (amount + " " + sign, "-" + amount + " " + sign) : (sign + amount, "-" + sign + amount);
        // Not measured: what the system says of English (United States), where negative amounts of money stand in parentheses.
        if (parentheses ?? !region.Words.CurrencyAfter)
            negative = "(" + positive + ")";
        return Number(value, positive + ";" + negative, region);
    }
}
