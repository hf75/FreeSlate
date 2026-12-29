using System.Globalization;
using System.Text;
using FreeSlate.Xlsx.Databases;

namespace FreeSlate.Odf;

// The functions of statements: those of HSQLDB 1.8, of Firebird 3 and of the standard, by their names.
sealed partial class OdfStatement
{
    sealed partial class Worker
    {
        (DatabaseType Type, int Digits, int Length, string Kind) Described(Call call, Scope scope)
        {
            static (DatabaseType, int, int, string) Plain(DatabaseType type, int digits = 0) => (type, digits, 0, "");
            (DatabaseType Type, int Digits, int Length, string Kind) First() => call.Arguments.Count > 0 ? Described(call.Arguments[0], scope) : Plain(DatabaseType.Text);
            switch (call.Name)
            {
                case "MIN" or "MAX" when call.IsAggregate:
                case "SUM" or "AVG" or "NULLIF" or "TRUNC" or "ABSOLUTE":
                    return First();
                case "COUNT" or "LENGTH" or "CHAR_LENGTH" or "CHARACTER_LENGTH" or "OCTET_LENGTH" or "BIT_LENGTH" or "POSITION" or "LOCATE" or "ASCII" or "ASCII_VAL" or "SIGN" or "MOD" or "DATEDIFF" or "YEAR" or "MONTH" or "DAY" or "DAYOFMONTH" or "DAYOFWEEK"
                    or "DAYOFYEAR" or "WEEK" or "QUARTER" or "HOUR" or "MINUTE" or "SECOND" or "BITAND" or "BITOR" or "BITXOR" or "BIN_AND" or "BIN_OR" or "BIN_XOR" or "DIFFERENCE" or "IDENTITY":
                    return Plain(DatabaseType.Whole);
                case "EXTRACT":
                    return Fire && call.Word == "SECOND" ? Plain(DatabaseType.Decimal, 4) : Plain(DatabaseType.Whole);
                case "ABS" or "ROUND" or "FLOOR" or "CEILING" or "CEIL" or "TRUNCATE" when Fire && First() is { Type: not DatabaseType.Text } own:
                    return (call.Name is "FLOOR" or "CEILING" or "CEIL" || call.Name == "ROUND" && call.Arguments.Count == 1) && own.Type == DatabaseType.Decimal ? Plain(DatabaseType.Whole) : own;
                case "ABS" or "ROUND" or "FLOOR" or "CEILING" or "CEIL" or "TRUNCATE" or "SQRT" or "EXP" or "LN" or "LOG" or "LOG10" or "POWER" or "PI" or "SIN" or "COS" or "TAN" or "COT" or "ASIN" or "ACOS" or "ATAN" or "ATAN2" or "DEGREES" or "RADIANS" or "RAND"
                    or "STDDEV_POP" or "STDDEV_SAMP" or "VAR_POP" or "VAR_SAMP":
                    return Plain(DatabaseType.Real);
                case "EVERY" or "SOME" or "ANY" or "STARTING" or "CONTAINING":
                    return Plain(DatabaseType.Logical);
                case "COALESCE" or "IFNULL" or "NVL" or "MAXVALUE" or "MINVALUE" or "GREATEST" or "LEAST" or "MIN" or "MAX":
                    return Together(call.Arguments, scope);
                case "CASEWHEN" or "IIF":
                    return Together(call.Arguments.Skip(1), scope);
                case "DECODE":
                    return Together(call.Arguments.Where((_, i) => i > 0 && (i % 2 == 0 || i == call.Arguments.Count - 1)), scope);
                case "CURDATE" or "CURRENT_DATE" or "TODAY":
                    return Plain(DatabaseType.Date);
                case "CURTIME" or "CURRENT_TIME" or "LOCALTIME":
                    return Plain(DatabaseType.Time);
                case "NOW" or "CURRENT_TIMESTAMP" or "LOCALTIMESTAMP" or "SYSDATE":
                    return Plain(DatabaseType.Moment);
                case "DATEADD":
                    return call.Arguments.Count > 1 ? Described(call.Arguments[1], scope) : Plain(DatabaseType.Date);
                default:
                    return Plain(DatabaseType.Text);
            }
        }

        object? Aggregated(Call call, Scope scope)
        {
            if (scope.Group is not { } group)
                throw new FormatException($"{call.Name} stands where the statement has no groups.");
            var inner = new Scope(scope.Head, scope.Outer);
            var values = new List<object>(group.Count);
            asking.Step(group.Count);
            foreach (var row in group)
            {
                inner.Row = row;
                if (call.Arguments.Count == 0)
                    values.Add(1m);
                else if (Value(call.Arguments[0], inner) is { } value)
                    values.Add(value);
            }
            if (call.Distinct)
            {
                var seen = new HashSet<object?[]>(new Same(this));
                values = values.FindAll(v => seen.Add([v]));
            }
            if (call.Name == "COUNT")
                return (decimal)values.Count;
            if (values.Count == 0)
                return null;
            switch (call.Name)
            {
                case "MIN" or "MAX":
                    var most = values[0];
                    foreach (var value in values)
                    {
                        if (Compared(value, most) is { } order && (call.Name == "MIN" ? order < 0 : order > 0))
                            most = value;
                    }
                    return most;
                case "EVERY":
                    return values.TrueForAll(v => v is true or decimal and not 0m);
                case "SOME" or "ANY":
                    return values.Exists(v => v is true or decimal and not 0m);
                case "LIST" or "GROUP_CONCAT":
                    var between = call.Arguments.Count > 1 && Value(call.Arguments[1], scope) is { } sign ? Text(sign) : ",";
                    return string.Join(between, values.Select(Text));
                case "SUM" or "AVG":
                    object? sum = 0m;
                    foreach (var value in values)
                        sum = Number(value) is { } number ? Worked("+", sum!, number) : sum;
                    if (call.Name == "SUM" || sum == null)
                        return sum;
                    // The mean of whole numbers is one itself, that of others has as many digits as they have.
                    return sum is decimal ? Worked("/", sum, (decimal)values.Count) : ToDouble(sum) / values.Count;
                default:
                    var numbers = values.Select(Number).OfType<object>().Select(ToDouble).ToList();
                    if (numbers.Count == 0 || call.Name.EndsWith("SAMP", StringComparison.Ordinal) && numbers.Count < 2)
                        return null;
                    var mean = numbers.Average();
                    var spread = numbers.Sum(n => (n - mean) * (n - mean)) / (call.Name.EndsWith("SAMP", StringComparison.Ordinal) ? numbers.Count - 1 : numbers.Count);
                    return call.Name.StartsWith("STDDEV", StringComparison.Ordinal) ? Math.Sqrt(spread) : spread;
            }
        }

        object? Called(Call call, Scope scope)
        {
            var count = call.Arguments.Count;
            object? At(int i) => i < count ? Value(call.Arguments[i], scope) : null;
            string? Word(int i) => At(i) is { } value ? Text(value, call.Arguments[i], scope) : null;
            double? Real(int i) => At(i) is { } value && Number(value) is { } number ? ToDouble(number) : null;
            int? Whole(int i) => Real(i) is { } real && Math.Abs(real) < int.MaxValue ? (int)(Fire ? Math.Round(real, MidpointRounding.AwayFromZero) : Math.Truncate(real)) : null;
            DateTime? Day(int i) => At(i) switch { DateTime moment => moment, TimeSpan time => DateTime.MinValue + time, string text => Converted(text, DatabaseType.Moment) as DateTime? ?? (Converted(text, DatabaseType.Time) is TimeSpan said ? DateTime.MinValue + said : null), _ => null };
            object? Of(Func<double, double> work) => Real(0) is { } real ? work(real) : null;
            object? Part(Func<DateTime, int> work) => Day(0) is { } day ? (decimal)work(day) : null;
            void Need(int least)
            {
                if (count < least)
                    throw new FormatException($"{call.Name} needs {least} values.");
            }
            switch (call.Name)
            {
                // ---------------------------------------- texts
                case "UPPER" or "UCASE":
                    return Word(0)?.ToUpperInvariant();
                case "LOWER" or "LCASE":
                    return Word(0)?.ToLowerInvariant();
                case "LENGTH" or "CHAR_LENGTH" or "CHARACTER_LENGTH":
                    return Word(0) is { } counted ? (decimal)counted.Length : null;
                case "OCTET_LENGTH" or "BIT_LENGTH":
                    // Two bytes a letter in HSQLDB, those of UTF-8 in Firebird.
                    return Word(0) is { } sized ? (decimal)(Fire ? Encoding.UTF8.GetByteCount(sized) : 2 * sized.Length) * (call.Name == "BIT_LENGTH" ? 8 : 1) : null;
                case "LTRIM":
                    return Word(0)?.TrimStart(' ');
                case "RTRIM":
                    return Word(0)?.TrimEnd(' ');
                case "TRIM":
                    return Word(0) is { } trimmed && (count < 2 ? " " : Word(1)) is { Length: > 0 } away ? Trimmed(trimmed, away, call.Word) : null;
                case "SUBSTRING" or "SUBSTR":
                    Need(2);
                    return Word(0) is { } whole && Whole(1) is { } from && (count < 3 || Whole(2) != null) ? Piece(whole, from, count < 3 ? null : Whole(2)) : null;
                case "LEFT":
                    return Word(0) is { } left && Whole(1) is { } lefts ? left[..Math.Clamp(lefts, 0, left.Length)] : null;
                case "RIGHT":
                    return Word(0) is { } right && Whole(1) is { } rights ? right[^Math.Clamp(rights, 0, right.Length)..] : null;
                case "REPLACE":
                    Need(3);
                    return Word(0) is { } within && Word(1) is { } old ? old.Length == 0 ? within : within.Replace(old, Word(2) ?? "", StringComparison.Ordinal) : null;
                case "REVERSE":
                    return Word(0) is { } turned ? string.Concat(turned.Reverse()) : null;
                case "REPEAT" or "SPACE":
                    var (repeated, times) = call.Name == "SPACE" ? (" ", Whole(0)) : (Word(0), Whole(1));
                    return repeated != null && times is >= 0 and < 100_000 ? string.Concat(Enumerable.Repeat(repeated, times.Value)) : null;
                case "CONCAT":
                    // What is nothing counts as no letter here, other than between ||.
                    return string.Concat(Enumerable.Range(0, count).Select(i => Word(i) ?? ""));
                case "INSERT":
                    Need(4);
                    var (into, place, taken, put) = (Word(0) ?? "", Whole(1), Whole(2), Word(3) ?? "");
                    if (place is not { } begun || taken is not { } gone)
                        return null;
                    begun = Math.Clamp(begun - 1, 0, into.Length);
                    return into[..begun] + put + into[Math.Min(into.Length, begun + Math.Max(0, gone))..];
                case "OVERLAY":
                    Need(3);
                    if (Word(0) is not { } under || Word(1) is not { } over || Whole(2) is not { } first || count > 3 && Whole(3) == null)
                        return null;
                    first = Math.Clamp(first - 1, 0, under.Length);
                    return under[..first] + over + under[Math.Min(under.Length, first + Math.Max(0, count > 3 ? Whole(3)!.Value : over.Length))..];
                case "LOCATE" or "POSITION":
                    if (Word(0) is not { } sought || Word(1) is not { } searched)
                        return Fire ? null : 0m;
                    var start = Math.Max(0, (Whole(2) ?? 1) - 1);
                    return start > searched.Length ? 0m : (decimal)(searched.IndexOf(sought, start, StringComparison.Ordinal) + 1);
                case "ASCII" or "ASCII_VAL":
                    return Word(0) is { Length: > 0 } letters ? (decimal)letters[0] : null;
                case "CHAR" or "CHR" or "ASCII_CHAR":
                    return Whole(0) is >= 0 and <= 0xFFFF and var code ? ((char)code).ToString() : null;
                case "LPAD" or "RPAD":
                    if (Word(0) is not { } padded || Whole(1) is not (>= 0 and < 100_000 and var width))
                        return null;
                    var filler = count > 2 ? Word(2) : " ";
                    if (padded.Length >= width || filler is not { Length: > 0 })
                        return padded[..Math.Min(width, padded.Length)];
                    var fill = string.Concat(Enumerable.Repeat(filler, (width - padded.Length) / filler.Length + 1))[..(width - padded.Length)];
                    return call.Name == "LPAD" ? fill + padded : padded + fill;
                case "SOUNDEX":
                    return Word(0) is { } heard ? Soundex(heard) : null;
                case "DIFFERENCE":
                    // How many of the four signs of their sounds are not alike.
                    return Word(0) is { } one && Word(1) is { } two ? (decimal)Soundex(one).Zip(Soundex(two)).Count(p => p.First != p.Second) : 0m;
                case "RAWTOHEX":
                    return Word(0) is { } raw ? string.Concat(raw.Select(c => ((int)c).ToString("x4", CultureInfo.InvariantCulture))) : null;
                case "HEXTORAW":
                    return Word(0) is { } hex ? string.Concat(Enumerable.Range(0, hex.Length / 4).Select(i => ushort.TryParse(hex.AsSpan(4 * i, 4), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var letter) ? (char)letter : '?')) : null;
                case "STARTING":
                    return Word(0) is { } begins && Word(1) is { } beginning ? begins.StartsWith(beginning, StringComparison.Ordinal) : null;
                case "CONTAINING":
                    return Word(0) is { } holds && Word(1) is { } held ? holds.Contains(held, StringComparison.OrdinalIgnoreCase) : null;

                // ---------------------------------------- numbers
                case "ABS":
                    return At(0) is { } sized2 && Number(sized2) is { } magnitude ? magnitude is decimal exact && Fire ? Math.Abs(exact) : Math.Abs(ToDouble(magnitude)) : null;
                case "SIGN":
                    return Real(0) is { } signed ? (decimal)Math.Sign(signed) : null;
                case "MOD":
                    Need(2);
                    if (Whole(0) is not { } divided || Whole(1) is not { } by)
                        return null;
                    return by == 0 ? throw new FormatException("The statement divides by zero.") : (decimal)((long)divided % by);
                case "ROUND" or "TRUNCATE" or "TRUNC":
                    if (At(0) is not { } rounded || Number(rounded) is not { } number || count > 1 && Whole(1) == null)
                        return null;
                    return Rounded(number, count > 1 ? Math.Clamp(Whole(1)!.Value, -28, 28) : null, call.Name != "ROUND");
                case "FLOOR":
                    return At(0) is { } floored && Number(floored) is { } low ? low is decimal exactly && Fire ? decimal.Floor(exactly) : Math.Floor(ToDouble(low)) : null;
                case "CEILING" or "CEIL":
                    return At(0) is { } raised && Number(raised) is { } high ? high is decimal exactly2 && Fire ? decimal.Ceiling(exactly2) : Math.Ceiling(ToDouble(high)) : null;
                case "SQRT":
                    return Of(Math.Sqrt);
                case "EXP":
                    return Of(Math.Exp);
                case "LN":
                    return Of(Math.Log);
                case "LOG":
                    // Of the base that stands first, in Firebird.
                    return count > 1 ? Real(0) is { } root && Real(1) is { } power ? Math.Log(power) / Math.Log(root) : null : Of(Math.Log);
                case "LOG10":
                    return Of(Math.Log10);
                case "POWER":
                    return Real(0) is { } lower && Real(1) is { } upper ? Math.Pow(lower, upper) : null;
                case "PI":
                    return Math.PI;
                case "RAND":
                    return Random.Shared.NextDouble();
                case "SIN":
                    return Of(Math.Sin);
                case "COS":
                    return Of(Math.Cos);
                case "TAN":
                    return Of(Math.Tan);
                case "COT":
                    return Of(r => 1 / Math.Tan(r));
                case "ASIN":
                    return Of(Math.Asin);
                case "ACOS":
                    return Of(Math.Acos);
                case "ATAN":
                    return Of(Math.Atan);
                case "ATAN2":
                    return Real(0) is { } y && Real(1) is { } x ? Math.Atan2(y, x) : null;
                case "DEGREES":
                    return Of(r => r * 180 / Math.PI);
                case "RADIANS":
                    return Of(r => r * Math.PI / 180);
                case "BITAND" or "BIN_AND":
                    return Whole(0) is { } bits && Whole(1) is { } mask ? (decimal)(bits & mask) : null;
                case "BITOR" or "BIN_OR":
                    return Whole(0) is { } some && Whole(1) is { } more ? (decimal)(some | more) : null;
                case "BITXOR" or "BIN_XOR":
                    return Whole(0) is { } these && Whole(1) is { } those ? (decimal)(these ^ those) : null;

                // ---------------------------------------- choices
                case "COALESCE" or "IFNULL" or "NVL":
                    for (var i = 0; i < count; i++)
                    {
                        if (At(i) is { } value)
                            return value;
                    }
                    return null;
                case "NULLIF":
                    return At(0) is { } kept && (At(1) is not { } same || Compared(kept, same) != 0) ? kept : null;
                case "CASEWHEN" or "IIF":
                    Need(3);
                    return Truth(call.Arguments[0], scope) == true ? At(1) : At(2);
                case "DECODE":
                    var of = At(0);
                    for (var i = 1; i + 1 < count; i += 2)
                    {
                        if (At(i) is var wanted && (of == null ? wanted == null : wanted != null && Compared(of, wanted) == 0))
                            return At(i + 1);
                    }
                    return count % 2 == 0 ? At(count - 1) : null;
                case "MAXVALUE" or "MINVALUE" or "GREATEST" or "LEAST" or "MIN" or "MAX":
                    object? best = null;
                    for (var i = 0; i < count; i++)
                    {
                        if (At(i) is not { } next)
                            return null;
                        if (best == null || Compared(next, best) is { } order && (call.Name is "MAXVALUE" or "GREATEST" or "MAX" ? order > 0 : order < 0))
                            best = next;
                    }
                    return best;

                // ---------------------------------------- days and times
                case "CURDATE" or "CURRENT_DATE" or "TODAY":
                    return asking.Now.Date;
                case "CURTIME" or "CURRENT_TIME" or "LOCALTIME":
                    return TimeSpan.FromSeconds(Math.Floor(asking.Now.TimeOfDay.TotalSeconds));
                case "NOW" or "CURRENT_TIMESTAMP" or "LOCALTIMESTAMP" or "SYSDATE":
                    return asking.Now;
                case "YEAR" or "MONTH" or "DAY" or "DAYOFMONTH" or "HOUR" or "MINUTE" or "SECOND" or "DAYOFWEEK" or "DAYOFYEAR" or "WEEK" or "QUARTER":
                    return Part(d => PartOf(call.Name, d));
                case "EXTRACT":
                    if (Day(0) is not { } parted)
                        return null;
                    return call.Word switch
                    {
                        "SECOND" when Fire => Scaled(parted.Second + parted.Ticks % TimeSpan.TicksPerSecond / 1000 / 10_000m, 4), "MILLISECOND" => Scaled(parted.Ticks % TimeSpan.TicksPerSecond / 1000 / 10m, 1),
                        "WEEKDAY" => (decimal)(int)parted.DayOfWeek, "YEARDAY" => (decimal)parted.DayOfYear - 1, _ => (decimal)PartOf(call.Word!, parted),
                    };
                case "DAYNAME":
                    return Day(0)?.ToString("dddd", CultureInfo.InvariantCulture);
                case "MONTHNAME":
                    return Day(0)?.ToString("MMMM", CultureInfo.InvariantCulture);
                case "TO_CHAR":
                    return Day(0) is { } shown && Word(1) is { } pattern ? Shown(shown, pattern) : null;
                case "DATEDIFF":
                    var unit = call.Word ?? (count > 2 ? Word(0) : "dd");
                    var at = count > 2 ? 1 : 0;
                    return Day(at) is { } begin && Day(at + 1) is { } end && unit != null ? Between(unit, begin, end) : null;
                case "DATEADD":
                    return Real(0) is { } added && At(1) is { } moment ? Added(moment, call.Word ?? "DAY", added) : null;

                // ---------------------------------------- the database
                case "USER" or "CURRENT_USER" or "SESSION_USER":
                    return Fire ? "SYSDBA" : "SA";
                case "DATABASE" or "CURRENT_CATALOG":
                    return "";
                default:
                    throw new FormatException($"There is no function {call.Name}.");
            }
        }

        static int PartOf(string part, DateTime day) => part switch
        {
            "YEAR" => day.Year, "MONTH" => day.Month, "DAY" or "DAYOFMONTH" => day.Day, "HOUR" => day.Hour, "MINUTE" => day.Minute, "SECOND" => day.Second, "DAYOFWEEK" => (int)day.DayOfWeek + 1, "DAYOFYEAR" => day.DayOfYear,
            "WEEK" => ISOWeek.GetWeekOfYear(day), "QUARTER" => (day.Month + 2) / 3, _ => throw new FormatException($"A day has no {part}."),
        };

        static string Trimmed(string text, string away, string? side)
        {
            while (side is "LEADING" or "BOTH" or null && text.StartsWith(away, StringComparison.Ordinal))
                text = text[away.Length..];
            while (side is "TRAILING" or "BOTH" or null && text.EndsWith(away, StringComparison.Ordinal))
                text = text[..^away.Length];
            return text;
        }

        /// <summary>Letters of a text, counted from 1. HSQLDB takes 0 as 1, counts numbers below from the end, and has nothing where no letter is left.</summary>
        string? Piece(string text, int from, int? length)
        {
            if (Fire)
            {
                // Places before the first letter count as they are, without one there.
                var last = length is { } taken ? (long)from + Math.Max(0, taken) : long.MaxValue;
                var first = Math.Clamp(from - 1, 0, text.Length);
                return text[first..(int)Math.Clamp(last - 1, first, text.Length)];
            }
            var start = from < 0 ? text.Length + from : Math.Max(0, from - 1);
            if (start < 0 || start >= text.Length)
                return null;
            return text.Substring(start, Math.Min(Math.Max(0, length ?? int.MaxValue), text.Length - start));
        }

        /// <summary>The sounds of a word: its first letter and three digits, one for each kind of sound that follows.</summary>
        static string Soundex(string text)
        {
            static char Sound(char c) => char.ToUpperInvariant(c) switch
            {
                'B' or 'F' or 'P' or 'V' => '1', 'C' or 'G' or 'J' or 'K' or 'Q' or 'S' or 'X' or 'Z' => '2', 'D' or 'T' => '3', 'L' => '4', 'M' or 'N' => '5', 'R' => '6', 'H' or 'W' => 'h', _ => '0',
            };
            var letters = text.Where(char.IsLetter).ToList();
            if (letters.Count == 0)
                return "0000";
            var made = new StringBuilder(4).Append(char.ToUpperInvariant(letters[0]));
            var before = Sound(letters[0]);
            foreach (var letter in letters.Skip(1))
            {
                var sound = Sound(letter);
                if (sound is not ('0' or 'h') && sound != before && made.Length < 4)
                    made.Append(sound);
                if (sound != 'h')
                    before = sound;
            }
            return made.ToString().PadRight(4, '0');
        }

        object? Rounded(object number, int? places, bool cut)
        {
            var digits = places ?? 0;
            if (Fire && number is decimal exact)
            {
                // It keeps as many places as it had, unless none are asked for at all.
                var scale = places == null ? 0 : exact.Scale;
                if (digits >= 0)
                    return Scaled(Math.Round(exact, digits, cut ? MidpointRounding.ToZero : MidpointRounding.AwayFromZero), scale);
                var size = 1m;
                for (var i = 0; i < -digits; i++)
                    size *= 10;
                return Scaled(Math.Round(exact / size, 0, cut ? MidpointRounding.ToZero : MidpointRounding.AwayFromZero) * size, scale);
            }
            var real = ToDouble(number);
            if (!double.IsFinite(real))
                return real;
            var power = Math.Pow(10, digits);
            var raised = real * power;
            if (!double.IsFinite(raised) || Math.Abs(raised) >= 1L << 52)
                return real;
            // Halves go up in HSQLDB, away from zero in Firebird.
            return (cut ? Math.Truncate(raised) : Fire ? Math.Round(raised, MidpointRounding.AwayFromZero) : Math.Floor(raised + 0.5)) / power;
        }

        /// <summary>How many borders of days, months, years ... lie between two moments.</summary>
        static object? Between(string unit, DateTime begin, DateTime end)
        {
            static decimal Borders(DateTime begin, DateTime end, long ticks) => end.Ticks / ticks - begin.Ticks / ticks;
            return unit.ToUpperInvariant() switch
            {
                "DD" or "DAY" => Borders(begin, end, TimeSpan.TicksPerDay), "MM" or "MONTH" => (end.Year - begin.Year) * 12 + end.Month - begin.Month, "YY" or "YEAR" => end.Year - begin.Year,
                "HH" or "HOUR" => Borders(begin, end, TimeSpan.TicksPerHour), "MI" or "MINUTE" => Borders(begin, end, TimeSpan.TicksPerMinute), "SS" or "SECOND" => Borders(begin, end, TimeSpan.TicksPerSecond),
                "MS" or "MILLISECOND" => Borders(begin, end, TimeSpan.TicksPerMillisecond), "WEEK" => Borders(begin, end, TimeSpan.TicksPerDay * 7), _ => null as decimal?,
            };
        }

        static object? Added(object to, string unit, double count)
        {
            try
            {
                if (to is TimeSpan time)
                    return time + unit switch { "HOUR" => TimeSpan.FromHours(count), "MINUTE" => TimeSpan.FromMinutes(count), "SECOND" => TimeSpan.FromSeconds(count), "MILLISECOND" => TimeSpan.FromMilliseconds(count), _ => TimeSpan.Zero };
                if ((to is string text ? Converted(text, DatabaseType.Moment) : to) is not DateTime moment)
                    return null;
                return unit switch
                {
                    "YEAR" => moment.AddYears((int)count), "MONTH" => moment.AddMonths((int)count), "WEEK" => moment.AddDays(7 * count), "DAY" => moment.AddDays(count), "HOUR" => moment.AddHours(count), "MINUTE" => moment.AddMinutes(count),
                    "SECOND" => moment.AddSeconds(count), "MILLISECOND" => moment.AddMilliseconds(count), _ => null,
                };
            }
            catch (Exception e) when (e is ArgumentOutOfRangeException or OverflowException)
            {
                return null;
            }
        }

        /// <summary>A moment by a pattern of TO_CHAR. HSQLDB hands it on to Java by its letters: hours stand without a zero before them, midnight is hour 24, noon in halves of the day 0.</summary>
        string Shown(DateTime moment, string pattern)
        {
            var made = new StringBuilder();
            string Two(int number) => number.ToString("00", CultureInfo.InvariantCulture);
            string Plain(int number) => number.ToString(CultureInfo.InvariantCulture);
            ReadOnlySpan<string> parts = ["YYYY", "YY", "MONTH", "MON", "MM", "DD", "HH24", "HH12", "HH", "MI", "SS", "AM", "PM", "WW", "IW", "Q"];
            for (var i = 0; i < pattern.Length;)
            {
                var found = "";
                foreach (var part in parts)
                {
                    if (string.Compare(pattern, i, part, 0, part.Length, StringComparison.OrdinalIgnoreCase) == 0)
                    {
                        found = part;
                        break;
                    }
                }
                made.Append(found switch
                {
                    "YYYY" => moment.Year.ToString("0000", CultureInfo.InvariantCulture), "YY" => Two(moment.Year % 100), "MONTH" => asking.Culture.Months[moment.Month - 1], "MON" => asking.Culture.ShortMonths[moment.Month - 1], "MM" => Two(moment.Month),
                    "DD" => Two(moment.Day), "HH24" => Plain(moment.Hour == 0 ? 24 : moment.Hour), "HH12" or "HH" => Plain(moment.Hour % 12), "MI" => Two(moment.Minute), "SS" => Two(moment.Second), "AM" or "PM" => moment.Hour < 12 ? "AM" : "PM",
                    "WW" or "IW" => Plain(ISOWeek.GetWeekOfYear(moment)), "Q" => Plain((moment.Month + 2) / 3), _ => pattern[i].ToString(),
                });
                i += Math.Max(1, found.Length);
            }
            return made.ToString();
        }
    }
}
