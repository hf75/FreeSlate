using System.Globalization;
using System.Text;

namespace FreeSlate.Odf;

// The functions of a report's expressions.
sealed partial class OdfReportFormula
{
    sealed partial class Worker
    {
        object? Called(Call call)
        {
            var count = call.Arguments.Count;
            object? Given(int i) => i < count && call.Arguments[i] is { } node ? Value(node) : null;
            // Those that do not need all their values, or ask whether there is one.
            switch (call.Name)
            {
                case "TRUE" or "FALSE":
                    return call.Name == "TRUE";
                case "NULL":
                    return null;
                case "NA":
                    return Absent;
                case "PI":
                    return Math.PI;
                case "NOW":
                    return state.Now;
                case "TODAY":
                    return state.Now.Date;
                case "TITLE":
                    return state.Title;
                case "PAGENUMBER" or "PAGECOUNT":
                    return (call.Name == "PAGENUMBER" ? PageNumber : PageCount).ToString();
                case "HASCHANGED":
                    return Given(0) is string name ? state.Changed(name) : call.Arguments is [Reference field] ? state.Changed(field.Name) : Bad;
                case "IF":
                    return Truth(Given(0)) is { } truth ? truth ? count > 1 ? Given(1) : true : count > 2 ? Given(2) : false : Absent;
                case "IFNA":
                    return Given(0) is var there && ReferenceEquals(there, Absent) ? Given(1) : there;
                case "IFERROR":
                    return Given(0) is var whole and not Missing ? whole : Given(1);
                case "ISBLANK":
                    return Given(0) is null;
                case "ISERROR":
                    return Given(0) is Missing;
                case "ISNA":
                    return ReferenceEquals(Given(0), Absent);
                case "ISERR":
                    return ReferenceEquals(Given(0), Bad);
                case "ISREF":
                    return call.Arguments is [Reference];
                case "ISLOGICAL":
                    return Given(0) is bool;
                case "ISNUMBER":
                    return IsNumber(Given(0));
                case "ISTEXT":
                    return Given(0) is string;
                case "ISNONTEXT":
                    return Given(0) is not string;
                case "NOT":
                    return Truth(Given(0)) is { } holds ? !holds : Absent;
                case "AND" or "OR" or "XOR":
                    return Together(call.Name, count, Given);
                case "COUNT":
                    return (decimal)All(count, Given).Count(IsNumber);
                case "COUNTA":
                    return (decimal)All(count, Given).Count(v => v is not null);
                case "COUNTBLANK":
                    return (decimal)All(count, Given).Count(v => v is null or "");
                case "LEN":
                    var whose = Given(0);
                    return whose is Missing || count == 0 ? whose : (decimal)(Text(whose, call.Arguments[0] is Reference) ?? "").Length;
                case "CHOOSE":
                    return Number(Given(0)) is decimal or double && Real(Number(Given(0))!) is >= 1 and < 256 and var place && (int)place < count ? Given((int)place) : Bad;
            }
            var values = new object?[count];
            for (var i = 0; i < count; i++)
            {
                values[i] = Given(i);
                if (values[i] is null or Missing)
                    return values[i] ?? Absent;
            }
            return Known(call, values);
        }

        /// <summary>Whether a value counts as true; null for one that says neither: a text, none at all.</summary>
        static bool? Truth(object? value) => value switch { bool logical => logical, decimal exact => exact != 0, double real => real != 0, _ => null };

        static object Together(string name, int count, Func<int, object?> given)
        {
            var (any, all, odd, unknown) = (false, true, false, false);
            for (var i = 0; i < count; i++)
            {
                if (Truth(given(i)) is not { } truth)
                {
                    unknown = true;
                    continue;
                }
                any |= truth;
                all &= truth;
                odd ^= truth;
            }
            // One true value is enough for OR, whatever the others are, and one that is not for AND.
            return unknown && !(name == "OR" && any || name == "AND" && !all) ? Absent : name switch { "AND" => all, "OR" => any, _ => odd };
        }

        /// <summary>The values of all parameters, those of a list one by one.</summary>
        static IEnumerable<object?> All(int count, Func<int, object?> given) => Enumerable.Range(0, count).SelectMany(i => given(i) is object?[] several ? several : [given(i)]);

        /// <summary>A function whose values are all there.</summary>
        object? Known(Call call, object?[] values)
        {
            var count = values.Length;
            bool Own(int i) => call.Arguments[i] is Reference;
            string? Words(int i) => i < count ? Text(values[i], Own(i)) : null;
            double? Real(int i) => i < count && Number(values[i]) is decimal or double && Number(values[i]) is { } number ? OdfReportFormula.Real(number) : null;
            int? Whole(int i) => Real(i) is >= -2e9 and <= 2e9 and var number ? (int)Math.Floor(number) : null;
            object Of(Func<double, double> function) => Real(0) is { } x ? Bounded(function(x)) : Bad;
            DateTime? Moment(int i) => i < count ? Day(values[i]) : null;
            TimeSpan? Time(int i) => i < count ? values[i] is TimeSpan time ? time : values[i] is string text ? TimeSpan.TryParseExact(text.Trim(), ["h\\:mm", "h\\:mm\\:ss", "hh\\:mm", "hh\\:mm\\:ss"], CultureInfo.InvariantCulture, out var read) ? read : Moment(i)?.TimeOfDay : Moment(i)?.TimeOfDay : null;
            switch (call.Name)
            {
                case "SUM" or "SUMA" or "AVERAGE" or "AVERAGEA" or "MAX" or "MAXA" or "MIN" or "MINA" or "VAR" or "VARA" or "VARP" or "VARPA" or "STDEV" or "STDEVP":
                    return Gathered(call.Name, [.. All(count, i => values[i])]);
                case "ABS":
                    return Number(values[0]) switch { decimal exact => Math.Abs(exact), double real => Math.Abs(real), _ => Bad };
                case "ACOS":
                    return Of(Math.Acos);
                case "ACOSH":
                    return Of(Math.Acosh);
                case "ASIN":
                    return Of(Math.Asin);
                case "ATAN":
                    return Of(Math.Atan);
                case "ATAN2":
                    // The standard names the way across first.
                    return Real(0) is { } across && Real(1) is { } up ? across == 0 && up == 0 ? Bad : Math.Atan2(up, across) : Bad;
                case "COS":
                    return Of(Math.Cos);
                case "SIN":
                    return Of(Math.Sin);
                case "TAN":
                    return Of(Math.Tan);
                case "EXP":
                    return Of(Math.Exp);
                case "LN":
                    return Of(Math.Log);
                case "LOG":
                    return Real(0) is { } of ? Bounded(count > 1 ? Real(1) is { } root ? Math.Log(of, root) : double.NaN : Math.Log10(of)) : Bad;
                case "LOG10":
                    return Of(Math.Log10);
                case "SQRT":
                    return Of(Math.Sqrt);
                case "POWER":
                    return count > 1 ? Worked("^", values[0], values[1]) : Bad;
                case "INT":
                    return Number(values[0]) switch { decimal exact => decimal.Floor(exact), double real => Math.Floor(real), _ => Bad };
                case "SIGN":
                    return Real(0) is { } signed ? (decimal)Math.Sign(signed) : Bad;
                case "EVEN" or "ODD":
                    // The next whole number of the kind away from zero.
                    if (Real(0) is not { } near || Math.Abs(near) > 1e15)
                        return Bad;
                    var up2 = Math.Ceiling(Math.Abs(near));
                    if (up2 % 2 != (call.Name == "ODD" ? 1 : 0))
                        up2++;
                    return (decimal)(near < 0 ? -up2 : up2);
                case "MOD":
                    if (count < 2 || Number(values[0]) is not (decimal or double) || Number(values[1]) is not (decimal or double) || Real(1) == 0)
                        return Bad;
                    if (Number(values[0]) is decimal part && Number(values[1]) is decimal by && Math.Abs(part / by) < 1e27m)
                        return part - by * decimal.Floor(part / by);
                    return Bounded(Real(0)!.Value - Real(1)!.Value * Math.Floor(Real(0)!.Value / Real(1)!.Value));
                case "ROUND" or "ROUNDUP" or "ROUNDDOWN" or "TRUNC":
                    if (Number(values[0]) is not { } rounded || (count > 1 ? Whole(1) : 0) is not (>= -15 and <= 15 and var places))
                        return Bad;
                    if (Math.Abs(OdfReportFormula.Real(rounded)) is > 7e12)
                        return rounded;
                    var (exactly, power) = (rounded is decimal own ? own : (decimal)(double)rounded, 1m);
                    for (var i = 0; i < Math.Abs(places); i++)
                        power *= 10;
                    var (scaled, back) = places < 0 ? (exactly / power, power) : (exactly * power, 1 / power);
                    return (call.Name switch { "ROUND" => Math.Round(scaled, MidpointRounding.AwayFromZero), "ROUNDUP" => scaled < 0 ? decimal.Floor(scaled) : decimal.Ceiling(scaled), _ => decimal.Truncate(scaled) }) * back;
                case "ISEVEN" or "ISODD":
                    return Real(0) is { } tested && Math.Abs(tested) < 1e15 ? Math.Truncate(Math.Abs(tested)) % 2 == (call.Name == "ISODD" ? 1 : 0) : Bad;
                case "INDEX":
                    return values[0] is object?[] list ? (Whole(count > 2 ? 2 : 1) ?? 0) is >= 1 and var at && at <= list.Length ? list[at - 1] ?? Absent : Bad : values[0];
                case "CSVTEXT":
                    return string.Join(count > 2 ? Words(2) : ",", All(1, i => values[i]).Select(v => Text(v, true)));
                case "CONCATENATE":
                    return string.Concat(Enumerable.Range(0, count).Select(Words));
                case "EXACT":
                    return count > 1 ? string.Equals(Words(0), Words(1), StringComparison.Ordinal) : Bad;
                case "FIND":
                    var from = count > 2 ? Whole(2) ?? 0 : 1;
                    return Words(0) is { } sought && Words(1) is { } within && from >= 1 && from <= within.Length + 1 && within.IndexOf(sought, from - 1, StringComparison.Ordinal) is >= 0 and var found ? (decimal)(found + 1) : Bad;
                case "LEFT" or "RIGHT":
                    if (Words(0) is not { } whole2 || (count > 1 ? Whole(1) : 1) is not (>= 0 and var most))
                        return Bad;
                    most = Math.Min(most, whole2.Length);
                    return call.Name == "LEFT" ? whole2[..most] : whole2[(whole2.Length - most)..];
                case "MID":
                    return Words(0) is { } middle && Whole(1) is >= 1 and var first && Whole(2) is >= 0 and var long2 && first <= middle.Length ? middle.Substring(first - 1, Math.Min(long2, middle.Length - first + 1)) : Bad;
                case "REPLACE":
                    if (Words(0) is not { } changed || Whole(1) is not (>= 1 and var begin) || Whole(2) is not (>= 0 and var gone) || Words(3) is not { } put)
                        return Bad;
                    begin = Math.Min(begin - 1, changed.Length);
                    return changed[..begin] + put + changed[Math.Min(changed.Length, begin + Math.Min(gone, changed.Length))..];
                case "REPT":
                    return Words(0) is { } again && Whole(1) is >= 0 and var times && (long)times * again.Length <= 1 << 20 ? new StringBuilder().Insert(0, again, times).ToString() : Bad;
                case "SUBSTITUTE":
                    return Words(0) is { } base_ && Words(1) is { } old && Words(2) is { } fresh ? count > 3 && Whole(3) is { } which ? Substituted(base_, old, fresh, which) : old.Length == 0 ? base_ : base_.Replace(old, fresh, StringComparison.Ordinal) : Bad;
                case "LOWER":
                    return Words(0)?.ToLowerInvariant() ?? (object)Bad;
                case "UPPER":
                    return Words(0)?.ToUpperInvariant() ?? (object)Bad;
                case "TRIM":
                    return Words(0) is { } wide ? string.Join(' ', wide.Split(' ', StringSplitOptions.RemoveEmptyEntries)) : Bad;
                case "T":
                    return values[0] is string ? values[0] : Bad;
                case "TEXT":
                    return Words(0) ?? (object)Bad;
                case "VALUE":
                    return values[0] is not string digits ? Number(values[0]) : decimal.TryParse(digits.Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? number : Bad;
                case "UNICHAR" or "CHAR":
                    return Whole(0) is > 0 and < 0x110000 and var letter && letter is not (>= 0xD800 and < 0xE000) ? char.ConvertFromUtf32(letter) : Bad;
                case "UNICODE" or "CODE":
                    return Words(0) is { Length: > 0 } letters ? (decimal)(char.IsSurrogatePair(letters, 0) || !char.IsSurrogate(letters[0]) ? char.ConvertToUtf32(letters, 0) : letters[0]) : Bad;
                case "URLENCODE":
                    return Words(0) is { } address ? Encoded(address, Words(1)) : Bad;
                case "MESSAGE":
                    return Words(0) is { } pattern ? Message(pattern, values) : Bad;
                case "DATE":
                    return Whole(0) is >= 1 and <= 9999 and var year && Whole(1) is >= -100_000 and <= 100_000 and var month && Whole(2) is >= -1_000_000 and <= 1_000_000 and var day ? Made(year, month, day) : Bad;
                case "DATEVALUE":
                    return Moment(0)?.Date ?? (object)Bad;
                case "PARSEDATE":
                    return Words(0) is { } said && Words(1) is { Length: > 0 } form ? Parsed(said, form) : Bad;
                case "TIME":
                    return Real(0) is { } h && Real(1) is { } m && Real(2) is { } s && Math.Abs(h * 3600 + m * 60 + s) < 1e12 && (h * 3600 + m * 60 + s) % 86_400 is var seconds ? TimeSpan.FromSeconds(seconds < 0 ? seconds + 86_400 : seconds) : Bad;
                case "TIMEVALUE":
                    return Time(0) ?? (object)Bad;
                case "YEAR":
                    return (decimal?)Moment(0)?.Year ?? (object)Bad;
                case "MONTH":
                    return (decimal?)Moment(0)?.Month ?? (object)Bad;
                case "DAY":
                    return (decimal?)Moment(0)?.Day ?? (object)Bad;
                case "HOUR":
                    return (decimal?)Time(0)?.Hours ?? (object)Bad;
                case "MINUTE":
                    return (decimal?)Time(0)?.Minutes ?? (object)Bad;
                case "SECOND":
                    return (decimal?)Time(0)?.Seconds ?? (object)Bad;
                case "WEEKDAY":
                    var kind = count > 1 ? Whole(1) : 1;
                    return Moment(0) is { } weekday && kind is 1 or 2 or 3 && (int)Moment(0)!.Value.DayOfWeek is var sunday ? (decimal)(kind == 1 ? sunday + 1 : (sunday + 6) % 7 + (kind == 2 ? 1 : 0)) : Bad;
                case "DAYS":
                    // From the first to the second, the other way round than the standard has it (measured).
                    return Moment(0) is { } start && Moment(1) is { } end ? (decimal)(end.Date - start.Date).Days : Bad;
                case "DATEDIF":
                    return Moment(0) is { } early && Moment(1) is { } late && Words(2) is { } unit ? Apart(early.Date, late.Date, unit.ToLowerInvariant()) : Bad;
                default:
                    return Bad;
            }
        }

        /// <summary>What a function makes of many numbers; texts among them count nothing.</summary>
        object Gathered(string name, List<object?> values)
        {
            var numbers = new List<object>();
            foreach (var value in values)
            {
                if (value is null or Missing)
                    return value ?? Absent;
                if (Number(value) is { } number and (decimal or double))
                    numbers.Add(number);
            }
            if (numbers.Count == 0)
                return Bad;
            object? sum = 0m;
            foreach (var number in numbers)
                sum = Worked("+", sum, number);
            switch (name)
            {
                case "SUM" or "SUMA":
                    return sum ?? Bad;
                case "AVERAGE" or "AVERAGEA":
                    return Worked("/", sum, (decimal)numbers.Count) ?? Bad;
                case "MAX" or "MAXA" or "MIN" or "MINA":
                    // Days stay days: the value itself is given.
                    var best = values[0]!;
                    foreach (var value in values.Skip(1))
                    {
                        if (Compared(Number(value)!, Number(best)!) * (name[1] == 'A' ? 1 : -1) > 0)
                            best = value!;
                    }
                    return best;
                default:
                    var whole = name.EndsWith('P') || name.EndsWith("PA", StringComparison.Ordinal);
                    if (numbers.Count < (whole ? 1 : 2))
                        return Bad;
                    var middle = numbers.Average(Real);
                    var spread = numbers.Sum(n => (Real(n) - middle) * (Real(n) - middle)) / (whole ? numbers.Count : numbers.Count - 1);
                    return Bounded(name.StartsWith("STDEV", StringComparison.Ordinal) ? Math.Sqrt(spread) : spread);
            }
        }

        static string Substituted(string text, string old, string fresh, int which)
        {
            var at = -1;
            for (var i = 0; i < which && old.Length > 0; i++)
            {
                at = text.IndexOf(old, at + 1, StringComparison.Ordinal);
                if (at < 0)
                    return text;
            }
            return at < 0 ? text : text[..at] + fresh + text[(at + old.Length)..];
        }

        static string Encoded(string address, string? encoding)
        {
            var made = new StringBuilder();
            foreach (var c in encoding?.Equals("UTF-8", StringComparison.OrdinalIgnoreCase) == true ? Encoding.UTF8.GetBytes(address) : Encoding.Latin1.GetBytes(address))
            {
                if (char.IsAsciiLetterOrDigit((char)c) || c is (byte)'-' or (byte)'_' or (byte)'.' or (byte)'~' or (byte)'*' or (byte)'!' or (byte)'\'' or (byte)'(' or (byte)')')
                    made.Append((char)c);
                else
                    made.Append('%').Append(c.ToString("X2", CultureInfo.InvariantCulture));
            }
            return made.ToString();
        }

        /// <summary>A text with places for values, {0} the first; what stands between single quotation marks stands as it is.</summary>
        string Message(string pattern, object?[] values)
        {
            var (made, quoted) = (new StringBuilder(), false);
            for (var i = 0; i < pattern.Length; i++)
            {
                if (pattern[i] == '\'')
                {
                    if (i + 1 < pattern.Length && pattern[i + 1] == '\'')
                        made.Append(pattern[i++]);
                    else
                        quoted = !quoted;
                }
                else if (pattern[i] == '{' && !quoted && pattern.IndexOf('}', i) is > 0 and var end && int.TryParse(pattern.AsSpan(i + 1, end - i - 1).ToString().Split(',')[0].Trim(), NumberStyles.None, CultureInfo.InvariantCulture, out var place))
                {
                    if (place + 1 < values.Length)
                    {
                        made.Append(values[place + 1] switch
                        {
                            decimal or double => OdfReportValues.Shown(values[place + 1]!, Real(values[place + 1]!) % 1 == 0 ? "#,##0" : "#,##0.###", state.Culture), DateTime moment => Short(moment),
                            var other => Text(other, true),
                        });
                    }
                    else
                        made.Append(pattern, i, end - i + 1);
                    i = end;
                }
                else
                    made.Append(pattern[i]);
            }
            return made.ToString();
        }

        /// <summary>A day with its time as short as the language writes them, "07.02.20, 00:00" and "2/7/20, 12:00 AM": what a place of such a text shows of it (measured).</summary>
        string Short(DateTime moment) => OdfReportValues.Shown(moment, state.Culture.Words.BuiltIn[14].Replace("yyyy", "yy", StringComparison.Ordinal), state.Culture)
            + ", " + OdfReportValues.Shown(moment.TimeOfDay, state.Culture.Words.ShortTime, state.Culture);

        static object Made(int year, int month, int day)
        {
            try
            {
                return new DateTime(year, 1, 1).AddMonths(month - 1).AddDays(day - 1);
            }
            catch (ArgumentOutOfRangeException)
            {
                return Bad;
            }
        }

        /// <summary>A day written in a form that says so in the letters of Java: like those of .NET but for the week's days and halves of the day.</summary>
        object Parsed(string text, string form)
        {
            var own = new StringBuilder();
            var quoted = false;
            foreach (var c in form)
            {
                quoted ^= c == '\'';
                own.Append(quoted ? c : c switch { 'E' => 'd', 'a' => 't', 'S' => 'f', _ => c });
            }
            CultureInfo language;
            try
            {
                language = CultureInfo.GetCultureInfo(state.Culture.RegionName);
            }
            catch (CultureNotFoundException)
            {
                language = CultureInfo.InvariantCulture;
            }
            try
            {
                return DateTime.TryParseExact(text, (own.Length == 1 ? "%" : "") + own, language, DateTimeStyles.None, out var day) || DateTime.TryParseExact(text, own.ToString(), CultureInfo.InvariantCulture, DateTimeStyles.None, out day) ? day : Bad;
            }
            catch (FormatException)
            {
                return Bad;
            }
        }

        /// <summary>How far two days are apart, in whole years, months or days, or in what is left beside them.</summary>
        static object Apart(DateTime from, DateTime to, string unit)
        {
            if (to < from)
                (from, to) = (to, from);
            var months = (to.Year - from.Year) * 12 + to.Month - from.Month - (to.Day < from.Day ? 1 : 0);
            return unit switch
            {
                "y" => (decimal)(months / 12), "m" => (decimal)months, "d" => (decimal)(to - from).Days, "ym" => (decimal)(months % 12),
                "md" => (decimal)(to - from.AddMonths(months)).Days, "yd" => (decimal)(to - from.AddYears(months / 12)).Days, _ => Bad,
            };
        }
    }
}
