using System.Globalization;
using FreeSlate.Xlsx.Formats;

namespace FreeSlate.Xlsx.Editing;

/// <summary>
/// The cells of one line of a fill's source (a column where it goes down or up, a row where it goes sideways) and how
/// the cells filled go on from them, as Excel 16 does it (measured, tests/corpus/xlsx/questions/fill). Cells of one kind
/// beside each other are one run that goes on by itself, blank cells between them counting for nothing: 1, a, 2 goes on
/// as 2, a, 3. A run is
/// <list type="bullet">
/// <item>numbers: on along the line that fits them best (1, 3, 4 gives 5.6667, 7.1667), one alone by 1, but copied
/// where there are only numbers alone in their lines;</item>
/// <item>dates: by months where all have the same day or are all their month's last, else by the days between them, one
/// alone by a day; dates not evenly spaced are repeated;</item>
/// <item>times: by the time between them, one alone by an hour;</item>
/// <item>texts with a number at their end or front that are alike but for it (Item 1, 3 Items): by the difference,
/// one alone by 1, without a sign, as wide as the widest that begins with a zero; quarters go round after the
/// fourth;</item>
/// <item>words of a list (days, months, the workbook's own lists), round and round, in the letters of the first.</item>
/// </list>
/// Everything else is repeated.
/// </summary>
sealed class FillLine
{
    /// <summary>A cell of the line: what it holds, as far as a fill looks at it; of a date whether its format shows the time of the day.</summary>
    public readonly record struct Item(ItemKind Kind, double Number = 0, string Text = "", bool Clock = false);

    public enum ItemKind { Blank, Number, Date, Time, Text, Other }

    readonly Run?[] runs;
    readonly int[] places;

    FillLine(int count) => (runs, places) = (new Run?[count], new int[count]);

    /// <summary>What the cell a number of whole sources further on (before it: a number below zero) gets for one of the source: a number, a text, or null to repeat it.</summary>
    public object? At(int place, long block) => runs[place] is { } run ? run.At(places[place] + block * run.Count) : null;

    /// <summary>Whether some cell of the line goes on otherwise than by being repeated.</summary>
    public bool Any => runs.Any(r => r != null);

    /// <param name="alone">Whether the lines filled are numbers alone.</param>
    public static FillLine Of(IReadOnlyList<Item> items, FillKind kind, Workbook book, bool alone)
    {
        var line = new FillLine(items.Count);
        if (kind is FillKind.Copy or FillKind.Formats)
            return line;
        List<int> run = [];
        TextNumber? number = null;
        List<string[]> lists = [];
        for (var i = 0; i < items.Count; i++)
        {
            var item = items[i];
            if (item.Kind == ItemKind.Blank)
                continue;
            if (run.Count > 0 && items[run[0]].Kind == item.Kind)
            {
                if (item.Kind != ItemKind.Text)
                {
                    run.Add(i);
                    continue;
                }
                if (lists.Count > 0)
                {
                    // Words go together as long as one list has them all (Mai and Jun are of the short months, Mai alone of the long).
                    if (lists.Where(l => CustomLists.Place(l, item.Text) >= 0).ToList() is { Count: > 0 } common)
                    {
                        lists = common;
                        run.Add(i);
                        continue;
                    }
                }
                else if (number != null && TextNumber.Read(item.Text, book.Culture) is { } next && next.Alike(number))
                {
                    run.Add(i);
                    continue;
                }
            }
            End();
            run = [i];
            if (item.Kind == ItemKind.Text)
            {
                lists = CustomLists.Of(book).Where(l => CustomLists.Place(l, item.Text) >= 0).ToList();
                number = lists.Count > 0 ? null : TextNumber.Read(item.Text, book.Culture);
            }
        }
        End();
        return line;

        void End()
        {
            if (run.Count == 0)
                return;
            var values = run.Select(i => items[i]).ToList();
            Run? made = values[0].Kind switch
            {
                ItemKind.Number => Numbers([.. values.Select(v => v.Number)], kind, alone),
                ItemKind.Date => Dates([.. values.Select(v => v.Number)], kind, [.. values.Select(v => v.Clock)], book.Date1904),
                ItemKind.Time => Times([.. values.Select(v => v.Number)], kind),
                ItemKind.Text when kind is not (FillKind.Automatic or FillKind.Series or FillKind.Values) => null,
                ItemKind.Text when lists.Count > 0 => Words([.. values.Select(v => v.Text)], lists[^1]),
                ItemKind.Text when number != null => TextNumbers([.. values.Select(v => TextNumber.Read(v.Text, book.Culture)!)]),
                _ => null,
            };
            if (made != null)
            {
                made.Count = run.Count;
                for (var i = 0; i < run.Count; i++)
                    (line.runs[run[i]], line.places[run[i]]) = (made, i);
            }
            run = [];
            (number, lists) = (null, []);
        }
    }

    /// <summary>Cells that go on together; the first is at 0.</summary>
    abstract class Run
    {
        public int Count;
        public abstract object? At(long index);
    }

    sealed class Made(Func<long, object?> at) : Run
    {
        public override object? At(long index) => at(index);
    }

    /// <summary>A number as Excel's fill leaves it: of 15 digits (measured: 0.1, 0.2 goes on as 0.3).</summary>
    static double Rounded(double value) =>
        double.IsFinite(value) ? double.Parse(value.ToString("E14", CultureInfo.InvariantCulture), CultureInfo.InvariantCulture) : 0;

    static Run? Numbers(double[] values, FillKind kind, bool alone)
    {
        if (kind is FillKind.Days or FillKind.Weekdays or FillKind.Months or FillKind.Years)
            return null;
        if (values.Length == 1)
        {
            if (kind == FillKind.Growth || alone && kind is (FillKind.Automatic or FillKind.Values))
                return null;
            return new Made(i => Rounded(values[0] + i));
        }
        double[] x = [.. Enumerable.Range(0, values.Length)];
        if (kind == FillKind.Growth)
        {
            // Excel gives zeros where a value has no logarithm.
            if (values.Any(v => v <= 0))
                return new Made(_ => 0.0);
            // The line through the logarithms by plain sums about their means (measured: 2, 3 goes on as 4.5, 6.75).
            double[] logs = [.. values.Select(v => Math.Log(v))];
            var (middle, mean) = (x.Average(), logs.Average());
            var slope = x.Zip(logs, (a, b) => (a - middle) * (b - mean)).Sum() / x.Sum(a => (a - middle) * (a - middle));
            var (first, factor) = (Math.Exp(mean - slope * middle), Math.Exp(slope));
            return new Made(i => Rounded(first * Math.Pow(factor, i)));
        }
        if (values.Length == 2)
            return new Made(i => Rounded(values[0] + i * (values[1] - values[0])));
        var fit = Calc.LeastSquares.Fit(values, [x], constant: true, statistics: false);
        return new Made(i => Rounded(fit.Intercept + fit.Slopes[0] * i));
    }

    /// <summary>The step of values evenly spaced; null for others.</summary>
    static double? Even(double[] values)
    {
        var step = values[1] - values[0];
        for (var i = 2; i < values.Length; i++)
        {
            if (Math.Abs(values[i] - values[i - 1] - step) > 1e-9)
                return null;
        }
        return step;
    }

    static Run? Times(double[] values, FillKind kind)
    {
        if (kind is not (FillKind.Automatic or FillKind.Series or FillKind.Values))
            return null;
        if (values.Length == 1)
            return new Made(i => Rounded(Day(values[0] + i / 24.0)));
        if (Even(values) is not { } step)
            return null;
        // Whole days between two times count for nothing (measured: 12:00 and 12:00 a day later go on as 12:00).
        step -= Math.Truncate(step);
        return new Made(i => Rounded(Day(values[0] + i * step)));

        // A time before midnight of the first day is one of the day before.
        static double Day(double time) => time < 0 ? time - Math.Floor(time) : time;
    }

    /// <param name="clocks">Whether the format of each shows the time of the day: a date without it counts by its day alone.</param>
    static Run? Dates(double[] values, FillKind kind, bool[] clocks, bool date1904)
    {
        const int Last = 2958465;
        if (kind is FillKind.Linear or FillKind.Growth || values.Any(v => v < 0 || v > Last + 1))
            return null;
        int[] days = [.. values.Select(v => (int)Math.Floor(v))];
        var n = values.Length;
        if (n == 1)
        {
            return kind switch
            {
                FillKind.Weekdays => new Made(i => (double)Bound(Workday(days[0], i, date1904))),
                FillKind.Months => new Made(i => (double)Months(days[0], i, date1904)),
                FillKind.Years => new Made(i => (double)Months(days[0], 12 * i, date1904)),
                FillKind.Days => new Made(i => (double)Bound(days[0] + i)),
                _ => new Made(i => Bounded((clocks[0] ? values[0] : days[0]) + i, values[0])),
            };
        }
        // The months between dates of the same day of the month, or all the last of theirs.
        var dates = days.Select(d => DateSerial.ToDate(d, date1904)).ToArray();
        var ends = dates.All(d => d.Day == DateSerial.DaysInMonth(d.Year, d.Month, date1904));
        double? months = ends || dates.All(d => d.Day == dates[0].Day) ? Even([.. dates.Select(d => (double)(d.Year * 12 + d.Month))]) : null;
        if (months == 0)
            months = null;
        // By days, and by the hour where all the dates show it (measured: 6:00 and 12:00 of a day go on with 18:00).
        var step = months != null ? null : clocks.All(c => c) ? Even(values) : Even([.. days.Select(d => (double)d)]);
        if (months == null && step == null)
            return null;
        // The time of the day goes on as it is where some of the dates show theirs (measured: that of the last which does).
        var clock = Array.LastIndexOf(clocks, true);
        var fraction = clock < 0 ? 0 : values[clock] - days[clock];
        var end = days[^1] + fraction;
        switch (kind)
        {
            case FillKind.Automatic or FillKind.Series or FillKind.Values when months is { } by:
                return new Made(i => Rounded(Months(days[^1], (long)by * (i - n + 1), date1904, ends) + fraction));
            case FillKind.Automatic or FillKind.Series or FillKind.Values:
                return new Made(i => Bounded(end + step!.Value * (i - n + 1), end));
            case FillKind.Days:
                {
                    if (Even([.. days.Select(d => (double)d)]) is not { } apart)
                        return null;
                    return new Made(i => (double)Bound(days[^1] + (long)apart * (i - n + 1)));
                }
            case FillKind.Months when months is { } by:
                return new Made(i => (double)Months(days[^1], (long)by * (i - n + 1), date1904, ends));
            case FillKind.Years when months is { } by && by % 12 == 0:
                return new Made(i => (double)Months(days[^1], (long)by * (i - n + 1), date1904, ends));
            case FillKind.Weekdays when step == 0:
                return null;
            case FillKind.Weekdays when step is 1 or -1:
                return new Made(i => (double)Bound(Workday(days[0], (long)step.Value * i, date1904)));
            case FillKind.Weekdays when step is { } small && Math.Abs(small) <= 7:
                // Dates further apart come again a week later, a month later beyond that; a weekend gives its Friday.
                return new Made(i => (double)Friday(Bound(days[Place(i, n)] + 7 * Block(i, n)), date1904));
            case FillKind.Weekdays when months is { } by:
                return new Made(i => (double)Friday(Months(days[^1], (long)by * (i - n + 1), date1904, ends), date1904));
            case FillKind.Weekdays:
                return new Made(i => (double)Friday(Months(days[Place(i, n)], Block(i, n), date1904), date1904));
            case FillKind.Months:
                return new Made(i => (double)Months(days[Place(i, n)], Block(i, n), date1904));
            default:
                return new Made(i => (double)Months(days[Place(i, n)], 12 * Block(i, n), date1904));
        }

        static int Place(long index, int count) => (int)(((index % count) + count) % count);
        static long Block(long index, int count) => (index - Place(index, count)) / count;
        static int Bound(long day) => (int)Math.Clamp(day, 0, Last);
        // Beyond the last day the date stays.
        static double Bounded(double value, double stay) => value is >= 0 and < Last + 1 ? Rounded(value) : value < 0 ? 0 : Math.Min(Math.Max(stay, 0), Last);

        static int Friday(int day, bool date1904) => DateSerial.DayOfWeek(day, date1904) switch { 6 => day - 1, 0 => day - 2, _ => day };
    }

    /// <summary>A date some months on: the same day or the month's last where it has none; the last day of its month gives last days.</summary>
    static int Months(int day, long months, bool date1904, bool? ends = null)
    {
        var (year, month, date) = DateSerial.ToDate(day, date1904);
        var last = ends ?? date == DateSerial.DaysInMonth(year, month, date1904);
        var at = year * 12L + month - 1 + months;
        var (toYear, toMonth) = (Math.DivRem(at, 12, out var rest), (int)rest + 1);
        if (toYear > 9999)
            return 2958465;
        if (toYear < 1900)
            return 0;
        var days = DateSerial.DaysInMonth((int)toYear, toMonth, date1904);
        return DateSerial.FromDate((int)toYear, toMonth, last || date > days ? days : date, date1904) ?? day;
    }

    /// <summary>The working day so many after a day (before it: a count below zero); a weekend counts as its Friday, going back as its Monday.</summary>
    internal static long Workday(long day, long count, bool date1904)
    {
        if (count == 0)
            return day;
        // Monday is 0.
        var weekday = (DateSerial.DayOfWeek((int)day, date1904) + 6) % 7;
        if (weekday > 4)
        {
            day += count > 0 ? 4 - weekday : 7 - weekday;
            weekday = count > 0 ? 4 : 0;
        }
        var at = weekday + count;
        var weeks = Math.DivRem(at, 5, out var rest);
        if (rest < 0)
            (weeks, rest) = (weeks - 1, rest + 5);
        return day - weekday + weeks * 7 + rest;
    }

    /// <summary>A date of a series: so many steps of days, working days, months or years after the first; null beyond the calendar.</summary>
    internal static double? Date(double first, FillKind kind, int index, double step, bool date1904)
    {
        if (first is < 0 or >= 2958466)
            return null;
        var (day, by) = ((int)Math.Floor(first), (long)Math.Truncate(step * index));
        var date = kind switch
        {
            FillKind.Weekdays => Workday(day, by, date1904),
            FillKind.Months => Months(day, by, date1904, false),
            FillKind.Years => Months(day, 12 * by, date1904, false),
            _ => day + by,
        };
        return date is < 0 or > 2958465 ? null : date;
    }

    static Run? Words(string[] words, string[] list)
    {
        int[] at = [.. words.Select(w => CustomLists.Place(list, w))];
        var length = list.Length;
        var step = 1;
        if (at.Length > 1)
        {
            step = Apart(1);
            for (var i = 2; i < at.Length; i++)
            {
                if (Apart(i) != step)
                    return null;
            }
        }
        var first = words[0];
        var upper = first.Length > 1 && char.IsUpper(first[0]) && char.IsUpper(first[1]);
        var lower = first.Length > 0 && char.IsLower(first[0]);
        return new Made(i =>
        {
            var word = list[(int)(((at[0] + step * i) % length + length) % length)];
            return upper ? word.ToUpperInvariant() : lower ? word.ToLowerInvariant() : word;
        });

        int Apart(int i) => ((at[i] - at[i - 1]) % length + length) % length;
    }

    static Run? TextNumbers(TextNumber[] numbers)
    {
        var first = numbers[0];
        var step = 1L;
        // Quarters go round (measured: Q3 goes on with Q4, Q1; Q5 with Q6).
        var round = first.Quarter && numbers.All(n => n.Digits == 1 && n.Value is >= 1 and <= 4) ? 4 : 0;
        if (numbers.Length > 1)
        {
            step = numbers[1].Value - numbers[0].Value;
            for (var i = 2; i < numbers.Length; i++)
            {
                var apart = numbers[i].Value - numbers[i - 1].Value;
                if (apart != step && (round == 0 || (apart - step) % round != 0))
                    return null;
            }
        }
        var width = numbers.Max(n => n.Zeros ? n.Digits : 0);
        return new Made(i =>
        {
            var value = first.Value + step * i;
            if (round > 0)
                value = ((value - 1) % round + round) % round + 1;
            // Numbers without a sign, of 32 bits as Excel counts them.
            value = Math.Abs(value) & uint.MaxValue;
            return first.Write(value, width);
        });
    }
}

/// <summary>A text with a number at its front or end that a fill counts on.</summary>
/// <param name="Front">Whether the number stands at the front.</param>
/// <param name="Before">The text before the number.</param>
/// <param name="After">The text after it.</param>
sealed record TextNumber(bool Front, string Before, string After, long Value, int Digits, bool Zeros, bool Ordinal, bool Quarter)
{
    /// <summary>
    /// Finds the number (measured): at the front, after blanks alone, where a blank and more text follow it, or a
    /// point and a blank or nothing (1. Item); else at the end, blanks after it dropped. Of more than 32 bits it is none.
    /// In English the number at the front may be an ordinal (1st, 2nd).
    /// </summary>
    public static TextNumber? Read(string text, Culture culture)
    {
        var english = culture.Name.StartsWith("en", StringComparison.OrdinalIgnoreCase);
        var from = 0;
        while (from < text.Length && text[from] == ' ')
            from++;
        var to = from;
        while (to < text.Length && char.IsAsciiDigit(text[to]))
            to++;
        if (to > from)
        {
            var point = to < text.Length && text[to] == '.';
            var ordinal = english && to + 2 <= text.Length && Suffix(text[from..to]) is { } suffix && string.Compare(text, to, suffix, 0, 2, StringComparison.OrdinalIgnoreCase) == 0;
            var end = ordinal ? to + 2 : point ? to + 1 : to;
            if (end == text.Length ? point || ordinal : text[end] == ' ' && (point || ordinal || text.AsSpan(end).Trim(' ').Length > 0))
            {
                var after = text[(ordinal ? end : to)..];
                return Made(true, text[..from], text[from..to], after, ordinal, Quarters(after.Trim(' ', '.')));
            }
        }
        var trimmed = text.TrimEnd(' ');
        var start = trimmed.Length;
        while (start > 0 && char.IsAsciiDigit(trimmed[start - 1]))
            start--;
        return start == trimmed.Length ? null : Made(false, trimmed[..start], trimmed[start..], "", false, Quarters(trimmed[..start].Trim(' ')));

        bool Quarters(string word) => word.ToUpperInvariant() is "Q" || (english ? word.ToUpperInvariant() is "QTR" or "QUARTER" : culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase) && word.ToUpperInvariant() is "QUARTAL");

        static TextNumber? Made(bool front, string before, string digits, string after, bool ordinal, bool quarter) =>
            uint.TryParse(digits, NumberStyles.None, CultureInfo.InvariantCulture, out var value)
                ? new TextNumber(front, before, after, value, digits.Length, digits.Length > 1 && digits[0] == '0', ordinal, quarter) : null;
    }

    /// <summary>The letters of an English ordinal.</summary>
    static string Suffix(string digits) => digits.Length > 1 && digits[^2] == '1' ? "th" : digits[^1] switch { '1' => "st", '2' => "nd", '3' => "rd", _ => "th" };

    /// <summary>Whether two texts are alike but for their numbers.</summary>
    public bool Alike(TextNumber other) => Front == other.Front && Ordinal == other.Ordinal
        && string.Equals(Before, other.Before, StringComparison.OrdinalIgnoreCase) && string.Equals(After, other.After, StringComparison.OrdinalIgnoreCase);

    /// <summary>The text with another number, of so many digits at least.</summary>
    public string Write(long value, int width)
    {
        var digits = value.ToString(CultureInfo.InvariantCulture).PadLeft(width, '0');
        return Before + digits + (Ordinal ? Suffix(digits) : "") + After;
    }
}
