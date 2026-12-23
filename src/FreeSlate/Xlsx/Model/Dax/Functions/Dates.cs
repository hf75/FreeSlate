using System.Globalization;

namespace FreeSlate.Xlsx.Model.Dax;

// Dates and times as values, and tables of days (measured, tests/corpus/xlsx/questions/dax/24).
static partial class DaxFunctions
{
    static void AddDates(Dictionary<string, DaxFunction> all)
    {
        all.Plain("DATE", "i year, i month, i day", DaxType.Date, (a, _) => ModelValue.OfDate(Day(a[0].Whole, a[1].Whole, a[2].Whole)));
        all.Plain("TIME", "i hour, i minute, i second", DaxType.Date, (a, _) =>
        {
            var (hour, minute, second) = (a[0].Whole, a[1].Whole, a[2].Whole);
            if (Math.Max(Math.Max(Math.Abs(hour), Math.Abs(minute)), Math.Abs(second)) > 32767 || hour * 3600 + minute * 60 + second < 0)
                throw new DaxException(DaxError.Value, "TIME takes numbers up to 32767 that make a time from zero on.");
            return ModelValue.OfDate((hour * 3600 + minute * 60 + second) % 86400 / 86400.0);
        });
        all.Plain("NOW", "", DaxType.Date, (_, run) => ModelValue.OfDate(DaxDates.Number(run.Now)));
        all.Plain("TODAY", "", DaxType.Date, (_, run) => ModelValue.OfDate(DaxDates.Number(run.Now.Date)));
        all.Plain("UTCNOW", "", DaxType.Date, (_, run) => ModelValue.OfDate(DaxDates.Number(run.Now.ToUniversalTime())), true);
        all.Plain("UTCTODAY", "", DaxType.Date, (_, run) => ModelValue.OfDate(DaxDates.Number(run.Now.ToUniversalTime().Date)), true);

        Part("YEAR", (date, _) => date.Year);
        Part("QUARTER", (date, _) => (date.Month + 2) / 3, true);
        Part("MONTH", (date, _) => date.Month);
        Part("DAY", (date, _) => date.Day);
        Part("HOUR", (_, seconds) => seconds / 3600);
        Part("MINUTE", (_, seconds) => seconds / 60 % 60);
        Part("SECOND", (_, seconds) => seconds % 60);
        void Part(string name, Func<DateTime, int, int> of, bool newer = false) => all.Plain(name, "t date", DaxType.Whole, (a, _) =>
        {
            if (a[0].IsBlank)
                return default;
            var (date, seconds) = DaxDates.Begun(a[0].Number);
            return ModelValue.Of((long)of(date, seconds));
        }, newer);

        all.Plain("WEEKDAY", "t date, [i return_type]", DaxType.Whole, (a, _) =>
        {
            var kind = a.Length > 1 ? a[1].Whole : 1;
            if (kind is not (1 or 2 or 3 or >= 11 and <= 17))
                throw new DaxException(DaxError.Value, "WEEKDAY knows the kinds 1 to 3 and 11 to 17.");
            if (a[0].IsBlank)
                return default;
            var day = (int)DaxDates.Date(DaxDates.Nearest(a[0].Number)).DayOfWeek;
            // 2 and 11 begin with Monday, 12 with Tuesday and so on; 3 counts from 0 on Monday.
            return ModelValue.Of(kind switch { 1 or 17 => day + 1L, 3 => (day + 6) % 7, 2 => (day + 6) % 7 + 1, _ => (day - (kind - 10) + 14) % 7 + 1 });
        });
        all.Plain("WEEKNUM", "t date, [i return_type]", DaxType.Whole, (a, _) =>
        {
            var kind = a.Length > 1 ? a[1].Whole : 1;
            if (kind is not (1 or 2 or 21 or >= 11 and <= 17))
                throw new DaxException(DaxError.Value, "WEEKNUM knows the kinds 1, 2, 11 to 17 and 21.");
            if (a[0].IsBlank)
                return default;
            var date = DaxDates.Date(DaxDates.Nearest(a[0].Number));
            if (kind == 21)
                return ModelValue.Of((long)ISOWeek.GetWeekOfYear(date));
            // The week of 1 January is the first; the next one starts with the day of the kind.
            var start = kind switch { 1 or 17 => 0, 2 => 1, _ => (int)kind - 10 };
            var first = ((int)new DateTime(date.Year, 1, 1).DayOfWeek - start + 7) % 7;
            return ModelValue.Of((date.DayOfYear - 1 + first) / 7 + 1L);
        });
        all.Plain("EDATE", "t start_date, i months", DaxType.Date, (a, _) => a[0].IsBlank ? default
            : ModelValue.OfDate(DaxDates.Number(DaxDates.AddMonths(DaxDates.Date(a[0].Number), a[1].Whole))));
        all.Plain("EOMONTH", "t start_date, i months", DaxType.Date, (a, _) =>
        {
            if (a[0].IsBlank)
                return default;
            var date = DaxDates.Date(a[0].Number);
            return ModelValue.OfDate(DaxDates.Number(DaxDates.MonthEnd(DaxDates.AddMonths(new DateTime(date.Year, date.Month, 1), a[1].Whole))));
        });
        all.Plain("DATEVALUE", "s date_text", DaxType.Date, (a, run) => a[0].IsBlank ? default : ModelValue.OfDate(DaxDates.Day(Read(a[0].Text, run))));
        all.Plain("TIMEVALUE", "s time_text", DaxType.Date, (a, run) => a[0].IsBlank ? default : ModelValue.OfDate(DaxDates.Time(Read(a[0].Text, run))));
        static double Read(string text, Run run) =>
            DaxDates.TryRead(text, run.Culture, run.Now, out var days) ? days : throw new DaxException(DaxError.Value, $"The text \"{text}\" is no date or time.");

        all.Special("DATEDIFF", "t start_date, t end_date, a interval", (b, call) => new DateDifferenceNode(b.Scalar(call.Arguments[0]!, DaxType.Date), b.Scalar(call.Arguments[1]!, DaxType.Date),
            Interval(b, call, 2, "SECOND", "MINUTE", "HOUR", "DAY", "WEEK", "MONTH", "QUARTER", "YEAR")));
        // Days before March 1900 are counted otherwise in a worksheet; 400 years later the calendar is the same.
        all.Plain("YEARFRAC", "t start_date, t end_date, [i basis]", DaxType.Decimal, (a, run) =>
        {
            var (from, to) = (a[0].Number, a[1].Number);
            var later = Math.Min(from, to) < 61 ? 146097 : 0;
            return ModelValue.Of(run.Sheet("YEARFRAC", from + later, to + later, a.Length > 2 ? a[2].Whole : 0));
        });
        all.Special("NETWORKDAYS", "t start_date, t end_date, [a weekend], [a holidays]", (b, call) => new WorkdaysNode(b, call), true);

        all.Table("CALENDAR", "t start_date, t end_date", (b, call) => new CalendarNode(b.Scalar(call.Arguments[0]!, DaxType.Date), b.Scalar(call.Arguments[1]!, DaxType.Date), null));
        all.Table("CALENDARAUTO", "[i fiscal_year_end_month]", (b, call) => new CalendarNode(null, null, call.Arguments.Length > 0 ? b.Scalar(call.Arguments[0]!, DaxType.Whole) : null));
    }

    /// <summary>An interval of time written as a word: DAY, MONTH.</summary>
    public static string Interval(Binder binder, CallSyntax call, int place, params ReadOnlySpan<string> known)
    {
        var word = binder.Word(call.Arguments[place]);
        return word != null && known.Contains(word) ? word : throw Binder.Wrong($"{call.Name} needs {string.Join(", ", known.ToArray()[..^1])} or {known[^1]} here.", call.Arguments[place]!);
    }

    /// <summary>
    /// The day of a year, month and day; months and days beyond their ends count on. Years below 100 are those of the 20th century. The day 0 is
    /// refused although -1 is not, and so are 29 February 1900, which worksheets have, and what lies behind the year 9999 (measured).
    /// </summary>
    static double Day(long year, long month, long day)
    {
        if (year < 100)
            year += 1900;
        if (year is < 100 or > 9999 || Math.Abs(month) > 1_000_000 || Math.Abs(day) > 10_000_000 || day == 0 || (year, month, day) is (1900, 2, 29))
            throw new DaxException(DaxError.Value, "There is no such day.");
        var months = year * 12 + month - 1;
        if (months is < 100 * 12 or >= 10000 * 12)
            throw new DaxException(DaxError.Value, "There is no such day.");
        var days = DaxDates.Of((int)(months / 12), (int)(months % 12) + 1, 1) + day - 1;
        return days is >= DaxDates.First and <= DaxDates.Last ? days : throw new DaxException(DaxError.Value, "There is no such day.");
    }
}

/// <summary>DATEDIFF: how many borders of an interval lie between two moments; a week starts on Sunday.</summary>
sealed class DateDifferenceNode : ScalarNode
{
    readonly ScalarNode from, to;
    readonly string interval;

    public DateDifferenceNode(ScalarNode from, ScalarNode to, string interval) : base(DaxType.Whole) => (this.from, this.to, this.interval) = (Uses(from), Uses(to), interval);

    public override ModelValue Evaluate(Frame frame, FilterContext filters)
    {
        var (a, b) = (from.Evaluate(frame, filters), to.Evaluate(frame, filters));
        if (a.IsBlank || b.IsBlank)
            return default;
        // Not to be caught by IFERROR (measured); newer engines count backwards instead.
        if (a.Number > b.Number)
            throw Placed(new DaxException(DaxError.Meaning, "DATEDIFF needs the earlier date first."));
        return ModelValue.Of(Count(b.Number) - Count(a.Number));
    }

    long Count(double days)
    {
        var (date, seconds) = DaxDates.Begun(days);
        var day = (long)DaxDates.Number(date);
        return interval switch
        {
            "SECOND" => day * 86400 + seconds,
            "MINUTE" => day * 1440 + seconds / 60,
            "HOUR" => day * 24 + seconds / 3600,
            "DAY" => day,
            // Day 1 was a Sunday.
            "WEEK" => (day - 1 + 7_000_000) / 7,
            "MONTH" => date.Year * 12L + date.Month,
            "QUARTER" => date.Year * 4L + (date.Month - 1) / 3,
            _ => date.Year,
        };
    }
}

/// <summary>NETWORKDAYS: the days between two but for those of weekends and holidays. From the documentation of newer engines.</summary>
sealed class WorkdaysNode : ScalarNode
{
    readonly ScalarNode from, to;
    readonly ScalarNode? weekend;
    readonly TableNode? holidays;

    public WorkdaysNode(Binder binder, CallSyntax call) : base(DaxType.Whole)
    {
        from = Uses(binder.Scalar(call.Arguments[0]!, DaxType.Date));
        to = Uses(binder.Scalar(call.Arguments[1]!, DaxType.Date));
        weekend = Uses(call.Arguments.Length > 2 ? binder.Scalar(call.Arguments[2]!) : null);
        holidays = Uses(call.Arguments.Length > 3 ? binder.Table(call.Arguments[3]!) : null);
    }

    public override ModelValue Evaluate(Frame frame, FilterContext filters)
    {
        var (a, b) = (from.Evaluate(frame, filters), to.Evaluate(frame, filters));
        if (a.IsBlank || b.IsBlank)
            return default;
        var free = Weekend(weekend?.Evaluate(frame, filters) ?? default);
        var (first, last) = ((long)DaxDates.Day(a.Number), (long)DaxDates.Day(b.Number));
        var sign = first <= last ? 1 : -1;
        if (sign < 0)
            (first, last) = (last, first);
        long days = 0;
        var weeks = (last - first + 1) / 7;
        for (var i = 0; i < 7; i++)
            days += free[i] ? 0 : weeks;
        for (var day = first + weeks * 7; day <= last; day++)
            days += free[Weekday(day)] ? 0 : 1;
        if (holidays != null)
        {
            var table = holidays.Evaluate(frame, filters);
            var seen = new HashSet<long>();
            for (var row = 0; row < table.Count; row++)
            {
                if (table.Columns[0][row] is { IsBlank: false } value && (long)DaxDates.Day(Conversion.Number(value, frame.Run)) is var day && day >= first && day <= last && !free[Weekday(day)] && seen.Add(day))
                    days--;
            }
        }
        return ModelValue.Of(sign * days);
    }

    /// <summary>The day of the week from Monday on.</summary>
    static int Weekday(long day) => (int)(((day - 2) % 7 + 7) % 7);

    /// <summary>Which days from Monday on are free: 1 is Saturday and Sunday, 11 Sunday alone, "0000011" each day by itself.</summary>
    bool[] Weekend(in ModelValue value)
    {
        var free = new bool[7];
        if (value.Kind == ModelValue.TextKind && value.Text is { Length: 7 } text && !text.AsSpan().ContainsAnyExcept('0', '1'))
        {
            for (var i = 0; i < 7; i++)
                free[i] = text[i] == '1';
            return free;
        }
        var kind = value.IsBlank ? 1 : value.Kind == ModelValue.TextKind ? 0 : (int)Math.Clamp(value.Number, 0, 99);
        switch (kind)
        {
            case >= 1 and <= 7:
                (free[(kind + 4) % 7], free[(kind + 5) % 7]) = (true, true);
                break;
            case >= 11 and <= 17:
                free[(kind - 5) % 7] = true;
                break;
            default:
                throw Placed(new DaxException(DaxError.Value, "NETWORKDAYS knows the weekends 1 to 7 and 11 to 17, or seven signs 0 and 1."));
        }
        return free;
    }
}

/// <summary>CALENDAR and CALENDARAUTO: a row for each day, in one column named Date.</summary>
sealed class CalendarNode : TableNode
{
    readonly ScalarNode? from, to, yearEnd;

    public CalendarNode(ScalarNode? from, ScalarNode? to, ScalarNode? yearEnd) : base(new Schema([new ColumnInfo(null, "Date", DaxType.Date)])) =>
        (this.from, this.to, this.yearEnd) = (Uses(from), Uses(to), Uses(yearEnd));

    public override TableValue Evaluate(Frame frame, FilterContext filters)
    {
        var (first, last) = from != null ? (DaxDates.Day(from.Evaluate(frame, filters).Number), DaxDates.Day(to!.Evaluate(frame, filters).Number)) : Whole(frame, filters);
        if (first > last)
            throw Placed(new DaxException(DaxError.Value, "The first day of CALENDAR cannot lie behind the last."));
        var days = new ModelValue[frame.Run.Fits((long)(last - first) + 1)];
        for (var i = 0; i < days.Length; i++)
            days[i] = ModelValue.OfDate(first + i);
        return new TableValue(days.Length, [new ValueVector(days)], []);
    }

    /// <summary>All years of the dates in the model, but those of calculated columns and tables; a year ends with the month that is told.</summary>
    (double First, double Last) Whole(Frame frame, FilterContext filters)
    {
        var end = yearEnd?.Evaluate(frame, filters) is { IsBlank: false } given ? given.Whole : 12;
        if (end is < 1 or > 12)
            throw Placed(new DaxException(DaxError.Value, "The month a year ends with is one from 1 to 12."));
        var (low, high) = (double.MaxValue, double.MinValue);
        foreach (var table in frame.Run.Store.Tables)
        {
            if (table.Table is not { } model || model.Formula != null)
                continue;
            foreach (var column in table.Columns)
            {
                if (column.Type != DaxType.Date || column.Model?.Formula != null)
                    continue;
                foreach (var value in column.Values)
                {
                    if (!value.IsBlank)
                        (low, high) = (Math.Min(low, value.Number), Math.Max(high, value.Number));
                }
            }
        }
        if (low > high)
            throw Placed(new DaxException(DaxError.Value, "The model has no dates CALENDARAUTO could span."));
        var (first, last) = (DaxDates.Date(low), DaxDates.Date(high));
        var start = new DateTime(first.Month > end ? first.Year : first.Year - 1, (int)end, 1).AddMonths(1);
        var stop = DaxDates.MonthEnd(new DateTime(last.Month > end ? last.Year + 1 : last.Year, (int)end, 1));
        return (DaxDates.Number(start), DaxDates.Number(stop));
    }
}
