namespace FreeSlate.Xlsx.Model.Dax;

// Functions of time: from the days left to see in a column of dates others of the same column (measured, tests/corpus/xlsx/questions/dax/14).
static partial class DaxFunctions
{
    static void AddTime(Dictionary<string, DaxFunction> all)
    {
        // The first and the last of the days seen.
        Days("FIRSTDATE", (days, _) => (days.First, days.First));
        Days("LASTDATE", (days, _) => (days.Last, days.Last));

        // Up to the last day seen from the start of its month, quarter or year.
        Days("DATESMTD", (days, _) => (Period.Month.Start(days.Last), days.Last));
        Days("DATESQTD", (days, _) => (Period.Quarter.Start(days.Last), days.Last));
        Days("DATESYTD", (days, year) => (year.Start(days.Last), days.Last), true);

        // The first or last day of the period a day seen lies in.
        Days("STARTOFMONTH", (days, _) => days.FirstOf(Period.Month, days.First));
        Days("STARTOFQUARTER", (days, _) => days.FirstOf(Period.Quarter, days.First));
        Days("STARTOFYEAR", (days, year) => days.FirstOf(year, days.First), true);
        Days("ENDOFMONTH", (days, _) => days.LastOf(Period.Month, days.Last));
        Days("ENDOFQUARTER", (days, _) => days.LastOf(Period.Quarter, days.Last));
        Days("ENDOFYEAR", (days, year) => days.LastOf(year, days.Last), true);

        // The whole period before that of the first day seen, or behind that of the last.
        Days("PREVIOUSDAY", (days, _) => (days.First - 1, days.First - 1));
        Days("PREVIOUSMONTH", (days, _) => Period.Month.Around(Period.Month.Start(days.First) - 1));
        Days("PREVIOUSQUARTER", (days, _) => Period.Quarter.Around(Period.Quarter.Start(days.First) - 1));
        Days("PREVIOUSYEAR", (days, year) => year.Around(year.Start(days.First) - 1), true);
        Days("NEXTDAY", (days, _) => (days.Last + 1, days.Last + 1));
        Days("NEXTMONTH", (days, _) => Period.Month.Around(Period.Month.End(days.Last) + 1));
        Days("NEXTQUARTER", (days, _) => Period.Quarter.Around(Period.Quarter.End(days.Last) + 1));
        Days("NEXTYEAR", (days, year) => year.Around(year.End(days.Last) + 1), true);

        void Days(string name, Func<DaySpan, Period, (double, double)> find, bool withYear = false) =>
            all.Table(name, withYear ? "a dates, [a year_end_date]" : "a dates", (b, call) => DaysNode.Of(b, call, name, find));

        all.Table("DATESBETWEEN", "a dates, t start_date, t end_date", (b, call) => new DaysBetweenNode(b, call));
        all.Table("DATESINPERIOD", "a dates, t start_date, i number_of_intervals, a interval", (b, call) => new DaysInPeriodNode(b, call));
        all.Table("DATEADD", "a dates, i number_of_intervals, a interval", (b, call) => new MovedDaysNode(b, call, b.Scalar(call.Arguments[1]!, DaxType.Whole), Interval(b, call, 2, "DAY", "MONTH", "QUARTER", "YEAR")));
        all.Table("SAMEPERIODLASTYEAR", "a dates", (b, call) => new MovedDaysNode(b, call, new ConstantNode(ModelValue.Of(-1L)), "YEAR"));
        all.Table("PARALLELPERIOD", "a dates, i number_of_intervals, a interval", (b, call) => new ParallelDaysNode(b, call));

        // A value under the days of such a function.
        Total("TOTALMTD", "DATESMTD", false);
        Total("TOTALQTD", "DATESQTD", false);
        Total("TOTALYTD", "DATESYTD", true);
        Total("CLOSINGBALANCEMONTH", "ENDOFMONTH", false);
        Total("CLOSINGBALANCEQUARTER", "ENDOFQUARTER", false);
        Total("CLOSINGBALANCEYEAR", "ENDOFYEAR", true);
        Total("OPENINGBALANCEMONTH", "STARTOFMONTH", false);
        Total("OPENINGBALANCEQUARTER", "STARTOFQUARTER", false);
        Total("OPENINGBALANCEYEAR", "STARTOFYEAR", true);
        void Total(string name, string days, bool withYear) =>
            all.Special(name, withYear ? "a expression, a dates, [a filter], [a year_end_date]" : "a expression, a dates, [a filter]", (b, call) => TotalOver(b, call, days, withYear));
    }

    /// <summary>TOTALYTD and its kin are CALCULATE with the days of a function of time for a filter; a text in the place of the filter is the end of the year.</summary>
    static CalculateNode TotalOver(Binder b, CallSyntax call, string function, bool withYear)
    {
        var given = call.Arguments;
        var yearEnd = given.Length > 3 ? given[3] : null;
        var filter = given.Length > 2 ? given[2] : null;
        if (withYear && filter is ConstantSyntax { Value.Kind: ModelValue.TextKind })
        {
            if (yearEnd != null)
                throw Binder.Wrong($"{call.Name} has two ends of the year here and no filter.", filter);
            (yearEnd, filter) = (filter, null);
        }
        Syntax days = new CallSyntax(call.Start, call.End, function, function.Length, yearEnd == null ? [given[1]] : [given[1], yearEnd]);
        // The opening value is that of the day before the period starts.
        if (function.StartsWith("START", StringComparison.Ordinal))
            days = new CallSyntax(call.Start, call.End, "PREVIOUSDAY", 11, [days]);
        var change = b.Change(filter == null ? [days] : [days, filter]);
        return new CalculateNode(change, b.Inside(() => b.Scalar(given[0]!)));
    }
}

/// <summary>A month, a quarter or a year, which may end on another day than 31 December.</summary>
sealed class Period
{
    readonly int months;
    readonly int endMonth = 12, endDay = 31;

    Period(int months) => this.months = months;

    /// <summary>A year that ends on a day.</summary>
    public Period(int endMonth, int endDay) : this(12) => (this.endMonth, this.endDay) = (endMonth, endDay);

    public static readonly Period Month = new(1), Quarter = new(3), Year = new(12);

    /// <summary>The first day of the period a day lies in.</summary>
    public double Start(double day)
    {
        var date = DaxDates.Date(Math.Floor(day));
        if (months < 12)
            return DaxDates.Number(new DateTime(date.Year, (date.Month - 1) / months * months + 1, 1));
        var end = YearEnd(date.Year);
        return DaxDates.Number(end < date ? end.AddDays(1) : date.Year > 1 ? YearEnd(date.Year - 1).AddDays(1) : date);
    }

    /// <summary>The last day of the period a day lies in.</summary>
    public double End(double day)
    {
        var date = DaxDates.Date(Math.Floor(day));
        if (months < 12)
            return DaxDates.Number(DaxDates.MonthEnd(new DateTime(date.Year, (date.Month - 1) / months * months + months, 1)));
        var end = YearEnd(date.Year);
        return DaxDates.Number(end >= date || date.Year == 9999 ? end : YearEnd(date.Year + 1));
    }

    public (double From, double To) Around(double day) => (Start(day), End(day));

    DateTime YearEnd(int year) => new(year, endMonth, Math.Min(endDay, DateTime.DaysInMonth(year, endMonth)));
}

/// <summary>The days a function of time starts from, and all days it can give: those the column has, whatever is filtered.</summary>
sealed class DaySpan
{
    /// <summary>The different days of the column in their order, and the code of each.</summary>
    readonly double[] days;
    readonly int[] codes;

    /// <summary>The days seen, in their order.</summary>
    public readonly double[] Seen;

    public DaySpan(double[] days, int[] codes, double[] seen) => (this.days, this.codes, Seen) = (days, codes, seen);

    public bool IsEmpty => Seen.Length == 0;
    public double First => Seen[0];
    public double Last => Seen[^1];

    /// <summary>Where the days from one on start.</summary>
    int From(double day)
    {
        var at = Array.BinarySearch(days, day);
        return at < 0 ? ~at : at;
    }

    /// <summary>The first day the column has of the period around a day.</summary>
    public (double, double) FirstOf(Period period, double day)
    {
        var at = From(period.Start(day));
        return at < days.Length ? (days[at], days[at]) : (0, -1);
    }

    /// <summary>The last day the column has of the period around a day.</summary>
    public (double, double) LastOf(Period period, double day)
    {
        var at = From(Math.BitIncrement(period.End(day) + 1 - 1e-9)) - 1;
        return at >= 0 ? (days[at], days[at]) : (0, -1);
    }

    /// <summary>The codes of the days from one to another, both among them; a day counts with all its times.</summary>
    public int[] Between(double from, double to)
    {
        var (start, end) = (From(from), From(Math.BitIncrement(to)));
        return end > start ? codes[start..end] : [];
    }

    /// <summary>Whether no day of the column between the first seen and the last is missing among them.</summary>
    public bool IsUnbroken => From(Last) - From(First) + 1 == Seen.Distinct().Count();

    /// <summary>
    /// The days seen as a stretch that can be moved by months: where the first of several is the first the column has in its month it begins with the
    /// month, and where the last is the last there it ends with it.
    /// </summary>
    public (double From, double To) Whole
    {
        get
        {
            if (First == Last)
                return (First, Last);
            var (month, end) = (Period.Month.Start(First), Period.Month.End(Last));
            return (days[From(month)] == First ? month : First, days[From(Math.BitIncrement(end + 1 - 1e-9)) - 1] == Last ? end : Last);
        }
    }
}

/// <summary>A function that gives days of a column by those of it that are seen.</summary>
abstract class DayNode : TableNode
{
    readonly TableNode dates;
    readonly ColumnStore column;

    protected DayNode(TableNode dates) : base(dates.Schema) => (this.dates, column) = (Uses(dates), dates.Schema.Columns[0].Source!);

    protected static TableNode Dates(Binder b, CallSyntax call)
    {
        var syntax = call.Arguments[0]!;
        var table = b.ColumnTable(syntax, call.Name);
        // A column that is named stands for its values under the row at hand, as in CALCULATETABLE(VALUES(…)).
        if (syntax is NameSyntax { Column: not null } && b.Transition() is not null)
            table = new CalculateTableNode(b.Change([]), table);
        var type = table.Schema.Columns[0].Type;
        if (type is not (DaxType.Date or DaxType.Blank))
            throw Binder.Wrong($"{call.Name} needs dates here, not values of the type {type.Called()}.", syntax);
        // Days a formula wrote itself belong to no column (measured: FIRSTDATE({DATE(2024,1,1)}) is an error).
        return table.Schema.Columns[0].Source != null ? table : throw Binder.Wrong($"{call.Name} needs the days of a column of the model.", syntax);
    }

    public sealed override TableValue Evaluate(Frame frame, FilterContext filters)
    {
        var seen = dates.Evaluate(frame, filters);
        var days = new List<double>(seen.Count);
        for (var row = 0; row < seen.Count; row++)
        {
            if (seen.Columns[0][row] is { IsBlank: false } value)
                days.Add(value.Number);
        }
        days.Sort();
        var (all, codes) = column.Calendar;
        int[] found;
        try
        {
            found = Find(new DaySpan(all, codes, [.. days]), frame, filters);
        }
        catch (DaxException e)
        {
            throw Placed(e);
        }
        return new TableValue(found.Length, [new CodeVector(column, found)], []);
    }

    /// <summary>The codes of the days it gives.</summary>
    protected abstract int[] Find(DaySpan days, Frame frame, FilterContext filters);
}

/// <summary>The functions that give a stretch of days: DATESYTD, PREVIOUSMONTH, LASTDATE.</summary>
sealed class DaysNode : DayNode
{
    readonly Func<DaySpan, Period, (double From, double To)> find;
    readonly Period year;

    DaysNode(TableNode dates, Func<DaySpan, Period, (double, double)> find, Period year) : base(dates) => (this.find, this.year) = (find, year);

    public static DaysNode Of(Binder b, CallSyntax call, string name, Func<DaySpan, Period, (double, double)> find) =>
        new(Dates(b, call), find, call.Arguments.Length > 1 ? YearEnd(b, call.Arguments[1]!) : Period.Year);

    protected override int[] Find(DaySpan days, Frame frame, FilterContext filters)
    {
        if (days.IsEmpty)
            return [];
        var (from, to) = find(days, year);
        return days.Between(from, to);
    }

    /// <summary>
    /// The end of a year, "6-30" or "30/6", with a year or without. It is read when the formula is, so nothing is taken that has to be calculated; a
    /// number counts as the day it is (measured).
    /// </summary>
    static Period YearEnd(Binder b, Syntax syntax)
    {
        if (syntax is CallSyntax { Arguments.Length: 0, Name: var name } && name.Equals("BLANK", StringComparison.OrdinalIgnoreCase))
            return Period.Year;
        if (syntax is ConstantSyntax { Value: { IsBlank: false } value })
        {
            var day = value.Type is ModelType.WholeNumber or ModelType.DecimalNumber or ModelType.TrueFalse ? value.Number : double.NaN;
            if (value.Type == ModelType.Text ? DaxDates.TryRead(value.Text, b.Store.Collation.Culture, DateTime.Now, out day) : DaxDates.IsDate(day))
                return new Period(DaxDates.Date(day).Month, DaxDates.Date(day).Day);
        }
        throw Binder.Wrong("The end of a year is written as a text, \"6-30\".", syntax);
    }
}

/// <summary>DATESBETWEEN: the days from one to another; without the first or the last from the start or to the end.</summary>
sealed class DaysBetweenNode : DayNode
{
    readonly ScalarNode from, to;

    public DaysBetweenNode(Binder b, CallSyntax call) : base(Dates(b, call)) =>
        (from, to) = (Uses(b.Scalar(call.Arguments[1]!, DaxType.Date)), Uses(b.Scalar(call.Arguments[2]!, DaxType.Date)));

    protected override int[] Find(DaySpan days, Frame frame, FilterContext filters)
    {
        var (first, last) = (from.Evaluate(frame, filters), to.Evaluate(frame, filters));
        return days.Between(first.IsBlank ? double.NegativeInfinity : first.Number, last.IsBlank ? double.MaxValue : last.Number);
    }
}

/// <summary>Moments moved by days, months, quarters or years.</summary>
static class DayShift
{
    public static double By(double day, long number, string interval)
    {
        if (interval == "DAY")
            return day + number;
        var months = number * (interval switch { "MONTH" => 1, "QUARTER" => 3, _ => 12 });
        var date = DaxDates.Date(day);
        return DaxDates.Number(DaxDates.AddMonths(date, months)) + DaxDates.Time(day);
    }

    public static bool EndsMonth(double day) => DaxDates.Date(Math.Floor(day)) is var date && date.Day == DateTime.DaysInMonth(date.Year, date.Month);

    /// <summary>The same where the last day of a month becomes the last of another.</summary>
    public static double ByEnds(double day, long number, string interval)
    {
        var moved = By(day, number, interval);
        return interval != "DAY" && EndsMonth(day) ? Period.Month.End(moved) + DaxDates.Time(day) : moved;
    }

    public static Period? Of(string interval) => interval switch { "MONTH" => Period.Month, "QUARTER" => Period.Quarter, "YEAR" => Period.Year, _ => null };
}

/// <summary>
/// DATESINPERIOD: a number of months or days from a day on, or back from it. From the last day of a month the last of another is reached (measured: a
/// month from 28 February 2023 on are 31 days).
/// </summary>
sealed class DaysInPeriodNode : DayNode
{
    readonly ScalarNode start, number;
    readonly string interval;

    public DaysInPeriodNode(Binder b, CallSyntax call) : base(Dates(b, call))
    {
        start = Uses(b.Scalar(call.Arguments[1]!, DaxType.Date));
        number = Uses(b.Scalar(call.Arguments[2]!, DaxType.Whole));
        interval = DaxFunctions.Interval(b, call, 3, "DAY", "MONTH", "QUARTER", "YEAR");
    }

    protected override int[] Find(DaySpan days, Frame frame, FilterContext filters)
    {
        var (day, count) = (start.Evaluate(frame, filters), number.Evaluate(frame, filters).Whole);
        if (day.IsBlank || count == 0)
            return [];
        var other = DayShift.ByEnds(day.Number, count, interval);
        return count > 0 ? days.Between(day.Number, other - 1) : days.Between(other + 1, day.Number);
    }
}

/// <summary>
/// DATEADD and SAMEPERIODLASTYEAR: from the first day seen, moved, to the last. Those that are seen may leave out no day of the column. By months whole
/// ones stay whole (documented and measured: 26 to 28 February a month on are 26 to 31 March, the 28th alone is the 28th), and whole is a month of
/// which all days the column has are seen (measured: with the 6th and the 14th alone in January 2022 a month on gives every day of February).
/// </summary>
sealed class MovedDaysNode : DayNode
{
    readonly ScalarNode number;
    readonly string interval;

    public MovedDaysNode(Binder b, CallSyntax call, ScalarNode number, string interval) : base(Dates(b, call)) => (this.number, this.interval) = (Uses(number), interval);

    protected override int[] Find(DaySpan days, Frame frame, FilterContext filters)
    {
        var count = number.Evaluate(frame, filters).Whole;
        if (days.IsEmpty)
            return [];
        if (!days.IsUnbroken)
            throw new DaxException(DaxError.Meaning, "Days can only be moved where none is missing between the first and the last.");
        if (interval == "DAY")
            return days.Between(DayShift.By(days.First, count, interval), DayShift.By(days.Last, count, interval));
        var (from, to) = days.Whole;
        return days.Between(DayShift.By(from, count, interval), from == to ? DayShift.By(to, count, interval) : DayShift.ByEnds(to, count, interval));
    }
}

/// <summary>PARALLELPERIOD: the whole months, quarters or years of the days seen, moved.</summary>
sealed class ParallelDaysNode : DayNode
{
    readonly ScalarNode number;
    readonly string interval;

    public ParallelDaysNode(Binder b, CallSyntax call) : base(Dates(b, call)) =>
        (number, interval) = (Uses(b.Scalar(call.Arguments[1]!, DaxType.Whole)), DaxFunctions.Interval(b, call, 2, "MONTH", "QUARTER", "YEAR"));

    protected override int[] Find(DaySpan days, Frame frame, FilterContext filters)
    {
        var count = number.Evaluate(frame, filters).Whole;
        if (days.IsEmpty)
            return [];
        var period = DayShift.Of(interval)!;
        return days.Between(period.Start(DayShift.By(period.Start(days.First), count, interval)), period.End(DayShift.By(period.Start(days.Last), count, interval)));
    }
}
