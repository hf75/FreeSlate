namespace FreeSlate.Vba.Library;

/// <summary>The functions for dates and times (measured: tests/corpus/xlsx/questions/vba/05-dates).</summary>
static partial class VbaStandard
{
    static void DescribeDateTime(VbaModuleBuilder m)
    {
        m.Get("Now", a => VbaValue.Date(VbaDates.FromDateTime(a.Region.Now().Date) + Math.Floor(a.Region.Now().TimeOfDay.TotalSeconds) / 86400), "The date and the time.");
        m.Get("Date", a => VbaValue.Date(VbaDates.FromDateTime(a.Region.Now().Date)), "The day.");
        m.Get("Date$", a => a.Region.Now().ToString("MM-dd-yyyy", System.Globalization.CultureInfo.InvariantCulture), "The day as a text, month-day-year.");
        m.Get("Time", a => VbaValue.Date(Math.Floor(a.Region.Now().TimeOfDay.TotalSeconds) / 86400), "The time of day.");
        m.Get("Time$ As String", a => a.Region.Now().ToString("HH:mm:ss", System.Globalization.CultureInfo.InvariantCulture), "The time of day as a text.");
        m.Let("Date", a => SetDay(a, a[0]));
        m.Let("Date$", a => SetDay(a, a[0]));
        m.Let("Time", a => SetTime(a, a[0]));
        m.Let("Time$", a => SetTime(a, a[0]));
        m.Get("Timer As Single", a => VbaValue.Single((float)(Math.Floor(a.Region.Now().TimeOfDay.TotalSeconds * 128) / 128)), "The seconds since midnight.");
        m.Function("DateSerial(Year As Integer, Month As Integer, Day As Integer)", a => VbaValue.Date(Serial((int)a[0].bits, (int)a[1].bits, (int)a[2].bits)), "A date from its year, month and day.");
        m.Function("TimeSerial(Hour As Integer, Minute As Integer, Second As Integer)", a => VbaValue.Date((a[0].bits * 3600 + a[1].bits * 60 + a[2].bits) / 86400.0), "A time from its hours, minutes and seconds.");
        m.Function("DateValue(Date)", a => Part(a, day: true), "The day in a date or a text.");
        m.Function("TimeValue(Time)", a => Part(a, day: false), "The time in a date or a text.");
        Piece(m, "Year(Date)", (date, _) => VbaDates.Parts(date.Day).Year, "The year of a date.");
        Piece(m, "Month(Date)", (date, _) => VbaDates.Parts(date.Day).Month, "The month of a date, from 1.");
        Piece(m, "Day(Date)", (date, _) => VbaDates.Parts(date.Day).Day, "The day of the month of a date.");
        Piece(m, "Hour(Time)", (date, _) => date.Second / 3600, "The hour of a time.");
        Piece(m, "Minute(Time)", (date, _) => date.Second / 60 % 60, "The minute of a time.");
        Piece(m, "Second(Time)", (date, _) => date.Second % 60, "The second of a time.");
        Piece(m, "Weekday(Date, [FirstDayOfWeek As VbDayOfWeek = vbSunday])", (date, a) => VbaDates.Weekday(date.Day, FirstDay(a, 1)), "The day of the week of a date, from 1.");
        m.Function("DateAdd(Interval As String, Number As Double, Date)", Added, "A date and so many days, months, hours … more.");
        m.Function("DateDiff(Interval As String, Date1, Date2, [FirstDayOfWeek As VbDayOfWeek = vbSunday], [FirstWeekOfYear As VbFirstWeekOfYear = vbFirstJan1])", Difference, "How many days, months, hours … lie between two dates.");
        m.Function("DatePart(Interval As String, Date, [FirstDayOfWeek As VbDayOfWeek = vbSunday], [FirstWeekOfYear As VbFirstWeekOfYear = vbFirstJan1])", PartOf, "The year, the month, the week … of a date.");
        m.Get("Calendar As VbCalendar", _ => 0, "The calendar dates are counted in: the Gregorian.");
        m.Let("Calendar As VbCalendar", a =>
        {
            if (a.Region.ToLong(a[0]) != 0)
                throw VbaErrors.Invalid();
        });
    }

    /// <summary>A function that gives a whole number of a date, and Null where it is given Null.</summary>
    static void Piece(VbaModuleBuilder m, string signature, Func<(int Day, int Second), VbaArguments, int> piece, string description) =>
        m.Function(signature, a => a[0].IsNull ? VbaValue.Null : VbaValue.Integer((short)piece(VbaDates.Split(a.Region.ToDate(a[0])), a)), description);

    /// <summary>The first day of the week in an argument: 1 for Sunday; 0 or none given is the system's.</summary>
    static int FirstDay(in VbaArguments a, int index) => VbaDates.FirstDay(Long(a, index), a.Region);

    /// <summary>What the clock is set to: a date or its text, no number (measured: 13).</summary>
    static VbaValue Settable(in VbaValue value) => value.kind is VbaKind.Date or VbaKind.String ? value : throw VbaErrors.Mismatch();

    static void SetDay(in VbaArguments a, in VbaValue value) => a.Host.SetClock(VbaDates.ToDateTime(VbaDates.Split(a.Region.ToDate(Settable(value))).Day).Add(a.Region.Now().TimeOfDay));

    static void SetTime(in VbaArguments a, in VbaValue value) => a.Host.SetClock(a.Region.Now().Date.AddSeconds(VbaDates.Split(a.Region.ToDate(Settable(value))).Second));

    /// <summary>
    /// A day from a year, a month and a day of any size: month 13 is January of the next year. Years up to 49 are those of this century, up to 99 of the
    /// last, and negative ones count back from 2000.
    /// </summary>
    static double Serial(int year, int month, int day)
    {
        year = year < 0 ? year + 2000 : year < 50 ? year + 2000 : year < 100 ? year + 1900 : year;
        var months = year * 12L + month - 1;
        if (months is < 12 or > 120000)
            throw VbaErrors.Invalid();
        var date = (months == 120000 ? VbaRegion.LastDay + 1 : VbaDates.Of((int)(months / 12), (int)(months % 12) + 1, 1)) + day - 1;
        return date is >= VbaRegion.FirstDay and <= VbaRegion.LastDay ? date : throw VbaErrors.Invalid();
    }

    /// <summary>DateValue and TimeValue: a text has to read as a date or a time; a number is none.</summary>
    static VbaValue Part(in VbaArguments a, bool day)
    {
        var value = a[0];
        double date;
        if (value.kind == VbaKind.Date)
            date = value.Number;
        else if (value.kind == VbaKind.Null)
            throw VbaErrors.Raise(VbaErrors.InvalidNull);
        else if (value.kind != VbaKind.String || !VbaDates.TryRead(value.Characters, a.Region, out date))
            throw VbaErrors.Mismatch();
        var whole = Math.Truncate(date);
        return VbaValue.Date(day ? whole : Math.Abs(date - whole));
    }

    // ---- Intervals

    enum Interval { Year, Quarter, Month, DayOfYear, Day, Weekday, Week, Hour, Minute, Second }

    static Interval IntervalOf(in VbaArguments a) => Text(a, 0).ToLowerInvariant() switch
    {
        "yyyy" => Interval.Year,
        "q" => Interval.Quarter,
        "m" => Interval.Month,
        "y" => Interval.DayOfYear,
        "d" => Interval.Day,
        "w" => Interval.Weekday,
        "ww" => Interval.Week,
        "h" => Interval.Hour,
        "n" => Interval.Minute,
        "s" => Interval.Second,
        _ => throw VbaErrors.Invalid(),
    };

    static VbaValue Added(VbaArguments a)
    {
        var interval = IntervalOf(a);
        var number = VbaConvert.Long(Math.Truncate(a.Region.ToDouble(a[1])));
        if (a[2].IsNull)
            return VbaValue.Null;
        var date = a.Region.ToDate(a[2]);
        var (day, second) = VbaDates.Split(date);
        double added;
        switch (interval)
        {
            case Interval.Year or Interval.Quarter or Interval.Month:
                var (year, month, number2) = VbaDates.Parts(day);
                var months = year * 12L + month - 1 + (long)number * (interval switch { Interval.Year => 12, Interval.Quarter => 3, _ => 1 });
                if (months is < 1200 or >= 120000)
                    throw VbaErrors.Invalid();
                (year, month) = ((int)(months / 12), (int)(months % 12) + 1);
                var moved = VbaDates.Of(year, month, Math.Min(number2, DateTime.DaysInMonth(year, month)));
                added = VbaDates.With(moved, Math.Abs(date - Math.Truncate(date)));
                break;
            case Interval.Hour or Interval.Minute or Interval.Second:
                var seconds = day * 86400L + second + (long)number * (interval switch { Interval.Hour => 3600, Interval.Minute => 60, _ => 1 });
                var days = Math.DivRem(seconds, 86400, out var rest);
                if (rest < 0)
                    (days, rest) = (days - 1, rest + 86400);
                added = VbaDates.With(days, rest / 86400.0);
                break;
            default:
                var sum = Math.Truncate(date) + (double)number * (interval == Interval.Week ? 7 : 1);
                added = VbaDates.With(sum, Math.Abs(date - Math.Truncate(date)));
                break;
        }
        return added > VbaRegion.FirstDay - 1 && added < VbaRegion.LastDay + 1 ? VbaValue.Date(added) : throw VbaErrors.Invalid();
    }

    static VbaValue Difference(VbaArguments a)
    {
        var interval = IntervalOf(a);
        var first = FirstDay(a, 3);
        if (a[1].IsNull || a[2].IsNull)
            return VbaValue.Null;
        var (from, to) = (VbaDates.Split(a.Region.ToDate(a[1])), VbaDates.Split(a.Region.ToDate(a[2])));
        var (x, y) = (VbaDates.Parts(from.Day), VbaDates.Parts(to.Day));
        long passed = interval switch
        {
            Interval.Year => y.Year - x.Year,
            Interval.Quarter => (y.Year - x.Year) * 4 + (y.Month - 1) / 3 - (x.Month - 1) / 3,
            Interval.Month => (y.Year - x.Year) * 12 + y.Month - x.Month,
            Interval.DayOfYear or Interval.Day => to.Day - from.Day,
            Interval.Weekday => (to.Day - from.Day) / 7,
            // How many times a week began since.
            Interval.Week => (to.Day - VbaDates.Weekday(to.Day, first) - (from.Day - VbaDates.Weekday(from.Day, first))) / 7,
            Interval.Hour => Seconds(to, 3600) - Seconds(from, 3600),
            Interval.Minute => Seconds(to, 60) - Seconds(from, 60),
            _ => Seconds(to, 1) - Seconds(from, 1),
        };
        return passed is >= int.MinValue and <= int.MaxValue ? VbaValue.Long((int)passed) : VbaValue.Double(passed);

        static long Seconds((int Day, int Second) date, int unit) => date.Day * (86400L / unit) + date.Second / unit;
    }

    static VbaValue PartOf(VbaArguments a)
    {
        var interval = IntervalOf(a);
        var (first, week) = (FirstDay(a, 2), VbaDates.FirstWeek(Long(a, 3), a.Region));
        if (a[1].IsNull)
            return VbaValue.Null;
        var (day, second) = VbaDates.Split(a.Region.ToDate(a[1]));
        var (year, month, number) = VbaDates.Parts(day);
        return VbaValue.Integer((short)(interval switch
        {
            Interval.Year => year,
            Interval.Quarter => (month + 2) / 3,
            Interval.Month => month,
            Interval.DayOfYear => day - (int)VbaDates.Of(year, 1, 1) + 1,
            Interval.Day => number,
            Interval.Weekday => VbaDates.Weekday(day, first),
            Interval.Week => VbaDates.Week(day, first, week),
            Interval.Hour => second / 3600,
            Interval.Minute => second / 60 % 60,
            _ => second % 60,
        }));
    }
}
