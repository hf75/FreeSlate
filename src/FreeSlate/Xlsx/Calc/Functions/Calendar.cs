namespace FreeSlate.Xlsx.Calc;

// Working days, weeks, and the time between two dates.
static partial class Functions
{
    static void RegisterCalendar()
    {
        Set("WEEKNUM", static (ref Args a) =>
        {
            // The day is checked before the kind of week is read (measured: WEEKNUM(-1,"a") is #NUM!).
            if (DayOf(ref a, 0) is not { } day)
                return a.Failure;
            // Left empty, the kind is 1; a fraction is read as the whole number below it, a number just below a whole one
            // being that one (1.9999999 is 2, 2.9999997 is 2).
            var type = a.Has(1) ? Arithmetic.Near(a.Number(1)) : 1;
            if (a.Failed)
                return a.Failure;
            var date1904 = a.E.Calc.Date1904;
            if (type == 21)
                return IsoWeek(day, date1904);
            // The day each week begins with, 0 for Sunday: 1 and 17 Sunday, 2 and 11 Monday, 12 to 16 Tuesday to Saturday.
            // Measured: a kind below zero or from 22 on has no answer of its own in Excel, it gives what the WEEKNUM
            // calculated before it left behind (WEEKNUM(45000,22) is 12 after WEEKNUM(45000,2), #NUM! after
            // WEEKNUM(45000,20)); here it is #NUM! like the other kinds that are none.
            var first = type switch
            {
                1 or 17 => 0,
                2 or 11 => 1,
                >= 12 and <= 16 => (int)type - 10,
                _ => -1,
            };
            if (first < 0)
                return Value.BadNumber;
            // The week with 1 January is the first; the weekday is the one Excel names, so in January and February 1900
            // the weeks are counted from a 1 January that is a Sunday, and day 0 lies in the week before the first.
            var year = DateSerial.ToDate(day, date1904).Year;
            var january = FirstOfYear(year, date1904);
            var before = (DateSerial.DayOfWeek(january, date1904) - first + 7) % 7;
            return (double)(FloorDivide(day - january + before, 7) + 1);
        });
        Set("ISOWEEKNUM", static (ref Args a) => DayOf(ref a, 0) is { } day ? IsoWeek(day, a.E.Calc.Date1904) : a.Failure);
        Set("DAYS360", static (ref Args a) =>
        {
            // All three are read before the dates are checked (measured: DAYS360(-1,2,"a") is #VALUE!); the method is a
            // logical value, a text only as the word for one.
            var (start, end, european) = (a.Number(0), a.Number(1), a.Bool(2, false));
            if (a.Failed)
                return a.Failure;
            var date1904 = a.E.Calc.Date1904;
            // The days are read as DAY reads them, to the second (measured: DAYS360(0,1.9999999) is 2).
            if (DayToSecond(start, date1904) is not { } first || DayToSecond(end, date1904) is not { } last)
                return Value.BadNumber;
            var (y1, m1, d1) = DateSerial.ToDate(first, date1904);
            var (y2, m2, d2) = DateSerial.ToDate(last, date1904);
            if (european)
            {
                // Every 31st is a 30th.
                d1 = Math.Min(d1, 30);
                d2 = Math.Min(d2, 30);
            }
            else
            {
                // The American method: a start on the last day of its month is the 30th, the last of February too;
                // an end on the 31st is the 30th where the start is the 30th now.
                if (d1 == 31 || m1 == 2 && d1 == DateSerial.DaysInMonth(y1, 2, date1904))
                    d1 = 30;
                if (d2 == 31 && d1 == 30)
                    d2 = 30;
            }
            return (double)((y2 - y1) * 360 + (m2 - m1) * 30 + (d2 - d1));
        });
    }

    /// <summary>
    /// A number as the day DAY, MONTH and YEAR read in it: to the second, half a second ahead, so 1.9999999 is day 2;
    /// null where that is no day of the calendar.
    /// </summary>
    static int? DayToSecond(double number, bool date1904)
    {
        var last = LastSerial(date1904) + 1L;
        if (!(number >= 0 && number < last))
            return null;
        var seconds = DateSerial.ToSeconds(number);
        return seconds >= last * 86400 ? null : (int)(seconds / 86400);
    }

    /// <summary>
    /// An argument as the number of a day: the time of day is cut off, not rounded (measured with WEEKNUM, ISOWEEKNUM,
    /// WORKDAY, DATEDIF: 45003.99999999999 is day 45003). Null with the arguments failed at the argument's own place
    /// where it names no day, so that a later argument's error comes after it (WEEKNUM(-1,1/0) is #NUM!).
    /// </summary>
    static int? DayOf(ref Args a, int index)
    {
        var number = a.Number(index);
        if (a.Failed)
            return null;
        if (!(number >= 0 && number < LastSerial(a.E.Calc.Date1904) + 1))
        {
            FailAt(ref a, CellError.Number, index);
            return null;
        }
        return (int)Math.Floor(number);
    }

    /// <summary>The number of the last day there is, 31 December 9999, counted from the workbook's first day.</summary>
    static int LastSerial(bool date1904) => DateSerial.LastDay - (date1904 ? DateSerial.Shift1904 : 0);

    /// <summary>Makes the result an error found at an argument's place: an error of an argument written before it still comes first, one written after it does not.</summary>
    static void FailAt(ref Args a, CellError error, int index)
    {
        if (!a.Failed || index < a.FailedAt)
            (a.Failed, a.Failure, a.FailedAt) = (true, Value.Fail(error), index);
    }

    /// <summary>The number of 1 January of a year, also of the year before the workbook's first day (then below zero).</summary>
    static int FirstOfYear(int year, bool date1904)
    {
        if (DateSerial.FromDate(year, 1, 1, date1904) is { } serial)
            return serial;
        // The year before the first: 1899 or 1903, a year of 365 days.
        return (DateSerial.FromDate(year + 1, 1, 1, date1904) ?? 0) - 365;
    }

    static int FloorDivide(int a, int b) => a >= 0 ? a / b : -((-a + b - 1) / b);

    /// <summary>
    /// The week of ISO 8601: weeks begin on Monday, and the first of a year is the one with its first Thursday. The
    /// weekday is the one Excel names (measured: ISOWEEKNUM(1) is 52, day 1 being a Sunday to Excel, ISOWEEKNUM(2) is 1).
    /// </summary>
    static Value IsoWeek(int day, bool date1904)
    {
        // Monday 1 to Sunday 7; the week belongs to the year its Thursday is in.
        var weekday = (DateSerial.DayOfWeek(day, date1904) + 6) % 7 + 1;
        var thursday = day - weekday + 4;
        var first = date1904 ? -1 : 1;
        var year = thursday >= first ? DateSerial.ToDate(thursday, date1904).Year : date1904 ? 1903 : 1899;
        return (double)((thursday - FirstOfYear(year, date1904)) / 7 + 1);
    }
}
