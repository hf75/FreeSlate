namespace FreeSlate.Xlsx.Calc;

// Dates and times: numbers of days counted from the workbook's first day, the time of day their fraction.
static partial class Functions
{
    static void RegisterDates()
    {
        Set("DATE", static (ref Args a) =>
        {
            // Year, month and day as whole numbers, a number just below one being that one (DATE(1900,1,1.9999998) is the second).
            var (year, month, day) = (Arithmetic.Near(a.Number(0)), Arithmetic.Near(a.Number(1)), Arithmetic.Near(a.Number(2)));
            if (a.Failed)
                return a.Failure;
            // Month and day are kept in sixteen binary digits: a month beyond them is none, a day beyond them is the
            // largest they hold.
            if (year < 0 || year >= 10000 || month > 32766 || month < -32767)
                return Value.BadNumber;
            if (day is > 32767 or < -32768)
                day = 32767;
            // A year below 1900 counts from 1900.
            var y = (int)year;
            if (y < 1900)
                y += 1900;
            return DateSerial.FromDate(y, (int)month, (int)day, a.E.Calc.Date1904) is { } serial ? serial : Value.BadNumber;
        });
        Set("YEAR", static (ref Args a) => Seconds(ref a, 0) is { } moment ? DateSerial.ToDate((int)(moment / 86400), a.E.Calc.Date1904).Year : a.Failure);
        Set("MONTH", static (ref Args a) => Seconds(ref a, 0) is { } moment ? DateSerial.ToDate((int)(moment / 86400), a.E.Calc.Date1904).Month : a.Failure);
        Set("DAY", static (ref Args a) => Seconds(ref a, 0) is { } moment ? DateSerial.ToDate((int)(moment / 86400), a.E.Calc.Date1904).Day : a.Failure);
        Set("HOUR", static (ref Args a) => Seconds(ref a, 0) is { } moment ? moment % 86400 / 3600 : a.Failure);
        Set("MINUTE", static (ref Args a) => Seconds(ref a, 0) is { } moment ? moment % 3600 / 60 : a.Failure);
        Set("SECOND", static (ref Args a) => Seconds(ref a, 0) is { } moment ? moment % 60 : a.Failure);
        Set("TIME", static (ref Args a) =>
        {
            // Whole hours, minutes and seconds, each the next lower whole number (half a second less is a second less, and no time where that goes below zero).
            var (hours, minutes, seconds) = (Arithmetic.Near(a.Number(0)), Arithmetic.Near(a.Number(1)), Arithmetic.Near(a.Number(2)));
            if (a.Failed)
                return a.Failure;
            if (Math.Abs(hours) > 32767 || Math.Abs(minutes) > 32767 || Math.Abs(seconds) > 32767)
                return Value.BadNumber;
            var time = DateSerial.FromTime(hours, minutes, seconds);
            // A time of day: whole days are dropped.
            return time < 0 ? Value.BadNumber : time - Math.Floor(time);
        });
        Set("TODAY", static (ref Args a) => Math.Floor(DateSerial.FromDateTime(a.E.Calc.Now, a.E.Calc.Date1904)));
        Set("NOW", static (ref Args a) => a.E.Calc.Pinned ? a.E.NotAvailable("the time of day") : DateSerial.FromDateTime(a.E.Calc.Now, a.E.Calc.Date1904));
        Set("WEEKDAY", static (ref Args a) =>
        {
            // Left empty between commas the type is 0, which is none (measured: WEEKDAY(45000,) is #NUM!).
            var type = a.Near(1, 1);
            if (Seconds(ref a, 0) is not { } moment)
                return a.Failure;
            var day = (int)(moment / 86400);
            // 0 for Sunday to 6 for Saturday.
            var weekday = DateSerial.DayOfWeek(day, a.E.Calc.Date1904);
            return type switch
            {
                1 or 17 => weekday + 1,
                2 or 11 => (weekday + 6) % 7 + 1,
                3 => (weekday + 6) % 7,
                >= 12 and <= 16 => (weekday - (type - 10) + 7) % 7 + 1,
                _ => Value.BadNumber,
            };
        });
        Set("DATEVALUE", static (ref Args a) =>
        {
            if (!a[0].IsText)
                return Moment(ref a);
            return a.E.Calc.TryDateTime(a[0].Text, out var number) ? Math.Floor(number) : Value.BadValue;
        });
        Set("TIMEVALUE", static (ref Args a) =>
        {
            if (!a[0].IsText)
                return Moment(ref a);
            return a.E.Calc.TryDateTime(a[0].Text, out var number) ? number - Math.Floor(number) : Value.BadValue;
        });
        Set("DAYS", static (ref Args a) =>
        {
            var (end, start) = (Math.Floor(a.Number(0)), Math.Floor(a.Number(1)));
            if (a.Failed)
                return a.Failure;
            // Both are days of the calendar.
            if (end < 0 || end > DateSerial.LastDay || start < 0 || start > DateSerial.LastDay)
                return Value.BadNumber;
            return end - start;
        });
        Set("EDATE", static (ref Args a) => Months(ref a, end: false));
        Set("EOMONTH", static (ref Args a) => Months(ref a, end: true));
    }

    /// <summary>What DATEVALUE and TIMEVALUE give for anything but a text: nothing, but by the rules of Lotus 1-2-3 the number it is (TIMEVALUE(5) is 5).</summary>
    static Value Moment(ref Args a) =>
        a[0].IsError ? a[0] : !a.E.Lotus ? Value.BadValue : a[0].Kind is Kind.Number or Kind.Logical ? Value.Raw(a[0].Number) : Value.Zero;

    /// <summary>An argument as the number of a day; null with the arguments failed where it names none.</summary>
    static int? Day(ref Args a, int index)
    {
        var number = a.Number(index);
        if (a.Failed)
            return null;
        if (number < 0 || number >= DateSerial.LastDay + 1)
        {
            a.Fail(CellError.Number);
            return null;
        }
        return (int)Math.Floor(number);
    }

    /// <summary>
    /// An argument as a moment in whole seconds from the start of day 0, read as Excel reads the clock (half a second
    /// ahead); null with the arguments failed where it is no moment of the calendar. The day and the time of day both
    /// come from it: DAY(1.9999999) is 2.
    /// </summary>
    static long? Seconds(ref Args a, int index)
    {
        var number = a.Number(index);
        if (a.Failed)
            return null;
        if (!(number >= 0 && number < DateSerial.LastDay + 1))
        {
            a.Fail(CellError.Number);
            return null;
        }
        var seconds = DateSerial.ToSeconds(number);
        if (seconds >= (DateSerial.LastDay + 1L) * 86400)
        {
            a.Fail(CellError.Number);
            return null;
        }
        return seconds;
    }

    /// <summary>EDATE and EOMONTH: the day a number of months after a date, or the last day of that month.</summary>
    static Value Months(ref Args a, bool end)
    {
        // The date is read before the months (measured: EDATE(1/0,"a") is #DIV/0!), and both before the date is checked.
        a.Number(0);
        var months = Math.Truncate(a.Number(1));
        if (Day(ref a, 0) is not { } day)
            return a.Failure;
        var date1904 = a.E.Calc.Date1904;
        var (year, month, dayOfMonth) = DateSerial.ToDate(day, date1904);
        var total = year * 12L + (month - 1) + (long)Math.Clamp(months, -200000, 200000);
        if (total < (date1904 ? 1904 : 1900) * 12L || total >= 10000 * 12L)
            return Value.BadNumber;
        (year, month) = ((int)(total / 12), (int)(total % 12) + 1);
        // These two know the calendar as it was: the February of 1900 has 28 days here, though the days are counted as if it had 29.
        var last = year == 1900 && month == 2 ? 28 : DateSerial.DaysInMonth(year, month, date1904);
        // The day before the first one (the number 0) stays the day before the first of its month.
        if (dayOfMonth == 0 && !end)
            return DateSerial.FromDate(year, month, 1, date1904) is { } first ? first - 1 : Value.BadNumber;
        return DateSerial.FromDate(year, month, end ? last : Math.Min(dayOfMonth, last), date1904) is { } serial ? serial : Value.BadNumber;
    }
}
