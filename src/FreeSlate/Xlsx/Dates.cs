using System.Globalization;

namespace FreeSlate.Xlsx;

/// <summary>
/// Dates as workbooks count them: a day is a number, its time the fraction. Day 1 is 1 January 1900, and the count
/// goes on as if 1900 had a 29 February (day 60, a day that never was: what Lotus 1-2-3 counted, and Excel after it);
/// workbooks that count from 1904 (see <see cref="FreeSlate.Workbook.Date1904"/>) begin with day 0 at 1 January 1904.
/// </summary>
public static class DateSerial
{
    /// <summary>The last day there is: 31 December 9999.</summary>
    public const int LastDay = 2958465;

    /// <summary>The distance between the two ways of counting: a day's number counted from 1900 less its number counted from 1904.</summary>
    public const int Shift1904 = 1462;

    /// <summary>The number of the days before 1 January of year 1 up to a date of the calendar in use today.</summary>
    static int DaysBefore(int year, int month, int day)
    {
        // Counted in years that begin with March, so the leap day is a year's last.
        year -= month <= 2 ? 1 : 0;
        var era = (year >= 0 ? year : year - 399) / 400;
        var yearOfEra = year - era * 400;
        var dayOfYear = (153 * (month + (month > 2 ? -3 : 9)) + 2) / 5 + day - 1;
        var dayOfEra = yearOfEra * 365 + yearOfEra / 4 - yearOfEra / 100 + dayOfYear;
        return era * 146097 + dayOfEra;
    }

    static readonly int Epoch = DaysBefore(1899, 12, 30);

    /// <summary>
    /// The number of a day. Months beyond the twelfth and days beyond the month's last count on into the next ones,
    /// those before the first back (month 14 of 2024 is February 2025, day 0 the day before a month's first).
    /// Null for a day before the first one or after the last.
    /// </summary>
    public static int? FromDate(int year, int month, int day, bool date1904 = false)
    {
        // Months outside 1..12 move the year.
        var months = (long)year * 12 + (month - 1);
        if (months < 0 || months >= 10000 * 12L)
            return null;
        (year, month) = ((int)(months / 12), (int)(months % 12) + 1);
        // The month's first day, then on by days: counted from 1900, the months before March 1900 are a day short of the
        // calendar, which makes room for the 29 February that never was.
        long first = DaysBefore(year, month, 1) - Epoch;
        if (date1904)
            first -= Shift1904;
        else if (year < 1900 || year == 1900 && month <= 2)
            first--;
        var serial = first + day - 1;
        return serial < 0 || serial > LastDay - (date1904 ? Shift1904 : 0) ? null : (int)serial;
    }

    /// <summary>
    /// The date of a day's number. Day 60 counted from 1900 reads as 29 February 1900, day 0 as the 0th of January 1900:
    /// what Excel shows for them.
    /// </summary>
    public static (int Year, int Month, int Day) ToDate(int serial, bool date1904 = false)
    {
        if (date1904)
            serial += Shift1904;
        else
        {
            if (serial == 60)
                return (1900, 2, 29);
            if (serial == 0)
                return (1900, 1, 0);
            if (serial < 60)
                serial++;
        }
        // The calendar's day from the count of days, in years that begin with March.
        var days = serial + Epoch;
        var era = (days >= 0 ? days : days - 146096) / 146097;
        var dayOfEra = days - era * 146097;
        var yearOfEra = (dayOfEra - dayOfEra / 1460 + dayOfEra / 36524 - dayOfEra / 146096) / 365;
        var dayOfYear = dayOfEra - (365 * yearOfEra + yearOfEra / 4 - yearOfEra / 100);
        var shifted = (5 * dayOfYear + 2) / 153;
        var day = dayOfYear - (153 * shifted + 2) / 5 + 1;
        var month = shifted < 10 ? shifted + 3 : shifted - 9;
        var year = yearOfEra + era * 400 + (month <= 2 ? 1 : 0);
        return (year, month, day);
    }

    /// <summary>
    /// The day of the week, 0 for Sunday to 6 for Saturday, as Excel names it: counted from 1900, the days before March
    /// 1900 are a day off the calendar (day 1, a Monday, is named a Sunday), the price of the leap day that never was.
    /// </summary>
    public static int DayOfWeek(int serial, bool date1904 = false) => date1904 ? (serial + 5) % 7 : (serial + 6) % 7;

    public static bool IsLeapYear(int year) => year % 4 == 0 && (year % 100 != 0 || year % 400 == 0);

    /// <summary>The number of days of a month; February 1900 has 29 where the count is from 1900.</summary>
    public static int DaysInMonth(int year, int month, bool date1904 = false) => month switch
    {
        2 => IsLeapYear(year) || year == 1900 && !date1904 ? 29 : 28,
        4 or 6 or 9 or 11 => 30,
        _ => 31,
    };

    /// <summary>
    /// A time of day as a day's fraction; hours, minutes and seconds beyond their range count on (90 minutes are an
    /// hour and a half).
    /// </summary>
    public static double FromTime(double hours, double minutes, double seconds) => (hours * 3600 + minutes * 60 + seconds) / 86400;

    /// <summary>A day's fraction as a time of day, to the second as Excel's HOUR, MINUTE and SECOND read it.</summary>
    public static (int Hour, int Minute, int Second) ToTime(double serial)
    {
        var seconds = ToSeconds(serial) % 86400;
        return ((int)(seconds / 3600), (int)(seconds / 60 % 60), (int)(seconds % 60));
    }

    /// <summary>
    /// A day's number with its time of day as whole seconds counted from the start of day 0, the way Excel reads the
    /// clock: half a second ahead, dropping what is less than a second. So 23:59:59.5 is the next day's first second,
    /// and the day, the hour, the minute and the second of a number all come from the same reading.
    /// </summary>
    public static long ToSeconds(double serial)
    {
        var moment = serial + 0.5 / 86400;
        var day = Math.Floor(moment);
        return (long)day * 86400 + Math.Min((long)Math.Floor((moment - day) * 86400), 86399);
    }

    static readonly DateTime Epoch1900 = new(1899, 12, 30), Epoch1904 = new(1904, 1, 1), March1900 = new(1900, 3, 1);

    /// <summary>The number of a date and time.</summary>
    public static double FromDateTime(DateTime date, bool date1904 = false)
    {
        if (date1904)
            return (date - Epoch1904).TotalDays;
        var days = (date - Epoch1900).TotalDays;
        // Before March 1900 the invented leap day is still to come: the numbers are one less.
        return date < March1900 ? days - 1 : days;
    }

    /// <summary>The date and time of a number, null where it names none (a negative number, or one beyond the year 9999).</summary>
    public static DateTime? ToDateTime(double serial, bool date1904 = false)
    {
        if (double.IsNaN(serial) || serial < 0 || serial >= 2958466)
            return null;
        if (date1904)
            return Epoch1904.AddTicks((long)Math.Round(serial * TimeSpan.TicksPerDay));
        // Day 60 is the 29 February 1900 that never was; it reads as 1 March.
        if (serial < 60)
            serial += 1;
        return Epoch1900.AddTicks((long)Math.Round(serial * TimeSpan.TicksPerDay));
    }

    /// <summary>Reads a date as markup writes it (ISO 8601, cells of type d).</summary>
    internal static bool TryParse(string text, bool date1904, out double serial)
    {
        serial = 0;
        var value = text.AsSpan().Trim();
        if (DateTime.TryParse(value, CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, out var date))
        {
            // A time of day alone reads as a time of today.
            serial = value.IndexOf('-') < 0 ? date.TimeOfDay.TotalDays : FromDateTime(DateTime.SpecifyKind(date, DateTimeKind.Unspecified), date1904);
            return true;
        }
        return false;
    }
}
