using System.Globalization;
using System.IO.Compression;
using System.Text;

namespace FreeSlate.Mashup;

/// <summary>
/// How a region writes numbers, dates and times, and the names it has for months and days. The data is the engine's own,
/// not that of the system it runs on: the same formula gives the same text everywhere, in a browser too.
/// </summary>
/// <remarks>
/// The table comes from Excel's answers: each of the 605 regions was asked to write the same numbers and dates, and the
/// patterns were found that write them so. A language alone (de) stands for the region Windows takes for it (de-DE).
/// </remarks>
sealed class MCulture
{
    static readonly Lazy<Dictionary<string, string>> Table = new(ReadTable);
    static readonly Dictionary<string, MCulture> Known = new(StringComparer.OrdinalIgnoreCase);

    readonly Calendar? calendar;

    MCulture(string name, NumberFormatInfo numbers, DateTimeFormatInfo dates, string era, Calendar? calendar)
    {
        (Name, Numbers, Dates, Era, this.calendar) = (name, numbers, dates, era, calendar);
    }

    /// <summary>The name of the region: "de-DE"; empty for the one that belongs to none.</summary>
    public string Name { get; }

    public NumberFormatInfo Numbers { get; }

    /// <summary>
    /// Names and patterns of dates. Its calendar is the Gregorian one also where the region has another: then days,
    /// months and years are to be had from <see cref="Parts"/>.
    /// </summary>
    public DateTimeFormatInfo Dates { get; }

    /// <summary>What stands for the years the region counts now: "A.D.", "n. Chr.".</summary>
    public string Era { get; }

    /// <summary>What the region writes numbers and dates like that belongs to none: English words, points and signs of the standards.</summary>
    public static MCulture Invariant { get; } = new("", NumberFormatInfo.InvariantInfo, DateTimeFormatInfo.InvariantInfo, "A.D.", null);

    /// <summary>A region by its name, in letters of either case and also written de_DE; null for a name that is none.</summary>
    public static MCulture? Find(string name)
    {
        if (name.Length == 0)
            return Invariant;
        lock (Known)
        {
            if (Known.TryGetValue(name, out var known))
                return known;
            if (!Table.Value.TryGetValue(name, out var line))
                return name.Contains('_') ? Find(name.Replace('_', '-')) : null;
            return Known[name] = line.StartsWith('=') ? Find(line[1..])!.Named(name) : Read(name, line);
        }
    }

    MCulture Named(string name) => new(name, Numbers, Dates, Era, calendar);

    static Dictionary<string, string> ReadTable()
    {
        using var stream = typeof(MCulture).Assembly.GetManifestResourceStream("mashupRegions.bin") ?? throw new InvalidOperationException("The table of regions is missing.");
        using var reader = new StreamReader(new DeflateStream(stream, CompressionMode.Decompress), Encoding.UTF8);
        var table = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        while (reader.ReadLine() is { } line)
        {
            var end = line.IndexOf('\t');
            table[line[..end]] = line[(end + 1)..];
        }
        return table;
    }

    /// <summary>
    /// A line of the table: first day of the week, rule for the first week and calendar; names of months, short ones,
    /// those beside the number of a day and short ones of these; names of days and short ones; the halves of the day, the
    /// era, separators; patterns; then what numbers, amounts and percentages are written with. What is empty is as before.
    /// </summary>
    static MCulture Read(string name, string line)
    {
        var fields = line.Split('\t');
        var months = Months(fields[1]);
        var shorts = fields[2].Length == 0 ? months : Months(fields[2]);
        var days = fields[5].Split('|');
        var dates = new DateTimeFormatInfo
        {
            FirstDayOfWeek = (DayOfWeek)(fields[0][0] - '0'),
            CalendarWeekRule = (CalendarWeekRule)(fields[0][1] - '0'),
            MonthNames = months,
            AbbreviatedMonthNames = shorts,
            MonthGenitiveNames = fields[3].Length == 0 ? months : Months(fields[3]),
            AbbreviatedMonthGenitiveNames = fields[4].Length == 0 ? shorts : Months(fields[4]),
            DayNames = days,
            AbbreviatedDayNames = fields[6].Length == 0 ? days : fields[6].Split('|'),
            AMDesignator = fields[7],
            PMDesignator = fields[8],
            DateSeparator = fields[10],
            TimeSeparator = fields[11],
            ShortDatePattern = fields[12],
            LongDatePattern = fields[13],
            MonthDayPattern = fields[14],
            YearMonthPattern = fields[15],
            ShortTimePattern = fields[16],
            LongTimePattern = fields[17],
            FullDateTimePattern = fields[13] + " " + fields[17],
        };
        var (point, group, sizes) = (fields[18], fields[19], Sizes(fields[20]));
        var numbers = new NumberFormatInfo
        {
            NumberDecimalSeparator = point,
            NumberGroupSeparator = group,
            NumberGroupSizes = sizes,
            NumberNegativePattern = Array.IndexOf(NumberWriter.NumberNegative, fields[21]),
            CurrencySymbol = fields[22],
            CurrencyDecimalSeparator = fields[23].Length == 0 ? point : fields[23],
            CurrencyGroupSeparator = fields[24].Length == 0 ? group : fields[24],
            CurrencyGroupSizes = fields[25].Length == 0 ? sizes : Sizes(fields[25]),
            CurrencyDecimalDigits = fields[26][0] - '0',
            CurrencyPositivePattern = Array.IndexOf(NumberWriter.CurrencyPositive, fields[27]),
            CurrencyNegativePattern = Array.IndexOf(NumberWriter.CurrencyNegative, fields[28]),
            PercentSymbol = fields[29],
            PercentDecimalSeparator = point,
            PercentGroupSeparator = group,
            PercentGroupSizes = sizes,
            PercentPositivePattern = Array.IndexOf(NumberWriter.PercentPositive, fields[30]),
            PercentNegativePattern = Array.IndexOf(NumberWriter.PercentNegative, fields[31]),
            NaNSymbol = fields[32],
            PositiveInfinitySymbol = "∞",
            NegativeInfinitySymbol = "-∞",
        };
        Calendar? calendar = fields[0][2] switch
        {
            // The last year two digits can mean, as measured: without it the calendars ask the system.
            'P' => new PersianCalendar { TwoDigitYearMax = 1429 },
            'T' => new ThaiBuddhistCalendar { TwoDigitYearMax = 2592 },
            'U' => new UmAlQuraCalendar { TwoDigitYearMax = 1451 },
            _ => null,
        };
        return new MCulture(name, NumberFormatInfo.ReadOnly(numbers), DateTimeFormatInfo.ReadOnly(dates), fields[9], calendar);

        // A thirteenth month has no name in these calendars.
        static string[] Months(string names) => [.. names.Split('|'), ""];

        static int[] Sizes(string sizes) => [.. sizes.Split(',').Select(s => int.Parse(s, CultureInfo.InvariantCulture))];
    }

    /// <summary>Whether the region counts its years otherwise than from Christ's birth.</summary>
    public bool HasOtherYears => calendar != null;

    /// <summary>The year, the month and the day of a moment in the calendar of the region.</summary>
    /// <exception cref="FormatException">The calendar does not reach that far.</exception>
    public (int Year, int Month, int Day) Parts(DateTime moment)
    {
        if (calendar == null)
            return (moment.Year, moment.Month, moment.Day);
        if (moment < calendar.MinSupportedDateTime || moment > calendar.MaxSupportedDateTime)
            throw new FormatException($"The calendar of {Name} does not reach the year {moment.Year}.");
        return (calendar.GetYear(moment), calendar.GetMonth(moment), calendar.GetDayOfMonth(moment));
    }

    /// <summary>The day the region's calendar has for a year, a month and a day; null where it has none.</summary>
    public DateTime? Moment(int year, int month, int day)
    {
        try
        {
            return calendar == null ? new DateTime(year, month, day) : calendar.ToDateTime(year, month, day, 0, 0, 0, 0);
        }
        catch (ArgumentOutOfRangeException)
        {
            return null;
        }
    }

    /// <summary>The year two digits stand for.</summary>
    public int FullYear(int year) => (calendar ?? Dates.Calendar).ToFourDigitYear(year);

    /// <summary>Whether the letters i and I belong to different letters here, with and without a dot (Turkish, Azerbaijani).</summary>
    bool HasDotlessI => Name.StartsWith("tr", StringComparison.OrdinalIgnoreCase) || Name.StartsWith("az", StringComparison.OrdinalIgnoreCase);

    // Measured: "ıiİI" becomes "IIİI" and "ıiii", in Turkish "IİİI" and "ıiiı".
    public string Upper(string text) => (HasDotlessI ? text.Replace('i', 'İ') : text).Replace('ı', 'I').ToUpperInvariant();

    public string Lower(string text) => (HasDotlessI ? text.Replace('I', 'ı') : text).Replace('İ', 'i').ToLowerInvariant();

    /// <summary>How the region orders words.</summary>
    /// <remarks>Of this the engine has no data of its own: it asks the system, which may know the region by a shorter name only, or none.</remarks>
    public CompareInfo Words
    {
        get
        {
            for (var name = Name; ;)
            {
                try
                {
                    return CultureInfo.GetCultureInfo(name).CompareInfo;
                }
                catch (CultureNotFoundException)
                {
                    var end = name.LastIndexOf('-');
                    if (name.Length == 0)
                        return CultureInfo.InvariantCulture.CompareInfo;
                    name = end < 0 ? "" : name[..end];
                }
            }
        }
    }
}
