using System.Globalization;

namespace FreeSlate.Mashup;

/// <summary>The functions of dates, times, moments and durations.</summary>
static class DateLibrary
{
    public static void Add(LibraryBuilder to)
    {
        to.Choices("Day", "Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday");
        // The name Windows has for the zone, whatever the system calls it.
        to.Value("TimeZone.Current", e => MText.Of(TimeZoneInfo.TryConvertIanaIdToWindowsId(e.Host.TimeZone.Id, out var windows) ? windows : e.Host.TimeZone.Id));
        Froms(to);
        Texts(to);
        Parts(to);
        Moves(to);
        Bounds(to);
        Nows(to);
        Durations(to);
    }

    // --- Moments of all kinds -------------------------------------------------------------------------------------

    /// <summary>The date and time a value of one of the kinds with a date tells.</summary>
    static DateTime Moment(MValue value) => value switch
    {
        MDate date => date.Start,
        MDateTime moment => moment.Moment,
        MDateTimeZone moment => moment.Moment.DateTime,
        _ => throw MException.Expression("The value has no date.", value),
    };

    /// <summary>The same for the kinds with a time: the time of a time counts from the first day.</summary>
    static DateTime Hours(MValue value) => value switch
    {
        MTime time => new DateTime(time.SinceMidnight.Ticks),
        MDateTime moment => moment.Moment,
        MDateTimeZone moment => moment.Moment.DateTime,
        _ => throw MException.Expression("The value has no time.", value),
    };

    /// <summary>A moment as a value of the kind another one has, with its zone.</summary>
    static MValue Like(MValue value, DateTime moment) => value switch
    {
        MDate => new MDate(DateOnly.FromDateTime(moment)),
        MTime => MTime.Around(moment.Ticks),
        MDateTime => new MDateTime(moment),
        _ => Zoned(moment, ((MDateTimeZone)value).Moment.Offset),
    };

    static MDateTimeZone Zoned(DateTime moment, TimeSpan offset)
    {
        try
        {
            return new MDateTimeZone(new DateTimeOffset(DateTime.SpecifyKind(moment, DateTimeKind.Unspecified), offset));
        }
        catch (ArgumentException)
        {
            throw Beyond();
        }
    }

    static MException Beyond() => MException.Expression("The date lies beyond the years 1 to 9999.");

    /// <summary>A function of a moment that is null for null.</summary>
    static void Of(LibraryBuilder to, string name, string parameters, string result, LibraryCode code) => to.Function(name, $"(dateTime as any{parameters}) as {result}", c => c.Has(0) ? code(c) : MNull.Value);

    // --- From other values ----------------------------------------------------------------------------------------

    static void Froms(LibraryBuilder to)
    {
        to.Function("Date.From", "(value as any, optional culture as nullable text) as nullable date", c => c[0] switch
        {
            MNull or MDate => c[0],
            MDateTime moment => new MDate(DateOnly.FromDateTime(moment.Moment)),
            MDateTimeZone moment => new MDate(DateOnly.FromDateTime(Local(c.Engine, moment).DateTime)),
            MNumber number => new MDate(DateOnly.FromDateTime(Numbered(number))),
            MText text => IsBlank(text) ? MNull.Value : MomentReader.Date(c.Engine, text, c.Culture(1)),
            _ => throw NoKindOf(c[0], "date"),
        });
        to.Function("Time.From", "(value as any, optional culture as nullable text) as nullable time", c => c[0] switch
        {
            MNull or MTime => c[0],
            MDateTime moment => new MTime(moment.Moment.TimeOfDay),
            MDateTimeZone moment => new MTime(Local(c.Engine, moment).TimeOfDay),
            MNumber number => number.Double is >= 0 and < 1 ? new MTime(Numbered(number).TimeOfDay) : throw MException.Format("A time is made of a number from 0 up to 1.", number),
            MText text => IsBlank(text) ? MNull.Value : MomentReader.Time(c.Engine, text, c.Culture(1)),
            _ => throw NoKindOf(c[0], "time"),
        });
        to.Function("DateTime.From", "(value as any, optional culture as nullable text) as nullable datetime", c => c[0] switch
        {
            MNull or MDateTime => c[0],
            MDate date => new MDateTime(date.Start),
            MTime time => new MDateTime(Zero + time.SinceMidnight),
            MDateTimeZone moment => new MDateTime(Local(c.Engine, moment).DateTime),
            MNumber number => new MDateTime(Numbered(number)),
            MText text => IsBlank(text) ? MNull.Value : MomentReader.DateTime(c.Engine, text, c.Culture(1)),
            _ => throw NoKindOf(c[0], "datetime"),
        });
        to.Function("DateTimeZone.From", "(value as any, optional culture as nullable text) as nullable datetimezone", c => c[0] switch
        {
            MNull or MDateTimeZone => c[0],
            MDate date => Here(c.Engine, date.Start),
            MTime time => Here(c.Engine, Zero + time.SinceMidnight),
            MDateTime moment => Here(c.Engine, moment.Moment),
            MNumber number => Here(c.Engine, Numbered(number)),
            MText text => IsBlank(text) ? MNull.Value : MomentReader.DateTimeZone(c.Engine, text, c.Culture(1)),
            _ => throw NoKindOf(c[0], "datetimezone"),
        });
        to.Function("DateTime.FromFileTime", "(fileTime as nullable number) as nullable datetime", c =>
            c[0] is MNumber ? new MDateTime(Local(c.Engine, FileTime(c)).DateTime) : MNull.Value);
        to.Function("DateTimeZone.FromFileTime", "(fileTime as nullable number) as nullable datetimezone", c =>
            c[0] is MNumber ? new MDateTimeZone(Local(c.Engine, FileTime(c))) : MNull.Value);
    }

    /// <summary>The day numbers count from.</summary>
    static readonly DateTime Zero = new(1899, 12, 30);

    static MException NoKindOf(MValue value, string kind) => MException.Format($"The value cannot be made a {kind}.", value);

    /// <summary>A text without a letter is null where it is to become another value.</summary>
    internal static bool IsBlank(MText text) => string.IsNullOrWhiteSpace(text.Text);

    /// <summary>The moment a number of days since the end of 1899 stands for; the part of a day counts forward, before that day too.</summary>
    static DateTime Numbered(MNumber number)
    {
        try
        {
            return DateTime.FromOADate(number.Double);
        }
        catch (ArgumentException)
        {
            throw MException.Format("The number is none that stands for a date.", number);
        }
    }

    static MDateTimeZone FileTime(Call call)
    {
        if (!((MNumber)call[0]).TryWhole(out var ticks) || ticks < 0 || ticks > DateTime.MaxValue.Ticks - FileTimeZero.Ticks)
            throw MException.Format("The number is no time of a file.", call[0]);
        return new MDateTimeZone(new DateTimeOffset(FileTimeZero.AddTicks(ticks), TimeSpan.Zero));
    }

    static readonly DateTime FileTimeZero = new(1601, 1, 1);

    /// <summary>A moment as the clocks here told it.</summary>
    internal static DateTimeOffset Local(MashupEngine engine, MDateTimeZone moment)
    {
        try
        {
            return TimeZoneInfo.ConvertTime(moment.Moment, engine.Host.TimeZone);
        }
        catch (ArgumentException)
        {
            throw Beyond();
        }
    }

    internal static MDateTimeZone Here(MashupEngine engine, DateTime moment) => Zoned(moment, engine.Host.TimeZone.GetUtcOffset(DateTime.SpecifyKind(moment, DateTimeKind.Unspecified)));

    // --- Texts ----------------------------------------------------------------------------------------------------

    static void Texts(LibraryBuilder to)
    {
        ToText("Date", "date", "nullable date", "d");
        ToText("Time", "time", "nullable time", "t");
        ToText("DateTime", "dateTime", "nullable datetime", "G");
        ToText("DateTimeZone", "dateTimeZone", "nullable datetimezone", "");
        FromText("Date", "nullable date", MomentReader.Date);
        FromText("Time", "nullable time", MomentReader.Time);
        FromText("DateTime", "nullable datetime", MomentReader.DateTime);
        FromText("DateTimeZone", "nullable datetimezone", MomentReader.DateTimeZone);

        void ToText(string kind, string parameter, string type, string usual) =>
            to.Function(kind + ".ToText", $"({parameter} as {type}, optional options as any, optional culture as nullable text) as nullable text", c =>
            {
                if (!c.Has(0))
                    return MNull.Value;
                var (format, culture) = Options(c, 1, true);
                if (c.Has(2))
                    culture = c.CultureOrUsual(2);
                return MText.Of(Written(c.Engine, c[0], format ?? usual, culture));
            });

        void FromText(string kind, string type, Func<MashupEngine, MText, MCulture, string?, MValue> read) =>
            to.Function(kind + ".FromText", $"(text as nullable text, optional options as any) as {type}", c =>
            {
                if (c[0] is not MText text)
                    return MNull.Value;
                // A text in place of the options names the region.
                var (format, culture) = c[1] is MText ? (null, c.Culture(1)) : Options(c, 1, false);
                if (IsBlank(text))
                    return MNull.Value;
                try
                {
                    return read(c.Engine, text, culture, format);
                }
                catch (MException wrong) when (format != null && ReferenceEquals(wrong.Detail, text))
                {
                    // Where a format was named, the error tells it.
                    throw MException.Format($"{wrong.Message} of the format \"{format}\"".Replace(". of", " of") + ".",
                        new MRecord(("Input", text), ("Format", MText.Of(format)), ("Culture", c[1] is MRecord options && options.Find("Culture") is { } named ? named : MNull.Value)));
                }
            });
    }

    static readonly string[] OptionNames = ["Format", "Culture"];

    /// <summary>A format and a region: a record of options, or the format alone.</summary>
    static (string? Format, MCulture Culture) Options(Call call, int parameter, bool usual)
    {
        switch (call[parameter])
        {
            case MNull:
                return (null, call.Engine.Culture);
            case MText format:
                return (format.Text, call.Engine.Culture);
            case MRecord options:
            {
                if (options.Names.FirstOrDefault(n => !OptionNames.Contains(n)) is { } unknown)
                    throw new MException("Parameter.Error", $"There is no option \"{unknown}\" here.", options);
                var (format, culture) = (options.Find("Format"), options.Find("Culture"));
                return (Text(format), Text(culture) is not { } region ? call.Engine.Culture
                    : MCulture.Find(region) ?? (usual ? call.Engine.Culture : throw MException.Format($"There is no region \"{region}\".", culture)));
            }
            default:
                throw MException.NotOfType(call[parameter], MType.Text);
        }

        static string? Text(MValue? value) => value switch
        {
            null or MNull => null,
            MText text => text.Text,
            _ => throw MException.NotOfType(value, MType.Text),
        };
    }

    /// <summary>A moment as a text; an empty format stands for the date and the time as the region writes them.</summary>
    public static string Written(MashupEngine engine, MValue value, string format, MCulture culture)
    {
        try
        {
            return value switch
            {
                MDate date => Write(date.Start, null, format.Length > 0 ? format : "G"),
                MTime time => Write(new DateTime(time.SinceMidnight.Ticks % TimeSpan.TicksPerDay), null, format.Length > 0 ? MomentWriter.HoursOf(format) : "G"),
                MDateTime moment => Write(moment.Moment, null, format.Length > 0 ? format : "G"),
                MDateTimeZone moment => Write(moment.Moment.DateTime, moment.Moment.Offset, format.Length > 0 ? format : $"{culture.Dates.ShortDatePattern} {culture.Dates.LongTimePattern} zzz"),
                _ => throw MException.NotOfType(value, MType.DateTime),
            };
        }
        catch (FormatException wrong)
        {
            throw MException.Expression(wrong.Message, MText.Of(format));
        }

        string Write(DateTime moment, TimeSpan? offset, string picture) =>
            MomentWriter.Write(moment, offset, picture, culture, at => engine.Host.TimeZone.GetUtcOffset(DateTime.SpecifyKind(at, DateTimeKind.Unspecified)));
    }

    // --- Parts ----------------------------------------------------------------------------------------------------

    static void Parts(LibraryBuilder to)
    {
        Of(to, "Date.Year", "", "nullable Int32.Type", c => MNumber.Of(Moment(c[0]).Year));
        Of(to, "Date.Month", "", "nullable Int32.Type", c => MNumber.Of(Moment(c[0]).Month));
        Of(to, "Date.Day", "", "nullable Int32.Type", c => MNumber.Of(Moment(c[0]).Day));
        Of(to, "Date.QuarterOfYear", "", "nullable Int32.Type", c => MNumber.Of((Moment(c[0]).Month + 2) / 3));
        Of(to, "Date.DayOfYear", "", "nullable Int32.Type", c => MNumber.Of(Moment(c[0]).DayOfYear));
        Of(to, "Date.DaysInMonth", "", "nullable Int32.Type", c => MNumber.Of(DateTime.DaysInMonth(Moment(c[0]).Year, Moment(c[0]).Month)));
        Of(to, "Date.IsLeapYear", "", "nullable logical", c => MLogical.Of(DateTime.IsLeapYear(Moment(c[0]).Year)));
        Of(to, "Date.DayOfWeek", ", optional firstDayOfWeek as nullable number", "nullable number", c => MNumber.Of(DaysInWeek(Moment(c[0]), First(c, 1))));
        Of(to, "Date.WeekOfMonth", ", optional firstDayOfWeek as nullable number", "nullable Int32.Type", c =>
        {
            var day = Moment(c[0]);
            return MNumber.Of((day.Day - 1 + DaysInWeek(day.AddDays(1 - day.Day), First(c, 1))) / 7 + 1);
        });
        Of(to, "Date.WeekOfYear", ", optional firstDayOfWeek as nullable number", "nullable Int32.Type", c =>
        {
            var day = Moment(c[0]);
            return MNumber.Of((day.DayOfYear - 1 + DaysInWeek(new DateTime(day.Year, 1, 1), First(c, 1))) / 7 + 1);
        });
        to.Function("Date.DayOfWeekName", "(date as any, optional culture as nullable text) as nullable text", c => c.Has(0) ? MText.Of(MomentWriter.Write(Moment(c[0]), null, "dddd", c.Culture(1))) : MNull.Value);
        to.Function("Date.MonthName", "(date as any, optional culture as nullable text) as nullable text", c => c.Has(0) ? MText.Of(MomentWriter.Write(Moment(c[0]), null, "MMMM", c.Culture(1))) : MNull.Value);
        Of(to, "Time.Hour", "", "nullable Int32.Type", c => MNumber.Of(Hours(c[0]).Hour));
        Of(to, "Time.Minute", "", "nullable Int32.Type", c => MNumber.Of(Hours(c[0]).Minute));
        Of(to, "Time.Second", "", "nullable number", c => Second(Hours(c[0])));
        to.Function("DateTime.Date", "(dateTime as any) as nullable date", c => c.Has(0) ? new MDate(DateOnly.FromDateTime(Moment(c[0]))) : MNull.Value);
        to.Function("DateTime.Time", "(dateTime as any) as nullable time", c => c.Has(0) ? c[0] is MTime ? c[0] : new MTime(Hours(c[0]).TimeOfDay) : MNull.Value);
        to.Function("DateTimeZone.ZoneHours", "(dateTimeZone as nullable datetimezone) as nullable Int32.Type", c => c[0] is MDateTimeZone moment ? MNumber.Of(moment.Moment.Offset.Hours) : MNull.Value);
        to.Function("DateTimeZone.ZoneMinutes", "(dateTimeZone as nullable datetimezone) as nullable Int32.Type", c => c[0] is MDateTimeZone moment ? MNumber.Of(moment.Moment.Offset.Minutes) : MNull.Value);

        to.Function("Date.ToRecord", "(date as date) as record", c => new MRecord(DateKeys, [.. DateParts(Moment(c[0]))], null));
        to.Function("Time.ToRecord", "(time as time) as record", c => new MRecord(TimeKeys, [.. TimeParts(Hours(c[0]))], null));
        to.Function("DateTime.ToRecord", "(dateTime as datetime) as record", c => new MRecord(MomentKeys, [.. DateParts(Moment(c[0])), .. TimeParts(Moment(c[0]))], null));
        to.Function("DateTimeZone.ToRecord", "(dateTimeZone as datetimezone) as record", c =>
        {
            var moment = ((MDateTimeZone)c[0]).Moment;
            return new MRecord(ZoneKeys, [.. DateParts(moment.DateTime), .. TimeParts(moment.DateTime), MNumber.Of(moment.Offset.Hours), MNumber.Of(moment.Offset.Minutes)], null);
        });
    }

    static readonly MKeys DateKeys = MKeys.Of("Year", "Month", "Day"), TimeKeys = MKeys.Of("Hour", "Minute", "Second");
    static readonly MKeys MomentKeys = MKeys.Of([.. DateKeys, .. TimeKeys]), ZoneKeys = MKeys.Of([.. MomentKeys, "ZoneHours", "ZoneMinutes"]);

    static MReference[] DateParts(DateTime moment) => [MNumber.Of(moment.Year), MNumber.Of(moment.Month), MNumber.Of(moment.Day)];

    static MReference[] TimeParts(DateTime moment) => [MNumber.Of(moment.Hour), MNumber.Of(moment.Minute), Second(moment)];

    /// <summary>The seconds with their fraction.</summary>
    static MNumber Second(DateTime moment)
    {
        var ticks = moment.Ticks % TimeSpan.TicksPerMinute;
        return ticks % TimeSpan.TicksPerSecond == 0 ? MNumber.Of(ticks / TimeSpan.TicksPerSecond) : MNumber.Of((double)((decimal)ticks / TimeSpan.TicksPerSecond));
    }

    /// <summary>The day a week begins with: the one an argument names, or that of the region.</summary>
    static int First(Call call, int parameter)
    {
        if (!call.Has(parameter))
            return (int)call.Engine.Culture.Dates.FirstDayOfWeek;
        var day = call.Whole(parameter);
        return day is >= 0 and <= 6 ? day : throw MException.Expression("The number stands for no day of the week.", call[parameter]);
    }

    /// <summary>How many days of the week have passed before a day.</summary>
    static int DaysInWeek(DateTime day, int first) => ((int)day.DayOfWeek - first + 7) % 7;

    // --- Moving ---------------------------------------------------------------------------------------------------

    static void Moves(LibraryBuilder to)
    {
        Move("Date.AddDays", "numberOfDays", (day, n) => day.AddDays(n));
        Move("Date.AddWeeks", "numberOfWeeks", (day, n) => day.AddDays(7.0 * n));
        Move("Date.AddMonths", "numberOfMonths", (day, n) => day.AddMonths(n));
        Move("Date.AddQuarters", "numberOfQuarters", (day, n) => day.AddMonths(checked(3 * n)));
        Move("Date.AddYears", "numberOfYears", (day, n) => day.AddYears(n));

        void Move(string name, string parameter, Func<DateTime, int, DateTime> move) => Of(to, name, $", {parameter} as number", "any", c =>
        {
            try
            {
                return Like(c[0], move(Moment(c[0]), c.Whole(1)));
            }
            catch (Exception e) when (e is ArgumentException or OverflowException)
            {
                throw Beyond();
            }
        });
    }

    // --- Where a day, a week, a month begins and ends ----------------------------------------------------------------

    static void Bounds(LibraryBuilder to)
    {
        Bound("Day", (d, _) => d.Date, d => d.AddDays(1));
        Bound("Month", (d, _) => Month(d), d => d.AddMonths(1));
        Bound("Quarter", (d, _) => Quarter(d), d => d.AddMonths(3));
        Bound("Year", (d, _) => Year(d), d => d.AddYears(1));
        Of(to, "Date.StartOfWeek", ", optional firstDayOfWeek as nullable number", "any", c => Start(c, d => Week(d, First(c, 1))));
        Of(to, "Date.EndOfWeek", ", optional firstDayOfWeek as nullable number", "any", c => End(c, d => Week(d, First(c, 1)), d => d.AddDays(7)));
        Of(to, "Time.StartOfHour", "", "any", c => Like(c[0], Hour(Hours(c[0]))));
        Of(to, "Time.EndOfHour", "", "any", c => Like(c[0], Hour(Hours(c[0])).AddTicks(TimeSpan.TicksPerHour - 1)));

        void Bound(string what, Func<DateTime, int, DateTime> start, Func<DateTime, DateTime> next)
        {
            Of(to, "Date.StartOf" + what, "", "any", c => Start(c, d => start(d, 0)));
            Of(to, "Date.EndOf" + what, "", "any", c => End(c, d => start(d, 0), next));
        }

        static MValue Start(Call call, Func<DateTime, DateTime> start)
        {
            try
            {
                return Like(call[0], start(Moment(call[0])));
            }
            catch (ArgumentException)
            {
                throw Beyond();
            }
        }

        // The end is the last tick before the next begins; of the last days there are no next.
        static MValue End(Call call, Func<DateTime, DateTime> start, Func<DateTime, DateTime> next)
        {
            var day = start(Moment(call[0]));
            DateTime end;
            try
            {
                end = next(day).AddTicks(-1);
            }
            catch (ArgumentException)
            {
                end = DateTime.MaxValue;
            }
            return Like(call[0], end);
        }
    }

    static DateTime Hour(DateTime moment) => new(moment.Ticks - moment.Ticks % TimeSpan.TicksPerHour);

    static DateTime Month(DateTime day) => new(day.Year, day.Month, 1);

    static DateTime Quarter(DateTime day) => new(day.Year, (day.Month - 1) / 3 * 3 + 1, 1);

    static DateTime Year(DateTime day) => new(day.Year, 1, 1);

    static DateTime Week(DateTime day, int first) => day.Date.AddDays(-DaysInWeek(day, first));

    // --- What the clock says --------------------------------------------------------------------------------------

    static void Nows(LibraryBuilder to)
    {
        to.Function("DateTime.LocalNow", "() as datetime", c => new MDateTime(TimeZoneInfo.ConvertTime(c.Engine.Host.Now, c.Engine.Host.TimeZone).DateTime));
        to.Function("DateTime.FixedLocalNow", "() as datetime", c => new MDateTime(LocalNow(c.Engine).DateTime));
        to.Function("DateTimeZone.LocalNow", "() as datetimezone", c => new MDateTimeZone(TimeZoneInfo.ConvertTime(c.Engine.Host.Now, c.Engine.Host.TimeZone)));
        to.Function("DateTimeZone.FixedLocalNow", "() as datetimezone", c => new MDateTimeZone(LocalNow(c.Engine)));
        to.Function("DateTimeZone.UtcNow", "() as datetimezone", c => new MDateTimeZone(c.Engine.Host.Now.ToUniversalTime()));
        to.Function("DateTimeZone.FixedUtcNow", "() as datetimezone", c => new MDateTimeZone(c.Engine.Now.ToUniversalTime()));
        to.Function("DateTimeZone.ToLocal", "(dateTimeZone as nullable datetimezone) as nullable datetimezone", c => c[0] is MDateTimeZone moment ? new MDateTimeZone(Local(c.Engine, moment)) : MNull.Value);
        to.Function("DateTimeZone.ToUtc", "(dateTimeZone as nullable datetimezone) as nullable datetimezone", c => c[0] is MDateTimeZone moment ? new MDateTimeZone(moment.Moment.ToUniversalTime()) : MNull.Value);
        to.Function("DateTimeZone.RemoveZone", "(dateTimeZone as nullable datetimezone) as nullable datetime", c => c[0] is MDateTimeZone moment ? new MDateTime(moment.Moment.DateTime) : MNull.Value);
        to.Function("DateTimeZone.SwitchZone", "(dateTimeZone as nullable datetimezone, timezoneHours as number, optional timezoneMinutes as nullable number) as nullable datetimezone", c =>
        {
            if (c[0] is not MDateTimeZone moment)
                return MNull.Value;
            try
            {
                return new MDateTimeZone(moment.Moment.ToOffset(Offset(c)));
            }
            catch (ArgumentException)
            {
                throw MException.Expression("No zone lies so far from universal time.");
            }
        });
        to.Function("DateTime.AddZone", "(dateTime as nullable datetime, timezoneHours as number, optional timezoneMinutes as nullable number) as nullable datetimezone",
            c => c[0] is MDateTime moment ? Zoned(moment.Moment, Offset(c)) : MNull.Value);

        // Whether a moment lies in the present day or week, in some of those before or behind it.
        Near(to, "Date", "Day", Moment, (d, _) => d.Date, (d, n) => d.AddDays(n), "days");
        Near(to, "Date", "Week", Moment, Week, (d, n) => d.AddDays(7.0 * n), "weeks");
        Near(to, "Date", "Month", Moment, (d, _) => Month(d), (d, n) => d.AddMonths(n), "months");
        Near(to, "Date", "Quarter", Moment, (d, _) => Quarter(d), (d, n) => d.AddMonths(checked(3 * n)), "quarters");
        Near(to, "Date", "Year", Moment, (d, _) => Year(d), (d, n) => d.AddYears(n), "years");
        Near(to, "DateTime", "Hour", Moment, (d, _) => Hour(d), (d, n) => d.AddHours(n), "hours");
        Near(to, "DateTime", "Minute", Moment, (d, _) => new DateTime(d.Ticks - d.Ticks % TimeSpan.TicksPerMinute), (d, n) => d.AddMinutes(n), "minutes");
        Near(to, "DateTime", "Second", Moment, (d, _) => new DateTime(d.Ticks - d.Ticks % TimeSpan.TicksPerSecond), (d, n) => d.AddSeconds(n), "seconds");
        Of(to, "Date.IsInYearToDate", "", "nullable logical", c =>
        {
            var (day, now) = (Moment(c[0]), LocalNow(c.Engine).DateTime);
            return MLogical.Of(day.Year == now.Year && day.Date <= now.Date);
        });
    }

    internal static DateTimeOffset LocalNow(MashupEngine engine) => TimeZoneInfo.ConvertTime(engine.Now, engine.Host.TimeZone);

    static TimeSpan Offset(Call call)
    {
        // Hours may have a fraction, minutes that are no whole ones are cut off.
        var minutes = Math.Truncate(call.Number(1) * 60 + call.Number(2, 0));
        var offset = Math.Abs(minutes) <= 14 * 60 ? TimeSpan.FromMinutes(minutes) : TimeSpan.MaxValue;
        return offset < TimeSpan.MaxValue ? offset : throw MException.Expression("No zone lies so far from universal time.");
    }

    static void Near(LibraryBuilder to, string group, string unit, Func<MValue, DateTime> moment, Func<DateTime, int, DateTime> start, Func<DateTime, int, DateTime> add, string counted)
    {
        Of(to, $"{group}.IsInCurrent{unit}", "", "nullable logical", c => In(c, 0, 1));
        Of(to, $"{group}.IsInNext{unit}", "", "nullable logical", c => In(c, 1, 1));
        Of(to, $"{group}.IsInPrevious{unit}", "", "nullable logical", c => In(c, -1, 1));
        Of(to, $"{group}.IsInNextN{unit}s", $", {counted} as number", "nullable logical", c => In(c, 1, c.Whole(1)));
        Of(to, $"{group}.IsInPreviousN{unit}s", $", {counted} as number", "nullable logical", c => In(c, -Math.Max(c.Whole(1), 0), c.Whole(1)));

        MLogical In(Call call, int first, int count)
        {
            var week = (int)call.Engine.Culture.Dates.FirstDayOfWeek;
            var now = start(LocalNow(call.Engine).DateTime, week);
            if (call[0] is not (MDate or MDateTime or MDateTimeZone))
                throw NoKindOf(call[0], "date");
            var there = moment(call[0]);
            try
            {
                return MLogical.Of(count > 0 && there >= add(now, first) && there < add(now, checked(first + count)));
            }
            catch (Exception e) when (e is ArgumentException or OverflowException)
            {
                throw Beyond();
            }
        }
    }

    // --- Durations ------------------------------------------------------------------------------------------------

    /// <summary>
    /// A length in one unit: times the part of the unit a tick is, not by the ticks of the unit. The last digit tells
    /// (measured: seven hours are 0.29166666666666663 days).
    /// </summary>
    internal static double Total(TimeSpan length, long unit) => length.Ticks * (1.0 / unit);

    static void Durations(LibraryBuilder to)
    {
        Part("Duration.Days", d => MNumber.Of(d.Days), "Int32.Type");
        Part("Duration.Hours", d => MNumber.Of(d.Hours), "Int32.Type");
        Part("Duration.Minutes", d => MNumber.Of(d.Minutes), "Int32.Type");
        Part("Duration.Seconds", Seconds);
        Part("Duration.TotalDays", d => MNumber.Of(Total(d, TimeSpan.TicksPerDay)));
        Part("Duration.TotalHours", d => MNumber.Of(Total(d, TimeSpan.TicksPerHour)));
        Part("Duration.TotalMinutes", d => MNumber.Of(Total(d, TimeSpan.TicksPerMinute)));
        Part("Duration.TotalSeconds", d => MNumber.Of(Total(d, TimeSpan.TicksPerSecond)));
        to.Function("Duration.ToRecord", "(duration as duration) as record", c =>
        {
            var length = ((MDuration)c[0]).Length;
            return new MRecord(DurationKeys, MNumber.Of(length.Days), MNumber.Of(length.Hours), MNumber.Of(length.Minutes), Seconds(length));
        });
        to.Function("Duration.ToText", "(duration as nullable duration, optional format as nullable text) as nullable text", c =>
            c.Has(1) ? throw MException.Expression("Durations have no formats.") : c[0] is MDuration length ? MText.Of(length.Length.ToString("c", CultureInfo.InvariantCulture)) : MNull.Value);
        to.Function("Duration.FromText", "(text as nullable text) as nullable duration", c => c[0] is MText text && !IsBlank(text) ? MomentReader.Duration(text) : MNull.Value);
        to.Function("Duration.From", "(value as any) as nullable duration", c => c[0] switch
        {
            MNull or MDuration => c[0],
            MNumber number => Math.Abs(number.Double) < TimeSpan.MaxValue.TotalDays ? MOperators.Multiply(new MDuration(TimeSpan.FromDays(1)), number) : throw NoKindOf(number, "duration"),
            MText text => IsBlank(text) ? MNull.Value : MomentReader.Duration(text),
            _ => throw NoKindOf(c[0], "duration"),
        });

        void Part(string name, Func<TimeSpan, MValue> part, string type = "number") => to.Function(name, $"(duration as nullable duration) as nullable {type}", c => c[0] is MDuration length ? part(length.Length) : MNull.Value);

        static MValue Seconds(TimeSpan length)
        {
            var ticks = length.Ticks % TimeSpan.TicksPerMinute;
            return ticks % TimeSpan.TicksPerSecond == 0 ? MNumber.Of(ticks / TimeSpan.TicksPerSecond) : MNumber.Of((double)((decimal)ticks / TimeSpan.TicksPerSecond));
        }
    }

    static readonly MKeys DurationKeys = MKeys.Of("Days", "Hours", "Minutes", "Seconds");
}
