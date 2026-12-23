using System.Globalization;

namespace FreeSlate.Mashup;

/// <summary>
/// Reads dates, times and durations from texts: as ISO 8601 writes them in any region, or as the region does, with much
/// left to the writer ("31. Dezember 2010", "Dec 31 2010"); or by a format and no other way.
/// </summary>
/// <remarks>
/// What texts are taken was measured, also by having each of the 605 regions read what it writes. A text for a date may
/// not tell a time, not even midnight, nor look like it, one for a time no date (<see cref="MCulture.ShowsTime"/>); but
/// what the region writes itself by its patterns is read whatever it looks like. What is told with the letter Z or the
/// offset +00:00 becomes the time of the place. Another offset ("+05:00") does so for a time alone; a date with a time
/// refuses it but for the kind that keeps it.
/// </remarks>
static partial class MomentReader
{
    const DateTimeStyles Loose = DateTimeStyles.AllowWhiteSpaces | DateTimeStyles.NoCurrentDateDefault | DateTimeStyles.RoundtripKind;

    /// <summary>What a text tells: a moment, whether it has a date and a time, and the zone it has one of.</summary>
    readonly record struct Told(DateTime Moment, bool HasDate, bool HasTime, TimeSpan? Offset, bool IsUniversal);

    /// <summary>What a text is asked for: the last is a moment with a zone.</summary>
    enum Sought { Date, Time, Moment, Zoned }

    // --- By kind --------------------------------------------------------------------------------------------------

    public static MValue Date(MashupEngine engine, MText text, MCulture culture, string? format = null)
    {
        if (Read(engine, text.Text, culture, format, Sought.Date) is not { HasDate: true } told || (format == null ? told.HasTime || told.Offset != null : told.Moment.TimeOfDay != TimeSpan.Zero) || Local(engine, told) is not { } moment)
            throw Wrong(text, "date");
        return new MDate(DateOnly.FromDateTime(moment));
    }

    public static MValue Time(MashupEngine engine, MText text, MCulture culture, string? format = null)
    {
        if (Read(engine, text.Text, culture, format, Sought.Time) is not { } told || told.HasDate && format == null || Local(engine, told with { IsUniversal = true }) is not { } moment)
            throw MException.Expression("The text is no time.", text);
        return new MTime(moment.TimeOfDay);
    }

    public static MValue DateTime(MashupEngine engine, MText text, MCulture culture, string? format = null) =>
        Read(engine, text.Text, culture, format, Sought.Moment) is { } told && Local(engine, told) is { } moment ? new MDateTime(told.HasDate ? moment : Today(engine) + moment.TimeOfDay) : throw Wrong(text, "date with a time");

    public static MValue DateTimeZone(MashupEngine engine, MText text, MCulture culture, string? format = null)
    {
        if (Read(engine, text.Text, culture, format, Sought.Zoned) is not { } told)
            throw Wrong(text, "date with a time and a zone");
        var moment = told.HasDate ? told.Moment : Today(engine) + told.Moment.TimeOfDay;
        try
        {
            return told.Offset is { } offset ? new MDateTimeZone(new DateTimeOffset(moment, offset)) : DateLibrary.Here(engine, moment);
        }
        catch (ArgumentException)
        {
            throw Wrong(text, "date with a time and a zone");
        }
    }

    /// <summary>The date, moment, time or duration a text tells; null for one that tells none.</summary>
    public static MValue? Any(MashupEngine engine, string text, MCulture culture)
    {
        // The dates and times the region writes are such, whatever else they look like.
        if ((Own(engine, text, culture, Sought.Date) ?? Own(engine, text, culture, Sought.Time) ?? Read(engine, text, culture, null, Sought.Moment)) is { } told)
        {
            if (told.Offset is { } offset && !told.IsUniversal)
            {
                try
                {
                    return new MDateTimeZone(new DateTimeOffset(told.HasDate ? told.Moment : Today(engine) + told.Moment.TimeOfDay, offset));
                }
                catch (ArgumentException)
                {
                    return null;
                }
            }
            if (Local(engine, told) is { } moment)
                return !told.HasDate ? new MTime(moment.TimeOfDay) : told.HasTime ? new MDateTime(moment) : new MDate(DateOnly.FromDateTime(moment));
        }
        return TryDuration(text, out var length) ? new MDuration(length) : null;
    }

    static MException Wrong(MText text, string kind) => MException.Format($"The text is no {kind}.", text);

    static DateTime Today(MashupEngine engine) => DateLibrary.LocalNow(engine).Date;

    /// <summary>The moment in the time of the place; null where the text tells an offset, which its kind has no room for.</summary>
    static DateTime? Local(MashupEngine engine, Told told)
    {
        if (told.Offset == null)
            return told.Moment;
        if (!told.IsUniversal)
            return null;
        try
        {
            var moment = told.Moment - told.Offset.Value;
            return moment + engine.Host.TimeZone.GetUtcOffset(new DateTimeOffset(moment, TimeSpan.Zero));
        }
        catch (ArgumentException)
        {
            return null;
        }
    }

    // --- Reading --------------------------------------------------------------------------------------------------

    static Told? Read(MashupEngine engine, string text, MCulture culture, string? format, Sought sought)
    {
        var isTime = sought == Sought.Time;
        if (format != null)
            return Exact(engine, text, culture, isTime ? MomentWriter.HoursRead(format) : format);
        if (Iso(text.AsSpan().Trim(), isTime) is { } told)
            return told;
        return Own(engine, text, culture, sought) ?? (isTime && culture.ShowsDate(text) ? null : Regional(engine, text, culture));
    }

    /// <summary>What the region writes itself: a date by its short and its long pattern, a time likewise, both by the two long ones; but no moment with a zone.</summary>
    static Told? Own(MashupEngine engine, string text, MCulture culture, Sought sought)
    {
        var dates = culture.Dates;
        var told = sought switch
        {
            Sought.Date => ByPicture(engine, text, dates.ShortDatePattern, culture) ?? ByPicture(engine, text, dates.LongDatePattern, culture),
            Sought.Time => ByPicture(engine, text, dates.ShortTimePattern, culture) ?? ByPicture(engine, text, dates.LongTimePattern, culture),
            Sought.Moment => ByPicture(engine, text, dates.FullDateTimePattern, culture),
            _ => null,
        };
        return told == null ? null : told.Value with { HasTime = sought != Sought.Date };
    }

    static Told? Exact(MashupEngine engine, string text, MCulture culture, string format)
    {
        var picture = MomentWriter.PictureOf(format, culture.Dates);
        if (culture.HasOtherYears && picture != null)
            return ByPicture(engine, text, picture, culture) is not { } day ? null : day.HasDate ? day : day with { Moment = Today(engine) + day.Moment.TimeOfDay, HasDate = true };
        try
        {
            if (!DateTimeOffset.TryParseExact(text, format, culture.Dates, DateTimeStyles.AssumeUniversal, out var told))
                return null;
            System.DateTime.TryParseExact(text, format, culture.Dates, DateTimeStyles.RoundtripKind, out var plain);
            var moment = told.DateTime;
            // What the format does not ask for .NET takes from the clock of the machine; here it is that of the host.
            if (picture != null && !Asks(picture, 'y'))
            {
                var now = DateLibrary.LocalNow(engine);
                if (Asks(picture, 'd') || Asks(picture, 'M'))
                {
                    if (moment.Day > System.DateTime.DaysInMonth(now.Year, moment.Month))
                        return null;
                    moment = moment.AddYears(now.Year - moment.Year);
                }
                else
                {
                    moment = now.Date + moment.TimeOfDay;
                }
            }
            return plain.Kind == DateTimeKind.Unspecified ? new Told(moment, true, true, null, false) : new Told(moment, true, true, told.Offset, plain.Kind == DateTimeKind.Utc);
        }
        catch (FormatException)
        {
            return null;
        }
    }

    /// <summary>Whether a picture has a letter outside of quotes, a d for the number of the day and not for its name.</summary>
    static bool Asks(string picture, char letter)
    {
        for (var i = 0; i < picture.Length; i++)
        {
            if (picture[i] is '\'' or '"')
            {
                i = picture.IndexOf(picture[i], i + 1);
                if (i < 0)
                    return false;
            }
            else if (picture[i] == '\\')
            {
                i++;
            }
            else if (picture[i] == letter)
            {
                var count = 1;
                while (i + count < picture.Length && picture[i + count] == letter)
                    count++;
                if (letter != 'd' || count <= 2)
                    return true;
                i += count - 1;
            }
        }
        return false;
    }

    /// <summary>
    /// ISO 8601: a year with a month and a day or without, with hyphens or none; the letter T and hours, minutes and
    /// seconds, with colons or none; Z or an offset. A time alone may leave out the T.
    /// </summary>
    static Told? Iso(ReadOnlySpan<char> text, bool time)
    {
        var at = 0;
        var date = new DateTime(1, 1, 1);
        if (!time)
        {
            if (Digits(text, ref at, 4) is not { } year)
                return null;
            var (month, day) = (1, 1);
            var hyphen = at < text.Length && text[at] == '-';
            if (hyphen || at < text.Length && char.IsAsciiDigit(text[at]))
            {
                at += hyphen ? 1 : 0;
                if (Digits(text, ref at, 2) is not { } m)
                    return null;
                month = m;
                if (at < text.Length && (hyphen ? text[at] == '-' : char.IsAsciiDigit(text[at])))
                {
                    at += hyphen ? 1 : 0;
                    if (Digits(text, ref at, 2) is not { } d)
                        return null;
                    day = d;
                }
                else if (!hyphen)
                {
                    return null;
                }
            }
            if (year < 1 || month is < 1 or > 12 || day < 1 || day > System.DateTime.DaysInMonth(year, month))
                return null;
            date = new DateTime(year, month, day);
            if (at == text.Length)
                return new Told(date, true, false, null, false);
            if (text[at++] != 'T')
                return null;
        }
        if (Digits(text, ref at, 2) is not { } hour)
            return null;
        var (minute, second, ticks) = (0, 0, 0L);
        var colon = at < text.Length && text[at] == ':';
        if (colon || at < text.Length && char.IsAsciiDigit(text[at]))
        {
            at += colon ? 1 : 0;
            if (Digits(text, ref at, 2) is not { } m)
                return null;
            minute = m;
            if (at < text.Length && (colon ? text[at] == ':' : char.IsAsciiDigit(text[at])))
            {
                at += colon ? 1 : 0;
                if (Digits(text, ref at, 2) is not { } s)
                    return null;
                second = s;
                if (at + 1 < text.Length && text[at] is '.' or ',' && char.IsAsciiDigit(text[at + 1]))
                {
                    var start = ++at;
                    while (at < text.Length && char.IsAsciiDigit(text[at]))
                        at++;
                    // Of a time alone there are no more than seven digits of a second (measured), behind a date the others are rounded.
                    if (time && at - start > 7)
                        return null;
                    ticks = (long)decimal.Round(decimal.Parse("0." + text[start..Math.Min(at, start + 20)].ToString(), CultureInfo.InvariantCulture) * TimeSpan.TicksPerSecond, MidpointRounding.AwayFromZero);
                }
            }
        }
        if (hour > 23 || minute > 59 || second > 59)
            return null;
        var moment = date + new TimeSpan(hour, minute, second) + new TimeSpan(ticks);
        if (at == text.Length)
            return new Told(moment, !time, true, null, false);
        if (text[at] is 'Z' or 'z' && at + 1 == text.Length)
            return new Told(moment, !time, true, TimeSpan.Zero, true);
        if (text[at] is not ('+' or '-'))
            return null;
        var sign = text[at++] == '-' ? -1 : 1;
        if (Digits(text, ref at, 2) is not { } hours)
            return null;
        var minutes = 0;
        if (at < text.Length)
        {
            at += text[at] == ':' ? 1 : 0;
            if (Digits(text, ref at, 2) is not { } m || at < text.Length)
                return null;
            minutes = m;
        }
        return hours * 60 + minutes <= 14 * 60 && minutes < 60 ? new Told(moment, !time, true, TimeSpan.FromMinutes(sign * (hours * 60 + minutes)), hours == 0 && minutes == 0) : null;

        static int? Digits(ReadOnlySpan<char> text, ref int at, int count)
        {
            if (at + count > text.Length)
                return null;
            var number = 0;
            for (var i = 0; i < count; i++)
            {
                if (!char.IsAsciiDigit(text[at + i]))
                    return null;
                number = number * 10 + text[at + i] - '0';
            }
            at += count;
            return number;
        }
    }

    /// <summary>As the region writes dates and times; .NET's reader knows the many ways to do so.</summary>
    static Told? Regional(MashupEngine engine, string text, MCulture culture)
    {
        if (culture.HasOtherYears && ByCalendar(engine, text, culture) is { } day)
            return day;
        // .NET's reader knows I and i for one letter.
        if (culture.HasDotlessI)
            text = culture.Lower(text);
        if (!System.DateTime.TryParse(text, culture.Reading, Loose, out var plain))
            return null;
        var hasDate = plain.Date != default;
        var moment = System.DateTime.SpecifyKind(plain, DateTimeKind.Unspecified);
        TimeSpan? offset = null;
        if (plain.Kind != DateTimeKind.Unspecified)
        {
            if (!DateTimeOffset.TryParse(text, culture.Reading, DateTimeStyles.AllowWhiteSpaces | DateTimeStyles.AssumeUniversal, out var zoned))
                return null;
            (moment, offset) = (hasDate ? zoned.DateTime : new DateTime(zoned.TimeOfDay.Ticks), zoned.Offset);
        }
        // A day without a year is one of this year: of the host's, not of the clock the reader looked at.
        if (hasDate && moment.Year == System.DateTime.Now.Year && !text.Contains(moment.Year.ToString(CultureInfo.InvariantCulture), StringComparison.Ordinal) && Numbers(text) < 3)
        {
            var year = DateLibrary.LocalNow(engine).Year;
            if (moment.Day > System.DateTime.DaysInMonth(year, moment.Month))
                return null;
            moment = moment.AddYears(year - moment.Year);
        }
        if (hasDate && culture.HasOtherYears)
        {
            if (culture.Moment(moment.Year, moment.Month, moment.Day) is not { } there)
                return null;
            moment = there + moment.TimeOfDay;
        }
        return new Told(moment, hasDate, moment.TimeOfDay != TimeSpan.Zero || culture.ShowsTime(text), offset, plain.Kind == DateTimeKind.Utc);
    }

    /// <summary>How many numbers a text has before its first colon.</summary>
    static int Numbers(string text)
    {
        var count = 0;
        for (var i = 0; i < text.Length && text[i] != ':'; i++)
        {
            if (char.IsAsciiDigit(text[i]) && (i == 0 || !char.IsAsciiDigit(text[i - 1])))
                count++;
        }
        return count;
    }

    // --- Durations ------------------------------------------------------------------------------------------------

    /// <summary>
    /// A duration: days alone; hours and minutes with days before and seconds behind them or not ("2.05:55:20.345");
    /// or as XML and ISO 8601 write it ("P1DT2H3M4.5S"), where a year has 365 days and a month 30.
    /// </summary>
    public static MDuration Duration(MText text) => TryDuration(text.Text, out var length) ? new MDuration(length) : throw MException.Expression("The text is no duration.", text);

    static bool TryDuration(string text, out TimeSpan length)
    {
        length = default;
        var rest = text.AsSpan().Trim();
        var negative = rest.StartsWith("-");
        if (negative)
            rest = rest[1..];
        try
        {
            if ((rest.StartsWith("P") ? Periods(rest[1..]) : Clock(rest)) is not { } told)
                return false;
            length = negative ? -told : told;
            return true;
        }
        catch (OverflowException)
        {
            // Longer than durations can be.
            return false;
        }
    }

    static TimeSpan? Clock(ReadOnlySpan<char> text)
    {
        var at = 0;
        if (Number(text, ref at, 8) is not { } days)
            return null;
        if (at == text.Length)
            return new TimeSpan(checked(days * TimeSpan.TicksPerDay));
        var hours = days;
        if (text[at] == '.')
        {
            at++;
            if (Number(text, ref at, 2) is not { } h)
                return null;
            hours = h;
        }
        else
        {
            days = 0;
        }
        if (hours > 23 || at == text.Length || text[at++] != ':' || Number(text, ref at, 2) is not (<= 59 and var minutes))
            return null;
        var (seconds, ticks) = (0L, 0L);
        if (at < text.Length)
        {
            if (text[at++] != ':' || Number(text, ref at, 2) is not (<= 59 and var s))
                return null;
            seconds = s;
            if (at < text.Length)
            {
                var start = at + 1;
                if (text[at++] != '.' || Number(text, ref at, 7) is not { } fraction)
                    return null;
                ticks = fraction;
                for (var i = at - start; i < 7; i++)
                    ticks *= 10;
            }
        }
        return at < text.Length ? null : new TimeSpan(checked(days * TimeSpan.TicksPerDay + hours * TimeSpan.TicksPerHour + minutes * TimeSpan.TicksPerMinute + seconds * TimeSpan.TicksPerSecond + ticks));
    }

    static long? Number(ReadOnlySpan<char> text, ref int at, int most)
    {
        var (start, number) = (at, 0L);
        while (at < text.Length && char.IsAsciiDigit(text[at]))
        {
            if (at - start == most)
                return null;
            number = number * 10 + text[at++] - '0';
        }
        return at > start ? number : null;
    }

    static TimeSpan? Periods(ReadOnlySpan<char> text)
    {
        var (at, ticks, time, last) = (0, 0m, false, -1);
        const string Letters = "YMDHmS";
        ReadOnlySpan<long> lengths = [365 * TimeSpan.TicksPerDay, 30 * TimeSpan.TicksPerDay, TimeSpan.TicksPerDay, TimeSpan.TicksPerHour, TimeSpan.TicksPerMinute, TimeSpan.TicksPerSecond];
        while (at < text.Length)
        {
            if (text[at] == 'T')
            {
                if (time || ++at == text.Length)
                    return null;
                time = true;
                continue;
            }
            var start = at;
            if (Number(text, ref at, 9) == null)
                return null;
            var fraction = at < text.Length && text[at] == '.';
            if (fraction)
            {
                at++;
                if (Number(text, ref at, 15) == null)
                    return null;
            }
            var amount = decimal.Parse(text[start..at], CultureInfo.InvariantCulture);
            if (at == text.Length)
                return null;
            var letter = text[at++];
            // An M before the T counts months, one behind it minutes.
            var unit = Letters.IndexOf(time && letter == 'M' ? 'm' : letter);
            if (unit <= last || letter == 'm' || unit >= 3 != time || fraction && letter != 'S')
                return null;
            last = unit;
            ticks += amount * lengths[unit];
        }
        return last < 0 ? null : new TimeSpan(checked((long)decimal.Truncate(ticks)));
    }
}
