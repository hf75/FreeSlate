using System.Globalization;

namespace FreeSlate.Mashup;

/// <summary>Reads dates, times and durations from texts, by a format or as a region writes them.</summary>
static class MomentReader
{
    static MException Wrong(MText text, string kind) => MException.Format($"The text is no {kind}.", text);

    static bool Read(string text, MCulture culture, string? format, out DateTimeOffset moment, out bool zoned)
    {
        zoned = true;
        const DateTimeStyles Styles = DateTimeStyles.AllowWhiteSpaces | DateTimeStyles.AssumeUniversal;
        return format != null ? DateTimeOffset.TryParseExact(text, format, culture.Dates, Styles, out moment) : DateTimeOffset.TryParse(text, culture.Dates, Styles, out moment);
    }

    public static MValue Date(MText text, MCulture culture, string? format = null) =>
        Read(text.Text, culture, format, out var moment, out _) ? new MDate(DateOnly.FromDateTime(moment.DateTime)) : throw Wrong(text, "date");

    public static MValue Time(MText text, MCulture culture, string? format = null) =>
        Read(text.Text, culture, format, out var moment, out _) ? new MTime(moment.TimeOfDay) : throw Wrong(text, "time");

    public static MValue DateTime(MText text, MCulture culture, string? format = null) =>
        Read(text.Text, culture, format, out var moment, out _) ? new MDateTime(moment.DateTime) : throw Wrong(text, "date with a time");

    public static MValue DateTimeZone(MText text, MCulture culture, MashupEngine engine, string? format = null) =>
        Read(text.Text, culture, format, out var moment, out _) ? new MDateTimeZone(moment) : throw Wrong(text, "date with a time and a zone");

    /// <summary>A duration as "days.hours:minutes:seconds": days alone, or hours and minutes at least.</summary>
    public static MValue Duration(MText text) =>
        TimeSpan.TryParse(text.Text, CultureInfo.InvariantCulture, out var length) ? new MDuration(length) : throw Wrong(text, "duration");
}
