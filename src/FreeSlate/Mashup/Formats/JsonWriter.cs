using System.Globalization;
using System.Text;

namespace FreeSlate.Mashup;

/// <summary>
/// Writes values as JSON the way Excel does (<c>Json.FromValue</c>): without blanks, all characters beyond ASCII and those
/// that control something as \uXXXX, moments as the standard of dates has them, numbers JSON has no words for as null.
/// </summary>
sealed class JsonWriter(CancellationToken cancel)
{
    readonly StringBuilder to = new();

    public static string Write(MValue value, CancellationToken cancel)
    {
        var writer = new JsonWriter(cancel);
        writer.Value(value);
        return writer.to.ToString();
    }

    void Value(MValue value)
    {
        if (DeepStack.IsLow)
        {
            DeepStack.Go(() =>
            {
                Value(value);
                return true;
            }, () => MException.Expression("The value is nested too deeply."));
            return;
        }
        cancel.ThrowIfCancellationRequested();
        if (to.Length > TextLibrary.Longest)
            throw TextLibrary.TooLong();
        switch (value)
        {
            case MNull:
                to.Append("null");
                break;
            case MLogical logical:
                to.Append(logical.IsTrue ? "true" : "false");
                break;
            case MNumber number:
                to.Append(double.IsFinite(number.Double) ? NumberText(number) : "null");
                break;
            case MText text:
                Text(text.Text);
                break;
            case MDate date:
                Moment(date.Date.ToDateTime(TimeOnly.MinValue), "yyyy'-'MM'-'dd");
                break;
            case MTime time:
                Moment(new DateTime(Math.Min(time.SinceMidnight.Ticks, TimeSpan.TicksPerDay - 1)), "HH':'mm':'ss.FFFFFFF");
                break;
            case MDateTime moment:
                Moment(moment.Moment, "yyyy'-'MM'-'dd'T'HH':'mm':'ss.FFFFFFF");
                break;
            case MDateTimeZone moment:
                Moment(moment.Moment.DateTime, "yyyy'-'MM'-'dd'T'HH':'mm':'ss.FFFFFFF", ZoneText(moment.Moment.Offset));
                break;
            case MDuration duration:
                to.Append('"').Append(LengthText(duration.Length)).Append('"');
                break;
            case MBinary binary:
                to.Append('"').Append(Convert.ToBase64String(binary.Bytes).Replace("/", "\\/")).Append('"');
                break;
            case MList list:
            {
                to.Append('[');
                var first = true;
                foreach (var item in list.Values)
                {
                    if (!first)
                        to.Append(',');
                    first = false;
                    Value(item);
                }
                to.Append(']');
                break;
            }
            case MRecord record:
                Record(record);
                break;
            case MTable table:
            {
                to.Append('[');
                var first = true;
                foreach (var row in table.Rows)
                {
                    if (!first)
                        to.Append(',');
                    first = false;
                    Record(row.TakenOut);
                }
                to.Append(']');
                break;
            }
            default:
                throw MException.Expression($"JSON has no form for a value of the kind {value.KindName}.", value);
        }
    }

    void Record(MRecord record)
    {
        to.Append('{');
        for (var i = 0; i < record.Count; i++)
        {
            if (i > 0)
                to.Append(',');
            Text(record.Names[i]);
            to.Append(':');
            Value(record[i].Value);
        }
        to.Append('}');
    }

    void Moment(DateTime moment, string format, string zone = "") => to.Append('"').Append(moment.ToString(format, CultureInfo.InvariantCulture)).Append(zone).Append('"');

    static string ZoneText(TimeSpan offset) => offset == TimeSpan.Zero ? "Z" : (offset < TimeSpan.Zero ? "-" : "+") + offset.ToString("hh':'mm", CultureInfo.InvariantCulture);

    /// <summary>A number with all its digits; a power of ten only where it is very small or very large.</summary>
    static string NumberText(MNumber number) => number.Double == 0 ? "0" : Math.Abs(number.Double) >= 1e15 && number.TryDecimal(out var exact) && decimal.Truncate(exact) == exact
        ? exact.ToString("0", CultureInfo.InvariantCulture) : MWriter.NumberText(number);

    /// <summary>A length of time as the standard writes it: days, then hours, minutes and seconds, each only where it is not zero.</summary>
    static string LengthText(TimeSpan length)
    {
        var text = new StringBuilder(length < TimeSpan.Zero ? "-P" : "P");
        var ticks = length.Ticks < 0 ? 0 - (ulong)length.Ticks : (ulong)length.Ticks;
        var (days, rest) = (ticks / TimeSpan.TicksPerDay, (long)(ticks % TimeSpan.TicksPerDay));
        if (days > 0)
            text.Append(CultureInfo.InvariantCulture, $"{days}D");
        if (rest > 0 || days == 0)
            text.Append('T');
        if (rest / TimeSpan.TicksPerHour is var hours && hours > 0)
            text.Append(CultureInfo.InvariantCulture, $"{hours}H");
        if (rest / TimeSpan.TicksPerMinute % 60 is var minutes && minutes > 0)
            text.Append(CultureInfo.InvariantCulture, $"{minutes}M");
        if (rest % TimeSpan.TicksPerMinute is var seconds && seconds > 0 || ticks == 0)
            text.Append(((decimal)(rest % TimeSpan.TicksPerMinute) / TimeSpan.TicksPerSecond).ToString("0.#######", CultureInfo.InvariantCulture)).Append('S');
        return text.ToString();
    }

    void Text(string text)
    {
        to.Append('"');
        foreach (var c in text)
        {
            if (c is '"' or '\\' or '/')
                to.Append('\\').Append(c);
            else if (c is < ' ' or > '\u007F')
                to.Append("\\u").Append(((int)c).ToString("x4", CultureInfo.InvariantCulture));
            else
                to.Append(c);
        }
        to.Append('"');
    }
}
