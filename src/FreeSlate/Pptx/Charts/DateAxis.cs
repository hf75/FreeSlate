using System.Xml.Linq;

namespace FreeSlate.Pptx.Charts;

/// <summary>What an axis of dates counts, and what its labels lie apart in.</summary>
internal enum DateUnit
{
    Days,
    Months,
    Years,
}

/// <summary>So many days, months or years.</summary>
internal readonly record struct DateStep(int Every, DateUnit Unit);

/// <summary>
/// An axis of dates from its first unit to its last. What stands every so many days, months or years stands by the calendar,
/// from the first date on: every month on the day of the month of the first one, every seven days without regard to the months
/// (measured in print, and with 7,400 axes in Excel's object model: xlsx/print/c-dates, vbaexcel3/12).
/// </summary>
/// <param name="first">The first day of its first unit.</param>
/// <param name="count">How many units it has.</param>
/// <param name="unit">What it counts.</param>
internal sealed class DateAxis(DateTime first, int count, DateUnit unit)
{
    /// <summary>The day whose label tells how wide those of an axis may be: Tuesday, the 28th of the last December there is.</summary>
    public const double Widest = 2958462;

    /// <summary>The last day there is, 31.12.9999.</summary>
    public const double Last = 2958465;

    const int LastMonth = 9999 * 12 + 11;

    DateStep? found;

    /// <summary>How many of its units it has.</summary>
    public int Count => count;

    /// <summary>What it counts.</summary>
    public DateUnit Unit => unit;

    /// <summary>How far its labels, gridlines and marks lie apart where the chart says it.</summary>
    public DateStep? Said { get; init; }

    /// <summary>How far the smaller lines and marks lie apart where the chart says it.</summary>
    public DateStep? SaidMinor { get; init; }

    /// <summary>How far its labels, gridlines and marks lie apart: what the chart says, or was found last.</summary>
    public DateStep Major
    {
        get => Said ?? found ?? new(1, unit);
        set => found = value;
    }

    /// <summary>
    /// How far the smaller lines and marks lie apart. Where nobody says it they are the largest part of a greater step that
    /// divides it: ten days of twenty, three of nine, one of seven, a month of two (measured on 36 axes).
    /// </summary>
    public DateStep Minor
    {
        get
        {
            if (SaidMinor is { } said)
                return said;
            var part = Major.Every / 2;
            while (part > 1 && Major.Every % part != 0)
                part--;
            return Major with { Every = Math.Max(1, part) };
        }
    }

    /// <summary>The day a place on the axis stands for.</summary>
    public DateTime At(int place) => unit switch { DateUnit.Months => first.AddMonths(place), DateUnit.Years => first.AddYears(place), _ => first.AddDays(place) };

    /// <summary>The places so far apart, from the first on, that are not beyond <paramref name="last"/>.</summary>
    public IEnumerable<int> Places(DateStep step, int last)
    {
        for (long k = 0; Place(k * Math.Max(1, step.Every), step.Unit) is var place && place <= last; k++)
            yield return place;
    }

    int Place(long units, DateUnit of)
    {
        if (of <= unit)
            return (int)Math.Min(int.MaxValue, units);
        if (unit == DateUnit.Months)
            return (int)Math.Min(int.MaxValue, 12 * units);
        var months = of == DateUnit.Years ? 12 * units : units;
        return first.Year * 12 + first.Month - 1 + months > LastMonth ? int.MaxValue : (first.AddMonths((int)months) - first).Days;
    }

    /// <summary>How many days, months or years it spans: of greater units than its own the full ones between its ends, and one more.</summary>
    public int CountOf(DateUnit of) => of <= unit ? count : Places(new(1, of), count - 1).Count();

    /// <summary>
    /// What its labels tell: days as long as there are fewer than fifteen for each of the widest labels that stand side by side on
    /// the axis, then months, and years from 181 days or months for each on.
    /// </summary>
    /// <param name="room">The length of the axis.</param>
    /// <param name="wide">How much of it the widest word of a label takes.</param>
    public DateUnit Telling(double room, double wide)
    {
        var widest = Math.Max(1, Math.Floor(room / Math.Max(1e-6, wide) + 1e-9));
        return unit != DateUnit.Years && count >= 181 * widest ? DateUnit.Years : unit == DateUnit.Days && count >= 15 * widest ? DateUnit.Months : unit;
    }

    /// <summary>
    /// How far its labels lie apart where nobody says it: as close as they have room for it, by one or two days or whole weeks, by any
    /// number of months or years.
    /// </summary>
    /// <param name="room">The length of the axis.</param>
    /// <param name="wide">How much of it the widest word of a label takes.</param>
    /// <param name="apart">How far apart the labels lie at least.</param>
    /// <param name="slanted">Whether they are turned by hand and neither level nor upright: their distance is then reckoned in whole units.</param>
    public DateStep Fitting(double room, double wide, double apart, bool slanted = false)
    {
        var of = Telling(room, wide);
        var units = CountOf(of);
        for (var k = 0; ; k++)
        {
            var every = of != DateUnit.Days ? k + 1 : k < 2 ? k + 1 : 7 * (k - 1);
            var labels = Labels(units, every);
            if (labels == 1 || (slanted ? (units + 1) / labels * room / units >= apart - 1e-9 : labels <= Math.Floor(room / apart + 1e-9)))
                return new(every, of);
        }
    }

    /// <summary>
    /// The turn of labels nobody turned: none where the widest word of the first of them has room; else 45° if
    /// they fit side by side, reckoned in whole units where the step was found by itself; else 90°.
    /// </summary>
    /// <param name="room">The length of the axis.</param>
    /// <param name="level">The room the first label needs to stand level, with what keeps it from the next.</param>
    /// <param name="slanted">The room one turned by 45° needs.</param>
    public double Turn(double room, double level, double slanted)
    {
        var units = CountOf(Major.Unit);
        var labels = Labels(units, Major.Every);
        if (level <= room / labels)
            return 0;
        var apart = Said != null ? Major.Every * room / units : (units + 1) / labels * room / units;
        return apart >= slanted ? -45 : -90;
    }

    static int Labels(int units, int every) => (units + every - 1) / every;

    /// <summary>The unit a chart names (c:baseTimeUnit, c:majorTimeUnit, c:minorTimeUnit), or the one given.</summary>
    public static DateUnit Named(string? name, DateUnit other = DateUnit.Days) =>
        name switch { "days" => DateUnit.Days, "months" => DateUnit.Months, "years" => DateUnit.Years, _ => other };

    /// <summary>The step a chart gives an axis (c:majorUnit or c:minorUnit with its unit of time), null where it leaves that open.</summary>
    /// <param name="axis">The axis.</param>
    /// <param name="which">"major" or "minor".</param>
    /// <param name="unit">What the axis counts.</param>
    public static DateStep? Read(XElement axis, string which, DateUnit unit) =>
        ChartModel.Number(axis, which + "Unit") is > 0 and { } every ? new(Math.Max(1, (int)Math.Min(1e6, Math.Round(every))), Named(ChartModel.Val(axis, which + "TimeUnit"), unit)) : null;
}
