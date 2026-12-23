using FreeSlate.Xlsx.Painting;

namespace FreeSlate.Xlsx.Slicers;

/// <summary>
/// Where the parts of a timeline lie in its box, in a device's pixels, measured in pictures of Excel's window at 75, 100,
/// 130 and 200 percent and on its pages; all numbers are pixels at 100 percent:
/// <list type="bullet">
/// <item>8 are left at both sides. Below the header (its line is the 28th row, on paper, where the button is missing, the
/// 25th) stand the period and the level, the two rows of labels, the tiles 69 below the line and 16.5 high, and the
/// scroll bar 24 below the tiles' top. Nothing of it depends on the height of the box: what does not fit is cut off.</item>
/// <item>A tile is as wide as its days: 54 for 365 days of a year, 34 for 90 of a quarter, 42 for 30 of a month, 30 for a
/// day; its last pixel, 1.5 of it, is a gap.</item>
/// <item>The thumb and the band of the period in the scroll bar share the way between its buttons as the days do.</item>
/// </list>
/// </summary>
sealed class TimelineLayout
{
    readonly double unit, day;
    readonly bool paper;

    /// <summary>The middles of the frame's lines: the pixels themselves on a screen.</summary>
    public double Left { get; }
    public double Top { get; }
    public double Right { get; }
    public double Bottom { get; }

    /// <summary>What lies between the sides, the end behind the last pixel.</summary>
    public double ContentLeft { get; }
    public double ContentRight { get; }

    /// <summary>The row of the header's line, and the row the parts below are counted from (which is not the same below 100 percent).</summary>
    public double HeaderLine { get; }
    readonly double head;

    public TimelineLevel Level { get; }

    /// <summary>The days the timeline reaches over: from the first to the one behind the last.</summary>
    public DateTime First { get; }
    public DateTime End { get; }

    /// <summary>The days between them, and how many are scrolled out of sight.</summary>
    public int Days { get; }
    public double Scrolled { get; }

    /// <summary>How many days are in sight.</summary>
    public double InSight { get; }

    /// <summary>The first day that can stand at the left.</summary>
    public double LastScrolled => Math.Max(0, Days - InSight);

    public double Unit => unit;

    /// <summary>A day's width.</summary>
    static double DayWidth(TimelineLevel level) => level switch { TimelineLevel.Years => 54 / 365.0, TimelineLevel.Quarters => 34 / 90.0, TimelineLevel.Months => 42 / 30.0, _ => 30 };

    /// <summary>How many days are in sight in a timeline of a width in pixels at 100 percent.</summary>
    public static double DaysIn(double width, TimelineLevel level) => Math.Max(0, width - 16) / DayWidth(level);

    /// <param name="scrolled">The first day in sight; null for the one the file says.</param>
    public TimelineLayout(SheetDevice device, Timeline timeline, (DateTime First, DateTime Last) bounds, double left, double top, double right, double bottom, DateTime? scrolled)
    {
        (unit, paper) = (device.OnPaper ? 0.75 / device.Point * device.Percent / 100 : device.Percent / 100, device.OnPaper);
        if (paper)
            (Left, Top, Right, Bottom) = (left, top, right, bottom);
        else
        {
            (Left, Top) = (Math.Round(left), Math.Round(top));
            (Right, Bottom) = (Left + Math.Ceiling(right) - Math.Floor(left), Top + Math.Ceiling(bottom) - Math.Floor(top));
        }
        var margin = paper ? 8 * unit : Math.Round(8 * unit);
        (ContentLeft, ContentRight) = (Left + margin, Math.Max(Left + margin, Right - margin));
        // Without a header its room stays but for 4 pixels, without the period's name all stands a pixel higher.
        var less = (timeline.ShowHeader ? 0 : 4 * unit) + (timeline.ShowSelectionLabel ? 0 : unit);
        HeaderLine = paper ? Top + 24 * unit : Top + Math.Floor(5.2 + 22.4 * unit);
        head = HeaderLine + (!paper && unit < 1 ? 1 : 0) - (paper ? less : Math.Round(less));

        Level = timeline.Level;
        day = DayWidth(Level) * unit;
        (First, End) = (bounds.First, bounds.Last >= bounds.First ? bounds.Last.AddDays(1) : bounds.First.AddDays(1));
        Days = Math.Max(1, (End - First).Days);
        InSight = (ContentRight - ContentLeft) / day;
        Scrolled = Math.Clamp(((scrolled ?? timeline.ScrollPosition ?? First) - First).TotalDays, 0, LastScrolled);
    }

    double Below(double pixels) => paper ? head + pixels * unit : head + Math.Round(pixels * unit, MidpointRounding.AwayFromZero);

    /// <summary>The baselines of the texts: the caption's, the one the period and the level share, those of the two rows of labels.</summary>
    public double CaptionBaseline => paper ? Top + 16.4 * unit : Top + Math.Floor(17.4 * unit + 0.95);
    public double LabelBaseline => Below(18);
    public double UpperBaseline => Below(41);
    public double LowerBaseline => Below(62);

    public double TilesTop => Below(69);
    public double TilesBottom => TilesTop + (paper ? 16.2 * unit : Math.Ceiling(16.5 * unit));

    /// <summary>The lines of the scroll bar's buttons and thumb: the upper and the lower one, and how far apart the sides of a button are.</summary>
    public double BarTop => TilesTop + (paper ? 24 * unit : Math.Round(24 * unit));
    public double BarBottom => BarTop + (paper ? 15 * unit : Math.Round(15 * unit, MidpointRounding.AwayFromZero));
    public double ButtonWidth => paper ? 14 * unit : Math.Round(14 * unit, MidpointRounding.AwayFromZero);

    /// <summary>Where a day begins, of days counted from the first.</summary>
    public double At(double days)
    {
        var place = ContentLeft + (days - Scrolled) * day;
        return paper ? place : Math.Floor(place);
    }

    /// <summary>The gap at the end of a tile.</summary>
    public double Gap => paper ? 1.5 * unit : Math.Floor(1.5 * unit);

    /// <summary>The button that clears the filter: the square its sign is drawn in.</summary>
    public (double Left, double Top, double Size) Clear
    {
        get
        {
            var size = Math.Round(15.5 * unit);
            return (ContentRight - size, Top + Math.Round((HeaderLine - Top - size) / 2 + 0.25), size);
        }
    }

    /// <summary>The triangle after the level's name: its upper corners and its lower one.</summary>
    public (double Left, double Right, double Top, double Bottom) LevelSign
    {
        get
        {
            var top = Below(paper ? 12.1 : 12.5);
            return (ContentRight - 11 * unit, ContentRight - 4 * unit, top, top + 4 * unit);
        }
    }

    /// <summary>Where the level's name ends.</summary>
    public double LevelEnd => ContentRight - 17.5 * unit;

    // ---------------------------------------------------------------- the scroll bar

    double WayStart => ContentLeft + ButtonWidth + (paper ? 1.2 * unit : 1);

    /// <summary>The pixels a day takes of the way of the scroll bar.</summary>
    double Way => ContentRight - ContentLeft - ButtonWidth;

    /// <summary>The place of a day in the scroll bar, of days counted from the first.</summary>
    public double InBar(double days) => WayStart + days * Way / Days;

    /// <summary>The thumb's sides; null where all days are in sight.</summary>
    public (double Left, double Right)? Thumb
    {
        get
        {
            if (InSight >= Days || Way < 1)
                return null;
            var length = Math.Max(16, paper ? InSight * Way / Days : Math.Floor(InSight * Way / Days));
            var last = ContentRight - ButtonWidth - 2 * (paper ? unit : 1);
            var start = Math.Max(WayStart, Math.Min(InBar(Scrolled), last - length));
            return paper ? (start, start + length) : (Math.Round(start), Math.Round(start) + length);
        }
    }

    // ---------------------------------------------------------------- tiles

    /// <summary>The first day of the tile a day lies in.</summary>
    public static DateTime Start(DateTime day, TimelineLevel level) => level switch
    {
        TimelineLevel.Years => new DateTime(day.Year, 1, 1),
        TimelineLevel.Quarters => new DateTime(day.Year, (day.Month - 1) / 3 * 3 + 1, 1),
        TimelineLevel.Months => new DateTime(day.Year, day.Month, 1),
        _ => day.Date,
    };

    /// <summary>The first day of the tile after one that begins on a day; the last day there is where none comes after it.</summary>
    public static DateTime Next(DateTime start, TimelineLevel level)
    {
        if (start.Year >= 9999 && (level == TimelineLevel.Years || start.Month >= 10 && level == TimelineLevel.Quarters || start.Month == 12 && (level == TimelineLevel.Months || start.Day == 31)))
            return DateTime.MaxValue.Date;
        return level switch { TimelineLevel.Years => start.AddYears(1), TimelineLevel.Quarters => start.AddMonths(3), TimelineLevel.Months => start.AddMonths(1), _ => start.AddDays(1) };
    }

    /// <summary>The first day of the tile before one that begins on a day.</summary>
    public static DateTime Before(DateTime start, TimelineLevel level) => start.Year <= 1 ? start : Start(start.AddDays(-1), level);

    /// <summary>The tiles in sight, also those of which only a part is, and the day after each.</summary>
    public IEnumerable<(DateTime Start, DateTime End)> Tiles()
    {
        var tile = Start(First.AddDays(Math.Floor(Scrolled)), Level);
        while (tile < End && At((tile - First).TotalDays) < ContentRight)
        {
            var next = Next(tile, Level);
            if (next <= tile)
                yield break;
            yield return (tile, next);
            tile = next;
        }
    }

    /// <summary>The tile at a place; null for none.</summary>
    public (DateTime Start, DateTime End)? TileAt(double x, double y)
    {
        if (x < ContentLeft || x >= ContentRight || y < TilesTop || y >= TilesBottom || y >= Bottom)
            return null;
        foreach (var tile in Tiles())
        {
            if (x >= At((tile.Start - First).TotalDays) && x < At((tile.End - First).TotalDays))
                return tile;
        }
        return null;
    }
}
