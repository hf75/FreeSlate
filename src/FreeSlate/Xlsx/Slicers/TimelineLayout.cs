using FreeSlate.Xlsx.Painting;

namespace FreeSlate.Xlsx.Slicers;

/// <summary>
/// Where the parts of a timeline lie in its box, in a device's pixels, measured in pictures of Excel's window at 18 zooms
/// from 50 to 400 percent and on its pages; all numbers are pixels at 100 percent:
/// <list type="bullet">
/// <item>8 are left at both sides. Below the header (its line is the 28th row, on paper, where the button is missing, the
/// 25th) stand the period and the level, the two rows of labels, the tiles 69 below the line and 17 high, and the scroll
/// bar 24 below the tiles' top. Nothing of it depends on the height of the box: what does not fit is cut off. At 75, 100,
/// 130 and 200 percent every row is where Excel has it, at some of the other zooms one or two of them a pixel beside.</item>
/// <item>Where a style makes a font larger, its row is as much higher as a line of the font is (1.22 of its size), and the
/// header as that of a slicer (measured with 8 to 20 points for each of the parts).</item>
/// <item>A tile is as wide as its days, by the widest of its labels (<see cref="SlicerFormats.TileWidth"/>): with Excel's
/// fonts 54 for 365 days of a year, 34 for 90 of a quarter, 42 for 30 of a month, 30 for a day; its last pixel, 1.5 of it,
/// is a gap.</item>
/// <item>The thumb and the band of the period in the scroll bar share the way between its buttons as the days do. Without
/// a scroll bar its buttons stand at both ends of the tiles, 7 beside them.</item>
/// </list>
/// </summary>
sealed class TimelineLayout
{
    /// <summary>The sizes of a timeline's fonts in points, 0 for the header where nothing is written there.</summary>
    public readonly record struct Fonts(double Header, double Label, double Level, double Upper, double Lower);

    readonly double unit, day;
    readonly bool paper;
    readonly Fonts fonts;

    /// <summary>How much higher the rows are than with Excel's own fonts: down to the period, the upper and the lower labels.</summary>
    readonly double first, second, third;

    /// <summary>The middles of the frame's lines: the pixels themselves on a screen.</summary>
    public double Left { get; }
    public double Top { get; }
    public double Right { get; }
    public double Bottom { get; }

    /// <summary>What lies between the sides, the end behind the last pixel.</summary>
    public double ContentLeft { get; }
    public double ContentRight { get; }

    /// <summary>A pixel by which the tiles reach further right on a screen, and all between the sides from right to left, where the margins are no whole pixels (measured at 130 percent).</summary>
    public int Beside => !paper && 8 * unit % 1 > 1e-6 ? 1 : 0;

    /// <summary>The room of the tiles and their labels.</summary>
    public double TilesLeft { get; }
    public double TilesRight { get; }

    /// <summary>Whether the buttons of the scroll bar stand beside the tiles, since it is hidden.</summary>
    public bool ButtonsBeside { get; }

    /// <summary>The row of the header's line, and those the texts of the first row and all below them are counted from.</summary>
    public double HeaderLine { get; }
    readonly double text, head;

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

    /// <summary>The days for which a tile has its width.</summary>
    static double Length(TimelineLevel level) => level switch { TimelineLevel.Years => 365, TimelineLevel.Quarters => 90, TimelineLevel.Months => 30, _ => 1 };

    /// <summary>How many days are in sight in a timeline of a width in pixels at 100 percent, whose tiles have another.</summary>
    public static double DaysIn(double width, TimelineLevel level, double tile) => Math.Max(0, width - 16) / (tile / Length(level));

    /// <summary>
    /// The height of a new timeline in points, by the sizes the style itself gives the fonts of its header, of the period, the
    /// level and the two rows of labels: 108 with those of Excel's own styles, 92.25 where it gives none (measured with 8, 14
    /// and 20 points for each of them and for some together; the numbers are such that all of the heights come out).
    /// </summary>
    public static double UsualHeight(double? header, double? label, double? level, double? upper, double? lower)
    {
        var texts = Math.Max(label ?? 0, level ?? 0);
        return Math.Floor(70.83 + HeaderHeight(header ?? 11) + (texts > 0 ? Line(texts) + 1.1 : 0) + Row(upper) + Row(lower)) * 0.75;

        static double Row(double? size) => size is { } points ? Line(points) : 12.9;
    }

    /// <summary>The height a header takes with a font of a size, in pixels at 100 percent (measured: 27 for 11 points, 47 for 20).</summary>
    public static double HeaderHeight(double points) => Math.Max(22, Em(points) * 5 / 3 + 2.83);

    /// <param name="tile">The width of a tile in pixels at 100 percent.</param>
    /// <param name="cells">The pixels in which the cells of the window's pane begin.</param>
    /// <param name="scrolled">The first day in sight; null for the one with which the timeline is shown first (<see cref="Shown"/>).</param>
    public TimelineLayout(SheetDevice device, Timeline timeline, (DateTime First, DateTime Last) bounds, Fonts fonts, double tile, double left, double top, double right, double bottom, (int X, int Y) cells, DateTime? scrolled)
    {
        this.fonts = fonts;
        (unit, paper) = (device.OnPaper ? 0.75 / device.Point * device.Percent / 100 : device.Percent / 100, device.OnPaper);
        if (paper)
            (Left, Top, Right, Bottom) = (left, top, right, bottom);
        else
        {
            // It is as large as a slicer in its place, but begins at the pixel nearest to its corner.
            // From right to left, where it is laid out turned round, that corner is the one at its end, and what lies on a pixel of the sheet at 130 percent
            // is counted to the one before it: the zoom is a little less than that as a number of 32 bits (r-timelines).
            var around = device.Sheet.View.RightToLeft;
            var (across, down) = (new ScreenPlaces(around ? (float)unit : unit, cells.X), new ScreenPlaces(unit, cells.Y));
            var wide = across.End(across.Of(right)) - across.First(across.Of(left));
            Left = around ? Math.Ceiling(right - 0.5) - wide : Math.Round(left, MidpointRounding.AwayFromZero);
            Top = Math.Round(top, MidpointRounding.AwayFromZero);
            (Right, Bottom) = (Left + wide, Top + down.End(down.Of(bottom)) - down.First(down.Of(top)));
        }
        var margin = paper ? 8 * unit : Math.Round(8 * unit);
        (ContentLeft, ContentRight) = (Left + margin, Math.Max(Left + margin, Right - margin));
        // Without a header its room stays but for 4 pixels (of the screen's own at any zoom), without the period's name all
        // stands a pixel higher, and where the level is missing too, nothing is left of their row.
        var texts = timeline.ShowSelectionLabel || timeline.ShowTimeLevel;
        var (bare, less) = (timeline.ShowHeader ? 0 : paper ? 4 * unit : 4 + Halves, !texts ? 27 * unit : timeline.ShowSelectionLabel ? 0 : unit);
        // In the window a header of more than the usual 11 points is a little higher (timelines with 16 points at 75, 100, 130 and 200 percent; with 20 it makes no pixel more).
        var header = Math.Max(22.9, Em(fonts.Header) * 5 / 3 + 2.83 + (paper || fonts.Header <= 11 ? 0 : 0.35)) - 27.27;
        HeaderLine = paper ? Top + (24 + header) * unit : Top + LineAt(header);
        first = texts ? Line(Math.Max(fonts.Label, fonts.Level)) - Line(10) : 0;
        second = first + Line(fonts.Upper) - Line(9);
        third = second + Line(fonts.Lower) - Line(9);
        text = HeaderLine - bare - (paper ? less : Math.Round(less));
        head = text + (paper || !texts ? 0 : Halves);

        Level = timeline.Level;
        day = tile / Length(Level) * unit;
        (First, End) = (bounds.First, bounds.Last >= bounds.First ? bounds.Last.AddDays(1) : bounds.First.AddDays(1));
        Days = Math.Max(1, (End - First).Days);
        ButtonsBeside = !timeline.ShowScrollBar;
        var beside = ButtonsBeside ? paper ? 21 * unit : Math.Round(21 * unit) : 0;
        (TilesLeft, TilesRight) = (ContentLeft + beside, Math.Max(ContentLeft + beside, ContentRight - beside));
        InSight = (TilesRight - TilesLeft) / day;
        Scrolled = Math.Clamp(scrolled is { } chosen ? (chosen - First).TotalDays : Shown(((timeline.ScrollPosition ?? First) - First).TotalDays, InSight, Days, InDays(timeline.Cache.Period)), 0, Days);

        (int Start, int End)? InDays((DateTime First, DateTime Last)? period) => period is var (from, last) && last >= First && from < End ? ((from - First).Days, (last - First).Days + 1) : null;
    }

    /// <summary>At 75, 125 and 175 percent, where many parts take halves of pixels, the header's line and what is below the first row stand a pixel lower.</summary>
    double Halves => unit * 4 % 2 == 1 ? 1 : 0;

    /// <summary>The row of the header's line on a screen, of a header so much higher than the usual one: 22, 27, 34 and 50 at 75, 100, 130 and 200 percent.</summary>
    double LineAt(double more) => Math.Floor(4.38 + (23.21 + more) * unit) + Halves;

    /// <summary>
    /// The first day in sight of a timeline that is shown the first time, by the one the file gives: the first of all where all
    /// have room, one that shows some of the period chosen (<see cref="Revealed"/>); a day after the last one that can stand at
    /// the left is taken as it is, and the rest stays empty.
    /// </summary>
    static double Shown(double at, double sight, int days, (int Start, int End)? period) => sight >= days ? 0 : Revealed(at, sight, days, period);

    /// <summary>
    /// The first day in sight after a change: where nothing of the period chosen is in sight, its middle comes to the middle,
    /// no further than the first and the last day (measured: May 2024 in a timeline from 2023 to 2025 that shows 238 days
    /// begins on 18 January 2024, on 11 May 2024 where it shows 11 days; the first quarter in part in sight stays where it is).
    /// </summary>
    public static double Revealed(double at, double sight, int days, (int Start, int End)? period) =>
        period is var (start, end) && (start >= at + sight || end <= at) ? Math.Clamp(start + (end - start) / 2 - Math.Floor(sight / 2), 0, Latest(sight, days)) : at;

    /// <summary>The first day that shows the last one, with a day more where all behind it fit exactly (370 of 1096 days begin with the 728th).</summary>
    public static double Latest(double sight, int days) => Math.Clamp(Math.Floor(Math.Round(days - sight, 6)) + 1, 0, days - 1);

    double Below(double pixels) => paper ? head + pixels * unit : head + Math.Round(pixels * unit, MidpointRounding.AwayFromZero);

    /// <summary>The baseline of a text of the first row.</summary>
    double FirstRow(double points, double usual)
    {
        var place = 18 + first - Below(points, usual);
        return paper ? text + (place + (first != 0 ? 0.4 : 0)) * unit : text + Math.Ceiling(place * unit - 0.1);
    }

    /// <summary>A font's size in pixels, the height of a line of Aptos Narrow of a size and what of it is below the baseline.</summary>
    static double Em(double points) => points * 96 / 72;

    static double Line(double points) => Em(points) * 1.2207;

    static double Below(double points, double usual) => Em(points - usual) * 0.2817;

    /// <summary>The baselines of the texts: the caption's, those of the period and of the level, whose lines end together, and those of the two rows of labels.</summary>
    public double CaptionBaseline
    {
        get
        {
            // In the middle of the header.
            var more = (HeaderLine - Top - (paper ? 24 * unit : LineAt(0))) / 2 + Em(fonts.Header - 11) * (0.9390 - 0.2817) / 2 * unit;
            return Top + (paper ? 16.4 * unit + more : Math.Floor(2.15 + 16 * unit) + Math.Floor(more + 0.35));
        }
    }

    // The parts of a pixel are those with which the rows come out as measured for larger fonts.
    public double LabelBaseline => FirstRow(fonts.Label, 10);
    public double LevelBaseline => FirstRow(fonts.Level, 9);
    public double UpperBaseline => Below(41 + second - Below(fonts.Upper, 9) + (second != 0 ? 0.23 : 0));
    public double LowerBaseline => Below(62 + third - Below(fonts.Lower, 9) + (third != 0 ? 0.23 : 0));

    public double TilesTop => Below(69 + third + (third != 0 ? 0.22 : 0));
    public double TilesBottom => TilesTop + (paper ? 16.2 * unit : Math.Round(16 * unit) + 1);

    /// <summary>The lines of the scroll bar's buttons and thumb: the upper and the lower one, and how far apart the sides of a button are.</summary>
    public double BarTop => ButtonsBeside ? TilesTop : TilesTop + (paper ? 24 * unit : Math.Round(16 * unit) + Math.Round(8 * unit));
    public double BarBottom => BarTop + (paper ? 15 * unit : Math.Round(15 * unit, MidpointRounding.AwayFromZero));
    public double ButtonWidth => paper ? 14 * unit : Math.Round(14 * unit, MidpointRounding.AwayFromZero);

    /// <summary>Where a day begins, of days counted from the first.</summary>
    public double At(double days)
    {
        var place = TilesLeft + (days - Scrolled) * day;
        return paper ? place : Math.Floor(place);
    }

    /// <summary>The day with which the tile begins that lies at the right of the border between two tiles nearest to a place; the earlier of two alike near (measured).</summary>
    public DateTime Border(double x)
    {
        foreach (var tile in Tiles())
        {
            var (from, to) = (At((tile.Start - First).TotalDays), At((tile.End - First).TotalDays));
            if (x < to)
                return x - from <= to - x ? tile.Start : tile.End;
        }
        return End;
    }

    /// <summary>The gap at the end of a tile: two points on paper.</summary>
    public double Gap => paper ? 8 * unit / 3 : Math.Floor(1.5 * unit);

    /// <summary>The button that clears the filter: the square its sign is drawn in.</summary>
    public (double Left, double Top, double Size) Clear
    {
        get
        {
            var size = Math.Floor(15.5 * unit);
            return (ContentRight - size, Top + Math.Round((HeaderLine - Top - size) / 2 + 0.25), size);
        }
    }

    /// <summary>The triangle after the level's name: its upper corners and its lower one.</summary>
    public (double Left, double Right, double Top, double Bottom) LevelSign
    {
        get
        {
            var top = Below((paper ? 12.1 : 12.5) + first - Below(fonts.Level, 9));
            return (ContentRight - 11 * unit, ContentRight - 4 * unit, top, top + 4 * unit);
        }
    }

    /// <summary>Where the level's name ends.</summary>
    public double LevelEnd => ContentRight - 17.5 * unit;

    /// <summary>The caption reaches up to the button that clears the filter.</summary>
    public double CaptionRight => ContentRight - (paper ? 0 : 19 * unit);

    /// <summary>The sides of the grip at an end of the period: 7 pixels beside it; null where it lies out of sight.</summary>
    public (double Left, double Right)? Handle(double at, bool right)
    {
        var wide = Math.Round(7 * unit);
        var (from, to) = right ? (at, at + wide) : (at - wide, at);
        return to <= TilesLeft - wide || from >= TilesRight ? null : (from, to);
    }

    // ---------------------------------------------------------------- the scroll bar

    double WayStart => ContentLeft + ButtonWidth + (paper ? 1.2 * unit : 1);

    /// <summary>The pixels a day takes of the way of the scroll bar.</summary>
    double Way => ContentRight - ContentLeft - 2 * ButtonWidth;

    /// <summary>The place of a day in the scroll bar, of days counted from the first.</summary>
    public double InBar(double days) => WayStart + days * Way / Days;

    /// <summary>The thumb's sides; null where all days are in sight.</summary>
    public (double Left, double Right)? Thumb
    {
        get
        {
            if (ButtonsBeside || InSight >= Days || Way < 1)
                return null;
            var length = paper ? Math.Max(16 * unit, InSight * Way / Days) : Math.Max(Math.Round(16 * unit), Math.Floor(InSight * Way / Days));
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
        while (tile < End && At((tile - First).TotalDays) < TilesRight)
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
        if (x < TilesLeft || x >= TilesRight || y < TilesTop || y >= TilesBottom || y >= Bottom)
            return null;
        foreach (var tile in Tiles())
        {
            if (x >= At((tile.Start - First).TotalDays) && x < At((tile.End - First).TotalDays))
                return tile;
        }
        return null;
    }
}
