using FreeSlate.Text;
using FreeSlate.Xlsx.Painting;

namespace FreeSlate.Xlsx.Slicers;

/// <summary>
/// Where the parts of a slicer lie in its box, in a device's pixels, measured in pictures of Excel's window at 18 zooms from
/// 50 to 400 percent and on its pages; all numbers are pixels at 100 percent:
/// <list type="bullet">
/// <item>9 are left around the header and the items. The header is as high as its font asks, at least 23 (measured: its line
/// is the 22nd, 27th, 33rd and 47th row for Calibri of 8, 11, 14 and 20 points); its line is the last row of it, the items
/// begin 5 below. Without a header they begin 9 below the frame. In a box that is lower the header is as low as that, and
/// nothing is below it, the frame's line neither.</item>
/// <item>The items' columns share the room, 3 apart, in whole pixels. An item is as high as the slicer says, in whole
/// pixels, and the next one stands 3 below: 5 at 150 percent.</item>
/// <item>Where not all rows fit, a scroll bar 17 wide takes 22 of the room. Its thumb runs between two arrows, for which
/// 19 are kept at both ends, and is as much of the way long as whole rows are in sight.</item>
/// <item>A slicer that is out of date has a bar of 35 right below its header, with a word 7 from the left and a button of 71 by
/// 19 that ends 7 from the right. What the word has room for is 84 less than the slicer is wide.</item>
/// </list>
/// On paper the box is as wide and high as its cells are printed; the header, the room around the items and their rows keep
/// their sizes (19 points and 2.25 between them), so that a row less or a part of one may be in sight. That is how Excel
/// prints without a window; from one that is shown on a screen of 96 pixels per inch its rows are as much lower as the box is.
/// </summary>
sealed class SlicerLayout
{
    const double Margin = 9, Space = 3, Bar = 17, BarRoom = 22, NoticeHeight = 35;

    readonly double unit;
    readonly bool paper;

    /// <summary>How far apart the rows of items begin, and how wide the scroll bar is.</summary>
    readonly double pitch, bar;

    /// <summary>The frame's pixels, its lines among them.</summary>
    public int Left { get; }
    public int Top { get; }
    public int Right { get; }
    public int Bottom { get; }

    /// <summary>The corner of the box itself, which may lie between pixels.</summary>
    readonly double left, top, right, bottom;

    public bool HasHeader { get; }

    /// <summary>Where the header ends: behind the last pixel of its line.</summary>
    public int HeaderEnd { get; }

    /// <summary>
    /// From where to where the header's line goes. On the screen it begins and ends as many whole pixels within the frame as
    /// 9 are at the zoom, 12 at 130 percent, which is not always where the items do.
    /// </summary>
    public (int From, int To) HeaderLine => paper ? (ItemsLeft, BarRight) : (Left + (int)Math.Round(Margin * unit), Right - (int)Math.Round(Margin * unit));

    /// <summary>Whether the header takes the whole box.</summary>
    public bool OnlyHeader => HasHeader && HeaderEnd >= Bottom;

    /// <summary>The room of the items: outside of it nothing of them is drawn.</summary>
    public int ItemsLeft { get; }
    public int ItemsRight { get; }
    public int ItemsTop { get; }
    public int ItemsBottom { get; }

    /// <summary>The bar that says the slicer is out of date, its lines above and below among it; null where it is not.</summary>
    public (int Top, int Bottom)? Notice { get; }

    /// <summary>Where the word in that bar begins and how far it may reach, and the button behind it.</summary>
    public (double From, double To) NoticeText => (paper ? left + 7 * unit : Math.Round(left + 7 * unit), right - 77 * unit);

    public (int Left, int Top, int Right, int Bottom) NoticeButton => Notice is var (from, _)
        ? ((int)Math.Round(right - 78 * unit), (int)Math.Round(from + 8 * unit), (int)Math.Round(right - 7 * unit), (int)Math.Round(from + 27 * unit)) : default;

    /// <summary>The slicer's columns, the rows of all its items, the first of them in sight and how many are in sight as a whole.</summary>
    public int Columns { get; }
    public int Rows { get; }
    public int FirstRow { get; }
    public int WholeRows { get; }

    /// <summary>How many items there are.</summary>
    public int Count { get; }

    /// <summary>The height of an item.</summary>
    public int ItemHeight { get; }

    /// <summary>Whether not all rows fit.</summary>
    public bool HasBar { get; }
    public int BarLeft { get; }
    public int BarRight { get; }

    /// <summary>The first row of items that can stand at the top.</summary>
    public int LastFirstRow => Math.Max(0, Rows - WholeRows);

    /// <summary>How many pixels of the device one of the screen at 100 percent is.</summary>
    public double Unit => unit;

    static double UnitOf(SheetDevice device) => device.OnPaper ? 0.75 / device.Point * device.Percent / 100 : device.Percent / 100;

    /// <param name="font">How high the header's font is (<see cref="Points"/>).</param>
    /// <param name="stretch">How much higher than on the screen the cells below the box are printed; 1 on a screen.</param>
    /// <param name="cells">The pixels in which the cells of the window's pane begin.</param>
    /// <param name="scrolled">The row of items a window was scrolled to; null for the one the file says.</param>
    public SlicerLayout(SheetDevice device, Slicer slicer, int count, double font, double left, double top, double right, double bottom, double stretch, (int X, int Y) cells, int? scrolled)
    {
        (this.left, this.top, this.right, this.bottom, Count) = (left, top, right, bottom, count);
        (unit, paper) = (UnitOf(device), device.OnPaper);
        HasHeader = slicer.ShowHeader;
        var header = HeaderHeight(font);
        var head = HasHeader ? header + 5 : Margin;
        // A row of pixels of the items is shown however low the box is.
        // From right to left the zoom across is a number of 32 bits, as for timelines: at 130 percent a side on a pixel of the sheet lies in the one before it (r-slicers).
        var (across, down) = (new ScreenPlaces(device.Sheet.View.RightToLeft ? (float)unit : unit, cells.X), new ScreenPlaces(unit, cells.Y));
        var (x0, y0, x1, y1) = (across.Of(left), down.Of(top), across.Of(right), down.Of(bottom));
        if (paper)
        {
            (Left, Top, Right, Bottom) = ((int)Math.Floor(left), (int)Math.Floor(top), (int)Math.Ceiling(right), (int)Math.Ceiling(bottom));
            HeaderEnd = Math.Min(Bottom, (int)Math.Round(top + (header + 0.36) * unit));
            (ItemsLeft, ItemsTop) = ((int)Math.Floor(left + Margin * unit), (int)Math.Floor(top + head * unit));
            ItemsBottom = Math.Max(ItemsTop + 1, (int)Math.Ceiling(bottom - Margin * unit));
            if (slicer.CacheOrNull?.IsOutOfDate == true)
            {
                // It begins where the header's line would.
                var from = HasHeader ? HeaderEnd - (int)Math.Round(unit * 1.44) : Top;
                Notice = (from, Math.Min(Bottom, from + (int)Math.Round((NoticeHeight + 0.2) * unit)));
            }
        }
        else
        {
            (Left, Top, Right, Bottom) = (across.First(x0), down.First(y0), across.End(x1), down.End(y1));
            HeaderEnd = Math.Min(Bottom, down.End(y0 + Math.Round(header * ScreenPlaces.Pixel)));
            (ItemsLeft, ItemsTop) = (across.First(x0 + Margin * ScreenPlaces.Pixel), down.RoomFirst(y0 + Math.Round(head * ScreenPlaces.Pixel)));
            ItemsBottom = Math.Max(ItemsTop + 1, down.RoomEnd(y1 - Margin * ScreenPlaces.Pixel));
            if (slicer.CacheOrNull?.IsOutOfDate == true)
                Notice = (HasHeader ? HeaderEnd : Top, Math.Min(Bottom, down.End(y0 + Math.Round(((HasHeader ? header : 0) + NoticeHeight) * ScreenPlaces.Pixel))));
        }
        Columns = slicer.Columns;
        Rows = (count + Columns - 1) / Columns;

        var points = slicer.RowHeight * 96 / 72;
        double space;
        if (!paper)
        {
            (ItemHeight, space) = (Math.Max(1, (int)Math.Round(points * unit)), Math.Round(Space * unit, MidpointRounding.AwayFromZero));
            pitch = ItemHeight + space;
            HasBar = Rows * pitch - space > ItemsBottom - ItemsTop;
            WholeRows = Math.Max(1, (int)((ItemsBottom - ItemsTop + space) / pitch));
        }
        else
        {
            // What fits is decided as on the screen at 100 percent.
            var item = Math.Max(1, Math.Round(points));
            var room = Math.Ceiling((bottom - top) / (unit * stretch) - Margin) - Math.Floor(head);
            HasBar = Rows * (item + Space) - Space > room;
            WholeRows = Math.Max(1, (int)((room + Space) / (item + Space)));
            (ItemHeight, pitch) = (Math.Max(1, (int)(points * unit)), (points + Space) * unit);
        }
        var beside = Margin + (HasBar ? BarRoom : 0);
        ItemsRight = Math.Max(ItemsLeft, paper ? (int)Math.Ceiling(right - beside * unit) : across.End(x1 - beside * ScreenPlaces.Pixel));
        // 13, 17, 23 and 35 at 75, 100, 130 and 200 percent.
        bar = paper || unit == 1 ? Bar * unit : Math.Floor(Bar * unit) + 1;
        BarRight = paper ? (int)Math.Ceiling(right - Margin * unit) : across.End(x1 - Margin * ScreenPlaces.Pixel);
        BarLeft = (int)Math.Floor(right - Margin * unit - bar);
        FirstRow = HasBar ? Math.Clamp(scrolled ?? slicer.FirstItem / Columns, 0, LastFirstRow) : 0;
    }

    /// <summary>
    /// The height of a header with its line in pixels at 100 percent, of the whole points its font is high: 1.25 of them and 3
    /// points, at least 17.25 points. Measured in pictures for Calibri and through the height new slicers have in workbooks of
    /// other fonts, of which it is a part (<see cref="UsualHeight"/>).
    /// </summary>
    public static double HeaderHeight(double font) => Math.Max(23, (font * 1.25 + 3) * 96 / 72);

    /// <summary>
    /// The whole points a line of a font is high, as far as slicers ask: those of its ascent and those of its descent on a
    /// screen of 96 pixels per inch, each rounded up. Measured with eight fonts of 8 to 24 points: 14 for Calibri of 11
    /// points, 15 for Aptos Narrow, 13 for Arial of 10, but one less for Calibri of 8 and 9 and Arial of 8, one more for
    /// Aptos Narrow of 12.
    /// </summary>
    public static int Points(FontData font, double size)
    {
        var (ascent, descent) = font.GdiMetrics(TextMeasurer.PixelsPerEm(size));
        return (int)(Math.Ceiling(ascent * 0.75) + Math.Ceiling(descent * 0.75));
    }

    /// <summary>The height of an item of a new slicer in points, in a workbook whose font is so many points high: 19 for Calibri of 11 points.</summary>
    public static double UsualRow(int font) => 1.25 * font + 1.5;

    /// <summary>The height of a new slicer in points: that of its header and of eight items (198.75 for Calibri of 11 points).</summary>
    public static double UsualHeight(int header, int items) => 8 * (UsualRow(items) + 2.25) + Math.Max(25.5, 1.25 * header + 11.25);

    /// <summary>Where an item lies (its right and bottom end behind its last pixels), also above or below what is in sight; null for one there is no room for.</summary>
    public (int Left, int Top, int Right, int Bottom)? Item(int index)
    {
        var (row, column) = (index / Columns, index % Columns);
        if (Place(column) is not { } place)
            return null;
        var y = ItemsTop + (int)Math.Round((row - FirstRow) * pitch);
        return (place.Left, y, place.Right, y + ItemHeight);
    }

    /// <summary>Where a column of items lies; null for one there is no room for.</summary>
    (int Left, int Right)? Place(int column)
    {
        var total = ItemsRight - ItemsLeft;
        if (paper)
        {
            var space = Space * unit;
            var width = (total - (Columns - 1) * space) / Columns;
            var from = ItemsLeft + column * (width + space);
            return width < 1 ? null : ((int)Math.Round(from), (int)Math.Round(from + width));
        }
        else
        {
            var space = (int)Math.Round(Space * unit, MidpointRounding.AwayFromZero);
            var width = (total - (Columns - 1L) * space) / Columns;
            // An item ends a whole width after its exact place cut to pixels, and the next one begins a space after that: of six
            // in 389 pixels the fourth is one wider, of six in 428 the last four are (46 of 46 slicers found so).
            int End(int item) => ItemsLeft + (int)((long)item * (total + space) / Columns + width);
            return width < 1 ? null : (column == 0 ? ItemsLeft : End(column - 1) + space, End(column));
        }
    }

    /// <summary>The items in sight, also those of which only a part is.</summary>
    public (int First, int End) InSight
    {
        get
        {
            var first = FirstRow * Columns;
            if (Place(0) == null || Count == 0)
                return (first, first);
            // Behind the last row nothing is shown.
            var rows = (int)Math.Min(Rows - FirstRow, Math.Ceiling((ItemsBottom - ItemsTop) / pitch));
            return (first, (int)Math.Min(Count, first + (long)rows * Columns));
        }
    }

    /// <summary>The scroll bar's thumb; null where there is no room for one.</summary>
    public (int Left, int Top, int Right, int Bottom)? Thumb
    {
        get
        {
            var way = ItemsBottom - ItemsTop - 2 * ArrowRoom;
            if (!HasBar || way < 2)
                return null;
            var length = Math.Max(1, (int)Math.Floor((double)way * WholeRows / Rows));
            var start = ItemsTop + ArrowRoom + (int)((double)way * FirstRow / Rows);
            // It stands 7 pixels in from both sides at every zoom.
            var inset = paper ? (int)Math.Round(7 * unit) : 7;
            var to = BarRight - inset;
            return (Math.Min(BarLeft + inset, to - 1), start, to, start + length);
        }
    }

    /// <summary>The room kept for an arrow at both ends of the scroll bar.</summary>
    public int ArrowRoom => (int)Math.Round(bar + 2 * (paper ? unit : 1));

    /// <summary>The button that lets clicks choose several items, and the one that clears the filter: the squares their signs are drawn in.</summary>
    public (double Left, double Top, double Size) Several => Button(51);

    public (double Left, double Top, double Size) Clear => Button(20);

    /// <summary>
    /// The square of a sign whose middle is so many pixels before the right side, in the middle of the header: 16 pixels high,
    /// in a lower header 6 less than that has; below 100 percent a pixel more and whole ones, 13 at 75 percent. It begins at a
    /// whole pixel from above: counted from the frame, but at 100 percent and where it is large from the place of the box.
    /// </summary>
    (double Left, double Top, double Size) Button(double middle)
    {
        var size = Math.Max(1, Math.Min(16 * unit, HeaderEnd - Top - 6 * unit));
        if (unit < 1)
            size = Math.Round(size + 1);
        var large = size >= 28;
        var x = right - middle * unit - size / 2;
        var y = Math.Round((large || unit == 1 ? top : Top) + (HeaderEnd - Top - size) / 2, MidpointRounding.AwayFromZero);
        return (unit < 1 ? Math.Floor(x) : large ? Math.Round(x, MidpointRounding.AwayFromZero) : x, y, size);
    }

    /// <summary>The button of a sign with the ground a click on it takes: 3 pixels more on each side.</summary>
    public static bool IsOver((double Left, double Top, double Size) button, double x, double y)
    {
        var more = button.Size * 3 / 16;
        return x >= button.Left - more && x < button.Left + button.Size + more && y >= button.Top - more && y < button.Top + button.Size + more;
    }

    /// <summary>The caption begins where the line below it does and ends before the buttons.</summary>
    public double TextLeft => paper ? left + Margin * unit : HeaderLine.From;

    public double CaptionRight => right - 60 * unit;

    /// <summary>The room for the caption: from below the frame, whose line is so wide, to the header's line.</summary>
    public (double Top, double Bottom) CaptionRoom(int frame, int line) => (Top + Math.Max(frame, paper ? unit : 1), HeaderEnd - line);

    /// <summary>The item at a place; -1 for none.</summary>
    public int ItemAt(double x, double y)
    {
        if (x < ItemsLeft || x >= ItemsRight || y < ItemsTop || y >= ItemsBottom || pitch <= 0)
            return -1;
        var row = FirstRow + (int)Math.Floor((y - ItemsTop) / pitch);
        var total = Math.Max(1, ItemsRight - ItemsLeft);
        // The column that would be there if all were as wide; the one beside it where the pixels left over moved it.
        var guess = (int)Math.Clamp((x - ItemsLeft) * Columns / total, 0, Columns - 1);
        for (var column = Math.Max(0, guess - 1); column <= Math.Min(Columns - 1, guess + 1); column++)
        {
            var index = (long)row * Columns + column;
            if (index < Count && Item((int)index) is { } box && x >= box.Left && x < box.Right && y >= box.Top && y < box.Bottom)
                return (int)index;
        }
        return -1;
    }
}
