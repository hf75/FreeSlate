using FreeSlate.Text;
using FreeSlate.Xlsx.Painting;

namespace FreeSlate.Xlsx.Slicers;

/// <summary>
/// Where the parts of a slicer lie in its box, in a device's pixels, measured in pictures of Excel's window at 75, 100, 130
/// and 200 percent and on its pages; all numbers are pixels at 100 percent:
/// <list type="bullet">
/// <item>9 are left around the header and the items. The header is as high as its font asks, at least 22.9 (measured: 22,
/// 27, 33 and 47 for Calibri of 8, 11, 14 and 20 points); its line is the last row of it, the items begin 5 below. Without
/// a header they begin 9 below the frame. In a box that is lower the header is as low as that, and nothing is below it, the
/// frame's line neither.</item>
/// <item>The items' columns share the room, 3 apart; what does not divide goes to the last ones, a pixel each. An item is
/// as high as the slicer says, in whole pixels, and the next one stands 3 below.</item>
/// <item>Where not all rows fit, a scroll bar 17 wide takes 22 of the room. Its thumb runs between two arrows, for which
/// 19 are kept at both ends, and is as much of the way long as whole rows are in sight.</item>
/// </list>
/// On paper the box is as wide and high as its cells are printed, the header and the room around the items keep their
/// sizes, and the rows of items are as much higher or lower as the box is, those beside a scroll bar as the room for them.
/// </summary>
sealed class SlicerLayout
{
    const double Margin = 9, Space = 3, Bar = 17, BarRoom = 22;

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
    /// <param name="scrolled">The row of items a window was scrolled to; null for the one the file says.</param>
    public SlicerLayout(SheetDevice device, Slicer slicer, int count, double font, double left, double top, double right, double bottom, double stretch, int? scrolled)
    {
        (this.left, this.top, this.right, this.bottom, Count) = (left, top, right, bottom, count);
        (unit, paper) = (UnitOf(device), device.OnPaper);
        (Left, Top) = ((int)Math.Floor(left), (int)Math.Floor(top));
        (Right, Bottom) = ((int)Math.Ceiling(right), (int)Math.Ceiling(bottom));
        HasHeader = slicer.ShowHeader;
        var header = HeaderHeight(font);
        HeaderEnd = Math.Min(Bottom, paper ? (int)Math.Round(top + (header + 0.43) * unit) : (int)Math.Floor(top + header * unit) + 1);
        var head = HasHeader ? header + 5.1 : Margin;
        ItemsLeft = (int)Math.Floor(left + Margin * unit);
        ItemsTop = (int)Math.Floor(top + head * unit);
        // A row of pixels of them is shown however low the box is.
        ItemsBottom = Math.Max(ItemsTop + 1, paper || unit <= 1 ? (int)Math.Ceiling(bottom - Margin * unit) : (int)Math.Floor(bottom - Margin * unit) + 2);
        Columns = slicer.Columns;
        Rows = (count + Columns - 1) / Columns;

        var points = slicer.RowHeight * 96 / 72;
        double space;
        if (!paper)
        {
            (ItemHeight, space) = (Math.Max(1, (int)Math.Round(points * unit)), Math.Round(Space * unit));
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
            var scale = HasBar && room > 0 ? (bottom - Margin * unit - (top + head * unit)) / room : unit * stretch;
            (ItemHeight, pitch) = (Math.Max(1, (int)Math.Round(item * scale)), (item + Space) * scale);
        }
        ItemsRight = Math.Max(ItemsLeft, (int)Math.Ceiling(right - (Margin + (HasBar ? BarRoom : 0)) * unit));
        // 13, 17, 23 and 35 at 75, 100, 130 and 200 percent.
        bar = paper || unit == 1 ? Bar * unit : Math.Floor(Bar * unit) + 1;
        BarRight = (int)Math.Ceiling(right - Margin * unit);
        BarLeft = (int)Math.Floor(right - Margin * unit - bar);
        FirstRow = HasBar ? Math.Clamp(scrolled ?? slicer.FirstItem / Columns, 0, LastFirstRow) : 0;
    }

    /// <summary>
    /// The height of a header down to its line in pixels at 100 percent, of the whole points its font is high: measured in
    /// pictures for Calibri and through the height new slicers have in workbooks of other fonts.
    /// </summary>
    public static double HeaderHeight(double font) => Math.Max(22.9, font * 5 / 3 + 3.93);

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
            var space = (int)Math.Round(Space * unit);
            var (width, rest) = Math.DivRem(total - (Columns - 1L) * space, Columns);
            if (width < 1)
                return null;
            // The last ones are a pixel wider, one fewer than the pixels that are left.
            var wider = Math.Max(0, column - (Columns - Math.Max(0, rest - 1)));
            var from = ItemsLeft + column * (width + space) + wider;
            return ((int)from, (int)(from + width + (column >= Columns - Math.Max(0, rest - 1) ? 1 : 0)));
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
    /// in a lower header 6 less than that has. Below 100 percent it takes whole pixels, 13 at 75 percent; at 100 percent and
    /// where it is large it begins at one from above.
    /// </summary>
    (double Left, double Top, double Size) Button(double middle)
    {
        var size = Math.Max(1, Math.Min(16 * unit, HeaderEnd - Top - 6 * unit));
        var (x, y) = (right - middle * unit - size / 2, top + (HeaderEnd - Top - size) / 2);
        if (unit < 1)
            return (Math.Floor(x), Math.Floor(y), Math.Ceiling(x + size) - Math.Floor(x));
        return size >= 28 ? (Math.Round(x, MidpointRounding.AwayFromZero), Math.Round(y, MidpointRounding.AwayFromZero), size)
            : (x, unit == 1 ? Math.Round(y, MidpointRounding.AwayFromZero) : y, size);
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

    /// <summary>The room for the caption: from below the frame to the header's line.</summary>
    public (double Top, double Bottom) CaptionRoom(int line) => (Top + (paper ? unit : 1), HeaderEnd - line);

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
