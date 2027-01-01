using System.Globalization;
using System.Runtime.CompilerServices;
using System.Text;
using FreeSlate.Drawing;
using FreeSlate.Rendering;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Printing;
using FreeSlate.Xlsx.Rich;
using FreeSlate.Xlsx.Strings;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Painting;

/// <summary>
/// What cells show that is no text: pictures, check boxes and the icons of data types, measured in pictures of Excel's
/// window at up to 17 zooms and in its PDFs (tests/corpus/xlsx/print/v-pictures, v-boxes and v-entities):
/// <list type="bullet">
/// <item>A picture has the whole of its cell for its room but the line at the cell's end, in merged cells the whole of
/// those. It keeps its proportions and is as large as fits, also larger than its file; its size and its place are whole
/// pixels. It lies at the left, or where the cell is aligned right or centered; at the bottom, or at the top or in the
/// middle. Indents, rotation and wrapping do nothing to it.</item>
/// <item>A picture from the web may fill its room instead, have its own size or one given it, both as much larger as the
/// zoom makes its column and its row; it is cut at the edges of its room, one too wide at the right and one too high at
/// the top, however the cell is aligned.</item>
/// <item>A check box is as large as the cell's font and has its color; ticked, it is filled, and the tick shows the
/// ground. It stands in the middle of the cell unless that is aligned left or right, by the baseline of the row's texts,
/// and is cut at the edges of the cell. An empty cell shows one in a lighter color, on the screen alone, under the texts
/// that flow over the cell.</item>
/// <item>A data type (an entity) has an icon as large as the cell's font and in its color at the left of the cell, however
/// that is aligned, and its text in what is left of the cell. Turned and stacked texts have none.</item>
/// </list>
/// All of them are there too where the sheet shows its formulas, but for the box and the picture a formula gives. On a sheet
/// from right to left (v-turned) boxes stand where a mirror shows them, and icons at the right; but a picture lies at the
/// left unless it is aligned otherwise, and so does one aligned left, which a text there does too.
/// </summary>
abstract partial class SheetPainter
{
    /// <summary>Holds on to what keeps pictures the page shows.</summary>
    protected void Keep(object? more) => keeps = Kept(keeps, more);

    /// <summary>What keeps the pictures of two parts of a page: the first, which may take in the other.</summary>
    internal static object? Kept(object? one, object? other)
    {
        if (one == null || other == null || ReferenceEquals(one, other))
            return one ?? other;
        var all = one as HashSet<object> ?? [one];
        if (other is HashSet<object> more)
            all.UnionWith(more);
        else
            all.Add(other);
        return all;
    }

    /// <summary>The longest merged cells whose size is counted beyond the page, in rows or columns.</summary>
    const int Counted = 1 << 14;

    /// <summary>
    /// The lines around a cell of the page, or around the cells it is merged with, also where those begin before the page
    /// or go on behind it.
    /// </summary>
    (double Left, double Top, double Right, double Bottom) Around(int i, int j, RangeRef? merged)
    {
        if (merged is not { } range)
            return (xs[j], ys[i], xs[j + 1], ys[i + 1]);
        var (left, right) = Along(range.Column, range.LastColumn, columns, xs, device.ColumnsWide, j);
        var (top, bottom) = Along(range.Row, range.LastRow, rows, ys, device.RowsHigh, i);
        return (left, top, right, bottom);

        static (double From, double To) Along(int first, int last, int[] lines, double[] at, Func<int, int, int> between, int here)
        {
            if (last - first < Counted && LineAt(first, false, lines, at, between) is var from && LineAt(last + 1, true, lines, at, between) is var to && to >= from)
                return (from, to);
            var end = here;
            while (end + 1 < lines.Length && lines[end + 1] <= last)
                end++;
            return (at[here], at[end + 1]);
        }
    }

    /// <summary>The room a text would have between those lines, turned round on a sheet from right to left.</summary>
    (double Left, double Top, double Right, double Bottom) RoomOf(int i, int j, RangeRef? merged)
    {
        var lines = Around(i, j, merged);
        var (left, right) = Turned(lines.Left, lines.Right);
        ((left, right), var (top, bottom)) = (Room(left, right), Room(lines.Top, lines.Bottom));
        return (left, top, right, bottom);
    }

    /// <summary>Draws the pictures and check boxes of merged cells that begin before the page, each from the first of them on it.</summary>
    void Rests()
    {
        for (var i = 0; i < rows.Length; i++)
        {
            for (var j = 0; j < columns.Length; j++)
            {
                if (Merge(i, j) is not { } merged || merged.Row == rows[i] && merged.Column == columns[j] || !First(i, j, merged))
                    continue;
                ref readonly var cell = ref sheet.Cells.Find(merged.Row, merged.Column);
                if (!Unsafe.IsNullRef(in cell))
                    Value(i, j, merged, cell);
            }
        }
    }

    /// <summary>Draws a picture or a check box in a cell of the page that shows one; false for a cell that shows a text, or nothing.</summary>
    bool Value(int i, int j, RangeRef? merged, in Cell cell)
    {
        if (cell.Kind is not (ValueKind.Error or ValueKind.Logical) || device.Formulas && cell.HasFormula)
            return false;
        var (row, column) = merged is { } range ? (range.Row, range.Column) : (rows[i], columns[j]);
        if (cell.Kind == ValueKind.Error)
        {
            if (cell.Rich?.Picture is not { } picture)
                return false;
            if (bare)
                return true;
            Picture(picture, Style(row, column), Around(i, j, merged), column, row);
            return true;
        }
        if (!Boxed(row, column, merged))
            return false;
        if (bare)
            return true;
        CheckBox(cell.Value.Logical, i, j, merged);
        return true;
    }

    /// <summary>Puts an item into a rectangle of the page's pixels, cut at its edges and those of the page's cells.</summary>
    void Clipped(double left, double top, double right, double bottom, List<SceneItem> drawn)
    {
        var (first, last) = flow.FromRight ? (flow.X(xs[^1] + Shift + 1), flow.X(xs[0] + Shift)) : (xs[0] + Shift, xs[^1] + Shift + 1);
        (left, top) = (Math.Max(left, first), Math.Max(top, ys[0] + Shift));
        (right, bottom) = (Math.Min(right, last), Math.Min(bottom, ys[^1] + Shift + 1));
        if (right > left && bottom > top)
            items.Add(new ClipItem(left * Pt, top * Pt, (right - left) * Pt, (bottom - top) * Pt, drawn));
    }

    // ---------------------------------------------------------------- pictures

    void Picture(CellPicture picture, CellFormat format, (double Left, double Top, double Right, double Bottom) lines, int column, int row)
    {
        if (picture.Shown is not { } shown)
            return;
        var (left, top, right, bottom) = (lines.Left + Shift + 1, lines.Top + Shift + 1, lines.Right + Shift, lines.Bottom + Shift);
        if (flow.FromRight)
            (left, right) = (flow.X(right), flow.X(left));
        var (wide, high) = (right - left, bottom - top);
        if (wide < 1 || high < 1)
            return;
        double width, height;
        switch (picture.Sizing)
        {
            case PictureSizing.Fill:
                (width, height) = (wide, high);
                break;
            case PictureSizing.Original or PictureSizing.Custom:
                (width, height) = picture.Sizing == PictureSizing.Custom ? Given(picture, shown.Width, shown.Height) : (shown.Width, shown.Height);
                // As much larger as the first of its cells is: 50 pixels are 335 of the printer's in a column of 80 that prints 537 wide.
                (width, height) = (Math.Floor(width * Enlarged(device.ColumnWidth(column), device.ScreenWidth(column))), Math.Floor(height * Enlarged(device.RowHeight(row), device.ScreenHeight(row))));
                break;
            default:
            {
                var scale = Math.Min(wide / shown.Width, high / shown.Height);
                (width, height) = (Math.Clamp(Math.Floor(shown.Width * scale + 0.5), 1, wide), Math.Clamp(Math.Floor(shown.Height * scale + 0.5), 1, high));
                break;
            }
        }
        if (width < 1 || height < 1)
            return;
        var middle = Math.Max(0, Math.Floor((wide - width) / 2 + 0.5));
        var x = format.Alignment.Horizontal switch
        {
            HorizontalAlignment.Center => flow.FromRight ? Math.Max(left, right - middle - width) : left + middle,
            HorizontalAlignment.Right => Math.Max(left, right - width),
            HorizontalAlignment.General or HorizontalAlignment.Left => left,
            // Those spread over the cell begin where the sheet does.
            _ => flow.FromRight ? Math.Max(left, right - width) : left,
        };
        var y = bottom - height;
        if (height <= high && format.Alignment.Vertical == VerticalAlignment.Top)
            y = top;
        else if (height <= high && format.Alignment.Vertical == VerticalAlignment.Center)
        {
            // The room above and below it is alike in whole pixels, and the picture takes what is left: 27 pixels instead of 26 in 79.
            y = top + Math.Floor((high - height) / 2);
            height = bottom - Math.Floor((high - height) / 2) - y;
        }
        Keep(Pictures.Taken(picture));
        Clipped(left, top, right, bottom, [new ImageItem(shown.Source, x * Css, y * Css, width * Css, height * Css)]);

        double Enlarged(int drawn, double own) => own > 0 ? drawn / own : device.Percent / 100;
    }

    /// <summary>
    /// The size given for a picture, in whole pixels, what is over left out; where only one of both is a pixel at least the
    /// other follows from the picture's proportions (a height of 20 makes 40 by 120 pixels 6 by 20; measured).
    /// </summary>
    static (double Width, double Height) Given(CellPicture picture, double width, double height)
    {
        var (wide, high) = (Math.Floor(picture.Width ?? 0), Math.Floor(picture.Height ?? 0));
        return (wide >= 1, high >= 1) switch
        {
            (true, true) => (wide, high),
            (true, false) => (wide, Math.Floor(wide * height / width)),
            (false, true) => (Math.Floor(high * width / height), high),
            _ => (width, height),
        };
    }

    // ---------------------------------------------------------------- check boxes

    /// <summary>Whether a cell's format shows it as a check box, of merged cells the formats of the first and the last of them.</summary>
    bool Boxed(int row, int column, RangeRef? merged) => styles.HasCheckBoxes && sheet.IsCheckBox(row, column, merged);

    /// <summary>The boxes of a row's empty cells, before its texts, which may flow over them.</summary>
    void EmptyBoxes(int i)
    {
        for (var j = 0; j < columns.Length; j++)
        {
            if (device.ColumnWidth(columns[j]) == 0)
                continue;
            var merged = Merge(i, j);
            if (merged is { } range && !First(i, j, range))
                continue;
            var (row, column) = merged is { } whole ? (whole.Row, whole.Column) : (rows[i], columns[j]);
            if (Format(i, j) is { Control: CellControl.CheckBox } && sheet[row, column].Kind == ValueKind.Empty && Boxed(row, column, merged))
                CheckBox(null, i, j, merged);
        }
    }

    /// <summary>Whether a cell of the page is the first on it of the cells it is merged with.</summary>
    bool First(int i, int j, RangeRef merged) => (i == 0 || Merge(i - 1, j) != merged) && (j == 0 || Merge(i, j - 1) != merged);

    /// <summary>Whether empty cells show their check boxes.</summary>
    protected virtual bool ShowsEmptyBoxes => false;

    /// <summary>The color of an empty cell's check box: that of the font, 61 percent of the way to white lighter (black gives 9C9C9C, red FF9B9B; measured).</summary>
    static RgbColor Faded(RgbColor color)
    {
        var (hue, saturation, lightness) = color.ToHsl();
        return RgbColor.FromHsl(hue, saturation, lightness + (1 - lightness) * 0.61);
    }

    /// <summary>How thick the horizontal lines of a check box are, of the thickness its size calls for.</summary>
    protected virtual double CheckBoxLine(double thickness) => thickness;

    /// <summary>How far the bottom of a check box stands below the baseline of texts in the cell's font: as far as its letters reach, on paper 4 pixels less.</summary>
    protected virtual int BoxDrop(CellFont font) => Vertical(font).Descent + Shift;

    /// <summary>How many pixels one of 100 percent is wide at the zoom.</summary>
    protected int Pixel => Math.Max(1, (int)Math.Round(device.Percent / 100, MidpointRounding.AwayFromZero));

    /// <summary>Where a check box of a side begins between the edges of its cell, whose texts begin a padding from them.</summary>
    protected virtual double BoxLeft(HorizontalAlignment horizontal, double left, double right, double padding, double side) => Shift + horizontal switch
    {
        HorizontalAlignment.Left => left + padding,
        HorizontalAlignment.Right => right - padding - side - 1,
        _ => left + Math.Ceiling((right - left - side) / 2),
    };

    /// <summary>
    /// Where the check box of a cell of the page stands, and its side, in the device's pixels: on a sheet from right to left
    /// where a mirror shows that of a cell aligned to the other side.
    /// </summary>
    protected (double X, double Y, double Side) BoxAt(int i, int j, RangeRef? merged, CellFormat format)
    {
        var font = Level(format.Font);
        var lines = Around(i, j, merged);
        var ((left, right), (top, bottom)) = (Room(lines.Left, lines.Right), Room(lines.Top, lines.Bottom));
        double side = device.FontPixels(font.Size);
        var x = BoxLeft(Across(format.Alignment.Horizontal), left, right, Padding(Lay(new RichTextRun("", font))), side);
        return (flow.FromRight ? flow.X(x, side) + (device.OnPaper ? 1 : 0) : x,
            BoxTop(format.Alignment.Vertical, font, top, bottom, merged == null ? RowGap(i) + Foot(rows[i]) : null, side), side);
    }

    /// <summary>The font a check box or an icon goes by: raised letters and their like do nothing to them.</summary>
    static CellFont Level(CellFont font) => font.VerticalAlign == FontVerticalAlign.Baseline ? font : font with { VerticalAlign = FontVerticalAlign.Baseline };

    /// <summary>
    /// Where a check box begins between the edges of its cell: by the baseline of the texts beside it, <paramref name="gap"/>
    /// above the bottom; null for merged cells, at whose bottom edge it stands (measured with letters of 11 and 28 points).
    /// </summary>
    protected virtual double BoxTop(VerticalAlignment vertical, CellFont font, double top, double bottom, int? gap, double side) => vertical switch
    {
        VerticalAlignment.Top => top + Above(font) + BoxDrop(font) - side,
        VerticalAlignment.Center => Math.Ceiling((top + Above(font) + bottom - Gap(font)) / 2) + BoxDrop(font) - side,
        _ => gap is { } above ? bottom - above + BoxDrop(font) - side : bottom - side,
    };

    /// <summary>The check box of a cell: ticked, empty, or in a lighter color that of a cell without a value.</summary>
    void CheckBox(bool? ticked, int i, int j, RangeRef? merged)
    {
        var format = Format(i, j) ?? Style(rows[i], columns[j]);
        var color = Color(format.Font.Color, Ink);
        if (ticked == null)
            color = Faded(color);
        var (x, y, side) = BoxAt(i, j, merged, format);
        var (left, top, right, bottom) = RoomOf(i, j, merged);
        if (ticked == true && flow.FromRight && !device.OnPaper)
        {
            // In a window from right to left a ticked one, whose tick is not turned round, stands a pixel further to the right
            // and is cut where an empty one would end (at 75 to 130 percent its last pixels are, at 200 none).
            right = Math.Min(right, x + side + Pixel / 2);
            x++;
        }
        Shape(BoxPath(x, y, side, ticked == true), color, side, left, top, right, bottom);
    }

    /// <summary>A shape in one color, cut at the edges of its cell.</summary>
    void Shape(string path, RgbColor color, double side, double left, double top, double right, double bottom)
    {
        var defs = new StringBuilder();
        var fill = new SolidFill(color);
        var drawn = new List<SceneItem> { new ShapePathItem(path, fill, null, paint.Fill(fill, side * Css, side * Css, defs)) };
        if (defs.Length > 0)
            items.Add(new DefsItem(defs.ToString()));
        Clipped(left, top, right, bottom, drawn);
    }

    /// <summary>
    /// The outline of a check box as a path in CSS pixels: a square with corners round by a sixth of its side, open but for a line of
    /// 5 of its 48 parts, or filled but for the tick in it, a line as thick with round ends from (11, 24.7) over (19, 32.7) to
    /// (37.9, 13.9) of those parts. Measured in Excel's window with boxes of 8 to 96 pixels.
    /// </summary>
    string BoxPath(double x, double y, double side, bool ticked)
    {
        var path = new StringBuilder();
        string At(double u, double v) => Number((x + u) * Css) + " " + Number((y + v) * Css);
        void Corners(double across, double down, double radius, bool back)
        {
            // Clockwise the outer edge, back the inner one, which leaves the ground open.
            var (r, near, far, high, low) = (Number(radius * Css), across, side - across, down, side - down);
            path.Append(path.Length == 0 ? "M " : " M ").Append(At(near + radius, high));
            (double U, double V, double ToU, double ToV)[] turns = back
                ? [(near, high + radius, near, low - radius), (near + radius, low, far - radius, low), (far, low - radius, far, high + radius), (far - radius, high, near + radius, high)]
                : [(far, high + radius, far, low - radius), (far - radius, low, near + radius, low), (near, low - radius, near, high + radius), (near + radius, high, near + radius, high)];
            if (!back)
                path.Append(" L ").Append(At(far - radius, high));
            foreach (var (u, v, toU, toV) in turns)
                path.Append($" A {r} {r} 0 0 {(back ? 0 : 1)} ").Append(At(u, v)).Append(" L ").Append(At(toU, toV));
            path.Append(" Z");
        }
        var line = side * 5 / 48;
        Corners(0, 0, side / 6, false);
        if (!ticked)
        {
            Corners(line, CheckBoxLine(line), side / 6 - line, true);
            return path.ToString();
        }
        var (half, a) = (line / 2, line / 2 / Math.Sqrt(2));
        var ((x0, y0), (x1, y1), (x2, y2)) = ((0.2305 * side, 0.5135 * side), (0.397 * side, 0.68 * side), (0.788 * side, 0.289 * side));
        var round = $" A {Number(half * Css)} {Number(half * Css)} 0 0 0 ";
        path.Append(" M ").Append(At(x0 - a, y0 + a)).Append(" L ").Append(At(x1 - a, y1 + a)).Append(round).Append(At(x1 + a, y1 + a))
            .Append(" L ").Append(At(x2 + a, y2 + a)).Append(round).Append(At(x2 - a, y2 - a))
            .Append(" L ").Append(At(x1, y1 - 2 * a)).Append(" L ").Append(At(x0 + a, y0 - a)).Append(round).Append(At(x0 - a, y0 + a)).Append(" Z");
        return path.ToString();
    }

    // ---------------------------------------------------------------- the icons of data types

    /// <summary>Whether a cell has the icon of a data type before its text, which turned texts have not.</summary>
    bool HasIcon(in Cell cell, CellFormat? format) => cell.Rich is { Kind: RichKind.Entity or RichKind.LinkedEntity } && format is not { Alignment.TextRotation: not 0 } && device.TypeIcons;

    /// <summary>How far behind the place of a text at the left of its cell the icon of a data type begins, one of a side.</summary>
    protected virtual double IconBehind(double side) => -2;

    /// <summary>
    /// The icon of a data type at the side of its cell the sheet begins at. Excel has icons for some kinds of data; all of them are drawn here as
    /// the one it has for the others, two layers.
    /// </summary>
    void TypeIcon(int i, CellFormat format, double left, double top, double right, double bottom, bool merged)
    {
        var (x, y, side) = IconAt(i, format, left, top, right, bottom, merged);
        Shape(LayersPath(x, y, side), Color(format.Font.Color, Ink), side, left, top, right, bottom);
    }

    /// <summary>
    /// Where the icon of a data type stands between the edges of its cell, and its side: like a check box beside a single line of
    /// the cell's font, at the top, in the middle or at the bottom, there also where the lines are spread over the cell and in merged cells.
    /// </summary>
    (double X, double Y, double Side) IconAt(int i, CellFormat format, double left, double top, double right, double bottom, bool merged)
    {
        var font = Level(format.Font);
        double side = device.FontPixels(font.Size);
        var vertical = !merged && format.Alignment.Vertical is VerticalAlignment.Top or VerticalAlignment.Center ? format.Alignment.Vertical : VerticalAlignment.Bottom;
        var before = Padding(Lay(new RichTextRun("", font))) + IconBehind(side);
        // From right to left a mirror shows where it stands, but for a pixel in a window.
        return (flow.FromRight ? right - before - side + (device.OnPaper ? 0 : 1) : left + before, BoxTop(vertical, font, top, bottom, merged ? null : RowGap(i) + Foot(rows[i]), side), side);
    }

    /// <summary>The place of the icon of a cell of the page, in the device's pixels; null for one that shows none.</summary>
    protected (double X, double Y, double Side)? IconAt(int i, int j, RangeRef? merged)
    {
        ref readonly var cell = ref sheet.Cells.Find(rows[i], columns[j]);
        if (Unsafe.IsNullRef(in cell) || device.Formulas && cell.HasFormula)
            return null;
        var format = Format(i, j) ?? Style(rows[i], columns[j]);
        if (!HasIcon(cell, format))
            return null;
        var (left, top, right, bottom) = RoomOf(i, j, merged);
        return IconAt(i, format, left, top, right, bottom, merged != null);
    }

    /// <summary>
    /// Two layers one above the other as a path in CSS pixels, in a square of a side: a rhombus of lines, and of another one lower
    /// down what the first leaves to be seen. Where they lie in the square and how thick their lines are was measured in Excel's
    /// window at 400 percent with letters of 53 to 75 pixels: 471 thousandths to both sides of the middle, 353 up and down, 238
    /// apart, 66 thick; they begin at the left edge of the square.
    /// </summary>
    string LayersPath(double x, double y, double side)
    {
        const double Wide = 0.471, Middle = Wide, Upper = 0.385, Apart = 0.2375, High = 0.3535, Line = 0.066, Arm = 0.1075;
        var css = side * Css;
        var path = new StringBuilder();
        void Polygon(double down, params ReadOnlySpan<(double Across, double Down)> points)
        {
            for (var k = 0; k < points.Length; k++)
                path.Append(k > 0 ? " L " : path.Length == 0 ? "M " : " M ").Append(Number(x * Css + (Middle + points[k].Across) * css)).Append(' ').Append(Number(y * Css + (down + points[k].Down) * css));
            path.Append(" Z");
        }
        // The inner edge of the lines is a rhombus smaller by their thickness.
        var slant = Math.Sqrt(Wide * Wide + High * High);
        var inner = 1 - Line * slant / (Wide * High);
        Polygon(Upper, (0, -High), (Wide, 0), (0, High), (-Wide, 0));
        Polygon(Upper, (0, -High * inner), (-Wide * inner, 0), (0, High * inner), (Wide * inner, 0));
        // The lower one reaches up beside the upper one with two short arms, cut across.
        var (across, up) = (Wide - Arm, -Arm * High / Wide);
        var (withinAcross, withinUp) = (across - Line * High / slant, up + Line * Wide / slant);
        Polygon(Upper + Apart, (-across, up), (-Wide, 0), (0, High), (Wide, 0), (across, up), (withinAcross, withinUp),
            (Wide * inner, 0), (0, High * inner), (-Wide * inner, 0), (-withinAcross, withinUp));
        return path.ToString();
    }

    static string Number(double value) => value.ToString("0.####", CultureInfo.InvariantCulture);
}
