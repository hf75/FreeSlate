using System.Globalization;
using FreeSlate.Drawing;
using FreeSlate.Html;
using FreeSlate.Rendering;
using FreeSlate.Text;
using FreeSlate.Xlsx.Printing;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Painting;

/// <summary>
/// Draws a sheet's window, measured in pictures of Excel 16's window: the panes with their cells (ScreenPainter), the
/// marks of notes and the buttons of filters, what is selected, the objects over the cells, the headings, the lines
/// between the panes, and the outlines. Frames, marks and buttons are as large at every zoom, headings and the room of
/// the outlines grow with it. The places are those of a sheet from left to right: what draws (Rect, Clip and At, which
/// path data is made of) turns them round for one from right to left.
/// </summary>
sealed partial class WindowPainter
{
    /// <summary>The size of a filter's button in pixels.</summary>
    public const int ButtonSize = 17;

    /// <summary>How much of the shade covers the cells selected.</summary>
    const double Shading = 0.22;

    readonly WindowLayout at;
    readonly SheetFlow flow;
    readonly ScreenDevice device;
    readonly SheetWindowColors colors;
    readonly IReadOnlyList<RangeRef> selection;
    readonly RangeRef active;
    readonly double pt;
    List<SceneItem> items;

    WindowPainter(PageScene scene, WindowLayout at, SheetWindowColors colors, IReadOnlyList<RangeRef> selection, CellRef active)
    {
        (this.at, flow, device, this.colors, this.selection, items, pt) = (at, at.Flow, at.Device, colors, selection, scene.Items, at.Device.Point);
        this.active = device.Sheet.MergedRange(active.Row, active.Column) ?? new RangeRef(active);
    }

    /// <summary>For what lies in cells alone.</summary>
    WindowPainter(ScreenDevice device, SheetWindowColors colors, SheetFlow flow) => (at, this.flow, this.device, this.colors, selection, items, pt) = (null!, flow, device, colors, [], [], device.Point);

    /// <summary>
    /// The marks in the corners of cells, which lie under their texts, and the buttons of filters over them, for a picture
    /// of cells: it has the corners of notes and of failed checks as the window has them (measured).
    /// </summary>
    public static (List<SceneItem> Corners, List<SceneItem> Buttons) CellMarks(ScreenDevice device, SheetWindowColors colors, SheetFlow flow, Track rows, Track columns)
    {
        var painter = new WindowPainter(device, colors, flow);
        return (painter.Drawn(() => painter.Corners(rows, columns)), painter.Drawn(() => painter.Buttons(rows, columns)));
    }

    /// <param name="pointed">The hidden note that shows beside its cell; null for none.</param>
    /// <param name="pressed">The control the mouse holds down, and what of it; null for none.</param>
    public static void Paint(PageScene scene, WindowLayout at, SvgPaint paint, SheetWindowColors colors, IReadOnlyList<RangeRef> selection, CellRef active, SheetNotes.Box? pointed = null, (int Id, ControlPart Part)? pressed = null,
        Func<int, (List<SceneItem> Items, int Width, int Height)?>? live = null)
    {
        var painter = new WindowPainter(scene, at, colors, selection, active);
        painter.Rect(0, 0, at.Width, at.Height, at.Pages == null ? colors.Ground : colors.Desk);
        if (at.Pages is { } pages)
            painter.Clip(pages.Left, pages.Top, at.Width - pages.Left, at.Height - pages.Top, painter.Drawn(() => painter.PageGrounds(pages, paint, scene)));
        var panes = at.Rows.SelectMany(rows => at.Columns.Select(columns => (Rows: rows, Columns: columns)))
            .Where(p => p.Rows.Lines.Length > 0 && p.Columns.Lines.Length > 0 && p.Rows.Size > 0 && p.Columns.Size > 0).ToList();
        var breaks = at.Breaks;
        foreach (var (rows, columns) in breaks != null ? panes : [])
            painter.Clipped(rows, columns, 0, painter.Drawn(() => painter.PageGround(breaks!, rows, columns)));
        if (at.Device.Background is var (picture, wide, high))
        {
            foreach (var (rows, columns) in panes)
                painter.Behind(rows, columns, paint, picture, wide, high);
        }
        foreach (var (rows, columns) in panes)
        {
            var corners = painter.Drawn(() => painter.Corners(rows, columns));
            var cells = ScreenPainter.Paint(at.Device, paint, colors, at.Flow, rows.Lines, columns.Lines, columns.At[0], rows.At[0], at.View.GridLines, corners, out var keeps, breaks != null ? Within(breaks, rows, columns) : null);
            scene.Keeps = SheetPainter.Kept(scene.Keeps, keeps);
            painter.Clipped(rows, columns, 0, cells);
            painter.Clipped(rows, columns, 0, painter.Drawn(() => painter.Buttons(rows, columns)));
            if (breaks != null)
                painter.Clipped(rows, columns, 0, painter.Drawn(() => painter.PageLines(breaks, rows, columns)));
        }
        if (at.View.Headings)
            painter.Headings();
        // The frame of the first cells lies on the headings, objects lie over the frame.
        foreach (var (rows, columns) in panes)
        {
            painter.Selection(rows, columns);
            var objects = ScreenPainter.Objects(at.Device, paint, at.Flow, rows, columns, out var keeps, pressed, live);
            scene.Keeps = SheetPainter.Kept(scene.Keeps, keeps);
            painter.Clipped(rows, columns, 0, objects);
            painter.Clipped(rows, columns, 0, painter.Drawn(() => painter.Traces(rows, columns)));
            painter.Clipped(rows, columns, 0, ScreenPainter.Notes(at.Device, paint, at.Flow, rows, columns, out keeps));
            scene.Keeps = SheetPainter.Kept(scene.Keeps, keeps);
        }
        if (at.Pages != null)
        {
            if (at.View.Ruler)
                painter.Rulers(at.Pages);
        }
        else
            painter.Panes();
        // A note that shows only for a while lies over the panes and what parts them.
        if (pointed != null)
        {
            painter.Clip(at.CellsLeft, at.CellsTop, at.Width - at.CellsLeft, at.Height - at.CellsTop, ScreenPainter.Pointed(at, paint, pointed, out var keeps));
            scene.Keeps = SheetPainter.Kept(scene.Keeps, keeps);
        }
        if (at.Pages != null)
            return;
        if (at.Left > 0)
            painter.Outline(at.Device.RowOutline, at.Rows, rows: true);
        if (at.Top > 0)
            painter.Outline(at.Device.ColumnOutline, at.Columns, rows: false);
    }

    /// <summary>
    /// The picture behind the cells of a pane: tiles from the sheet's corner on, each pixel of it one of the screen at every
    /// zoom (n-ground). On a sheet from right to left they are laid as if its headings stood at the left (measured).
    /// </summary>
    void Behind(Track rows, Track columns, SvgPaint paint, string picture, double wide, double high)
    {
        var css = pt * 96 / 72;
        var left = flow.X(columns.Start, columns.Size);
        double Offset(double corner, double from, double tile) => ((corner - from) * css % tile - tile) % tile * 72 / 96;
        var fill = new PictureFill(picture, default, default, true)
        {
            NaturalSize = (wide, high),
            Tiling = new TileSpec(Offset(columns.At[0] - device.Before(columns.Lines[0], rows: false), left, wide), Offset(rows.At[0] - device.Before(rows.Lines[0], rows: true), rows.Start, high), 1, 1, "none", "tl"),
        };
        var defs = new System.Text.StringBuilder();
        var attributes = paint.Fill(fill, columns.Size * css, rows.Size * css, defs, offset: (left * css, rows.Start * css));
        if (defs.Length > 0)
            items.Add(new DefsItem(defs.ToString()));
        items.Add(new ShapeRectItem(left * css, rows.Start * css, columns.Size * css, rows.Size * css, fill, null, attributes));
    }

    static RgbColor Rgb(uint rgb) => new((rgb >> 16 & 0xFF) / 255.0, (rgb >> 8 & 0xFF) / 255.0, (rgb & 0xFF) / 255.0);

    static RgbColor Between(RgbColor from, RgbColor to, double share) => new(from.R + (to.R - from.R) * share, from.G + (to.G - from.G) * share, from.B + (to.B - from.B) * share);

    void Rect(double x, double y, double width, double height, uint color) => Rect(x, y, width, height, Rgb(color));

    void Rect(double x, double y, double width, double height, RgbColor color)
    {
        if (width > 0 && height > 0)
            items.Add(new RectItem(flow.X(x, width) * pt, y * pt, width * pt, height * pt, color));
    }

    void Frame(double left, double top, double right, double bottom, double thick, uint color)
    {
        Rect(left, top, right - left, thick, color);
        Rect(left, bottom - thick, right - left, thick, color);
        Rect(left, top + thick, thick, bottom - top - 2 * thick, color);
        Rect(right - thick, top + thick, thick, bottom - top - 2 * thick, color);
    }

    List<SceneItem> Drawn(Action draw)
    {
        var had = items;
        items = [];
        draw();
        var drawn = items;
        items = had;
        return drawn;
    }

    void Clip(double x, double y, double width, double height, List<SceneItem> drawn)
    {
        if (drawn.Count > 0 && width > 0 && height > 0)
            items.Add(new ClipItem(flow.X(x, width) * pt, y * pt, width * pt, height * pt, drawn));
    }

    /// <summary>Items cut at a pane, or as many pixels beyond the lines around it as a frame reaches over them.</summary>
    void Clipped(Track rows, Track columns, int over, List<SceneItem> drawn)
    {
        var (left, top) = (columns.At[0] == columns.Start ? over : 0, rows.At[0] == rows.Start ? over : 0);
        var (right, bottom) = (columns == at.Columns[^1] && at.Pages == null ? 0 : over, rows == at.Rows[^1] && at.Pages == null ? 0 : over);
        Clip(columns.Start - left, rows.Start - top, columns.Size + left + right, rows.Size + top + bottom, drawn);
    }

    // ---------------------------------------------------------------- marks in the cells

    /// <summary>The corner a filter's button in a cell begins at, from where the cell ends.</summary>
    public static (double X, double Y) FilterButton(double right, double bottom) => (right - 1 - ButtonSize, bottom - 2 - ButtonSize);

    /// <summary>
    /// How many pixels the marks in the corners of cells are wide and high: 6, and as many as the zoom makes of them; in a
    /// narrow column two less than it is wide (measured: 4 in a column of 6 pixels, 1 in one of 3, none in one of 2).
    /// </summary>
    public static int MarkSize(ScreenDevice device, RangeRef cells)
    {
        var size = (int)Math.Round(6 * device.Percent / 100, MidpointRounding.AwayFromZero);
        var wide = 0;
        for (var column = cells.Column; column <= cells.LastColumn && wide < size + 2; column++)
            wide += device.ColumnWidth(column);
        return Math.Clamp(wide - 2, 0, size);
    }

    /// <summary>The cells the green corner of a cell or of the merged cells around it stands in; null where there is none.</summary>
    public static RangeRef? Marked(ScreenDevice device, int row, int column)
    {
        var range = device.Sheet.MergedRange(row, column) ?? new RangeRef(row, column, row, column);
        return device.Sheet.Checks.Marks(range.Row, range.Column) != ErrorCheck.None ? range : null;
    }

    /// <summary>One of the marks in a cell's corner, which a low row cuts at its lower line.</summary>
    void Corner(double top, double bottom, int size, uint color, Func<int, (double X, int Wide)> line)
    {
        for (var i = 0; i < size && top + i < bottom - 1; i++)
        {
            var (x, wide) = line(i);
            Rect(x, top + i, wide, 1, color);
        }
    }

    /// <summary>The green corners of cells that fail one of Excel's error checks: a triangle at their top left, its first row as wide as it is high.</summary>
    void Errors(Track rows, Track columns)
    {
        for (var i = 0; i < rows.Lines.Length; i++)
        {
            if (rows.At[i + 1] == rows.At[i] || columns.Lines.Length == 0)
                continue;
            foreach (var column in device.Sheet.Checks.Places(rows.Lines[i], columns.Lines[0], columns.Lines[^1]))
            {
                var j = columns.First(column);
                if (columns.Lines[j] != column || columns.At[j + 1] == columns.At[j] || Marked(device, rows.Lines[i], column) is not { } range || range.Column != column || range.Row != rows.Lines[i])
                    continue;
                var (left, size) = (columns.At[j], MarkSize(device, range));
                Corner(rows.At[i], rows.Span(range.Row, range.LastRow)?.To ?? rows.At[i + 1], size, colors.Error, line => (left, size - line));
            }
        }
    }

    /// <summary>
    /// The marks in the corners of the cells, under what the cells show: of notes, of threads, and of errors, which lie
    /// over the others where a column is too narrow for both.
    /// </summary>
    void Corners(Track rows, Track columns)
    {
        foreach (var (key, thread) in device.Notes.Select(k => (k, false)).Concat(device.Threads.Select(k => (k, true))))
        {
            var cell = Grid.Cell(key);
            var range = device.Sheet.MergedRange(cell.Row, cell.Column) ?? new RangeRef(cell);
            if (columns.Span(range.Column, range.LastColumn) is not (_, var right) || rows.Span(range.Row, range.LastRow) is not (var top, var bottom) || double.IsInfinity(right) || double.IsInfinity(top))
                continue;
            var size = MarkSize(device, range);
            // A note's mark is a triangle, that of a thread a block without its lower left corner.
            Corner(top, bottom, size, thread ? colors.Comment : colors.Note, i =>
            {
                var wide = thread ? Math.Min(size, 2 * (size - i)) : size - i;
                return (right - 1 - wide, wide);
            });
        }
        if (device.Sheet.ShowsErrors)
            Errors(rows, columns);
    }

    /// <summary>The buttons of filters, over the cells.</summary>
    void Buttons(Track rows, Track columns)
    {
        foreach (var (key, filters) in device.FilterButtons)
        {
            var cell = Grid.Cell(key);
            var (i, j) = (rows.First(cell.Row), columns.First(cell.Column));
            if (i == rows.Lines.Length || rows.Lines[i] != cell.Row || j == columns.Lines.Length || columns.Lines[j] != cell.Column)
                continue;
            var (left, top, right, bottom) = (columns.At[j], rows.At[i], columns.At[j + 1], rows.At[i + 1]);
            if (right > left && bottom > top)
                Clip(left, top, right - left - 1, bottom - top - 1, Drawn(() => Button(FilterButton(right, bottom), filters)));
        }
    }

    /// <summary>A filter's button: an arrow down, and beside a small one a funnel where the column filters.</summary>
    void Button((double X, double Y) corner, bool filters)
    {
        var (x, y) = corner;
        var ground = Rgb(colors.Button);
        // Each row of the shading reaches down to the end, so that nothing shows between them in a turned picture of the cells.
        for (var i = 1; i < ButtonSize - 1; i++)
            Rect(x + 1, y + i, ButtonSize - 2, ButtonSize - 1 - i, Between(Between(ground, new RgbColor(1, 1, 1), 0.6), Between(ground, Rgb(colors.ButtonLine), 0.08), (i - 1) / (ButtonSize - 3.0)));
        Frame(x, y, x + ButtonSize, y + ButtonSize, 1, colors.ButtonLine);
        if (!filters)
        {
            for (var i = 0; i < 4; i++)
                Rect(x + 5 + i, y + 7 + i, 7 - 2 * i, 1, colors.ButtonText);
            return;
        }
        foreach (var (row, from, width) in ((int, int, int)[])[(4, 6, 8), (5, 6, 8), (6, 7, 6), (7, 8, 4), (8, 9, 2), (9, 9, 2), (10, 9, 2), (11, 9, 2), (12, 9, 1)])
            Rect(x + from, y + row, width, 1, colors.ButtonText);
        foreach (var (row, from, width) in ((int, int, int)[])[(9, 2, 5), (10, 3, 3), (11, 4, 1)])
            Rect(x + from, y + row, width, 1, colors.ButtonText);
    }

    // ---------------------------------------------------------------- the selection

    /// <summary>
    /// What is selected in a pane: one area in a frame of two pixels on the lines around it, with the square to continue
    /// it by; several each in a thin gray one, the active cell in one of its own. All cells but the active one are shaded.
    /// </summary>
    void Selection(Track rows, Track columns)
    {
        // Lines that run on in the next pane or out of the window lie beyond what is cut off.
        const int beyond = 16;
        (double Left, double Top, double Right, double Bottom)? Area(RangeRef range, (double From, double To)? piece)
        {
            if (columns.Span(range.Column, range.LastColumn) is not (var left, var right) || piece is not (var top, var bottom))
                return null;
            return (Math.Max(left, columns.Start - beyond), Math.Max(top, rows.Start - beyond), Math.Min(right, columns.End + beyond), Math.Min(bottom, rows.End + beyond));
        }
        var cell = selection.Count > 0 ? Area(active, rows.Span(active.Row, active.LastRow)) : null;
        foreach (var (range, piece, last) in selection.SelectMany(r => rows.Pieces(r.Row, r.LastRow) is var pieces ? pieces.Select((p, i) => (r, p, i == pieces.Count - 1)) : []))
        {
            if (Area(range, piece) is not var (left, top, right, bottom))
                continue;
            if (range != active)
                Clipped(rows, columns, 0, Shaded(left + 1, top + 1, right - 2, bottom - 2, range.Contains(active.First) && cell is var (l, t, r, b) && t >= top && t < bottom ? (l, t, r - 1, b - 1) : null));
            Clipped(rows, columns, 0, Drawn(() => Frame(left, top, right - 1, bottom - 1, 1, colors.Ground)));
            if (selection.Count > 1)
            {
                Clipped(rows, columns, 1, Drawn(() => Frame(left - 1, top - 1, right, bottom, 1, colors.AreaLine)));
                continue;
            }
            Clipped(rows, columns, 3, Drawn(() =>
            {
                Frame(left - 2, top - 2, right + 1, bottom + 1, 2, colors.Selection);
                if (range.IsWholeColumns && range.IsWholeRows || !last)
                    return;
                var (x, y) = (range.IsWholeRows ? left - 1 : right - 3, range.IsWholeColumns ? top - 1 : bottom - 3);
                // White lies above it and left of it alone: the lines and marks on its other sides go on.
                Rect(x - 1, y - 1, 6, 6, colors.Ground);
                Rect(x, y, 5, 5, colors.Selection);
            }));
        }
        if (selection.Count > 1 && cell is var (x0, y0, x1, y1))
            Clipped(rows, columns, 0, Drawn(() => Frame(x0 + 1, y0 + 1, x1 - 2, y1 - 2, 1, colors.Selection)));
    }

    /// <summary>The shade over an area without a hole in it.</summary>
    List<SceneItem> Shaded(double left, double top, double right, double bottom, (double Left, double Top, double Right, double Bottom)? hole)
    {
        var paths = new List<PathItem>();
        void Shade(double x0, double y0, double x1, double y1)
        {
            if (x1 <= x0 || y1 <= y0)
                return;
            paths.Add(new PathItem($"M{At(x0, y0)}L{At(x1, y0)}L{At(x1, y1)}L{At(x0, y1)}Z", Rgb(colors.Shade), null, 0) { Opacity = Shading });
        }
        if (hole is not var (l, t, r, b))
            Shade(left, top, right, bottom);
        else
        {
            (l, t, r, b) = (Math.Clamp(l, left, right), Math.Clamp(t, top, bottom), Math.Clamp(r, left, right), Math.Clamp(b, top, bottom));
            Shade(left, top, right, t);
            Shade(left, t, l, b);
            Shade(r, t, right, b);
            Shade(left, b, right, bottom);
        }
        return paths.Count > 0 ? [new PathsItem(paths)] : [];
    }

    // ---------------------------------------------------------------- the headings

    /// <summary>
    /// The headings: light gray, their labels in the default font centred over the columns, those of the rows on the baseline the
    /// texts of the row share, and thin lines between them that begin in the ground's color and grow darker towards the cells.
    /// Those of cells that are selected are darker, with a green edge beside the cells, those selected as a whole green.
    /// Columns are named by their numbers where the workbook names cells so (R1C1).
    /// </summary>
    void Headings()
    {
        var byNumbers = device.Sheet.Workbook.ReferenceStyle == ReferenceStyle.R1C1;
        var font = device.Sheet.Workbook.Styles.DefaultFont;
        // They are neither bold nor italic where the default font is. Where that one is the font Excel gives new workbooks since 2023, Aptos Narrow
        // of 11 points by the theme, they are written in Segoe UI of 10 (measured: in no other size, and not where the file names the font without the theme).
        var (name, size) = font is { Name: "Aptos Narrow", Scheme: FontScheme.Minor, Size: 11, Bold: false, Italic: false } ? ("Segoe UI", 10) : (device.FontName, font.Size);
        var pixels = device.FontPixels(size);
        var resolved = device.Sheet.Workbook.Faces.Font(name, font.Family, false, false);
        var widths = device.Widths(name, font.Family, pixels, false, false);
        var (left, top, cellsLeft, cellsTop) = (at.Left, at.Top, at.CellsLeft, at.CellsTop);
        // The letters stand as texts at the top of a cell do: as far below it as their size, or their ascent where that is more (16 default fonts at four zooms);
        // the smallest as far above the cells as they reach down.
        var rise = pixels < 8 ? at.HeadingHeight - 1 - device.Vertical(resolved.Data, pixels).Descent : Math.Max(pixels, device.Vertical(resolved.Data, pixels).Ascent);
        if (at.Pages == null)
        {
            Rect(left, top, at.Width - left, at.HeadingHeight, colors.Heading);
            Rect(left, top, at.HeadingWidth, at.Height - top, colors.Heading);
            // Beside outlines the corner is a pixel larger.
            var (beside, above) = (left > 0 ? 1 : 0, top > 0 ? 1 : 0);
            Rect(left - beside, top - above, at.HeadingWidth + beside - 1, at.HeadingHeight + above - 1, colors.Heading);
        }
        else
        {
            // In the page layout they stand beside the cells of each page.
            foreach (var track in at.Columns)
                Rect(track.Start - 1, top, track.Size + 1, at.HeadingHeight, colors.Heading);
            foreach (var track in at.Rows)
                Rect(left, track.Start - 1, at.HeadingWidth, track.Size + 1, colors.Heading);
        }
        // A label is cut where its row is too low for it or its column too narrow (measured).
        void Label(string text, double from, double to, double baseline, double low, double high, uint color)
        {
            // From right to left a label stands a pixel further right than turned round (measured).
            var wide = widths.Width(text);
            var x = flow.X(from + Math.Ceiling((to - from - wide) / 2), wide) + (flow.FromRight ? 1 : 0);
            var label = SheetPainter.Text(text, x, baseline, widths, resolved, pixels, pt, Rgb(color), false, false);
            if (wide > to - from || high - low < pixels)
                Clip(from, low, to - from, high - low, [label]);
            else
                items.Add(label);
        }
        foreach (var track in at.Columns)
        {
            Clip(track.Start, top, track.Size, at.HeadingHeight - 1, Drawn(() => Lines(track, c => Selected(c, rows: false), (i, from, to, state) =>
            {
                if (state != Part.None)
                    Rect(from, top, to - 1 - from, at.HeadingHeight - 1, state == Part.Whole ? colors.WholeHeading : colors.SelectedHeading);
                Label(byNumbers ? (track.Lines[i] + 1).ToString(CultureInfo.InvariantCulture) : CellRef.ColumnName(track.Lines[i]), from, to - 1, top + rise, top, cellsTop - 1, state != Part.None ? colors.Selection : colors.HeadingText);
            }, (place, state) => Fade(place, top, cellsTop - 1, vertical: true, state))));
        }
        foreach (var track in at.Rows)
        {
            Clip(left, track.Start, at.HeadingWidth - 1, track.Size, Drawn(() => Lines(track, r => Selected(r, rows: true), (i, from, to, state) =>
            {
                if (state != Part.None)
                    Rect(left, from, at.HeadingWidth - 1, to - 1 - from, state == Part.Whole ? colors.WholeHeading : colors.SelectedHeading);
                var baseline = to - 1 - device.Foot(track.Lines[i]) - device.RowGaps.GetValueOrDefault(track.Lines[i], device.LeastGap);
                Label((track.Lines[i] + 1).ToString(CultureInfo.InvariantCulture), left, cellsLeft - 1, baseline, from, to - 1,
                    device.IsFiltered(track.Lines[i]) ? colors.FilteredRow : state != Part.None ? colors.Selection : colors.HeadingText);
            }, (place, state) => Fade(place, left, cellsLeft - 1, vertical: false, state))));
        }
        // The lines beside the corner are those before the first headings.
        foreach (var track in at.Pages == null ? at.Columns[..1] : at.Columns)
        {
            Fade((at.Pages == null ? cellsLeft : track.Start) - 1, top, cellsTop - 1, vertical: true, First(track, rows: false));
            if (at.Pages != null)
                Rect(track.Start - 1, cellsTop - 1, track.Size + 1, 1, colors.HeadingEdge);
        }
        foreach (var track in at.Pages == null ? at.Rows[..1] : at.Rows)
        {
            Fade((at.Pages == null ? cellsTop : track.Start) - 1, left, cellsLeft - 1, vertical: false, First(track, rows: true));
            if (at.Pages != null)
                Rect(cellsLeft - 1, track.Start - 1, 1, track.Size + 1, colors.HeadingEdge);
        }
        if (at.Pages == null)
        {
            Rect(cellsLeft - 1, cellsTop - 1, 1, at.Height - cellsTop + 1, colors.HeadingEdge);
            Rect(cellsLeft - 1, cellsTop - 1, at.Width - cellsLeft + 1, 1, colors.HeadingEdge);
        }
        foreach (var (track, rows) in at.Columns.Select(t => (t, false)).Concat(at.Rows.Select(t => (t, true))))
        {
            for (var i = 0; i < track.Lines.Length; i++)
            {
                var state = Selected(track.Lines[i], rows);
                if (state == Part.None || track.At[i + 1] == track.At[i])
                    continue;
                var over = state == Part.Whole ? 1 : 0;
                var from = Math.Max(track.Start - 1, track.At[i] - 1 - over);
                var to = Math.Min(track.End, track.At[i + 1] + over);
                if (rows)
                    Rect(cellsLeft - 2, from, 2, to - from, colors.Selection);
                else
                    Rect(from, cellsTop - 2, to - from, 2, colors.Selection);
            }
        }
        // The corner's triangle, four pixels from the lines beside it and from the window's edge; in the page layout, with a ruler or without one, where it stands beside
        // headings that keep eleven pixels from the window's edges (n-layout at four zooms).
        var (x, y, high) = at.Pages == null ? (cellsLeft - 4, cellsTop - 4, at.HeadingHeight - 8.15) : (at.HeadingWidth + PageLayout.Aside - 4, at.HeadingHeight + PageLayout.Aside - 4, at.HeadingHeight - 8.15);
        if (high > 0)
        {
            var color = selection.Any(r => r.IsWholeColumns && r.IsWholeRows) ? Rgb(colors.Selection) : Between(Rgb(colors.Heading), Rgb(colors.HeadingLine), 0.63);
            items.Add(new PathsItem([new PathItem($"M{At(x, y - high)}L{At(x, y)}L{At(x - high, y)}Z", color, null, 0)]));
        }
    }

    /// <summary>A place in the window as path data has it.</summary>
    string At(double x, double y) => string.Create(CultureInfo.InvariantCulture, $"{flow.X(x) * pt:0.####} {y * pt:0.####}");

    /// <summary>How much of a row or column is selected.</summary>
    enum Part
    {
        None,
        Some,
        Whole,
    }

    Part Selected(int line, bool rows)
    {
        var part = Part.None;
        foreach (var range in selection)
        {
            if (rows ? line < range.Row || line > range.LastRow : line < range.Column || line > range.LastColumn)
                continue;
            if (rows ? range.IsWholeRows : range.IsWholeColumns)
                return Part.Whole;
            part = Part.Some;
        }
        return part;
    }

    /// <summary>How much of the first row or column a track shows is selected.</summary>
    Part First(Track track, bool rows)
    {
        var i = Array.FindIndex(track.Lines, l => (rows ? device.RowHeight(l) : device.ColumnWidth(l)) > 0);
        return i < 0 ? Part.None : Selected(track.Lines[i], rows);
    }

    /// <summary>
    /// The headings of a track one after the other, and the line after each: that of the headings selected also before
    /// the first of them, and two lines beside its place where lines are hidden behind the heading.
    /// </summary>
    static void Lines(Track track, Func<int, Part> selected, Action<int, double, double, Part> draw, Action<double, Part> line)
    {
        var shown = Enumerable.Range(0, track.Lines.Length).Where(i => track.At[i + 1] > track.At[i]).ToArray();
        foreach (var i in shown)
            draw(i, track.At[i], track.At[i + 1], selected(track.Lines[i]));
        for (var k = 0; k < shown.Length; k++)
        {
            var i = shown[k];
            var state = selected(track.Lines[i]);
            var next = k + 1 < shown.Length ? selected(track.Lines[shown[k + 1]]) : Part.None;
            var place = track.At[i + 1] - 1;
            if (k + 1 < shown.Length && track.Places[shown[k + 1]] > track.Places[i] + 1)
            {
                line(place - 2, state);
                line(place + 2, next);
            }
            else
                line(place, state > next ? state : next);
        }
    }

    /// <summary>A line between two headings: from the ground's color at the window's edge to its own beside the cells; that of selected ones begins a third on its way.</summary>
    void Fade(double place, double from, double to, bool vertical, Part state)
    {
        var (ground, line, begin) = state switch
        {
            Part.Whole => (Rgb(colors.WholeLine), Rgb(colors.WholeLine), 0.0),
            Part.Some => (Rgb(colors.SelectedHeading), Rgb(colors.SelectedLine), 0.32),
            _ => (Rgb(colors.Heading), Rgb(colors.HeadingLine), 0.0),
        };
        if (state == Part.Whole)
        {
            Rect(vertical ? place : from, vertical ? from : place, vertical ? 1 : to - from, vertical ? to - from : 1, line);
            return;
        }
        // The last pixel of a selected heading is the green edge's.
        var steps = to - from - (state == Part.Some ? 2 : 1);
        for (var k = 0; k < to - from; k++)
        {
            var color = Between(ground, line, steps <= 0 ? 1 : Math.Min(1, begin + (1 - begin) * k / steps));
            Rect(vertical ? place : from + k, vertical ? from + k : place, 1, 1, color);
        }
    }

    // ---------------------------------------------------------------- the panes

    /// <summary>The line after frozen rows and columns, or the bars of a split window, through the headings too.</summary>
    void Panes()
    {
        if (at.Columns.Length > 1)
        {
            var end = at.Columns[0].End;
            if (!at.Split)
                Rect(end - 1, at.Top, 1, at.Height - at.Top, colors.FrozenLine);
            else
            {
                Rect(end, at.Top, 1, at.Height - at.Top, Between(Rgb(colors.SplitBar), Rgb(colors.Ground), 0.6));
                Rect(end + 1, at.Top, WindowLayout.Bar - 1, at.Height - at.Top, colors.SplitBar);
            }
        }
        if (at.Rows.Length > 1)
        {
            var end = at.Rows[0].End;
            if (!at.Split)
                Rect(at.Left, end - 1, at.Width - at.Left, 1, colors.FrozenLine);
            else
            {
                Rect(at.Left, end, at.Width - at.Left, 1, Between(Rgb(colors.SplitBar), Rgb(colors.Ground), 0.6));
                Rect(at.Left, end + 1, at.Width - at.Left, WindowLayout.Bar - 1, colors.SplitBar);
            }
        }
    }

    // ---------------------------------------------------------------- the outlines

    /// <summary>
    /// The outline of the rows (left of the headings) or of the columns (above them): numbered buttons for the levels in
    /// line with the headings of the others, for each group a line along its rows with a hook at its far end and a
    /// button at the row that stands for it, and dots beside the rows that no deeper group has.
    /// </summary>
    void Outline(SheetOutline outline, Track[] tracks, bool rows)
    {
        var unit = at.Unit;
        // The lines and dots of a group stand where the 6 pixels of a line with its hook are in the middle of a level.
        var middle = (unit - 6) / 2;
        // Everything is laid out across the levels and along the lines.
        void Mark(double across, double along, double wide, double long_, uint color)
        {
            if (rows)
                Rect(across, along, wide, long_, color);
            else
                Rect(along, across, long_, wide, color);
        }
        void Press(double across, double along, string label)
        {
            var (x, y) = rows ? (across, along) : (along, across);
            Rect(x, y, unit, unit, colors.OutlineButton);
            Frame(x, y, x + unit, y + unit, 1, colors.OutlineEdge);
            // What stands on a button is 8 pixels large at every zoom; a button too small for that has nothing on it.
            if (unit < 12)
                return;
            if (label is "+" or "-")
            {
                Rect(x + (unit - 7) / 2, y + unit / 2, 8, 2, colors.ButtonText);
                if (label == "+")
                    Rect(x + (unit - 7) / 2 + 3, y + unit / 2 - 3, 2, 8, colors.ButtonText);
                return;
            }
            const int pixels = 12;
            var font = device.Sheet.Workbook.Styles.DefaultFont;
            var resolved = device.Sheet.Workbook.Faces.Font(device.FontName, font.Family, false, false);
            var widths = device.Widths(device.FontName, font.Family, pixels, false, false);
            items.Add(SheetPainter.Text(label, flow.X(x, unit) + (unit + 1 - widths.Width(label)) / 2, y + (unit - 6) / 2 + 8, widths, resolved, pixels, pt, Rgb(colors.ButtonText), false, false));
        }
        if (at.View.Headings)
        {
            for (var level = 1; level <= outline.Deepest + 1; level++)
                Press(at.Level(level), rows ? at.Top : at.Left + (at.HeadingWidth - 1 - unit) / 2, level.ToString(CultureInfo.InvariantCulture));
        }
        Func<int, int> size = rows ? device.RowHeight : device.ColumnWidth;
        foreach (var track in tracks)
        {
            var drawn = Drawn(() =>
            {
                for (var i = 0; i < track.Lines.Length; i++)
                {
                    var (line, level) = (track.Lines[i], outline.Level(track.Lines[i]));
                    if (level > 0 && track.At[i + 1] > track.At[i] && outline.Of(line, level + 1) == null)
                        Mark(at.Level(level + 1) + middle, track.At[i] + Math.Floor((track.At[i + 1] - track.At[i] - 2) / 2.0), 2, 2, colors.OutlineLine);
                }
                foreach (var group in outline.Groups)
                {
                    var across = at.Level(group.Level);
                    var button = at.Button(group, track);
                    var closed = WindowLayout.Closed(group, size);
                    if (!closed && track.Span(group.First, group.Last) is var (from, to))
                    {
                        from = Math.Max(from, track.Start - 8);
                        to = Math.Min(to, track.End + 8);
                        // From the far end, with its hook, to the button.
                        var (begin, end) = outline.After ? (from + 1, button ?? to) : (button + unit - 1 ?? from, to - 1);
                        Mark(across + middle, begin, 2, end - begin, colors.OutlineLine);
                        Mark(across + middle, outline.After ? begin : end - 2, 6, 2, colors.OutlineLine);
                    }
                    if (button is { } place)
                        Press(across, place, closed ? "+" : "-");
                }
            });
            if (rows)
                Clip(0, track.Start, at.Left, track.Size, drawn);
            else
                Clip(track.Start, 0, track.Size, at.Top, drawn);
        }
    }
}
