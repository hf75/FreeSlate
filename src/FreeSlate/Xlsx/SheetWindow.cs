using FreeSlate.Html;
using FreeSlate.Rendering;
using FreeSlate.Xlsx.Painting;
using FreeSlate.Xlsx.Printing;

namespace FreeSlate.Xlsx;

/// <summary>The colors of a sheet's window, each 0xRRGGBB: those of Excel's light window unless they are given others.</summary>
public sealed record SheetWindowColors
{
    /// <summary>The ground of cells without a fill of their own.</summary>
    public uint Ground { get; init; } = 0xFFFFFF;

    /// <summary>Texts and borders whose color is the automatic one.</summary>
    public uint Text { get; init; } = 0x000000;

    /// <summary>The lines between the cells, where the sheet gives them no color.</summary>
    public uint GridLines { get; init; } = 0xE0E0E0;

    /// <summary>The headings: their ground, their letters and numbers, the lines between them and the line beside the cells.</summary>
    public uint Heading { get; init; } = 0xF0F0F0;
    public uint HeadingText { get; init; } = 0x444444;
    public uint HeadingLine { get; init; } = 0xD5D5D5;
    public uint HeadingEdge { get; init; } = 0xABABAB;

    /// <summary>The frame of what is selected and the labels of its rows and columns.</summary>
    public uint Selection { get; init; } = 0x217346;

    /// <summary>What darkens the cells selected beside the active one, over their own fills.</summary>
    public uint Shade { get; init; } = 0x000000;

    /// <summary>The headings of rows and columns of which cells are selected, and the lines beside them.</summary>
    public uint SelectedHeading { get; init; } = 0xE1E1E1;
    public uint SelectedLine { get; init; } = 0xAFAFAF;

    /// <summary>The headings of rows and columns that are selected as a whole, and the lines beside them.</summary>
    public uint WholeHeading { get; init; } = 0xD3F0E0;
    public uint WholeLine { get; init; } = 0xCFCFCF;

    /// <summary>The frames of the areas where several are selected.</summary>
    public uint AreaLine { get; init; } = 0xAFAFAF;

    /// <summary>The line after frozen rows and columns, and the bar between the panes of a split window.</summary>
    public uint FrozenLine { get; init; } = 0x9B9B9B;
    public uint SplitBar { get; init; } = 0xD3D3D3;

    /// <summary>The mark of a cell with a note.</summary>
    public uint Note { get; init; } = 0xFF0000;

    /// <summary>The mark of a cell with a thread of comments.</summary>
    public uint Comment { get; init; } = 0x7A3E9D;

    /// <summary>The corner of a cell that fails one of Excel's error checks.</summary>
    public uint Error { get; init; } = 0x008000;

    /// <summary>The numbers of the rows a filter has passed.</summary>
    public uint FilteredRow { get; init; } = 0x0000FF;

    /// <summary>The buttons of filters: their ground, their frames and what is drawn on them.</summary>
    public uint Button { get; init; } = 0xF5F6FA;
    public uint ButtonLine { get; init; } = 0xA6ACB3;
    public uint ButtonText { get; init; } = 0x646464;

    /// <summary>The buttons that open and close the items of pivot tables: their ground, their frames and the signs on them.</summary>
    public uint ItemButton { get; init; } = 0xE2E3E3;
    public uint ItemButtonLine { get; init; } = 0x8A9EBF;
    public uint ItemButtonText { get; init; } = 0x3D4E7C;

    /// <summary>The outline beside the headings: its buttons and their frames, and the lines and dots of its groups.</summary>
    public uint OutlineButton { get; init; } = 0xE4E4E4;
    public uint OutlineEdge { get; init; } = 0x828790;
    public uint OutlineLine { get; init; } = 0xABABAB;

    /// <summary>The page layout: the ground around the pages, their frames, the ground of pages no cell lies on, the gray words, and the lines and numbers of the rulers.</summary>
    public uint Desk { get; init; } = 0xF0F0F0;
    public uint PageEdge { get; init; } = 0xC6C6C6;
    public uint EmptyPage { get; init; } = 0xF2F2F2;
    public uint Hint { get; init; } = 0xB0B0B0;
    public uint RulerLine { get; init; } = 0xABABAB;

    /// <summary>The ground around the chart of a chart sheet.</summary>
    public uint ChartGround { get; init; } = 0xF6F6F6;

    /// <summary>The preview of the page breaks: its lines, the numbers of the pages, and the ground where nothing prints.</summary>
    public uint PageBreak { get; init; } = 0x0000D0;
    public uint PageNumber { get; init; } = 0x969696;
    public uint Outside { get; init; } = 0xA0A0A0;
}

/// <summary>A place in a sheet's window, in its pixels from its top left.</summary>
public readonly record struct WindowRect(double X, double Y, double Width, double Height)
{
    public double Right => X + Width;
    public double Bottom => Y + Height;

    public bool Contains(double x, double y) => x >= X && x < Right && y >= Y && y < Bottom;
}

/// <summary>What lies at a place of a sheet's window.</summary>
public enum WindowPart
{
    /// <summary>Nothing of the sheet: beside the window, or behind the sheet's last cell.</summary>
    None,
    Cell,
    RowHeading,
    ColumnHeading,
    /// <summary>The lower edge of a row's heading, by which the row is made higher or lower.</summary>
    RowEdge,
    /// <summary>The edge of a column's heading beside the next column, by which the column is made wider or narrower.</summary>
    ColumnEdge,
    /// <summary>The corner between the headings, which selects all cells.</summary>
    Corner,
    /// <summary>A picture, a shape or a chart.</summary>
    Drawing,
    /// <summary>The button of a filter in the cell: of a list, a table or a field of a pivot table.</summary>
    FilterButton,
    /// <summary>The button that opens or closes the item of a pivot table the cell is the label of.</summary>
    ItemButton,
    /// <summary>The check box in a cell, of merged cells in the first: a click on it ticks it or takes the tick away (<see cref="Worksheet.Toggle(RangeRef)"/>).</summary>
    CheckBox,
    /// <summary>The icon before the text of an entity, of merged cells in the first: a click on it opens the card with its fields (<see cref="Worksheet.RichValue(int, int)"/>).</summary>
    DataTypeIcon,
    /// <summary>The green corner of a cell that fails one of Excel's error checks; <see cref="Worksheet.ErrorMarks(int, int)"/> tells which.</summary>
    ErrorMark,
    /// <summary>The frame of what is selected, by which the cells are moved.</summary>
    SelectionEdge,
    /// <summary>The small square at the frame's corner, by which the cells are continued.</summary>
    FillHandle,
    /// <summary>The button or the line of a group of rows; the cell's row is the one that stands for the group.</summary>
    RowGroup,
    /// <summary>The button or the line of a group of columns; the cell's column is the one that stands for the group.</summary>
    ColumnGroup,
    /// <summary>A numbered button that shows so many levels of the outline of the rows.</summary>
    RowLevel,
    /// <summary>A numbered button that shows so many levels of the outline of the columns.</summary>
    ColumnLevel,
    /// <summary>The button of an item of a slicer.</summary>
    SlicerItem,
    /// <summary>The button of a slicer's header with which clicks choose several items.</summary>
    SeveralButton,
    /// <summary>The button of the header of a slicer or a timeline that clears the filter.</summary>
    ClearButton,
    /// <summary>The button in the bar of a slicer that is out of date (<see cref="Slicers.SlicerCache.Refresh"/>).</summary>
    RefreshButton,
    /// <summary>The scroll bar of a slicer or a timeline, its arrows too.</summary>
    ScrollBar,
    /// <summary>A tile of a timeline; the day is its first one.</summary>
    TimelineTile,
    /// <summary>The grip at an end of the period of a timeline, by which it is made longer or shorter; the day is the first or the last of it.</summary>
    TimelineHandle,
    /// <summary>The level of a timeline, a click on which opens the list of the levels (<see cref="Slicers.Timeline.Level"/>).</summary>
    TimelineLevel,
    /// <summary>The box of a cell's note that shows.</summary>
    Note,
    /// <summary>In the page layout a page's header; the level is 1, 2 or 3 for its left, middle or right part, the cell the page's first; <see cref="SheetWindow.PageTextAt"/> tells its text.</summary>
    PageHeader,
    /// <summary>In the page layout a page's footer, as its header.</summary>
    PageFooter,
    /// <summary>In the page layout the line on a ruler where a margin of the page ends, by which it is dragged; <see cref="SheetWindow.PageEdgeAt"/> tells which.</summary>
    PageEdge,
    /// <summary>In the preview of the page breaks a line between pages or around what prints; <see cref="SheetWindow.PageLineAt"/> tells which.</summary>
    PageLine,
}

/// <summary>
/// What lies at a place of a sheet's window: a cell, the row or column of a heading (its other number is 0), or an
/// object over the cells; the level in the outline of a group or of a numbered button; the item of a slicer, the day of a timeline.
/// </summary>
public readonly record struct WindowHit(WindowPart Part, CellRef Cell = default, SheetDrawing? Drawing = null, int Level = 0, Slicers.SlicerItem? Item = null, DateTime? Day = null)
{
    /// <summary>The member of a group that lies there, where Drawing is the group; null for an object that is none.</summary>
    public SheetDrawing? Member { get; init; }

    /// <summary>What of a form control lies there (see <see cref="SheetWindow.Press"/>).</summary>
    public ControlPart Control { get; init; }

    /// <summary>The number of the entry of a list that lies there, from 1 on; 0 for none.</summary>
    public int Entry { get; init; }

    /// <summary>The macro a click there calls, empty for none: that of the object, of a group that of its member there. The program runs it, or nobody.</summary>
    public string Macro => (Member ?? Drawing)?.Macro ?? "";

    /// <summary>Where a click on the object there leads; null for nowhere. A member of a group without a link has that of the group.</summary>
    public ObjectLink? Link => Member?.Link ?? Drawing?.Link;
}

/// <summary>
/// A window onto a sheet as Excel shows it on the screen: the cells from where it is scrolled to, as large as the zoom
/// says, with the headings, the frozen panes and what lies over the cells. Where the workbook has several windows it is one
/// of them (<see cref="Window"/>), with a view of the sheet of its own. It draws nothing by itself: <see cref="Paint"/>
/// gives the picture as a scene, <see cref="HitTest"/> says what lies at a place, <see cref="Bounds(RangeRef)"/> where
/// cells lie. All places are pixels from the window's top left, also in a sheet from right to left
/// (<see cref="SheetView.RightToLeft"/>), whose headings and first columns stand at the right.
/// <code>
/// var window = new SheetWindow(book.Sheets[0], 1200, 800) { Zoom = 125 };
/// window.ScrollTo(100, 0);
/// PageScene scene = window.Paint();
/// </code>
/// </summary>
public sealed partial class SheetWindow
{
    readonly SvgPaint paint = new() { Lit = true };
    ScreenDevice? device;
    (int Revision, int Drawings, int Styles, int Zoom, double Dpi, SheetView? View) deviceKey;
    WindowLayout? layout;
    int zoom, width, height, firstRow, firstColumn;
    double dpi;
    int offsetX, offsetY;

    /// <param name="width">The window's width in pixels.</param>
    /// <param name="height">The window's height in pixels.</param>
    /// <param name="dpi">The pixels to the inch the window is shown at: 96, or 144 on a screen whose texts are half as large again.</param>
    /// <param name="window">Which of the workbook's windows it is, by its place in <see cref="FreeSlate.Workbook.Windows"/>.</param>
    public SheetWindow(Worksheet sheet, int width, int height, double dpi = 96, int window = 0)
    {
        ArgumentNullException.ThrowIfNull(sheet);
        Sheet = sheet;
        Window = window;
        Resize(width, height);
        Dpi = dpi;
        Follow(sheet.ViewIn(window));
    }

    public Worksheet Sheet { get; }

    /// <summary>The window's width and height in pixels.</summary>
    public int Width => width;
    public int Height => height;

    public void Resize(int width, int height)
    {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(width);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(height);
        (this.width, this.height, layout) = (width, height, null);
    }

    /// <summary>The pixels to the inch the window is shown at.</summary>
    public double Dpi
    {
        get => dpi;
        set
        {
            if (!(value >= 24 && value <= 960))
                throw new ArgumentOutOfRangeException(nameof(value), value, "A screen has 24 to 960 pixels to the inch.");
            (dpi, layout) = (value, null);
        }
    }

    /// <summary>The zoom in percent, 10 to 400; at first the sheet's own.</summary>
    public int Zoom
    {
        get => zoomToFit ? Fitting : zoom;
        set
        {
            if (value is < 10 or > 400)
                throw new ArgumentOutOfRangeException(nameof(value), value, "The zoom is 10 to 400 percent.");
            (zoom, zoomToFit, offsetX, offsetY, layout) = (value, false, 0, 0, null);
        }
    }

    public SheetWindowColors Colors { get; set; } = new();

    /// <summary>Whether what the sheet has selected is drawn: its frame, and the headings of its rows and columns.</summary>
    public bool ShowSelection { get; set; } = true;

    // ---------------------------------------------------------------- scrolling

    /// <summary>
    /// The first row and the first column of the part of the window that scrolls. Where a named view sorts rows
    /// (<see cref="NamedViewFilter.Rows"/>), scrolling counts the places they stand at, not the rows.
    /// </summary>
    public int FirstRow => firstRow;
    public int FirstColumn => firstColumn;

    /// <summary>How many pixels of the first column and the first row are scrolled out.</summary>
    public int OffsetX => offsetX;
    public int OffsetY => offsetY;

    /// <summary>Scrolls a cell to the top left of the part of the window that scrolls; frozen rows and columns stay where they are.</summary>
    public void ScrollTo(int row, int column)
    {
        var (frozenRows, frozenColumns) = Frozen;
        toCell = new CellRef(Math.Clamp(row, 0, Grid.Rows - 1), Math.Clamp(column, 0, Grid.Columns - 1));
        firstRow = Math.Clamp(row, frozenRows, Grid.Rows - 1);
        firstColumn = Math.Clamp(column, frozenColumns, Grid.Columns - 1);
        (offsetX, offsetY, layout) = (0, 0, null);
    }

    /// <summary>
    /// Scrolls by pixels, to the right and down or, negative, to the left and up: the first row and column may then show in
    /// part. In a sheet from right to left the later columns come from the left.
    /// </summary>
    public void ScrollBy(int x, int y)
    {
        if (Sheet.Kind == SheetKind.Chart)
        {
            (pagesX, pagesY) = (pagesX + x, pagesY + y);
            _ = ChartPlace();
            return;
        }
        var at = Current;
        if (at.Pages != null)
        {
            (pagesX, pagesY, layout) = (Math.Max(0, pagesX + x * at.Flow.Step), Math.Max(0, pagesY + y), null);
            return;
        }
        var (frozenRows, frozenColumns) = Frozen;
        (firstColumn, offsetX) = Scrolled(firstColumn, offsetX + x * at.Flow.Step, frozenColumns, Grid.Columns, at.Device.ColumnWidth);
        (firstRow, offsetY) = Scrolled(firstRow, offsetY + y, frozenRows, Grid.Rows, Heights(at.Device));
        layout = null;
    }

    static (int Line, int Offset) Scrolled(int line, int offset, int least, int count, Func<int, int> size)
    {
        while (offset < 0 && line > least)
            offset += size(--line);
        while (line < count - 1 && offset >= size(line))
            offset -= size(line++);
        return (line, Math.Max(0, line == count - 1 ? 0 : offset));
    }

    /// <summary>Scrolls as little as it takes to show a range; of one larger than the window its first cells.</summary>
    public void ScrollIntoView(RangeRef range)
    {
        var at = Current;
        if (at.Pages is { } pages)
        {
            ScrollPagesTo(at, pages, range);
            return;
        }
        var (frozenRows, frozenColumns) = Frozen;
        var (first, last) = at.Device.Order?.Span(range.Row, range.LastRow) ?? (range.Row, range.LastRow);
        (firstRow, offsetY) = Shown(first, last, firstRow, offsetY, frozenRows, at.Rows[^1].Size, Heights(at.Device));
        (firstColumn, offsetX) = Shown(range.Column, range.LastColumn, firstColumn, offsetX, frozenColumns, at.Columns[^1].Size, at.Device.ColumnWidth);
        layout = null;
    }

    /// <summary>How high the row at a place is.</summary>
    static Func<int, int> Heights(ScreenDevice device) => device.Order is { } order ? place => device.RowHeight(order.Row(place)) : device.RowHeight;

    static (int Line, int Offset) Shown(int first, int last, int line, int offset, int frozen, int room, Func<int, int> size)
    {
        if (last < frozen)
            return (line, offset);
        first = Math.Max(first, frozen);
        if (first <= line)
            return first == line && offset == 0 ? (line, 0) : (first, 0);
        // The lines before the last that fit into the room with it: the window begins with the first of them, unless it shows the last already.
        var start = last;
        var used = size(last);
        while (start > first && used + size(start - 1) <= room)
            used += size(--start);
        while (start > line && start <= first && used + size(start - 1) <= room)
            used += size(--start);
        return start <= line ? (line, offset) : (start, 0);
    }

    /// <summary>The first row and column behind the frozen ones.</summary>
    (int Rows, int Columns) Frozen
    {
        get
        {
            var (rows, columns) = Sheet.FrozenIn(window);
            var corner = Sheet.ViewIn(window).TopLeft;
            return (rows > 0 ? corner.Row + rows : 0, columns > 0 ? corner.Column + columns : 0);
        }
    }

    // ---------------------------------------------------------------- the window's parts

    ScreenDevice Device(SheetView view)
    {
        var book = Sheet.Workbook;
        var key = (book.Revision, book.Parts.Writes, book.Styles.Version, zoom, dpi, view with { TopLeft = default });
        if (device == null || deviceKey != key)
        {
            // Another zoom draws the same objects and conditional formats: what was read of them stays.
            var same = device != null && deviceKey with { Zoom = zoom, Dpi = dpi } == key;
            (device, deviceKey, layout) = (new ScreenDevice(Sheet, zoom, dpi, same ? device : null, view) { Paper = view.Mode == SheetViewMode.PageLayout ? same && device!.Paper is { } paper ? paper : new SheetPrint(Sheet, view: view) : null,
                // Pages show the sheet in its own order, as it prints.
                Order = view.Mode == SheetViewMode.Normal ? Sheet.EnteredView?.Order : null }, key, null);
        }
        return device;
    }

    /// <summary>The window as it is divided now.</summary>
    WindowLayout Current
    {
        get
        {
            var view = Sheet.ViewIn(window);
            var device = Device(view);
            if (layout is { } known && known.View == view)
                return known;
            if (device.Paper != null)
                return layout = LayPages(view, device);
            var (frozenRows, frozenColumns) = Frozen;
            (firstRow, firstColumn) = (Math.Max(firstRow, frozenRows), Math.Max(firstColumn, frozenColumns));
            var (down, across) = Sheet.SplitPixelsIn(window);
            var unit = WindowLayout.UnitOf(device);
            var (left, top) = view.OutlineSymbols ? (WindowLayout.Room(device.RowOutline, unit), WindowLayout.Room(device.ColumnOutline, unit)) : (0, 0);
            var headingHeight = view.Headings ? device.HeadingHeight : 0;
            // Rows the sheet hides behind those it lists go on to its end.
            var lastRow = Sheet.Cells.HidesNew ? Math.Max(firstRow, Sheet.Cells.RowCount - 1) : Grid.Rows - 1;
            var order = device.Order;
            var rows = Array.ConvertAll(Tracks(view.TopLeft.Row, frozenRows, down, firstRow, lastRow, top + headingHeight, height, offsetY, Heights(device),
                order != null ? place => device.ScreenHeight(order.Row(place)) : device.ScreenHeight, hidden: false), t => t.Ordered(order));
            var headingWidth = view.Headings ? device.HeadingWidth(rows.Max(t => t.Lines.DefaultIfEmpty(0).Max())) : 0;
            var columns = Tracks(view.TopLeft.Column, frozenColumns, across, firstColumn, Grid.Columns - 1, left + headingWidth, width, offsetX, device.ColumnWidth, device.ScreenWidth, hidden: true);
            return layout = new WindowLayout
            {
                Device = device, View = view, Width = width, Height = height, Left = left, Top = top, HeadingWidth = headingWidth, HeadingHeight = headingHeight,
                Rows = rows, Columns = columns, Split = down > 0 || across > 0,
            };
        }
    }

    /// <summary>
    /// The rows (or columns) of the window's panes from the headings to the window's edge: those that are frozen, or
    /// those of the pane before the bar of a split window, then those that scroll.
    /// </summary>
    Track[] Tracks(int corner, int frozenEnd, double split, int first, int last, int start, int end, int offset, Func<int, int> size, Func<int, double> screen, bool hidden)
    {
        var tracks = new List<Track>();
        if (frozenEnd > 0)
        {
            var frozen = Track.Lay(corner, frozenEnd - 1, start, end, 0, size, hidden);
            tracks.Add(frozen = frozen with { End = Math.Min(end, frozen.At[^1]) });
            start = frozen.End;
        }
        else if (split > 0)
        {
            var room = 0;
            for (var line = corner; split > 0 && line <= last; split -= screen(line++))
                room += screen(line) <= split ? size(line) : PrintMetrics.Scaled((int)split, device!.Percent);
            var before = Track.Lay(corner, last, start, Math.Min(end, start + room), 0, size, hidden);
            tracks.Add(before);
            start = Math.Min(end, before.End + WindowLayout.Bar);
        }
        tracks.Add(Track.Lay(first, last, start, Math.Max(start, end), offset, size, hidden));
        return [.. tracks];
    }

    // ---------------------------------------------------------------- places

    /// <summary>What lies at a place of the window.</summary>
    public WindowHit HitTest(double x, double y)
    {
        if (x < 0 || y < 0 || x >= width || y >= height)
            return default;
        if (OpenAt(x, y) is { } opened)
            return opened;
        if (DroppedList is { } dropped && dropped.Place.Contains(x, y))
            return new WindowHit(WindowPart.Drawing, default, dropped.Form.DrawingOf(dropped.Control));
        if (Sheet.Kind == SheetKind.Chart)
            return ChartHit(x, y);
        var at = Current;
        if (PageEdgeAt(x, y) is { } margin)
            return new WindowHit(WindowPart.PageEdge, Level: (int)margin + 1);
        // What follows looks for places as they are laid out; objects and texts stand where they are drawn.
        var drawn = x;
        x = LaidOut(at, x);
        if (x < at.Left || y < at.Top)
            return at.Pages == null ? OutlineAt(at, x, y) : x < at.CellsLeft && y < at.CellsTop && at.View.Headings ? new WindowHit(WindowPart.Corner) : default;
        var (inRows, inColumns) = (x < at.CellsLeft, y < at.CellsTop);
        if (inRows && inColumns)
            return new WindowHit(WindowPart.Corner);
        if (inColumns)
        {
            if (Edge(at.Columns, x, Grid.Columns, at.Device.ColumnWidth) is >= 0 and var edge)
                return new WindowHit(WindowPart.ColumnEdge, new CellRef(0, edge));
            return Line(at.Columns, x) is >= 0 and var column ? new WindowHit(WindowPart.ColumnHeading, new CellRef(0, column)) : default;
        }
        if (inRows)
        {
            if (Edge(at.Rows, y, Grid.Rows, Heights(at.Device)) is >= 0 and var edge)
                return new WindowHit(WindowPart.RowEdge, new CellRef(edge, 0));
            return Line(at.Rows, y) is >= 0 and var row ? new WindowHit(WindowPart.RowHeading, new CellRef(row, 0)) : default;
        }
        if (NoteAt(at, drawn, y) is { } note)
            return new WindowHit(WindowPart.Note, note);
        if (ObjectAt(at, drawn, y) is { } drawing)
            return PartAt(drawing, drawn, y);
        // A dialog sheet's cells are nothing to a user but the grid beneath the controls.
        if (!Sheet.HasCells)
            return default;
        if (LineAt(at, x, y) is { } line)
            return new WindowHit(WindowPart.PageLine, line.Rows ? new CellRef(Math.Min(line.At, Grid.Rows - 1), 0) : new CellRef(0, Math.Min(line.At, Grid.Columns - 1)));
        var cell = new CellRef(Line(at.Rows, y), Line(at.Columns, x));
        if (ShowSelection && Selection is [var selected] && Place(at, selected) is { } frame)
        {
            var (right, bottom) = (selected.IsWholeRows ? frame.X + 1.5 : frame.Right - 0.5, selected.IsWholeColumns ? frame.Y + 1.5 : frame.Bottom - 0.5);
            if (!(selected.IsWholeRows && selected.IsWholeColumns) && Math.Abs(x - right) <= 3.5 && Math.Abs(y - bottom) <= 3.5)
                return new WindowHit(WindowPart.FillHandle, selected.Last);
            if (x >= frame.X - 3 && x < frame.Right + 2 && y >= frame.Y - 3 && y < frame.Bottom + 2
                && (x < frame.X + 1 || x >= frame.Right - 2 || y < frame.Y + 1 || y >= frame.Bottom - 2))
                return new WindowHit(WindowPart.SelectionEdge, cell.Row >= 0 && cell.Column >= 0 ? cell : selected.First);
        }
        if (cell.Row < 0 || cell.Column < 0)
            return at.Pages is { } pages ? PageAt(at, pages, x, y) : default;
        if (at.Device.FilterButtons.ContainsKey(Grid.Key(cell.Row, cell.Column)) && Place(at, new RangeRef(cell)) is { } bounds
            && WindowPainter.FilterButton(bounds.Right, bounds.Bottom) is var button && x >= button.X && x < button.X + WindowPainter.ButtonSize && y >= button.Y && y < button.Y + WindowPainter.ButtonSize)
            return new WindowHit(WindowPart.FilterButton, cell);
        if (at.Device.Labels.Find(cell.Row, cell.Column) is { Button: true } && Place(at, new RangeRef(cell)) is { } label
            && ScreenPainter.PivotButton(at.Device, paint, Colors, at.Flow, cell.Row, cell.Column, label.X, label.Y) is { } sign
            && drawn >= sign.X && drawn < sign.X + sign.Size && y >= sign.Y && y < sign.Y + sign.Size)
            return new WindowHit(WindowPart.ItemButton, cell);
        if (BoxAt(at, cell, drawn, y) is { } box)
            return new WindowHit(WindowPart.CheckBox, box);
        if (IconAt(at, cell, drawn, y) is { } entity)
            return new WindowHit(WindowPart.DataTypeIcon, entity);
        if (Sheet.ShowsErrors && WindowPainter.Marked(at.Device, cell.Row, cell.Column) is { } marked && Place(at, marked) is { } corner
            && Math.Floor(x - corner.X) + Math.Floor(y - corner.Y) < WindowPainter.MarkSize(at.Device, marked))
            return new WindowHit(WindowPart.ErrorMark, marked.First);
        return new WindowHit(WindowPart.Cell, cell);
    }

    /// <summary>
    /// The cell whose check box lies at a place; null where none does, or one a click does not change. Excel takes the box and
    /// a pixel more at its right and below it (measured at 100 and 200 percent).
    /// </summary>
    CellRef? BoxAt(WindowLayout at, CellRef cell, double x, double y)
    {
        if (!Sheet.Workbook.Styles.HasCheckBoxes)
            return null;
        var merged = Sheet.MergedRange(cell.Row, cell.Column);
        var first = merged?.First ?? cell;
        return Place(at, merged ?? new RangeRef(cell)) is { } bounds && ScreenPainter.CheckBox(at.Device, paint, Colors, at.Flow, first, merged, bounds.X, bounds.Y) is { } box
            && x >= box.X && x < box.X + box.Side + 1 && y >= box.Y && y < box.Y + box.Side + 1 ? first : null;
    }

    /// <summary>The cell whose icon of a data type lies at a place, taken as wide as a check box is; null where none does.</summary>
    CellRef? IconAt(WindowLayout at, CellRef cell, double x, double y)
    {
        var merged = Sheet.MergedRange(cell.Row, cell.Column);
        var first = merged?.First ?? cell;
        return Sheet[first.Row, first.Column].Rich != null && Place(at, merged ?? new RangeRef(cell)) is { } bounds
            && ScreenPainter.TypeIcon(at.Device, paint, Colors, at.Flow, first, merged, bounds.X, bounds.Y) is { } icon
            && x >= icon.X && x < icon.X + icon.Side + 1 && y >= icon.Y && y < icon.Y + icon.Side + 1 ? first : null;
    }

    /// <summary>What of the outlines lies at a place beside or above the headings.</summary>
    static WindowHit OutlineAt(WindowLayout at, double x, double y)
    {
        foreach (var rows in new[] { true, false })
        {
            var outline = rows ? at.Device.RowOutline : at.Device.ColumnOutline;
            // Across the levels, and along the lines.
            var (across, along, room, head) = rows ? (x, y, at.Left, at.CellsTop) : (y, x, at.Top, at.CellsLeft);
            if (across >= room || outline.Deepest == 0)
                continue;
            var level = (int)Math.Floor((across - 2) / at.Unit) + 1;
            if (across < 2 || level < 1 || level > outline.Deepest + 1)
                continue;
            if (along < head)
                return along >= head - (rows ? at.HeadingHeight : at.HeadingWidth) ? new WindowHit(rows ? WindowPart.RowLevel : WindowPart.ColumnLevel, Level: level) : default;
            foreach (var track in rows ? at.Rows : at.Columns)
            {
                if (track.Find(along) is not (>= 0 and var i))
                    continue;
                foreach (var group in outline.Groups)
                {
                    if (group.Level != level || group.Summary < 0 || track.Lines[i] != group.Summary && !(track.Lines[i] >= group.First && track.Lines[i] <= group.Last))
                        continue;
                    if (track.Lines[i] != group.Summary || at.Button(group, track) is { } button && along >= button && along < button + at.Unit)
                        return new WindowHit(rows ? WindowPart.RowGroup : WindowPart.ColumnGroup, rows ? new CellRef(group.Summary, 0) : new CellRef(0, group.Summary), Level: level);
                }
            }
        }
        return default;
    }

    /// <summary>The rows and columns of the pane at a place, given as it is drawn; null outside the cells.</summary>
    static (Track Rows, Track Columns)? Pane(WindowLayout at, double x, double y)
    {
        var along = LaidOut(at, x);
        return at.Rows.FirstOrDefault(t => y >= t.Start && y < t.End) is { } rows && at.Columns.FirstOrDefault(t => along >= t.Start && along < t.End) is { } columns ? (rows, columns) : null;
    }

    /// <summary>A place across the window as rows and columns are laid out, given as it is drawn.</summary>
    static double LaidOut(WindowLayout at, double x) => at.Flow.FromRight ? Math.BitDecrement(at.Flow.X(x)) : x;

    /// <summary>Where an object lies in the window (of one that lies in several panes, its place in the last); null for one the window shows nothing of.</summary>
    public WindowRect? Bounds(SheetDrawing drawing)
    {
        ArgumentNullException.ThrowIfNull(drawing);
        if (Sheet.Kind == SheetKind.Chart)
            return ChartAnchor?.Index == drawing.Index ? ChartPlace().Chart : null;
        var at = Current;
        var (index, kept) = (drawing.Index, drawing.Kept?.Id);
        WindowRect? found = null;
        foreach (var rows in at.Rows)
        foreach (var columns in at.Columns)
        foreach (var (anchor, left, top, right, bottom) in ScreenPainter.Placed(at.Device, at.Flow, rows, columns))
        {
            if (anchor.Index == index && anchor.Kept?.Id == kept)
                found = new WindowRect(left, top, right - left, bottom - top);
        }
        // A member of a group lies where that has it, a control of one where the sheet does.
        return found is { } group && kept == null && drawing.Parent != null && drawing.Frame((group.X, group.Y, group.Width, group.Height)).Box is var box
            ? new WindowRect(box.X, box.Y, box.Width, box.Height) : found;
    }

    static int Line(Track[] tracks, double place)
    {
        foreach (var track in tracks)
        {
            if (track.Find(place) is >= 0 and var i)
                return track.Lines[i];
        }
        return -1;
    }

    /// <summary>
    /// The row or column whose edge lies at a place of the headings, up to 3 pixels beside it; right after the edge that
    /// of a hidden one that ends there, so that it can be drawn open.
    /// </summary>
    static int Edge(Track[] tracks, double place, int count, Func<int, int> size)
    {
        foreach (var track in tracks)
        {
            if (place < track.Start || place >= track.End + 3)
                continue;
            for (var i = 0; i < track.Lines.Length; i++)
            {
                var end = track.At[i + 1];
                if (end == track.At[i] || end > track.End || Math.Abs(place - end + 0.5) > 3)
                    continue;
                var line = track.Places[i];
                if (place >= end)
                {
                    while (line + 1 < count && size(line + 1) == 0 && (i + 1 == track.Places.Length || line + 1 < (track.Places.Skip(i + 1).FirstOrDefault(l => size(l) > 0, count))))
                        line++;
                }
                return track.Order?.Row(line) ?? line;
            }
        }
        return -1;
    }

    /// <summary>
    /// Where cells lie in the window, from the first of a range to its last, also where they reach over the window's
    /// edges (up to a window's size beyond them) or under its frozen panes; null for cells of which the window shows none.
    /// Of rows a named view sorts it is all from the uppermost to the lowest, others between them too.
    /// </summary>
    public WindowRect? Bounds(RangeRef range)
    {
        if (Sheet.Kind == SheetKind.Chart)
            return null;
        var at = Current;
        return Place(at, range) is { } place ? place with { X = at.Flow.X(place.X, place.Width) } : null;
    }

    /// <summary>Where cells are laid out.</summary>
    WindowRect? Place(WindowLayout at, RangeRef range)
    {
        var (first, last) = at.Device.Order?.Span(range.Row, range.LastRow) ?? (range.Row, range.LastRow);
        if (Span(at.Columns, range.Column, range.LastColumn, width, at.Device.ColumnWidth) is not (var left, var right) || Span(at.Rows, first, last, height, Heights(at.Device)) is not (var top, var bottom))
            return null;
        return new WindowRect(left, top, right - left, bottom - top);
    }

    /// <summary>Where a run of rows or columns begins and ends; null where none of them shows.</summary>
    static (int From, int To)? Span(Track[] tracks, int first, int last, int room, Func<int, int> size)
    {
        int? from = null, to = null;
        foreach (var track in tracks)
        {
            if (track.Places.Length == 0 || last < track.Places[0] || first > track.Places[^1])
                continue;
            if (from == null)
            {
                var i = Array.BinarySearch(track.Places, first);
                if (i < 0)
                    i = ~i;
                var place = track.At[i];
                if (i == 0)
                {
                    for (var line = track.Places[0] - 1; line >= first && place > track.Start - room; line--)
                        place -= size(line);
                }
                from = place;
            }
            var k = Array.BinarySearch(track.Places, last);
            if (k < 0)
                k = ~k - 1;
            var end = track.At[k + 1];
            if (k == track.Places.Length - 1)
            {
                for (var line = track.Places[^1] + 1; line <= last && end < track.End + room; line++)
                    end += size(line);
            }
            to = end;
        }
        return from is { } a && to is { } b && b > a ? (a, b) : null;
    }

    /// <summary>The cells of the part of the window that scrolls, those that show in part included; where a named view sorts rows, from the first of them in the sheet to the last.</summary>
    public RangeRef Visible
    {
        get
        {
            if (Sheet.Kind == SheetKind.Chart)
                return default;
            var at = Current;
            if (at.Pages is { Down: [var up, ..] down, Across: [var before, ..] across })
                return new RangeRef(up.Lines.First, before.Lines.First, down[^1].Lines.Last, across[^1].Lines.Last);
            var (rows, columns) = (at.Rows[^1].Lines, at.Columns[^1].Lines);
            return new RangeRef(rows.Length > 0 ? rows.Min() : firstRow, columns.Length > 0 ? columns[0] : firstColumn, rows.Length > 0 ? rows.Max() : firstRow, columns.Length > 0 ? columns[^1] : firstColumn);
        }
    }

    // ---------------------------------------------------------------- the picture

    /// <summary>The window's picture as a scene: a page as large as the window, whose points are 72 to the inch of the screen.</summary>
    public PageScene Paint()
    {
        if (Sheet.Kind == SheetKind.Chart)
        {
            var shown = new PageScene { Number = 1, Paper = "window", Width = width * 72 / dpi, Height = height * 72 / dpi, Pixel = 72 / dpi, Glyphs = Sheet.Workbook.Glyphs, Fonts = Sheet.Workbook.Fonts };
            PaintChart(shown, 72 / dpi);
            return shown;
        }
        var at = Current;
        _ = PanelsOf(at);
        var point = at.Device.Point;
        var scene = new PageScene { Number = 1, Paper = "window", Width = width * point, Height = height * point, Pixel = point, Glyphs = Sheet.Workbook.Glyphs, Fonts = Sheet.Workbook.Fonts };
        WindowPainter.Paint(scene, at, paint, Colors, ShowSelection && Sheet.HasCells ? Selection : [], ActiveCell, Pointed(at), Pressed, Live(at));
        scene.Items.AddRange(OpenItems());
        scene.Items.AddRange(DroppedItems(at));
        return scene;
    }
}
