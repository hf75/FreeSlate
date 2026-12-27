using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>
/// A window of a workbook, which shows the sheet in front the way the file says (<see cref="Worksheet.ViewIn"/>). Its place and size on the screen belong to the program around; what a macro sets
/// of them is kept and read again.
/// </summary>
/// <param name="book">The workbook.</param>
/// <param name="given">One of its windows; null for the one in front.</param>
sealed class WindowObject(Workbook book, OpenWindow? given = null) : BookPart(book)
{
    public WindowObject(Workbook book, int number) : this(book, book.Application?.WindowsOf(book)[number])
    {
    }

    readonly OpenWindow own = given ?? (book.Application is { } excel ? excel.ByFront(book)[0] : new OpenWindow(book));

    /// <summary>The number of the window among those of its workbook, from 0.</summary>
    /// <exception cref="VbaException">Error 424: the window was closed.</exception>
    public int Number => Book is not null && own.Number is >= 0 and var number ? number : throw ExcelErrors.Deleted();

    /// <summary>What the workbook says of the window.</summary>
    BookWindow Frame
    {
        get => Book.Windows[Number];
        set => Book.ChangeWindow(Number, value);
    }

    public static async ValueTask<WindowObject> AnotherAsync(Workbook book)
    {
        try
        {
            return new WindowObject(book, await ExcelApplication.Of(book).NewWindowAsync(book));
        }
        catch (InvalidOperationException)
        {
            throw ExcelErrors.MethodFailed("NewWindow", "Window");
        }
    }

    async ValueTask CloseAsync(VbaArguments a)
    {
        // The last window closes with its workbook.
        if (Number >= 0 && Book.WindowCount > 1)
            await Excel.CloseWindowAsync(own);
        else
            await Excel.CloseAsync(Book, a.Has(0) ? a.Flag(0, false) : null, a.Text(1));
    }

    /// <summary>What a window measures in points where nobody gave it a size: its width and height, and the place for cells within it.</summary>
    const double Wide = 1440, High = 756;

    /// <summary>What the frame of a window takes of its width and height: headings, bars for scrolling, tabs.</summary>
    const double Aside = 36, Above = 48;

    public static readonly VbaType Described = VbaType.Of<WindowObject>("Window", t =>
    {
        t.Method("Activate() As Variant", async (o, _) => { await o.Excel.ActivateAsync(o.Number >= 0 ? o.own : throw ExcelErrors.Deleted()); return true; });
        t.Method("ActivateNext() As Variant", async (o, _) => { await o.Excel.ActivateBesideAsync(o.own, 1); return true; });
        t.Method("ActivatePrevious() As Variant", async (o, _) => { await o.Excel.ActivateBesideAsync(o.own, -1); return true; });
        t.Method("Close([SaveChanges], [Filename], [RouteWorkbook]) As Boolean", async (o, a) => { await o.CloseAsync(a); return true; });
        t.Method("NewWindow() As Window", async (o, _) => (VbaValue)await AnotherAsync(o.Book));
        t.Get("ActiveCell As Range", o => o.Cells is { } sheet ? new RangeObject(sheet, new RangeRef(sheet.ActiveCellIn(o.Number))) : VbaValue.Nothing);
        t.Get("ActiveChart As Chart", o => o.Excel.ChartInFront(o.Book));
        t.Get("ActiveSheet As Object", o => o.Excel.ObjectOf(o.Front));
        t.Get("ActivePane As Pane", o => new PaneObject(o, o.PaneCount));
        t.Get("Panes As Panes", o => new PanesObject(o));
        t.Get("Selection As Object", o => o.Book == o.Excel.ActiveWorkbook && o.Number == o.Book.FrontWindow ? o.Excel.Selection : o.Selected);
        t.Get("RangeSelection As Range", o => o.Selected);
        t.Get("SelectedSheets As Sheets", o => new SheetsObject(o.Book, SheetGroup.All, o.Book.SelectedSheetsIn(o.Number)));
        t.Property("Caption", o => o.Caption, (o, value) => o.Excel.KeptOf(o.KeptBy)["Caption"] = value.ToText());
        t.Get("Index As Long", o => o.Number >= 0 ? o.Excel.AllWindows.TakeWhile(w => w != o.own).Count() + 1 : 0);
        t.Get("WindowNumber As Long", o => o.Number + 1);
        t.Get("Type As XlWindowType", _ => 1);
        t.Get("Visible As Boolean", o => o.Frame.Shown);
        t.Let("Visible As Boolean", async (o, _, value) =>
        {
            if (o.Number == 0)
                await o.Excel.ShowWindowAsync(o.Book, value.ToBoolean());
            else
                o.Frame = o.Frame with { Shown = value.ToBoolean() };
        });

        // What the sheet in front is shown with.
        View(t, "DisplayGridlines", v => v.GridLines, (v, on) => v with { GridLines = on });
        View(t, "DisplayHeadings", v => v.Headings, (v, on) => v with { Headings = on });
        View(t, "DisplayZeros", v => v.Zeros, (v, on) => v with { Zeros = on });
        View(t, "DisplayFormulas", v => v.Formulas, (v, on) => v with { Formulas = on });
        View(t, "DisplayOutline", v => v.OutlineSymbols, (v, on) => v with { OutlineSymbols = on });
        View(t, "DisplayRuler", v => v.Ruler, (v, on) => v with { Ruler = on });
        View(t, "DisplayRightToLeft", v => v.RightToLeft, (v, on) => v with { RightToLeft = on });
        View(t, "_DisplayRightToLeft", v => v.RightToLeft, (v, on) => v with { RightToLeft = on });
        t.Property("DisplayWorkbookTabs As Boolean", o => o.Frame.Tabs, (o, value) => o.Frame = o.Frame with { Tabs = value.ToBoolean() });
        t.Property("TabRatio As Double", o => o.Frame.TabRatio, (o, value) => o.Frame = value.ToDouble() is >= 0 and <= 1 and var ratio ? o.Frame with { TabRatio = ratio } : throw ExcelErrors.CannotSet("TabRatio", "Window"));
        t.Property("Zoom", o => (double)o.Look.Zoom, (o, value) =>
        {
            // True fits the window to what is selected, which a program without a window cannot do: it stays as it is.
            if (value.Kind == VbaKind.Boolean)
                return;
            var zoom = value.ToInt32();
            o.Look = zoom is >= 10 and <= 400 ? o.Look with { Zoom = zoom } : throw ExcelErrors.CannotSet("Zoom", "Window");
        });
        t.Property("View As XlWindowView", o => (int)o.Look.Mode + 1, (o, value) =>
            o.Look = value.ToInt32() is >= 1 and <= 3 and var mode ? o.Look with { Mode = (SheetViewMode)(mode - 1) } : throw ExcelErrors.CannotSet("View", "Window"));
        t.Property("GridlineColor As Long", o => o.Look.GridColor is { } index and < 64 ? Colors.OfIndex(o.Book, index - 8 + 1) : 0, (o, value) => o.Look = o.Look with { GridColor = Colors.Nearest(o.Book, value.ToInt32()) - 1 + 8 });
        t.Property("GridlineColorIndex As XlColorIndex", o => o.Look.GridColor is { } index and >= 8 and < 64 ? index - 8 + 1 : Colors.Automatic, (o, value) =>
            o.Look = value.ToInt32() switch
            {
                Colors.Automatic => o.Look with { GridColor = null },
                >= 1 and <= 56 and var index => o.Look with { GridColor = index - 1 + 8 },
                _ => throw ExcelErrors.CannotSet("GridlineColorIndex", "Window"),
            });

        // Panes.
        t.Property("FreezePanes As Boolean", o => o.Cells?.IsFrozenIn(o.Number) == true, (o, value) => o.Freeze(value.ToBoolean()));
        t.Property("Split As Boolean", o => o.Divided is not (0, 0), (o, value) => o.Split(value.ToBoolean()));
        t.Property("SplitRow As Long", o => o.Divided.Rows, (o, value) => o.Divide(value.ToInt32(), o.Divided.Columns));
        t.Property("SplitColumn As Long", o => o.Divided.Columns, (o, value) => o.Divide(o.Divided.Rows, value.ToInt32()));
        t.Property("SplitHorizontal As Double", o => o.Cells is { } sheet ? Enumerable.Range(sheet.ViewIn(o.Number).TopLeft.Column, o.Divided.Columns).Sum(c => sheet.IsColumnHidden(c) ? 0 : sheet.ColumnPixels(c)) * 0.75 : 0, (o, value) => o.Divide(o.Divided.Rows, o.ColumnsWithin(value.ToDouble())));
        t.Property("SplitVertical As Double", o => o.Cells is { } sheet ? Enumerable.Range(sheet.ViewIn(o.Number).TopLeft.Row, o.Divided.Rows).Sum(sheet.RowHeight) : 0, (o, value) => o.Divide(o.RowsWithin(value.ToDouble()), o.Divided.Columns));
        Scrolled(t, o => (o.Cells, o.Number, true));
        t.Method("ScrollWorkbookTabs([Sheets], [Position]) As Variant", (_, _) => true);
        t.Get("SheetViews As SheetViews", o => new SheetViewsObject(o.Book, o.Number));
        t.Get("ActiveSheetView As Object", o => new WorksheetViewObject(o.Front, o.Number));

        // The place on the screen.
        t.Kept("Left As Double", 0.0);
        t.Kept("Top As Double", 0.0);
        t.Kept("Width As Double", Wide);
        t.Kept("Height As Double", High);
        t.Get("UsableWidth As Double", o => o.Width - Aside);
        t.Get("UsableHeight As Double", o => o.Height - Above);
        t.Kept("WindowState As XlWindowState", -4143);
        // Setting it does nothing (measured: it stays True).
        t.Property("EnableResize As Boolean", _ => true, (_, _) => { });
        t.Kept("DisplayHorizontalScrollBar As Boolean", true);
        t.Kept("DisplayVerticalScrollBar As Boolean", true);
        t.Kept("DisplayWhitespace As Boolean", true);
        View(t, "DisplayDataTypeIcons", v => v.DataTypeIcons, (v, on) => v with { DataTypeIcons = on });
        t.Kept("AutoFilterDateGrouping As Boolean", true);
        t.Get("Hwnd As Long", _ => 0);
        // Where no macro is given it cannot be read (measured).
        t.Get("OnWindow As String", o => o.Excel.MacroFor(o.Book, "OnWindow") is { Length: > 0 } macro ? macro : throw ExcelErrors.CannotGet("OnWindow", "Window"));
        t.Let("OnWindow As String", (o, a, value) => o.Excel.SetMacroFor(o.Book, "OnWindow", value.ToText(), o.Excel.BookOf(a.Caller)));
        t.Get("VisibleRange As Range", o => o.Cells is { } sheet ? new RangeObject(sheet, o.Visible(sheet, sheet.ScrolledIn(o.Number))) : throw ExcelErrors.CannotGet("VisibleRange", "Window"));
        t.Method("PointsToScreenPixelsX(Points As Long) As Long", (o, a) => (int)Math.Round(a[0].ToInt32() * o.Look.Zoom / 75.0));
        t.Method("PointsToScreenPixelsY(Points As Long) As Long", (o, a) => (int)Math.Round(a[0].ToInt32() * o.Look.Zoom / 75.0));
        t.Method("RangeFromPoint(x As Long, y As Long) As Object", (o, a) => o.At(a[0].ToInt32(), a[1].ToInt32()));
        t.Method("ScrollIntoView(Left As Long, Top As Long, Width As Long, Height As Long, [Start])", (o, a) => o.IntoView(a));
        t.Method($"PrintOut({PrintParameters}) As Variant", async (o, a) => await o.Excel.PrintAsync(o.Book.SelectedSheetsIn(o.Number), a));
        t.Method($"_PrintOut({PrintParameters}) As Variant", async (o, a) => await o.Excel.PrintAsync(o.Book.SelectedSheetsIn(o.Number), a));
        t.Method("PrintPreview([EnableChanges]) As Variant", async (o, _) => await o.Excel.PreviewAsync(o.Book.SelectedSheetsIn(o.Number)));
        t.Harmless("ScrollWorkbookTabs, UsableWidth, UsableHeight, Hwnd, PointsToScreenPixelsX, PointsToScreenPixelsY");
        t.Inherits(Shared);
    });

    /// <summary>The parameters printing has everywhere.</summary>
    public const string PrintParameters = "[From], [To], [Copies], [Preview], [ActivePrinter], [PrintToFile], [Collate], [PrToFileName]";

    public override VbaType Type => Described;

    public override object KeptBy => own;

    static void View(VbaTypeBuilder<WindowObject> t, string name, Func<SheetView, bool> read, Func<SheetView, bool, SheetView> change) =>
        t.Property(name + " As Boolean", o => read(o.Look), (o, value) => o.Look = change(o.Look, value.ToBoolean()));

    /// <summary>The members a window and its panes have for scrolling.</summary>
    /// <param name="t">The description.</param>
    /// <param name="place">The sheet, the window's number, and whether it is the part of the window that scrolls behind what is frozen.</param>
    public static void Scrolled<T>(VbaTypeBuilder<T> t, Func<T, (Worksheet? Sheet, int Window, bool IsLast)> place) where T : ExcelObject
    {
        static CellRef Corner((Worksheet? Sheet, int Window, bool IsLast) at) =>
            at.Sheet is not { } sheet ? throw ExcelErrors.CannotGet("ScrollRow", "Window") : at.IsLast ? sheet.ScrolledIn(at.Window) : sheet.ViewIn(at.Window).TopLeft;
        static void Scroll((Worksheet? Sheet, int Window, bool IsLast) at, int row, int column)
        {
            if (at.Sheet is not { } sheet || row is < 0 or >= Grid.Rows || column is < 0 or >= Grid.Columns)
                throw ExcelErrors.Failed();
            if (at.IsLast)
                sheet.ScrollIn(at.Window, new CellRef(row, column));
            else if (!sheet.IsFrozenIn(at.Window))
                sheet.ScrollFirstPane(at.Window, new CellRef(row, column));
        }
        static void By((Worksheet? Sheet, int Window, bool IsLast) at, VbaArguments a, int rows, int columns)
        {
            var corner = Corner(at);
            var row = corner.Row + ((long)a.Whole(0, 0) - a.Whole(1, 0)) * rows;
            var column = corner.Column + ((long)a.Whole(2, 0) - a.Whole(3, 0)) * columns;
            Scroll(at, (int)Math.Clamp(row, 0, Grid.Rows - 1), (int)Math.Clamp(column, 0, Grid.Columns - 1));
        }
        t.Property("ScrollRow As Long", o => Corner(place(o)).Row + 1, (o, value) => Scroll(place(o), value.ToInt32() - 1, Corner(place(o)).Column));
        t.Property("ScrollColumn As Long", o => Corner(place(o)).Column + 1, (o, value) => Scroll(place(o), Corner(place(o)).Row, value.ToInt32() - 1));
        t.Method("SmallScroll([Down], [Up], [ToRight], [ToLeft]) As Variant", (o, a) => { By(place(o), a, 1, 1); return true; });
        t.Method("LargeScroll([Down], [Up], [ToRight], [ToLeft]) As Variant", (o, a) =>
        {
            var at = place(o);
            var seen = at.Sheet is { } sheet ? new WindowObject(sheet.Workbook, at.Window).Visible(sheet, Corner(at)) : throw ExcelErrors.Failed();
            By(at, a, Math.Max(1, seen.LastRow - seen.Row), Math.Max(1, seen.LastColumn - seen.Column));
            return true;
        });
    }

    Worksheet Front => Book.ActiveSheetIn(Number);

    /// <summary>The sheet in front where it has cells.</summary>
    public Worksheet? Cells => Front is { HasCells: true } sheet ? sheet : null;

    SheetView Look
    {
        get => Front.ViewIn(Number);
        set => (Cells ?? throw ExcelErrors.Failed()).ChangeView(Number, value);
    }

    VbaValue Selected => Cells is { } sheet ? new RangeObject(sheet, sheet.SelectionIn(Number)) : VbaValue.Nothing;

    /// <summary>The title: the name of the workbook unless a macro gave it another.</summary>
    public string Caption => Excel.KeptOf(KeptBy).TryGetValue("Caption", out var value) ? value.ToText() : Book.WindowCaption(Number, Excel.NameOf(Book));

    double Width => Excel.KeptOf(KeptBy).TryGetValue("Width", out var value) ? value.ToDouble() : Wide;

    double Height => Excel.KeptOf(KeptBy).TryGetValue("Height", out var value) ? value.ToDouble() : High;

    // ---- Panes

    public (int Rows, int Columns) Divided => Cells?.DividedIn(Number) ?? default;

    public int PaneCount => Divided switch { (0, 0) => 1, (0, _) or (_, 0) => 2, _ => 4 };

    /// <summary>Freezes the rows above the cell that takes what is typed and the columns to its left, or what the window is split at; or lets them go.</summary>
    void Freeze(bool freezes)
    {
        var sheet = Cells ?? throw ExcelErrors.Failed();
        if (freezes == sheet.IsFrozenIn(Number))
            return;
        if (!freezes)
        {
            sheet.FreezeIn(Number, 0, 0);
            return;
        }
        var (rows, columns) = Divided;
        if ((rows, columns) == (0, 0))
        {
            // The cell counts from the first one the window shows; in the corner of the window it freezes the middle of what shows.
            var (cell, corner) = (sheet.ActiveCellIn(Number), sheet.ViewIn(Number).TopLeft);
            (rows, columns) = (Math.Max(0, cell.Row - corner.Row), Math.Max(0, cell.Column - corner.Column));
            if ((rows, columns) == (0, 0))
            {
                var seen = Visible(sheet, corner);
                (rows, columns) = ((seen.LastRow - seen.Row + 1) / 2, (seen.LastColumn - seen.Column + 1) / 2);
            }
        }
        sheet.FreezeIn(Number, rows, columns);
    }

    void Split(bool splits)
    {
        if (splits == (Divided is not (0, 0)))
            return;
        var sheet = Cells ?? throw ExcelErrors.Failed();
        if (!splits)
        {
            sheet.FreezeIn(Number, 0, 0);
            return;
        }
        var (cell, corner) = (sheet.ActiveCellIn(Number), sheet.ViewIn(Number).TopLeft);
        var seen = Visible(sheet, corner);
        var (rows, columns) = (Math.Max(0, cell.Row - corner.Row), Math.Max(0, cell.Column - corner.Column));
        sheet.SplitIn(Number, rows > 0 || columns > 0 ? rows : (seen.LastRow - seen.Row + 1) / 2, rows > 0 || columns > 0 ? columns : (seen.LastColumn - seen.Column + 1) / 2);
    }

    void Divide(int rows, int columns)
    {
        var sheet = Cells ?? throw ExcelErrors.Failed();
        if (rows is < 0 or >= Grid.Rows || columns is < 0 or >= Grid.Columns)
            throw ExcelErrors.Failed();
        if (sheet.IsFrozenIn(Number))
            sheet.FreezeIn(Number, rows, columns);
        else
            sheet.SplitIn(Number, rows, columns);
    }

    int RowsWithin(double points) => Cells is { } sheet ? Within(points, r => sheet.RowHeight(sheet.ViewIn(Number).TopLeft.Row + r), Grid.Rows - sheet.ViewIn(Number).TopLeft.Row) : 0;

    int ColumnsWithin(double points) => Cells is { } sheet ? Within(points, c => sheet.IsColumnHidden(sheet.ViewIn(Number).TopLeft.Column + c) ? 0 : sheet.ColumnPixels(sheet.ViewIn(Number).TopLeft.Column + c) * 0.75, Grid.Columns - sheet.ViewIn(Number).TopLeft.Column) : 0;

    static int Within(double points, Func<int, double> size, int most)
    {
        var count = 0;
        for (var sum = 0.0; count < most && (sum += size(count)) <= points + 0.01;)
            count++;
        return count;
    }

    // ---- What shows

    /// <summary>Scrolls the sheet in front so that a place, counted in points from its first cell, shows.</summary>
    public void IntoView(VbaArguments a)
    {
        var sheet = Cells ?? throw ExcelErrors.Failed();
        var (x, y) = (a[0].ToInt32() * 0.75, a[1].ToInt32() * 0.75);
        var (row, column) = (0, 0);
        for (var top = 0.0; row < Grid.Rows - 1 && (top += sheet.RowHeight(row)) <= y;)
            row++;
        for (var left = 0.0; column < Grid.Columns - 1 && (left += sheet.IsColumnHidden(column) ? 0 : sheet.ColumnPixels(column) * 0.75) <= x;)
            column++;
        if (!Visible(sheet, sheet.ScrolledIn(Number)).Contains(new CellRef(row, column)))
            sheet.ScrollIn(Number, new CellRef(row, column));
    }

    /// <summary>The cells a window of this size shows from a corner on, those cut off at its edges among them.</summary>
    public RangeRef Visible(Worksheet sheet, CellRef corner)
    {
        var scale = sheet.ViewIn(Number).Zoom / 100.0;
        var rows = Within((Height - Above) / scale, r => sheet.RowHeight(corner.Row + r), Grid.Rows - corner.Row);
        var columns = Within((Width - Aside) / scale, c => sheet.IsColumnHidden(corner.Column + c) ? 0 : sheet.ColumnPixels(corner.Column + c) * 0.75, Grid.Columns - corner.Column);
        return new RangeRef(corner.Row, corner.Column, Math.Min(Grid.Rows - 1, corner.Row + rows), Math.Min(Grid.Columns - 1, corner.Column + columns));
    }

    /// <summary>The cell at a place of the window, counted in pixels from the corner of its cells.</summary>
    VbaValue At(int x, int y)
    {
        if (Cells is not { } sheet || x < 0 || y < 0)
            return VbaValue.Nothing;
        var (scale, corner) = (sheet.ViewIn(Number).Zoom / 100.0, sheet.ScrolledIn(Number));
        var row = Within(y * 0.75 / scale, r => sheet.RowHeight(corner.Row + r), Grid.Rows - corner.Row);
        var column = Within(x * 0.75 / scale, c => sheet.IsColumnHidden(corner.Column + c) ? 0 : sheet.ColumnPixels(corner.Column + c) * 0.75, Grid.Columns - corner.Column);
        return corner.Row + row < Grid.Rows && corner.Column + column < Grid.Columns ? new RangeObject(sheet, new RangeRef(corner.Row + row, corner.Column + column, corner.Row + row, corner.Column + column)) : VbaValue.Nothing;
    }
}

/// <summary>The windows of the application, or those of a workbook: the one in front first.</summary>
sealed class WindowsObject(ExcelApplication excel, Workbook? book = null) : ExcelObject
{
    public static readonly VbaType Described = VbaType.Of<WindowsObject>("Windows", t =>
    {
        t.Collection("Window", o => o.Windows.Count, (o, index) => o.Item(index));
        t.Method("Arrange([ArrangeStyle As XlArrangeStyle = 1], [ActiveWorkbook], [SyncHorizontal], [SyncVertical]) As Variant", (_, _) => true);
        t.Method("CompareSideBySideWith(WindowName) As Boolean", (_, _) => false);
        t.Method("BreakSideBySide() As Boolean", _ => false);
        t.Method("ResetPositionsSideBySide()", _ => { });
        t.Kept("SyncScrollingSideBySide As Boolean", false);
        t.Harmless("Arrange, CompareSideBySideWith, BreakSideBySide, ResetPositionsSideBySide");
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override ExcelApplication Excel => excel;

    public override object KeptBy => (excel, "Windows");

    public override VbaObject? Parent => book != null ? new WorkbookObject(book) : excel.Object;

    // An add-in has none (measured).
    IReadOnlyList<OpenWindow> Windows => book != null ? excel.IsAddIn(book) ? [] : excel.ByFront(book) : excel.AllWindows;

    WindowObject Item(VbaValue index)
    {
        var open = Windows;
        // By name a window is found by its title.
        var place = ArgumentReading.Place(index, open.Count, i => new WindowObject(open[i].Book, open[i]).Caption);
        return open[place >= 0 ? place : throw ExcelErrors.OutOfRange()] is var found ? new WindowObject(found.Book, found) : throw ExcelErrors.OutOfRange();
    }
}

/// <summary>The parts a window is divided into, from the upper left to the lower right.</summary>
sealed class PanesObject(WindowObject window) : BookPart(window.Book)
{
    public static readonly VbaType Described = VbaType.Of<PanesObject>("Panes", t =>
    {
        t.Collection("Pane", o => o.Window.PaneCount, (o, index) => index.ToInt32() is var place && place >= 1 && place <= o.Window.PaneCount ? new PaneObject(o.Window, place) : throw ExcelErrors.CannotGet("Item", "Panes"), index: "Index As Long");
        t.Inherits(Shared);
    });

    WindowObject Window => window;

    public override VbaType Type => Described;

    public override VbaObject? Parent => window;
}

/// <summary>A part of a window.</summary>
sealed class PaneObject(WindowObject window, int index) : BookPart(window.Book)
{
    public static readonly VbaType Described = VbaType.Of<PaneObject>("Pane", t =>
    {
        t.Get("Index As Long", o => o.Index);
        t.Method("Activate() As Boolean", _ => true);
        WindowObject.Scrolled(t, o => (o.Sheet, o.Window.Number, o.IsLast));
        t.Get("VisibleRange As Range", o => o.Sheet is { } sheet ? new RangeObject(sheet, o.Visible(sheet)) : throw ExcelErrors.CannotGet("VisibleRange", "Pane"));
        t.Method("ScrollIntoView(Left As Long, Top As Long, Width As Long, Height As Long, [Start])", (o, a) => o.Window.IntoView(a));
        t.Method("PointsToScreenPixelsX(Points As Long) As Long", (o, a) => (int)Math.Round(a[0].ToInt32() * (o.Sheet?.ViewIn(o.Window.Number).Zoom ?? 100) / 75.0));
        t.Method("PointsToScreenPixelsY(Points As Long) As Long", (o, a) => (int)Math.Round(a[0].ToInt32() * (o.Sheet?.ViewIn(o.Window.Number).Zoom ?? 100) / 75.0));
        t.Harmless("Activate, PointsToScreenPixelsX, PointsToScreenPixelsY");
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override VbaObject? Parent => window;

    WindowObject Window => window;

    int Index => index;

    Worksheet? Sheet => window.Cells;

    /// <summary>Whether it is the part that scrolls behind what is frozen or split off.</summary>
    bool IsLast => index == window.PaneCount;

    RangeRef Visible(Worksheet sheet)
    {
        var (rows, columns) = window.Divided;
        var first = sheet.ViewIn(window.Number).TopLeft;
        var last = window.Visible(sheet, sheet.ScrolledIn(window.Number));
        var above = index == 1 && rows > 0 || index == 2 && rows > 0 && columns > 0;
        var beside = columns > 0 && index is 1 or 3;
        return new RangeRef(above ? first.Row : last.Row, beside ? first.Column : last.Column, above ? first.Row + rows - 1 : last.LastRow, beside ? first.Column + columns - 1 : last.LastColumn);
    }
}

/// <summary>How the window shows each sheet of its workbook.</summary>
sealed class SheetViewsObject(Workbook book, int window) : BookPart(book)
{
    public static readonly VbaType Described = VbaType.Of<SheetViewsObject>("SheetViews", t =>
    {
        t.Collection("Object", o => o.Book.Sheets.Count, (o, index) =>
            ArgumentReading.Place(index, o.Book.Sheets.Count, i => o.Book.Sheets[i].Name) is >= 0 and var place ? WorksheetViewObject.Of(o.Book.Sheets[place], o.Window) : throw ExcelErrors.OutOfRange());
        t.Inherits(Shared);
    });

    int Window => window;

    public override VbaType Type => Described;

    public override VbaObject? Parent => new WindowObject(Book, window);
}

/// <summary>How the window shows one sheet, whether it is in front or not.</summary>
sealed class WorksheetViewObject(Worksheet sheet, int window) : SheetPart(sheet)
{
    public static readonly VbaType Described = VbaType.Of<WorksheetViewObject>("WorksheetView", t =>
    {
        t.Get("Sheet As Object", o => o.Excel.ObjectOf(o.Sheet));
        Flag("DisplayGridlines", v => v.GridLines, (v, on) => v with { GridLines = on });
        Flag("DisplayHeadings", v => v.Headings, (v, on) => v with { Headings = on });
        Flag("DisplayZeros", v => v.Zeros, (v, on) => v with { Zeros = on });
        Flag("DisplayFormulas", v => v.Formulas, (v, on) => v with { Formulas = on });
        Flag("DisplayOutline", v => v.OutlineSymbols, (v, on) => v with { OutlineSymbols = on });
        Flag("DisplayDataTypeIcons", v => v.DataTypeIcons, (v, on) => v with { DataTypeIcons = on });
        t.Inherits(Shared);

        void Flag(string name, Func<SheetView, bool> read, Func<SheetView, bool, SheetView> change) =>
            t.Property(name + " As Boolean", o => read(o.Look), (o, value) => o.Look = change(o.Look, value.ToBoolean()));
    });

    SheetView Look
    {
        get => Sheet.ViewIn(window < Book.WindowCount ? window : throw ExcelErrors.Deleted());
        set => Sheet.ChangeView(window < Book.WindowCount ? window : throw ExcelErrors.Deleted(), value);
    }

    public static ExcelObject Of(Worksheet sheet, int window) => sheet.HasCells ? new WorksheetViewObject(sheet, window) : new ChartViewObject(sheet);

    public override VbaType Type => Described;

    public override object KeptBy => (Sheet, "View");

    public override VbaObject? Parent => new WindowObject(Book, window);
}

/// <summary>How the window shows a chart sheet: it says the sheet only.</summary>
sealed class ChartViewObject(Worksheet sheet) : SheetPart(sheet)
{
    public static readonly VbaType Described = VbaType.Of<ChartViewObject>("ChartView", t =>
    {
        t.Get("Sheet As Object", o => o.Excel.ObjectOf(o.Sheet));
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override VbaObject? Parent => new WindowObject(Book);
}
