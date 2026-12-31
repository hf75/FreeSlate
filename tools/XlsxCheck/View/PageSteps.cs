using FreeSlate;
using FreeSlate.Opc;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Editing;
using XlsxCheck.Checks;

namespace XlsxCheck.View;

/// <summary>
/// What a program does with the views of pages: moves breaks and edges, finds cells and headers on the pages, shows notes,
/// the picture behind the cells, a chart sheet, and more than one window. What Excel shows of it is measured by the pictures
/// (`view/n-`) and the pages (`print/n-`); here it is asked and changed.
/// </summary>
sealed class PageSteps : SmallSteps
{
    /// <summary>A picture of one pixel.</summary>
    static readonly byte[] Dot = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M/wHwAEBgIApD5fRAAAAABJRU5ErkJggg==");

    public override string Name => "pages";

    public override void Run(string folder)
    {
        Lines();
        Layout();
        Notes();
        Background(folder);
        ChartSheet(folder);
        Windows(folder);
    }

    static Workbook Filled(int rows, int columns)
    {
        var book = Workbook.Create("Data");
        for (var r = 0; r < rows; r++)
            for (var c = 0; c < columns; c++)
                book.Sheets[0].SetValue(r, c, r * 100 + c);
        return book;
    }

    void Lines()
    {
        using var book = Filled(120, 6);
        book.Culture = Culture.DeDE;
        var sheet = book.Sheets[0];
        string All() => string.Join(' ', sheet.PageLines.Where(l => l.Rows).OrderBy(l => l.At).Select(l => $"{l.At}{(l.Kind == PageLineKind.Automatic ? "a" : l.Kind == PageLineKind.ByHand ? "m" : "e")}"));
        Is("breaks of a sheet of 120 rows", "0e 50a 100a 120e", All());
        book.History.Begin("Move");
        sheet.MovePageLine(sheet.PageLines.First(l => l.Rows && l.At == 50), 30);
        Is("one moved up is set by hand", "0e 30m 80a 120e", All());
        book.History.Undo();
        Is("undone", "0e 50a 100a 120e", All());
        book.History.Redo();
        Is("done again", "0e 30m 80a 120e", All());
        sheet.InsertRows(10, 5);
        Is("rows inserted before it", "0e 35m 85a 125e", All());
        sheet.MovePageLine(sheet.PageLines.First(l => l.Rows && l.At == 35), 0);
        Is("moved out of the area it goes", "0e 50a 100a 125e", All());
        sheet.MovePageLine(sheet.PageLines.First(l => l.Rows && l.Kind == PageLineKind.LastEdge), 40);
        Is("the edge moved in sets the print area", "0e 40e", All());
        sheet.View = sheet.View with { Mode = SheetViewMode.PageBreaks };
        Is("the zoom of the preview", 60, sheet.View.Zoom);
        var window = new SheetWindow(sheet, 800, 700);
        var edge = window.Bounds(new RangeRef(39, 1, 39, 1))!.Value;
        Is("the line under the pointer", 40, window.PageLineAt(edge.X + 5, edge.Y + edge.Height)?.At);
        Is("the hit there", WindowPart.PageLine, window.HitTest(edge.X + 5, edge.Y + edge.Height).Part);
        Is("no line in the middle of a cell", null, window.PageLineAt(edge.X + 5, edge.Y + edge.Height / 2)?.At.ToString());
    }

    void Layout()
    {
        using var book = Filled(120, 6);
        var sheet = book.Sheets[0];
        sheet.View = sheet.View with { Mode = SheetViewMode.PageLayout };
        foreach (var turned in new[] { false, true })
        {
            sheet.View = sheet.View with { RightToLeft = turned };
            var window = new SheetWindow(sheet, 1000, 1400);
            var side = turned ? " from right to left" : "";
            foreach (var cell in new[] { new CellRef(0, 0), new CellRef(20, 5), new CellRef(47, 2) })
            {
                var box = window.Bounds(new RangeRef(cell.Row, cell.Column, cell.Row, cell.Column));
                Is($"{cell} is found where it lies{side}", (WindowPart.Cell, cell), box is { } at ? (window.HitTest(at.X + at.Width / 2, at.Y + at.Height / 2).Part, window.HitTest(at.X + at.Width / 2, at.Y + at.Height / 2).Cell) : default);
            }
            var first = window.Bounds(new RangeRef(0, 2, 0, 2))!.Value;
            Is($"the header above the cells{side}", WindowPart.PageHeader, window.HitTest(first.X + 5, first.Y - 40).Part);
        }
        // Headings that print take the room on the page that those of the window take at its zoom (n-layout).
        sheet.View = sheet.View with { RightToLeft = false };
        foreach (var (zoom, wide, high) in new[] { (75, 23, 15), (100, 26, 20), (130, 37, 25), (200, 54, 38) })
        {
            sheet.View = sheet.View with { Zoom = zoom };
            WindowRect At(bool headings)
            {
                sheet.PageSetup = sheet.PageSetup with { Headings = headings };
                return new SheetWindow(sheet, 1000, 1400).Bounds(new RangeRef(0, 0, 0, 0))!.Value;
            }
            var (without, with) = (At(false), At(true));
            Is($"the room of headings that print at {zoom} percent", (wide, high), (with.X - without.X, with.Y - without.Y));
        }
    }

    void Notes()
    {
        using var book = Filled(10, 3);
        var sheet = book.Sheets[0];
        sheet.SetNote("B2", "Seen");
        var window = new SheetWindow(sheet, 800, 600);
        var plain = window.Paint().Items.Count;
        Is("a hidden note has no box", null, window.NoteBounds(new CellRef(1, 1))?.ToString());
        window.PointedNote = new CellRef(1, 1);
        Is("the note under the pointer has", true, window.NoteBounds(new CellRef(1, 1)) is { Width: > 50, Height: > 20 });
        Is("and is painted", true, window.Paint().Items.Count > plain);
        window.PointedNote = null;
        sheet.ShowNote(1, 1, true);
        Is("so has one that is shown", true, window.NoteBounds(new CellRef(1, 1)) is { Width: > 50 });
    }

    void Background(string folder)
    {
        using var book = Filled(3, 3);
        var sheet = book.Sheets[0];
        Is("no picture", null, sheet.BackgroundPicture);
        book.History.Begin("Background");
        sheet.SetBackgroundPicture(Dot);
        Is("the picture", Dot.Length, sheet.BackgroundPicture?.Length);
        book.History.Undo();
        Is("undone", null, sheet.BackgroundPicture);
        book.History.Redo();
        Refused<ArgumentException>("no picture at all", () => sheet.SetBackgroundPicture([1, 2, 3]));
        var copy = book.CopySheet(sheet);
        Is("a copy of the sheet has it too", Dot.Length, copy.BackgroundPicture?.Length);
        sheet.SetBackgroundPicture(null);
        var file = Path.Combine(folder, "background.xlsx");
        book.Save(file);
        using var again = Workbook.Open(file);
        Is("removed and saved", null, again.Sheet("Data")!.BackgroundPicture);
        Is("the copy's saved", Dot.Length, again.Sheet(copy.Name)!.BackgroundPicture?.Length);
    }

    void ChartSheet(string folder)
    {
        using var book = Filled(4, 3);
        var made = book.Sheets[0].AddChart(ChartKind.Column, "A1:C4", "E2:L17").MoveToNewSheet("Picture");
        var window = new SheetWindow(made, 1465, 765);
        Is("as large as the window", true, window.ZoomToFit);
        Is("the percentage that gives", true, window.Zoom is > 110 and < 140);
        var chart = window.Bounds(made.Drawings[0])!.Value;
        Is("the chart in the middle", WindowPart.Drawing, window.HitTest(732, 382).Part);
        Is("nothing beside it", WindowPart.None, window.HitTest(3, 382).Part);
        Is("room at both sides", true, Math.Abs(chart.X - (1465 - chart.X - chart.Width)) <= 2);
        Is("no cells", null, window.Bounds(new RangeRef(0, 0, 0, 0))?.ToString());
        Is("something painted", true, window.Paint().Items.Count > 3);
        window.Zoom = 50;
        Is("a zoom of its own ends that", false, window.ZoomToFit);
        Is("half as large", true, window.Bounds(made.Drawings[0])!.Value.Width < chart.Width / 2);
        window.Zoom = 300;
        var before = window.Bounds(made.Drawings[0])!.Value;
        window.ScrollBy(40, 30);
        Is("scrolled", (before.X - 40, before.Y - 30), (window.Bounds(made.Drawings[0])!.Value.X, window.Bounds(made.Drawings[0])!.Value.Y));
        made.View = made.View with { Zoom = 80, ZoomToFit = false };
        var file = Path.Combine(folder, "chartsheet.xlsx");
        book.Save(file);
        using var again = Workbook.Open(file);
        Is("its view is kept", (80, false), (again.Sheet("Picture")!.View.Zoom, again.Sheet("Picture")!.View.ZoomToFit));
        ChartSheetPage(book, made);
    }

    /// <summary>What a chart sheet says of its page and its protection, as Excel does (asked by a macro: what a sheet of cells has beyond that is left out, and it is the protection of the objects that holds).</summary>
    void ChartSheetPage(Workbook book, Worksheet made)
    {
        Is("across at first", (PageOrientation.Landscape, 0, false), (made.PageSetup.Orientation, made.PageSetup.PaperSize, made.IsProtected));
        book.History.Begin("Page");
        made.PageSetup = made.PageSetup with
        {
            PaperSize = 11, Orientation = PageOrientation.Portrait, FirstPageNumber = 5, Draft = true, Scale = 70, GridLines = true, CenterHorizontally = true, OverThenDown = true, Fit = new(1, 2),
            Margins = new PageMargins(0.5, 0.25, 1.25, 0.75, 0.125, 0.375), Header = PageText.Parse("&CHead &P"),
        };
        string Said(string name) => ChartSheetPart.Find(made, name) is { } element ? string.Join(" ", element.Attributes().Where(a => !a.IsNamespaceDeclaration).Select(a => $"{a.Name.LocalName}={a.Value}")) : "none";
        Is("its paper as Excel writes it", "paperSize=11 orientation=portrait draft=1 firstPageNumber=5 useFirstPageNumber=1", Said("pageSetup"));
        Is("its margins", "left=0.5 right=0.25 top=1.25 bottom=0.75 header=0.125 footer=0.375", Said("pageMargins"));
        Is("nothing about cells", "none", Said("printOptions"));
        Is("read again", (11, PageOrientation.Portrait, 5, 100, false, "&CHead &P"),
            (made.PageSetup.PaperSize, made.PageSetup.Orientation, made.PageSetup.FirstPageNumber, made.PageSetup.Scale, made.PageSetup.GridLines, made.PageSetup.Header.ToString()));
        var page = book.Pages(made.Name).Single();
        Is("printed on it", true, Math.Abs(page.Width / page.Height - 148.0 / 210) < 0.01);
        book.History.Undo();
        Is("undone", (0, PageOrientation.Landscape, "none"), (made.PageSetup.PaperSize, made.PageSetup.Orientation, Said("pageSetup")));
        book.History.Begin("Protect");
        made.Protect("secret");
        Is("protected", (true, false), (made.IsProtected, made.Allowances.HasFlag(SheetAllowances.EditObjects)));
        Refused<InvalidOperationException>("its chart", () => made.Charts.Single().Title = "No");
        Refused<InvalidOperationException>("its page", () => made.PageSetup = made.PageSetup with { Draft = true });
        using var again = Workbook.Open(book.ToArray());
        Is("after opening", true, again.Sheet("Picture")!.IsProtected);
        Refused<PasswordException>("a wrong password", () => made.Unprotect("wrong"));
        made.Unprotect("secret");
        Is("no longer", (false, "none"), (made.IsProtected, Said("sheetProtection")));
        made.Protect(allow: SheetAllowances.EditObjects);
        Is("its contents alone", "content=1", Said("sheetProtection"));
        made.Charts.Single().Title = "Yes";
        Is("hold back nothing", "Yes", made.Charts.Single().Title);
        book.History.Undo();
        Is("undone too", false, made.IsProtected);
    }

    void Windows(string folder)
    {
        using var book = Workbook.Create("One", "Two", "Three");
        book.ActiveSheet = book.Sheets[1];
        Is("one window", 1, book.Windows.Count);
        Is("its title", "Sales.xlsx", book.WindowCaption(0, "Sales.xlsx"));
        book.ChangeWindow(0, book.Windows[0] with { Left = 50, Top = 40, Width = 600, Height = 400, HorizontalScrollBar = false });
        book.Sheets[1].View = book.Sheets[1].View with { Zoom = 60, GridLines = false };
        Is("another window", 1, book.NewWindow());
        Is("both titles", "Sales.xlsx  -  1|Sales.xlsx  -  2", book.WindowCaption(0, "Sales.xlsx") + "|" + book.WindowCaption(1, "Sales.xlsx"));
        Is("the new one stands lower", (69.5, 59.5, 600.0, 400.0, true), (book.Windows[1].Left, book.Windows[1].Top, book.Windows[1].Width, book.Windows[1].Height, book.Windows[1].HorizontalScrollBar));
        Is("and shows the sheet as a new one", (100, true), (book.Sheets[1].ViewIn(1).Zoom, book.Sheets[1].ViewIn(1).GridLines));
        Is("the first shows it as before", (60, false), (book.Sheets[1].ViewIn(0).Zoom, book.Sheets[1].ViewIn(0).GridLines));
        book.History.Begin("Typing");
        book.Sheets[1].SetValue(0, 0, 1);
        book.History.Undo();
        Is("windows are nothing one undoes", 2, book.Windows.Count);
        book.ChangeWindow(1, book.Windows[1] with { Minimized = true });
        book.DeleteSheet(book.Sheets[0]);
        var file = Path.Combine(folder, "windows.xlsx");
        book.Save(file);
        using (var again = Workbook.Open(file))
        {
            Is("two windows saved", 2, again.Windows.Count);
            Is("with what they have", (50.0, false, true), (again.Windows[0].Left, again.Windows[0].HorizontalScrollBar, again.Windows[1].Minimized));
            again.CloseWindow(0);
            Is("the second is the only one now", (1, true), (again.Windows.Count, again.Windows[0].Minimized));
            Is("the sheet in front in it", "Two", again.ActiveSheet.Name);
            Is("as it showed it", (100, true), (again.ActiveSheet.View.Zoom, again.ActiveSheet.View.GridLines));
            Refused<InvalidOperationException>("the last window", () => again.CloseWindow(0));
        }
        Refused<ArgumentOutOfRangeException>("a window that is not there", () => book.ChangeWindow(5, book.Windows[0]));
        Refused<ArgumentOutOfRangeException>("a window without a size", () => book.ChangeWindow(0, book.Windows[0] with { Width = 0 }));
    }
}
