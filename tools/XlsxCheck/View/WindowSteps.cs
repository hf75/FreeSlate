using FreeSlate;
using FreeSlate.Skia;
using FreeSlate.Xlsx;
using SkiaSharp;
using XlsxCheck.Checks;

namespace XlsxCheck.View;

/// <summary>
/// Several windows onto a workbook: each shows its sheets its own way, and shows them as the first window of another workbook would that has this view in
/// its first; the sheets in front, what is saved, undoing, and the places of arranged windows (measured with one to seven windows on a screen).
/// </summary>
sealed class WindowSteps : SmallSteps
{
    public override string Name => "windows";

    public override void Run(string folder)
    {
        Views(folder);
        Pictures();
        Fronts(folder);
        Undone(folder);
        Arranged();
        Headers();
        Margins();
        Columns();
    }

    static Workbook Filled(params string[] names)
    {
        var book = Workbook.Create(names);
        foreach (var sheet in book.Sheets)
        {
            for (var r = 0; r < 60; r++)
                for (var c = 0; c < 8; c++)
                    sheet.SetValue(r, c, r * c);
            sheet.SetFormula(1, 1, "A1+5");
        }
        book.Calculate();
        return book;
    }

    void Views(string folder)
    {
        using var book = Filled("One", "Two");
        var sheet = book.Sheets[0];
        sheet.View = sheet.View with { Zoom = 80 };
        sheet.Select(new RangeRef(3, 1, 4, 2));
        var second = book.NewWindow();
        var (first, window) = (new SheetWindow(sheet, 800, 600), new SheetWindow(sheet, 800, 600, window: second));
        Is("each has its zoom", (80, 100), (first.Zoom, window.Zoom));
        window.View = window.View with { GridLines = false, Formulas = true, Zeros = false };
        window.Select([new RangeRef(6, 0, 8, 2), new RangeRef(1, 1, 1, 1)], new CellRef(1, 1));
        window.FreezePanes(2, 1);
        window.Zoom = 150;
        window.ScrollTo(20, 3);
        Is("the first keeps its look", (80, true, false, true), (sheet.View.Zoom, sheet.View.GridLines, sheet.View.Formulas, sheet.View.Zeros));
        Is("and what is selected in it", "B4:C5", string.Join(' ', first.Selection));
        Is("and has nothing frozen", (0, 0), (sheet.FrozenRows, sheet.FrozenColumns));
        Is("the second has its own", ("A7:C9 B2", "B2"), (string.Join(' ', window.Selection), window.ActiveCell.ToString()));
        Is("a zoom of the window alone", 100, sheet.ViewIn(1).Zoom);
        var saved = book.Saved = true;
        window.Keep();
        Is("kept in the sheet", (150, saved), (sheet.ViewIn(1).Zoom, book.Saved));
        Is("a click in a frozen pane", (WindowPart.Cell, new CellRef(0, 0)), Hit(window, new RangeRef(0, 0, 0, 0)));
        Is("and one behind it", (WindowPart.Cell, new CellRef(20, 3)), Hit(window, new RangeRef(20, 3, 20, 3)));
        var file = Path.Combine(folder, "views.xlsx");
        book.Save(file);
        using (var again = Workbook.Open(file))
        {
            var read = new SheetWindow(again.Sheets[0], 800, 600, window: 1);
            Is("saved and read", (150, false, true, false, "A7:C9 B2", "B2"),
                (read.Zoom, read.View.GridLines, read.View.Formulas, read.View.Zeros, string.Join(' ', read.Selection), read.ActiveCell.ToString()));
            Is("scrolled as it was", (20, 3), (read.FirstRow, read.FirstColumn));
            Is("the first as well", (80, "B4:C5"), (again.Sheets[0].View.Zoom, string.Join(' ', again.Sheets[0].Selection)));
            Is("the same picture", 0, Different(window, read));
        }
        window.FreezePanes(0, 0);
        window.SplitPanes(4, 2);
        Is("split in the second alone", (0, 0), (sheet.FrozenRows, sheet.FrozenColumns));
        window.View = window.View with { Mode = SheetViewMode.PageBreaks };
        Is("pages in the zoom of theirs", (60, 60, SheetViewMode.Normal), (window.Zoom, sheet.ViewIn(1).Zoom, sheet.View.Mode));
        window.View = window.View with { Mode = SheetViewMode.Normal };
        Is("and back", 150, window.Zoom);
        sheet.ChangeView(1, sheet.ViewIn(1) with { RightToLeft = true, Zoom = 90 });
        Is("changed at the sheet", (true, false), (window.View.RightToLeft, sheet.View.RightToLeft));
        book.CloseWindow(0);
        window.Window = 0;
        Is("the one left is the first now", (true, 90), (sheet.View.RightToLeft, sheet.View.Zoom));
        Is("and drawn on", true, window.Paint().Items.Count > 0);
        Refused<ArgumentOutOfRangeException>("a window there is not", () => _ = new SheetWindow(sheet, 100, 100, window: 1));
        Refused<ArgumentOutOfRangeException>("its view", () => sheet.ChangeView(1, new SheetView()));
        Refused<ArgumentException>("a cell that is not selected", () => window.Select([new RangeRef(0, 0, 0, 0)], new CellRef(5, 5)));
    }

    static (WindowPart, CellRef) Hit(SheetWindow window, RangeRef cell) =>
        window.Bounds(cell) is { } at && window.HitTest(at.X + at.Width / 2, at.Y + at.Height / 2) is var hit ? (hit.Part, hit.Cell) : default;

    /// <summary>A second window's picture is that of a first one with the same view.</summary>
    void Pictures()
    {
        (string, Action<SheetWindow>)[] looks =
        [
            ("as it is", _ => { }),
            ("zoomed", w => w.View = w.View with { Zoom = 130, GridLines = false }),
            ("formulas", w => w.View = w.View with { Formulas = true }),
            ("no zeros", w => w.View = w.View with { Zeros = false, Headings = false }),
            ("from the right", w => w.View = w.View with { RightToLeft = true }),
            ("frozen", w => { w.FreezePanes(3, 2); w.ScrollTo(30, 5); }),
            ("split", w => w.SplitPanes(5, 3)),
            ("pages", w => w.View = w.View with { Mode = SheetViewMode.PageLayout }),
            ("breaks", w => w.View = w.View with { Mode = SheetViewMode.PageBreaks }),
            ("selected", w => w.Select([new RangeRef(2, 2, 6, 4)], new CellRef(4, 3))),
        ];
        using var two = Filled("One");
        two.Sheets[0].View = two.Sheets[0].View with { Zoom = 70, GridLines = false };
        var second = two.NewWindow();
        using var one = Filled("One");
        foreach (var (name, change) in looks)
        {
            var (window, twin) = (new SheetWindow(two.Sheets[0], 700, 500, window: second), new SheetWindow(one.Sheets[0], 700, 500));
            (window.View, twin.View) = (new SheetView(), new SheetView());
            change(window);
            change(twin);
            Is($"the second window {name}", 0, Different(window, twin));
        }
    }

    /// <summary>How many pixels of two windows' pictures are others.</summary>
    static int Different(SheetWindow a, SheetWindow b)
    {
        using var x = SKBitmap.Decode(SkiaScene.Png(a.Paint()));
        using var y = SKBitmap.Decode(SkiaScene.Png(b.Paint()));
        return x.Pixels.Length != y.Pixels.Length ? int.MaxValue : x.Pixels.Zip(y.Pixels).Count(p => p.First != p.Second);
    }

    void Fronts(string folder)
    {
        using var book = Filled("One", "Two", "Three", "Four");
        var (one, two, three, four) = (book.Sheets[0], book.Sheets[1], book.Sheets[2], book.Sheets[3]);
        book.NewWindow();
        four.Activate(1);
        Is("each its sheet in front", (one, four), (book.ActiveSheet, book.ActiveSheetIn(1)));
        book.SelectSheets([two, four], null, 1);
        Is("the tabs selected there", "Two Four", string.Join(' ', book.SelectedSheetsIn(1).Select(s => s.Name)));
        Is("and here", "One", string.Join(' ', book.SelectedSheets.Select(s => s.Name)));
        book.MoveSheet(four, before: one);
        Is("it stays in front when it moves", four, book.ActiveSheetIn(1));
        book.DeleteSheet(four);
        Is("and makes room for the next one", (one, one), (book.ActiveSheet, book.ActiveSheetIn(1)));
        three.Activate(1);
        three.Visibility = SheetVisibility.Hidden;
        Is("a hidden one too", two, book.ActiveSheetIn(1));
        var added = book.AddSheet("New");
        Is("a new sheet has both views", new SheetView(), added.ViewIn(1));
        added.Activate();
        book.DeleteSheet(added);
        Is("the last one deleted, the one before it comes", two, book.ActiveSheet);
        var file = Path.Combine(folder, "fronts.xlsx");
        added = book.AddSheet("Newer");
        added.Activate(1);
        book.Save(file);
        using var again = Workbook.Open(file);
        Is("saved", ("Two", "Newer"), (again.ActiveSheet.Name, again.ActiveSheetIn(1).Name));
        Refused<InvalidOperationException>("a hidden sheet", () => three.Activate(1));
        Refused<ArgumentOutOfRangeException>("a window there is not", () => one.Activate(2));
    }

    void Undone(string folder)
    {
        using var book = Filled("One", "Two");
        var sheet = book.Sheets[0];
        book.History.Begin("Typing");
        sheet.SetValue(0, 0, 7);
        book.NewWindow();
        var window = new SheetWindow(sheet, 400, 300, window: 1);
        window.View = window.View with { Zoom = 70 };
        book.Sheets[1].Activate(1);
        book.History.Undo();
        Is("a window opened since stays", (2, 70, "Two"), (book.Windows.Count, sheet.ViewIn(1).Zoom, book.ActiveSheetIn(1).Name));
        book.History.Redo();
        Is("done again", (2, 70, 7.0), (book.Windows.Count, sheet.ViewIn(1).Zoom, sheet[0, 0].Number));
        book.History.Undo();
        var file = Path.Combine(folder, "undone.xlsx");
        book.Save(file);
        using (var again = Workbook.Open(file))
            Is("and is saved", (2, 70, "Two"), (again.Windows.Count, again.Sheets[0].ViewIn(1).Zoom, again.ActiveSheetIn(1).Name));
        book.History.Begin("Delete");
        book.DeleteSheet(book.Sheets[1]);
        book.CloseWindow(1);
        book.History.Undo();
        Is("a window closed since stays closed", (1, 2), (book.Windows.Count, book.Sheets.Count));
        book.Save(file);
        using (var again = Workbook.Open(file))
            Is("nor do the sheets speak of it", 1, again.Windows.Count);
    }

    void Headers()
    {
        foreach (var turned in new[] { false, true })
        {
            var side = turned ? " from right to left" : "";
            using var book = Filled("One");
            var sheet = book.Sheets[0];
            sheet.View = sheet.View with { Mode = SheetViewMode.PageLayout, RightToLeft = turned };
            sheet.PageSetup = sheet.PageSetup with { Header = new("Left", "&P/&N", ""), DifferentEvenPages = true, EvenHeader = new("", "even", ""), DifferentFirstPage = true };
            var window = new SheetWindow(sheet, 1000, 2600);
            Is($"six parts of each page{side}", 0, window.PageTexts.Count % 6);
            var first = window.PageTexts.First(p => p is { Page: 1, IsFooter: false, Part: 2 });
            Is($"the first page has its own{side}", (HeaderPages.First, ""), (first.Pages, first.Text));
            var second = window.PageTexts.First(p => p is { Page: 2, IsFooter: false, Part: 2 });
            Is($"and even ones{side}", (HeaderPages.Even, "even", new CellRef(50, 0)), (second.Pages, second.Text, second.Cell));
            foreach (var place in window.PageTexts.Where(p => p.Bounds is var b && b.X >= 60 && b.Right < 1000 && b.Y >= 60 && b.Bottom < 2600))
            {
                var (x, y) = (place.Bounds.X + place.Bounds.Width / 2, place.Bounds.Y + place.Bounds.Height / 2);
                Is($"part {place.Part} of page {place.Page} is found where it stands{side}", place, window.PageTextAt(x, y));
            }
            book.History.Begin("Header");
            window.SetPageText(first, "Title && &D");
            Is($"typed{side}", ("Title && &D", new PageText("Left", "&P/&N")), (sheet.PageSetup.FirstHeader.Center, sheet.PageSetup.Header));
            Is($"and shown{side}", "Title && &D", window.PageTexts.First(p => p is { Page: 1, IsFooter: false, Part: 2 }).Text);
            window.SetPageText(window.PageTexts.First(p => p is { Page: 2, IsFooter: true, Part: 3 }), "right");
            Is($"below as well{side}", "right", sheet.PageSetup.EvenFooter.Right);
            book.History.Undo();
            Is($"taken back in one{side}", ("", ""), (sheet.PageSetup.FirstHeader.Center, sheet.PageSetup.EvenFooter.Right));
            Refused<ArgumentException>($"a code of another part{side}", () => window.SetPageText(first, "a&Rb"));
            Refused<ArgumentException>($"too long a text{side}", () => window.SetPageText(first, new string('x', 260)));
            Is($"nothing between the cells{side}", null, window.PageTextAt(500, 400));
        }
    }

    void Margins()
    {
        foreach (var turned in new[] { false, true })
        {
            var side = turned ? " from right to left" : "";
            using var book = Filled("One");
            var sheet = book.Sheets[0];
            sheet.View = sheet.View with { Mode = SheetViewMode.PageLayout, RightToLeft = turned };
            sheet.PageSetup = sheet.PageSetup with { Margins = new PageMargins(1, 0.5, 0.75, 0.75, 0.3, 0.3) };
            var window = new SheetWindow(sheet, 1000, 1300);
            (double X, double Y) Of(PageEdge edge)
            {
                for (var along = 0; along < 1300; along++)
                {
                    var (x, y) = edge is PageEdge.Left or PageEdge.Right ? (along, 18.0) : (turned ? 1000 - 20 : 20.0, (double)along);
                    if (window.PageEdgeAt(x, y) == edge)
                        return edge is PageEdge.Left or PageEdge.Right ? (along + 3, y) : (x, along + 3);
                }
                return (-1, -1);
            }
            foreach (var edge in Enum.GetValues<PageEdge>())
            {
                var (x, y) = Of(edge);
                Is($"the {edge} margin is on its ruler{side}", (WindowPart.PageEdge, (int)edge + 1), window.HitTest(x, y) is var hit ? (hit.Part, hit.Level) : default);
                Is($"as wide as it is{side}", true, Math.Abs(window.PageEdgeTo(edge, x, y) - (edge switch { PageEdge.Left => 1, PageEdge.Right => 0.5, _ => 0.75 })) < 0.02);
            }
            var (at, ruler) = Of(PageEdge.Left);
            window.MovePageEdge(PageEdge.Left, at - 48, ruler);
            Is($"half an inch to the left{side}", true, Math.Abs(sheet.PageSetup.Margins.Left - 0.5) < 0.02);
            window.MovePageEdge(PageEdge.Bottom, at, -5000);
            Is($"half an inch stays{side}", true, sheet.PageSetup.Margins is var m && m.Top + m.Bottom is > 11.1 and < 11.3);
            sheet.View = sheet.View with { Ruler = false };
            Is($"no rulers, no lines{side}", null, window.PageEdgeAt(at, ruler));
        }
    }

    void Columns()
    {
        using var book = Filled("One");
        var sheet = book.Sheets[0];
        sheet.SetColumnCentimeters(1, 2, 3);
        Is("three centimeters", (true, true), (Math.Abs(sheet.ColumnCentimeters(1) - 3) < 0.02, Math.Abs(sheet.ColumnCentimeters(2) - 3) < 0.02));
        sheet.SetColumnCentimeters(1, 1, sheet.ColumnCentimeters(0));
        Is("as wide as another", sheet.ColumnWidth(0), sheet.ColumnWidth(1));
        sheet.SetColumnCentimeters(1, 1, 0);
        Is("none at all", (true, 0.0), (sheet.IsColumnHidden(1), sheet.ColumnCentimeters(1)));
        Refused<ArgumentOutOfRangeException>("a negative width", () => sheet.SetColumnCentimeters(0, 0, -1));
    }

    void Arranged()
    {
        using var book = Filled("One");
        string Places() => string.Join("  ", book.Windows.Select(w => FormattableString.Invariant($"{w.Left}/{w.Top}/{w.Width}/{w.Height}")).Reverse());
        // A screen of 1920 by 1032 pixels; Excel's windows reach a pixel over its edges, which no program needs.
        const double Wide = 1440, High = 774;
        book.ArrangeWindows(WindowArrangement.Tiled, 0, 0, Wide, High);
        Is("one", "0/0/1440/774", Places());
        book.NewWindow();
        book.ArrangeWindows(WindowArrangement.Tiled, 0, 0, Wide, High);
        Is("two beside each other", "0/0/720/774  720/0/720/774", Places());
        book.ArrangeWindows(WindowArrangement.Horizontal, 0, 0, Wide, High);
        Is("two one above the other", "0/0/1440/387  0/387/1440/387", Places());
        book.ArrangeWindows(WindowArrangement.Cascade, 0, 0, Wide, High);
        Is("two one before the other", "16.5/17.25/1423.5/756.75  0/0/1423.5/756.75", Places());
        book.NewWindow();
        book.ArrangeWindows(WindowArrangement.Tiled, 0, 0, Wide, High);
        Is("three", "0/0/720/774  720/0/720/387  720/387/720/387", Places());
        book.NewWindow();
        book.NewWindow();
        book.ArrangeWindows(WindowArrangement.Tiled, 10, 20, Wide, High);
        Is("five", "10/20/480/774  490/20/480/387  490/407/480/387  970/20/480/387  970/407/480/387", Places());
        book.ArrangeWindows(WindowArrangement.Horizontal, 0, 0, Wide, High);
        Is("five rows", "0/0/1440/154.5  0/154.5/1440/154.5  0/309/1440/154.5  0/463.5/1440/154.5  0/618/1440/156", Places());
        book.ArrangeWindows(WindowArrangement.Vertical, 0, 0, Wide, High);
        Is("five columns", "0/0/288/774  288/0/288/774  576/0/288/774  864/0/288/774  1152/0/288/774", Places());
        book.ChangeWindow(1, book.Windows[1] with { Minimized = true });
        book.ArrangeWindows(WindowArrangement.Vertical, 0, 0, Wide, High, [0, 1, 2]);
        Is("some of them", "0/0/720/774", FormattableString.Invariant($"{book.Windows[0].Left}/{book.Windows[0].Top}/{book.Windows[0].Width}/{book.Windows[0].Height}"));
        Refused<ArgumentException>("a window twice", () => book.ArrangeWindows(WindowArrangement.Tiled, 0, 0, Wide, High, [0, 0]));
        Refused<ArgumentOutOfRangeException>("no room", () => book.ArrangeWindows(WindowArrangement.Tiled, 0, 0, 0, High));
    }
}
