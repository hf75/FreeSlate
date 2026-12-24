using FreeSlate;
using FreeSlate.Skia;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Styles;
using SkiaSharp;
using XlsxCheck.Checks;

namespace XlsxCheck.View;

/// <summary>
/// The rows of named views in the window: a sheet shown in a view that filters and sorts looks as one whose rows stand in that
/// order, and what lies at a place is told by the rows' own numbers; the order of icons and of fields.
/// </summary>
sealed class NamedViewSteps : SmallSteps
{
    public override string Name => "namedviews";

    public override void Run(string folder)
    {
        Drawn();
        Places();
        Kept();
        Icons();
        Fields();
    }

    const int Count = 40;

    /// <summary>Rows 2 to 41 with values, looks, heights, a note and a shape, those of the list in its order; what is not in the list is hidden behind.</summary>
    static Workbook Book(IReadOnlyList<int> order)
    {
        var book = Workbook.Create("One");
        var sheet = book.Sheets[0];
        for (var c = 0; c < 4; c++)
            sheet.SetValue(0, c, "Column " + (c + 1));
        for (var i = 0; i < order.Count; i++)
        {
            var (row, n) = (i + 1, order[i]);
            sheet.SetValue(row, 0, "Row " + n);
            sheet.SetValue(row, 1, n * 7 % Count);
            sheet.SetValue(row, 2, n % 3);
            sheet.SetValue(row, 3, n % 5 == 0 ? "a text that flows over the cells at its right" : default(CellValue));
            if (n % 4 == 0)
                sheet.Format(new RangeRef(row, 0, row, 1), new FormatChange { Fill = CellFill.Solid(StyleColor.FromRgb(0xFFE699)) });
            if (n % 6 == 0)
                sheet.SetBorder(new RangeRef(row, 1, row, 2), BorderSides.Bottom, BorderStyle.Medium, StyleColor.FromRgb(0xC00000));
            if (n % 9 == 0)
                sheet.SetRowHeight(row, row, 27);
        }
        for (var c = 0; c < 4; c++)
            sheet.SetValue(Count + 1, c, "behind");
        return book;
    }

    static byte[] Picture(Worksheet sheet, Action<SheetWindow>? before = null, bool headings = false)
    {
        sheet.View = sheet.View with { Headings = headings };
        var window = new SheetWindow(sheet, 700, 900);
        before?.Invoke(window);
        return SKBitmap.Decode(SkiaScene.Png(window.Paint())).Bytes;
    }

    /// <summary>The sheet with a view that shows the rows whose third column is not 1, sorted by the second downwards, entered.</summary>
    static (Workbook Book, NamedSheetView View, int[] Order) Viewed()
    {
        var book = Book([.. Enumerable.Range(1, Count)]);
        var sheet = book.Sheets[0];
        sheet.AutoFilter("A1:D41");
        var view = sheet.NamedSheetViews.Add("Mine");
        view.Activate();
        sheet.AutoFilter("A1:D41", 3, ColumnFilter.Matching("<>1"));
        sheet.Sort("A2:D41", new SortField("B", true));
        return (book, view, [.. Enumerable.Range(1, Count).Where(n => n % 3 != 1).OrderByDescending(n => n * 7 % Count)]);
    }

    void Drawn()
    {
        var (book, view, order) = Viewed();
        using var held = book;
        var sheet = book.Sheets[0];
        Is("the view's order", string.Join(' ', order), string.Join(' ', view.Filters[0].Rows));
        using var other = Book(order);
        var plain = other.Sheets[0];
        // The rows behind stand where the hidden ones leave them, and the buttons of the filter are the same.
        plain.DeleteRows(order.Length + 1, Count - order.Length);
        plain.AutoFilter("A1:D" + (order.Length + 1), 3, ColumnFilter.Matching("<>1"));
        Is("drawn as rows that stand so", true, Picture(sheet).AsSpan().SequenceEqual(Picture(plain)));
        Is("scrolled", true, Picture(sheet, w => w.ScrollTo(Place(5), 0)).AsSpan().SequenceEqual(Picture(plain, w => w.ScrollTo(6, 0))));
        int Place(int shown) => Enumerable.Range(1, Count).Where(n => n % 3 != 1).ElementAt(shown);
        sheet.Select(new RangeRef(order[7], 1, order[7], 2));
        plain.Select(new RangeRef(8, 1, 8, 2));
        Is("with cells selected", true, Picture(sheet).AsSpan().SequenceEqual(Picture(plain)));
        sheet.FreezePanes(3, 1);
        plain.FreezePanes(2, 1);
        Is("frozen", true, Picture(sheet, w => w.ScrollTo(Place(9), 1)).AsSpan().SequenceEqual(Picture(plain, w => w.ScrollTo(10, 1))));
        sheet.FreezePanes(0, 0);
        plain.FreezePanes(0, 0);
        foreach (var (on, to, from) in new[] { (sheet, order[2], order[6]), (plain, 3, 7) })
        {
            on.SetFormula(to, 5, $"=B{from + 1}*2");
            on.ShowPrecedents(to, 5);
            on.SetValidation($"B{from + 1}", new DataValidation { Kind = ValidationKind.Whole, Operator = ComparisonOperator.GreaterThan, First = "1000" });
            on.CircleInvalid();
        }
        Is("an arrow and a circle", (1, 1, 1, 1), (sheet.Arrows.Count, sheet.Circles.Count, plain.Arrows.Count, plain.Circles.Count));
        Is("lie at their rows", true, Picture(sheet).AsSpan().SequenceEqual(Picture(plain)));
        Is("the arrow's beginning out of sight", true, Picture(sheet, w => w.ScrollTo(Place(4), 0)).AsSpan().SequenceEqual(Picture(plain, w => w.ScrollTo(5, 0))));
        sheet.SetNote(order[2], 3, "A note");
        plain.SetNote(3, 3, "A note");
        sheet.ShowNote(order[2], 3, true);
        plain.ShowNote(3, 3, true);
        Is("a note stands at its cell", new SheetWindow(plain, 700, 900).NoteBounds(new CellRef(3, 3)), new SheetWindow(sheet, 700, 900).NoteBounds(new CellRef(order[2], 3)));
        sheet.NamedSheetViews.Exit();
        Is("left, each at its own place", 20.0, new SheetWindow(sheet, 700, 900).Bounds(new RangeRef(1, 0, 1, 0))?.Y);
    }

    void Places()
    {
        var (book, _, order) = Viewed();
        using var held = book;
        var sheet = book.Sheets[0];
        var window = new SheetWindow(sheet, 700, 500);
        var (wrong, rows, last) = (0, new List<int>(), -1.0);
        for (var y = window.Bounds(new RangeRef(order[0], 0, order[0], 0))!.Value.Y + 0.5; y < 500; y++)
        {
            var (hit, heading) = (window.HitTest(200, y), window.HitTest(10, y));
            if (rows.Count == 0 || rows[^1] != hit.Cell.Row)
                rows.Add(hit.Cell.Row);
            if (hit.Part != WindowPart.Cell || window.Bounds(new RangeRef(hit.Cell)) is not { } box || y < box.Y || y > box.Bottom || heading.Part == WindowPart.RowHeading && heading.Cell.Row != hit.Cell.Row)
                wrong++;
            if (heading.Part == WindowPart.RowEdge && y - last > 5)
            {
                last = y;
                // Right behind an edge a hidden row is drawn open.
                if (window.Bounds(new RangeRef(heading.Cell)) is { } edge ? Math.Abs(edge.Bottom - y) > 4 : !sheet.IsRowHidden(heading.Cell.Row))
                    wrong++;
            }
        }
        Is("the rows under the pointer", (0, string.Join(' ', order.Take(rows.Count))), (wrong, string.Join(' ', rows)));
        window.ScrollIntoView(new RangeRef(order[^1], 0, order[^1], 0));
        Is("the last row shown", true, window.Bounds(new RangeRef(order[^1], 0, order[^1], 0)) is { } end && end.Bottom <= 501 && end.Y > 20);
        window.ScrollIntoView(new RangeRef(order[0], 0, order[0], 0));
        Is("and the first", true, window.Bounds(new RangeRef(order[0], 0, order[0], 0)) is { } begin && begin.Y >= 20);
        window.ScrollBy(0, 30);
        Is("scrolled by pixels", true, window.HitTest(200, 200).Cell.Row is var at && order.Contains(at));
        sheet.Select(new RangeRef(order[3], 0, Math.Max(order[3], order[5]), 1), new RangeRef(1, 2, 30, 3));
        window.Paint();
        foreach (var mode in new[] { SheetViewMode.PageLayout, SheetViewMode.PageBreaks })
        {
            sheet.View = sheet.View with { Mode = mode };
            var pages = new SheetWindow(sheet, 700, 500);
            pages.Paint();
            var cells = Enumerable.Range(0, 480).Select(y => pages.HitTest(250, y + 10)).Where(h => h.Part == WindowPart.Cell).Select(h => h.Cell.Row).Distinct().ToList();
            Is($"pages keep the sheet's order ({mode})", true, cells.Count > 5 && cells.SequenceEqual(cells.Order()));
        }
    }

    /// <summary>A cell that changes moves no row until the view is filtered or sorted again; rows put in and taken out leave the order of the others; every step is undone.</summary>
    void Kept()
    {
        var (book, view, order) = Viewed();
        using var held = book;
        var sheet = book.Sheets[0];
        string Shown()
        {
            var (window, rows) = (new SheetWindow(sheet, 700, 2000), new List<int>());
            for (var y = 45; y < 1900; y++)
            {
                if (window.HitTest(200, y) is { Part: WindowPart.Cell } hit && (rows.Count == 0 || rows[^1] != hit.Cell.Row) && hit.Cell.Row <= sheet.AutoFilterRange!.Value.LastRow)
                    rows.Add(hit.Cell.Row);
            }
            return string.Join(' ', rows);
        }
        var (states, steps) = (new List<string> { Shown() }, new (string What, Action Do)[]
        {
            ("a cell changed", () => sheet.SetValue(order[0], 1, -1)), ("filtered again", () => sheet.ApplyFilter()), ("a row put in", () => sheet.InsertRows(5, 1)), ("a row out", () => sheet.DeleteRows(8, 1)),
            ("sorted by another", () => sheet.Sort("A2:D41", new SortField("A"))), ("another view", () => sheet.NamedSheetViews.Add("Other").Activate()), ("back", () => view.Activate()), ("left", () => sheet.NamedSheetViews.Exit()),
        });
        Is("in its order", string.Join(' ', order), states[0]);
        foreach (var (what, step) in steps)
        {
            book.History.Begin(what);
            step();
            states.Add(Shown());
        }
        Is("changed, and no row moved", states[0], states[1]);
        Is("filtered again, the row comes last", string.Join(' ', order.Skip(1).Append(order[0])), states[2]);
        Is("a row put in shows at its own place", true, states[3].Split(' ').Contains("5") && states[3].Split(' ').Length == order.Length + 1);
        Is("the view entered again is sorted", string.Join(' ', view.Filters[0].Rows), states[7]);
        for (var i = steps.Length - 1; i >= 0; i--)
        {
            book.History.Undo();
            Is("undone: " + steps[i].What, states[i], Shown());
        }
        for (var i = 0; i < steps.Length; i++)
        {
            book.History.Redo();
            Is("done again: " + steps[i].What, states[i + 1], Shown());
        }
    }

    static string Rows(NamedSheetView view) => string.Join(' ', view.Filters[0].Rows.Select(r => r + 1));

    void Icons()
    {
        foreach (var set in new[] { "3Arrows", "3Stars" })
        {
            using var book = Workbook.Create("One");
            var sheet = book.Sheets[0];
            sheet.SetValue(0, 0, "Values");
            for (var i = 0; i < 9; i++)
                sheet.SetValue(i + 1, 0, i * 4 % 9);
            sheet.AddConditionalFormat("A2:A9", ConditionalRule.IconSet(set));
            sheet.AutoFilter("A1:A10");
            var view = sheet.NamedSheetViews.Add("By icons");
            view.Activate();
            // The values are 0 4 8 3 7 2 6 1 5, and the last cell has no icon.
            sheet.Sort("A2:A10", new SortField("A") { On = SortOn.Icon, IconSet = set, Icon = 2 }, new SortField("A") { On = SortOn.Icon, IconSet = set, Icon = 1, Descending = true });
            // Of the values 0 to 8 those from a third on have the second icon, those from two thirds on the third: 4 and 3 have the second, 0, 2 and 1 the first, which come last.
            var order = Rows(view);
            Is($"sorted by icons of {set}", "3 5 4 6 8 10 2 7 9", order);
            using (var again = Workbook.Open(book.ToArray()))
            {
                var kept = again.Sheets[0].NamedSheetViews["By icons"]!;
                Is($"read again ({set})", order, Rows(kept));
                Is($"the keys ({set})", $"{set} 2 False, {set} 1 True", string.Join(", ", kept.Filters[0].Sorts.Select(s => $"{s.IconSet} {s.Icon} {s.Descending}")));
                kept.Activate();
                again.Sheets[0].InsertColumns(0, 1);
                Is($"moved with the column ({set})", order, Rows(kept));
            }
            sheet.Sort("A2:A10", new SortField("A") { On = SortOn.Icon });
            Is($"those without an icon first ({set})", "10", Rows(view).Split(' ')[0]);
            using (var again = Workbook.Open(book.ToArray()))
                Is($"read again without an icon ({set})", Rows(view), Rows(again.Sheets[0].NamedSheetViews["By icons"]!));
        }
    }

    void Fields()
    {
        using var book = Workbook.Create("One");
        var sheet = book.Sheets[0];
        sheet.SetValue(0, 0, "Town");
        (string Name, int People)[] towns = [("Berlin", 3_700_000), ("Paris", 2_100_000), ("Rome", 2_800_000), ("Bern", 134_000)];
        for (var i = 0; i < towns.Length; i++)
            sheet[i + 1, 0] = RichValue.Entity(towns[i].Name, ("Name", towns[i].Name), ("Population", towns[i].People));
        sheet[5, 0] = "no town";
        sheet.AutoFilter("A1:A6");
        var view = sheet.NamedSheetViews.Add("By people");
        view.Activate();
        sheet.Sort("A2:A6", new SortField("A", true) { Field = "Population" });
        Is("sorted by a field", "2 4 3 5 6", string.Join(' ', Rows(view).Split(' ').Where(r => r != "6").Append("6")));
        var order = Rows(view);
        using var again = Workbook.Open(book.ToArray());
        var kept = again.Sheets[0].NamedSheetViews["By people"]!;
        Is("by a field, read again", (order, "Population", true), (Rows(kept), kept.Filters[0].Sorts[0].Field, kept.Filters[0].Sorts[0].Descending));
    }
}
