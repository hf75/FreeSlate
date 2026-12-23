using System.IO.Compression;
using System.Text;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Pivot;
using FreeSlate.Xlsx.Sorting;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Make;

/// <summary>
/// What the scripts of <see cref="ToolWords"/> cannot ask: views entered and left (Excel does so only with workbooks in the
/// cloud), sources in another workbook, and files and documents that mean harm.
/// </summary>
public sealed class ToolSteps : SmallSteps
{
    public override string Name => "tools";

    public override void Run(string folder)
    {
        Entered();
        Beside();
        Edited();
        Temporary();
        OfTable();
        ByColor();
        Undone();
        Damaged();
        Others();
        Consolidated();
        InSharedBooks();
        HostileXml();
        XmlNumbers();
        Opened();
    }

    static byte[] ViewsFile() => File.ReadAllBytes(Path.Combine(Repo.Corpus, "questions", "make", "views", "views.xlsx"));

    /// <summary>The rows from 1 to 14 a sheet hides, as they are numbered on it.</summary>
    static string Hidden(Worksheet sheet) => string.Join(' ', Enumerable.Range(0, 14).Where(sheet.IsRowHidden).Select(r => r + 1));

    static string Saved(Workbook book, int sheet)
    {
        using var again = Workbook.Open(book.ToArray());
        return Hidden(again.Sheets[sheet]);
    }

    static string Rows(NamedSheetView view, int filter = 0) => string.Join(' ', view.Filters[filter].Rows.Select(r => r + 1));

    static string Columns(NamedSheetView view, int filter = 0) => string.Join(' ', view.Filters[filter].Columns);

    static string Names(Worksheet sheet) => string.Join(", ", sheet.NamedSheetViews.Select(v => v.Name));

    /// <summary>A view shows its rows, and what is filtered then is its own; the sheet stays as it was, on the screen after leaving and in the file at once.</summary>
    void Entered()
    {
        using var book = Workbook.Open(ViewsFile());
        var sheet = book.Sheets[0];
        var views = sheet.NamedSheetViews;
        Is("views", "Beta, Only a", Names(sheet));
        Is("none entered", null, views.Active);
        var only = views["ONLY A"]!;
        only.Activate();
        Is("rows of the view", "3 5 6 8", Hidden(sheet));
        Is("rows in its order", "4 2 7", Rows(only));
        Is("columns of the view", "1", Columns(only));
        Is("sorts of the view", (1, 2, true), (only.Filters[0].Sorts.Count, only.Filters[0].Sorts[0].Index, only.Filters[0].Sorts[0].Descending));
        Is("entered", ("Only a", true, false), (views.Active!.Name, only.IsActive, views["Beta"]!.IsActive));
        Is("saved meanwhile", "", Saved(book, 0));
        views["Beta"]!.Activate();
        Is("from view to view", "2 4 5 7 8", Hidden(sheet));

        // What is filtered now is the view's.
        sheet.AutoFilter("A1:C8", 3, null);
        Is("a column shown whole", "2 4 7", Hidden(sheet));
        sheet.AutoFilter("A1:C8", 1, ColumnFilter.Matching("<>n2"));
        Is("another column", ("2 3 4 7", "0 1"), (Hidden(sheet), Columns(views["Beta"]!)));
        Is("the other view", "1", Columns(only));
        Is("saved with the view changed", "", Saved(book, 0));
        views.Exit();
        Is("left", ("", null), (Hidden(sheet), views.Active));
        Is("the sheet's filter", "A1:C8", sheet.AutoFilterRange?.ToString());
        using (var again = Workbook.Open(book.ToArray()))
        {
            var other = again.Sheets[0];
            Is("read again", ("Beta, Only a", null), (Names(other), other.NamedSheetViews.Active));
            other.NamedSheetViews["Beta"]!.Activate();
            Is("the changed view read again", "2 3 4 7", Hidden(other));
            other.ShowAllData();
            Is("all shown in the view", ("", ""), (Hidden(other), Columns(other.NamedSheetViews["Beta"]!)));
            other["B2"] = "b";
            other.NamedSheetViews["Only a"]!.Activate();
            Is("as the cells are now", "2 3 5 6 8", Hidden(other));
            other["B3"] = "a";
            other.ApplyFilter();
            Is("applied again", "2 5 6 8", Hidden(other));
            other.NamedSheetViews["Only a"]!.Delete();
            Is("deleted while entered", ("", "Beta", null), (Hidden(other), Names(other), other.NamedSheetViews.Active));
        }

        // A sort of the filter's range orders the view and moves no cells.
        only.Activate();
        sheet.Sort(RangeRef.Parse("A1:C8"), [new SortField("B"), new SortField("C")], SortHeader.Yes);
        Is("cells stay", ("n1", "n7"), (sheet["A2"].Text, sheet["A8"].Text));
        Is("order of the view", "7 2 4", Rows(only));
        views["Beta"]!.Activate();
        sheet.Sort("A2:C8", new SortField("B", true), new SortField("A"));
        Is("two keys", "5 8 6", Rows(views["Beta"]!));
        sheet.ShowAllData();
        Is("two keys, all rows", "5 8 3 6 2 4 7", Rows(views["Beta"]!));
        views.Exit();
        sheet.Sort("A2:C8", new SortField("C"));
        Is("sorted itself", ("n4", "n3"), (sheet["A2"].Text, sheet["A8"].Text));
    }

    /// <summary>A sheet that filters itself comes back as it was.</summary>
    void Beside()
    {
        using var book = Workbook.Open(ViewsFile());
        var sheet = book.Sheets[0];
        var views = sheet.NamedSheetViews;
        sheet.AutoFilter("A1:C8", 2, ColumnFilter.Equal("a"));
        Is("the sheet's rows", "3 5 6 8", Hidden(sheet));
        views["Beta"]!.Activate();
        Is("the view's rows", "2 4 5 7 8", Hidden(sheet));
        Is("the sheet's rows in the file", "3 5 6 8", Saved(book, 0));
        Is("in files of other kinds", ("3 5 6 8", "3 5 6 8"), (Hidden(Workbook.Open(book.ToArray(WorkbookFormat.Excel97)).Sheets[0]), Hidden(Workbook.Open(book.ToOds()).Sheets[0])));
        sheet.ShowAllData();
        Is("nothing filtered in the view", "", Hidden(sheet));
        Is("the sheet's rows in the file still", "3 5 6 8", Saved(book, 0));
        views.Exit();
        Is("the sheet's rows again", "3 5 6 8", Hidden(sheet));
        views.Add("Now");
        Is("a view as the sheet is", ("1", "2 4 7"), (Columns(views["Now"]!), Rows(views["Now"]!)));
        sheet.ShowAllData();
        views["Now"]!.Activate();
        Is("kept in the view", "3 5 6 8", Hidden(sheet));

        // Without the filter there is nothing the views could say.
        sheet.RemoveAutoFilter();
        Is("no filter any more", ("", 0), (Hidden(sheet), views["Now"]!.Filters.Count));
        views.Exit();
        Is("left without a filter", "", Hidden(sheet));
        Is("views without filters", "Beta, Now, Only a", Names(sheet));

        // On a protected sheet views can be made and entered, and no filter set.
        sheet.AutoFilter("A1:C8");
        views["Beta"]!.Activate();
        sheet.AutoFilter("A1:C8", 2, ColumnFilter.Equal("c"));
        views.Exit();
        sheet.Protect();
        views["Beta"]!.Activate();
        Is("entered on a protected sheet", "2 3 4 6 7", Hidden(sheet));
        Refused<InvalidOperationException>("filtered on a protected sheet", () => sheet.AutoFilter("A1:C8", 2, ColumnFilter.Equal("a")));
        views.Exit();
        Is("left on a protected sheet", "", Hidden(sheet));
    }

    /// <summary>Rows put in and taken out while a view is entered move the rows the sheet hides itself.</summary>
    void Edited()
    {
        using var book = Workbook.Open(ViewsFile());
        var sheet = book.Sheets[0];
        var views = sheet.NamedSheetViews;
        sheet.AutoFilter("A1:C8", 2, ColumnFilter.Equal("a"));
        views["Beta"]!.Activate();
        sheet.InsertRows(0, 2);
        Is("rows moved with the view", "4 6 7 9 10", Hidden(sheet));
        Is("the sheet's rows moved", "5 7 8 10", Saved(book, 0));
        Is("the view's range", "A3:C10", views["Beta"]!.Filters[0].Range.ToString());
        sheet.DeleteRows(4, 1);
        views.Exit();
        Is("the sheet's rows after both", "6 7 9", Hidden(sheet));
        views["Only a"]!.Activate();
        sheet.InsertColumns(0, 1);
        Is("a column before", ("2", "3"), (Columns(views["Only a"]!), string.Join(' ', views["Only a"]!.Filters[0].Sorts.Select(s => s.Index))));
        sheet.DeleteColumns(2, 1);
        Is("the filtered column out", "", Columns(views["Only a"]!));
        var copy = book.CopySheet(sheet);
        Is("views of a copy", ("Beta, Only a", null), (Names(copy), copy.NamedSheetViews.Active));
        copy.NamedSheetViews["Beta"]!.Delete();
        Is("views apart", ("Beta, Only a", "Only a"), (Names(sheet), Names(copy)));
    }

    /// <summary>A temporary view is nowhere in the file until it gets a name.</summary>
    void Temporary()
    {
        using var book = Workbook.Open(ViewsFile());
        var sheet = book.Sheets[0];
        var views = sheet.NamedSheetViews;
        sheet.AutoFilter("A1:C8", 2, ColumnFilter.Equal("a"));
        var plain = MakeFacts.Read(book.ToArray());
        var view = views.EnterTemporary();
        Is("begins as the sheet is", ("3 5 6 8", "1", "", 2), (Hidden(sheet), Columns(view), view.Name, views.Count));
        sheet.AutoFilter("A1:C8", 2, ColumnFilter.Equal("c"));
        Is("changed", "2 3 4 6 7", Hidden(sheet));
        Is("not in the file", "", string.Join("; ", MakeFacts.Read(book.ToArray()).Except(plain)));
        sheet.InsertRows(3, 1);
        Is("a row put in", "2 3 5 7 8", Hidden(sheet).Replace("4 ", "", StringComparison.Ordinal));
        sheet.DeleteRows(3, 1);
        views.Exit();
        Is("gone", ("3 5 6 8", 2, null), (Hidden(sheet), views.Count, views.Active));
        Refused<InvalidOperationException>("asked when gone", () => _ = view.Filters);
        views["Beta"]!.Activate();
        view = views.EnterTemporary();
        Is("begins as the view entered", ("1 2", "2 4 5 7 8"), (Columns(view), Hidden(sheet)));
        Refused<InvalidOperationException>("a name there is", () => view.Name = "only a");
        view.Name = "Kept";
        Is("kept", ("Beta, Kept, Only a", "Kept", true), (Names(sheet), views.Active!.Name, view.IsActive));
        sheet.AutoFilter("A1:C8", 3, null);
        Is("changed as any other", ("1", "1 2"), (Columns(views["Kept"]!), Columns(views["Beta"]!)));
        views.Exit();
        Is("left as any other", ("3 5 6 8", 3), (Hidden(sheet), views.Count));
    }

    /// <summary>The filter of a table in a view.</summary>
    void OfTable()
    {
        using var book = Workbook.Open(ViewsFile());
        var sheet = book.Sheets[1];
        var (views, table) = (sheet.NamedSheetViews, book.Tables["List"]!);
        var view = views["Of table"]!;
        view.Activate();
        Is("rows of a table", ("2 4 5 7 8", "3 6"), (Hidden(sheet), Rows(view)));
        table.AutoFilter("Kind", ColumnFilter.Equal("a"));
        table.AutoFilter("Count", ColumnFilter.Matching(">4"));
        Is("filtered in the view", ("3 5 6 7 8", "1 2", "List"), (Hidden(sheet), Columns(view), view.Filters[0].Table!.Name));
        table.Sort(table.Key("Count", true));
        Is("sorted in the view", ("4 2", "n1"), (Rows(view), sheet["A2"].Text));
        Is("the table itself in the file", "", Saved(book, 1));
        table.AddColumn(0, "New");
        Is("a column put in", "2 3", Columns(view));
        Is("the columns' numbers", "4 2", Rows(view));
        table.AddRow();
        sheet["C9"] = "a";
        sheet["D9"] = 6;
        table.ApplyFilter();
        Is("a row added", "4 9 2", Rows(view));
        views.Exit();
        Is("the table itself", "", Hidden(sheet));
        table.ConvertToRange();
        Is("no table any more", 0, view.Filters.Count);
    }

    /// <summary>A view holds the color it filters or sorts by itself.</summary>
    void ByColor()
    {
        using var book = Workbook.Open(ViewsFile());
        var sheet = book.Sheets[0];
        sheet.Format("B3:B4", new FormatChange { Fill = CellFill.Solid(StyleColor.FromRgb(0xFF0000)) });
        sheet.Format("C6", new FormatChange { FontColor = StyleColor.FromRgb(0x0000FF) });
        var view = sheet.NamedSheetViews.Add("Colors");
        view.Activate();
        sheet.AutoFilter("A1:C8", 2, ColumnFilter.Filled(0xFF0000));
        Is("by a fill", "2 5 6 7 8", Hidden(sheet));
        var file = book.ToArray();
        Is("the color in the view", true, Text(file, "xl/namedSheetViews/namedSheetView1.xml").Contains("<dxf>", StringComparison.Ordinal));
        using (var again = Workbook.Open(file))
        {
            var other = again.Sheets[0];
            other.NamedSheetViews["Colors"]!.Activate();
            Is("by a fill, read again", "2 5 6 7 8", Hidden(other));
        }
        sheet.AutoFilter("A1:C8", 2, null);
        sheet.AutoFilter("A1:C8", 3, ColumnFilter.Font(0x0000FF));
        Is("by a font", "2 3 4 5 7 8", Hidden(sheet));
        sheet.ShowAllData();
        sheet.Sort("A2:C8", new SortField("B") { On = SortOn.CellColor, Color = 0xFF0000 }, new SortField("C") { On = SortOn.FontColor, Color = 0x0000FF });
        Is("sorted by colors", "3 4 6 2 5 7 8", Rows(view));
        using (var again = Workbook.Open(book.ToArray()))
            Is("sorted by colors, read again", "3 4 6 2 5 7 8", Rows(again.Sheets[0].NamedSheetViews["Colors"]!));
        sheet.Sort("A2:C8", new SortField("B") { CustomOrder = ["c", "a", "b"] });
        Is("sorted by a list", "5 8 2 4 7 3 6", Rows(view));
    }

    /// <summary>Every step with views is one of the workbook's history.</summary>
    void Undone()
    {
        using var book = Workbook.Open(ViewsFile());
        var sheet = book.Sheets[0];
        var views = sheet.NamedSheetViews;
        (string What, Action Do)[] steps =
        [
            ("activate", () => views["Only a"]!.Activate()), ("filter", () => sheet.AutoFilter("A1:C8", 2, ColumnFilter.Equal("b"))),
            ("sort", () => sheet.Sort("A2:C8", new SortField("C"))), ("rows in", () => sheet.InsertRows(2, 1)), ("another", () => views["Beta"]!.Activate()),
            ("temporary", () => views.EnterTemporary()), ("filter it", () => sheet.AutoFilter("A1:C9", 1, ColumnFilter.Equal("n1"))), ("name", () => views.Active!.Name = "Third"),
            ("copy", () => views["Third"]!.Duplicate()), ("delete", () => views["Third"]!.Delete()), ("enter", () => views["Third (2)"]!.Activate()), ("exit", () => views.Exit()),
        ];
        string State() => string.Join('|', Names(sheet), views.Active?.Name ?? "-", Hidden(sheet), string.Join(';', views.Select(v => Columns(v) + "/" + Rows(v))), string.Join(';', MakeFacts.Read(book.ToArray())));
        var states = new List<string> { State() };
        foreach (var (what, step) in steps)
        {
            book.History.Begin(what);
            step();
            states.Add(State());
        }
        for (var i = steps.Length - 1; i >= 0; i--)
        {
            book.History.Undo();
            Is("undone: " + steps[i].What, states[i], State());
        }
        for (var i = 0; i < steps.Length; i++)
        {
            book.History.Redo();
            Is("done again: " + steps[i].What, states[i + 1], State());
        }
    }

    /// <summary>What a damaged part says of views is passed over.</summary>
    void Damaged()
    {
        const string part = "xl/namedSheetViews/namedSheetView1.xml";
        (string What, string Old, string New)[] damages =
        [
            ("numbers of columns", "colId=\"1\"", "colId=\"-3\""), ("columns far off", "colId=\"1\"", "colId=\"2147483647\""), ("columns beyond numbers", "colId=\"2\"", "colId=\"99999999999999999999\""),
            ("the range", "ref=\"A1:C8\"", "ref=\"nowhere\""), ("no range", "ref=\"A1:C8\"", ""), ("the filter's number", "filterId=\"{11111111-1111-4111-8111-111111111111}\"", "filterId=\"?\""),
            ("the table's number", "tableId=\"0\"", "tableId=\"x\""), ("both numbers", "filterId=\"{11111111-1111-4111-8111-111111111111}\" ref=\"A1:C8\" tableId=\"0\"", "ref=\"A1:C8\""),
            ("the views' numbers", " id=\"{A0000000-0000-4000-8000-000000000002}\"", ""), ("the same number twice", "{A0000000-0000-4000-8000-000000000002}", "{A0000000-0000-4000-8000-000000000001}"),
            ("no names", "name=\"Beta\"", ""), ("the sort's range", "ref=\"C1:C8\"", "ref=\"ZZZZ1\""), ("the criteria", "<x:filters>", "<x:filters><x:nothing/>"), ("kinds of filters", "x:filters>", "x:nothing>"),
        ];
        foreach (var (what, old, given) in damages)
        {
            using var book = Workbook.Open(Replaced(ViewsFile(), part, t => t.Replace(old, given, StringComparison.Ordinal)));
            var sheet = book.Sheets[0];
            foreach (var view in sheet.NamedSheetViews.ToList())
            {
                view.Activate();
                _ = Rows(view) + Columns(view) + view.Filters[0].Sorts.Count;
            }
            sheet.InsertRows(0, 1);
            sheet.DeleteColumns(1, 1);
            sheet.NamedSheetViews.Exit();
            Is("damaged: " + what, ("", 3), (Hidden(sheet), Workbook.Open(book.ToArray()).Sheets[0].NamedSheetViews.Add().Name.Length > 0 ? 3 : 0));
        }
    }

    /// <summary>A workbook others made: each of its views is entered and left, and nothing of it changes in the file.</summary>
    void Others()
    {
        var path = Path.Combine(Repo.External, "libreoffice", "sc-unit-xlsx", "NamedSheetViews.xlsx");
        if (!File.Exists(path))
            return;
        using var book = Workbook.Open(path);
        var before = MakeFacts.Read(book.ToArray());
        var entered = 0;
        foreach (var sheet in book.Sheets)
        {
            var hidden = Hidden(sheet);
            foreach (var view in sheet.NamedSheetViews)
            {
                view.Activate();
                entered++;
                foreach (var filter in view.Filters)
                    Is($"rows of {view.Name}", string.Join(' ', filter.Rows.Order()), string.Join(' ', Enumerable.Range(filter.Range.Row + 1, filter.Range.Rows - 1).Where(r => !sheet.IsRowHidden(r))));
            }
            sheet.NamedSheetViews.Exit();
            Is("rows of the sheet", hidden, Hidden(sheet));
        }
        Is("views entered", true, entered > 0);
        Is("the file", "", string.Join("; ", MakeFacts.Read(book.ToArray()).Except(before)));
    }

    /// <summary>Sources in another open workbook, and what is kept of a consolidation.</summary>
    void Consolidated()
    {
        using var book = Workbook.Create("Sum", "Here");
        using var other = Workbook.Create("There");
        var (sum, here, there) = (book.Sheets[0], book.Sheets[1], other.Sheets[0]);
        foreach (var (sheet, factor) in new[] { (here, 1), (there, 10) })
        {
            (sheet["B1"], sheet["A2"], sheet["B2"], sheet["A3"], sheet["B3"]) = ("Pieces", "East", factor, "West", 2 * factor);
        }
        there["A3"] = "North";
        var made = sum.Consolidate(RangeRef.Parse("A1"), [new SheetRange(here, RangeRef.Parse("A1:B3")), new SheetRange(there, RangeRef.Parse("A1:B3"))], PivotFunction.Sum, topLabels: true, leftLabels: true);
        Is("where", "A1:B4", made.ToString());
        Is("two workbooks", "East 11, North 20, West 2", string.Join(", ", Enumerable.Range(1, 3).Select(r => $"{sum[r, 0].Text} {sum[r, 1].Number}")));
        var kept = sum.Consolidation!;
        Is("kept", (PivotFunction.Sum, true, true, false, 2), (kept.Function, kept.TopLabels, kept.LeftLabels, kept.Links, kept.Sources.Count));
        using (var again = Workbook.Open(book.ToArray()))
            Is("kept in the file", string.Join(", ", kept.Sources), string.Join(", ", again.Sheets[0].Consolidation!.Sources));
        // Links to the other workbook lead to its file.
        Refused<InvalidOperationException>("links to a workbook without a file", () => sum.Consolidate(RangeRef.Parse("F1"), [new SheetRange(there, RangeRef.Parse("A1:B3"))], links: true));
        Is("nothing done", true, sum["F1"].IsEmpty);
        other.FileName = "C:\\Reports\\the year's books.xlsx";
        var (sources, before) = (new List<SheetRange> { new(here, RangeRef.Parse("A1:B3")), new(there, RangeRef.Parse("A1:B3")) }, MakeFacts.Read(book.ToArray()));
        book.History.Begin("links");
        made = sum.Consolidate(RangeRef.Parse("F1"), sources, PivotFunction.Sum, topLabels: true, leftLabels: true, links: true);
        book.Recalculate();
        Is("links to both", ("F1:H8", "East 11, North 20, West 2"), (made.ToString(), string.Join(", ", Enumerable.Range(1, 7).Where(r => sum[r, 5].IsText).Select(r => $"{sum[r, 5].Text} {sum[r, 7].Number}"))));
        Is("a link", (10.0, "='C:\\Reports\\[the year''s books.xlsx]There'!$B$2"), (sum["H2"].Number, sum.FormulaLocal("H2")));
        Is("one file", "C:\\Reports\\the year's books.xlsx", string.Join(", ", book.LinkSources.Select(l => l.Path)));
        using (var again = Workbook.Open(book.ToArray()))
            Is("links in the file", (1, 10.0), (again.LinkSources.Count, again.Sheets[0]["H2"].Number));
        Is("the program's opener", null, book.LinkOpener);
        book.History.Undo();
        Is("links undone", "", string.Join("; ", MakeFacts.Read(book.ToArray()).Except(before).Concat(before.Except(MakeFacts.Read(book.ToArray())))));
        Refused<ArgumentException>("no sources", () => sum.Consolidate(RangeRef.Parse("A1"), []));
        Refused<ArgumentException>("no cells", () => sum.Consolidate("A1", ["Here!Nowhere"]));
        Refused<InvalidOperationException>("onto itself", () => here.Consolidate("A1", ["Here!A1:B3"]));
    }

    /// <summary>What Excel refuses while a workbook is shared, and what it does (measured one by one).</summary>
    void InSharedBooks()
    {
        using var book = Workbook.Create("Data", "Second", "Empty");
        var (data, second, empty) = (book.Sheets[0], book.Sheets[1], book.Sheets[2]);
        (data["A1"], data["B1"], data["A2"], data["B2"]) = ("x", 1, "y", 2);
        (second["A1"], second["B1"]) = ("x", 5);
        data.SetFormula("B3", "B1+B2");
        var scenario = data.Scenarios.Add("S", "B1:B2", [3, 4], user: "Ann");
        data.Scenarios.Add("Last", "B1:B2", [30, 40]);
        second.Scenarios.Add("T", "B1", [6]);
        book.CustomViews.Add("V");
        book.Share();
        Refused<InvalidOperationException>("a scenario made", () => data.Scenarios.Add("New", "B1"));
        Refused<InvalidOperationException>("a scenario changed", () => scenario.Change("B1:B2", [5, 6]));
        Refused<InvalidOperationException>("a scenario's note", () => scenario.Comment = "c");
        Refused<InvalidOperationException>("a scenario's name", () => scenario.Name = "S2");
        Refused<InvalidOperationException>("a scenario deleted", () => scenario.Delete());
        Refused<InvalidOperationException>("scenarios merged", () => data.Scenarios.Merge(second));
        Refused<InvalidOperationException>("a map", () => book.XmlMaps.Add("<a><b>1</b></a>"));
        Refused<InvalidOperationException>("a document without a map", () => empty.ImportXml("K1", "<a><b>1</b></a>"));
        scenario.Show();
        Is("a scenario shown", (3.0, 4.0), (data["B1"].Number, data["B2"].Number));
        var report = data.Scenarios.CreateSummary("B3");
        Is("a report", (4, 3.0, 7.0), (book.Sheets.Count, data["B1"].Number, data["B3"].Number));
        Is("consolidated", "A1:B2", empty.Consolidate("A1", ["Data!A1:B2", "Second!A1:B1"], leftLabels: true).ToString());
        Is("consolidated with links", "F1:H5", empty.Consolidate("F1", ["Data!A1:B2", "Second!A1:B1"], leftLabels: true, links: true).ToString());
        book.CustomViews.Add("W");
        book.CustomViews["V"]!.Show();
        book.CustomViews["W"]!.Delete();
        data.NamedSheetViews.Add("N").Name = "N2";
        data.NamedSheetViews["N2"]!.Duplicate();
        data.NamedSheetViews["N2"]!.Delete();
        Is("views", (1, "N2 (2)"), (book.CustomViews.Count, Names(data)));
        using var again = Workbook.Open(book.ToArray());
        Is("saved", (4, 7.0), (again.Sheets.Count, again.Sheet("Data")!["B3"].Number));
        // What the report tried out is none of the workbook's history.
        Is("changes told of", "B1, B2", string.Join(", ", again.TrackedChanges().Where(c => c.Sheet?.Name == "Data").Select(c => $"{c.Place}")));
    }

    /// <summary>XML that means harm, or none at all, is refused, and leaves no map behind.</summary>
    void HostileXml()
    {
        using var book = Workbook.Create("Sheet1");
        var sheet = book.Sheets[0];
        (string What, string Xml)[] texts =
        [
            ("a document type", "<!DOCTYPE a [<!ENTITY x \"y\">]><a>&x;</a>"), ("a document from outside", "<!DOCTYPE a [<!ENTITY x SYSTEM \"file:///c:/windows/win.ini\">]><a>&x;</a>"),
            ("a type from outside", "<!DOCTYPE a SYSTEM \"http://localhost:9/a.dtd\"><a/>"), ("a document too deep", string.Concat(Enumerable.Repeat("<a>", 100_000))),
            ("entities of entities", "<!DOCTYPE a [<!ENTITY b \"" + new string('x', 1000) + "\"><!ENTITY c \"" + string.Concat(Enumerable.Repeat("&b;", 1000)) + "\">]><a>&c;</a>"),
            ("no XML", "a,b,c"), ("nothing", ""), ("half a document", "<a><b>"),
        ];
        foreach (var (what, xml) in texts)
        {
            Refused<FormatException>("map of " + what, () => book.XmlMaps.Add(xml));
            Refused<FormatException>("import of " + what, () => sheet.ImportXml("A1", xml));
            Refused<FormatException>("workbook of " + what, () => Workbook.FromXml(xml));
        }
        Is("no maps", (0, true), (book.XmlMaps.Count, sheet["A1"].IsEmpty));

        // Schemas that lead elsewhere or in a circle.
        const string head = "<xs:schema xmlns:xs=\"http://www.w3.org/2001/XMLSchema\">";
        var map = book.XmlMaps.Add(head + "<xs:include schemaLocation=\"http://localhost:9/more.xsd\"/><xs:element name=\"a\"><xs:complexType><xs:sequence><xs:element name=\"b\" type=\"Elsewhere\"/></xs:sequence></xs:complexType></xs:element></xs:schema>");
        sheet.BindXml("A1", map, "/a/b");
        Is("a type that is elsewhere", (XmlImportResult.Success, "x"), (map.Import("<a><b>x</b></a>"), sheet["A1"].Text));
        map = book.XmlMaps.Add(head + "<xs:element name=\"n\" type=\"N\"/><xs:complexType name=\"N\"><xs:sequence><xs:element name=\"v\" type=\"xs:int\"/><xs:element name=\"n\" type=\"N\" minOccurs=\"0\" maxOccurs=\"unbounded\"/></xs:sequence></xs:complexType></xs:schema>");
        sheet.BindXml("C1", map, "/n/v");
        var deep = string.Concat(Enumerable.Repeat("<n><v>1</v>", 150)) + string.Concat(Enumerable.Repeat("</n>", 150));
        Is("a type within itself", (XmlImportResult.Success, 1.0), (map.Import(deep), sheet["C1"].Number));
        map = book.XmlMaps.Add(head + "<xs:element name=\"g\"><xs:complexType><xs:group ref=\"G\"/></xs:complexType></xs:element><xs:group name=\"G\"><xs:sequence><xs:group ref=\"G\"/><xs:element name=\"v\"/></xs:sequence></xs:group></xs:schema>");
        Is("a group within itself", true, map.RootElement == "g");
        map = book.XmlMaps.Add(head + "<xs:element name=\"t\" type=\"T\"/><xs:simpleType name=\"T\"><xs:restriction base=\"T\"/></xs:simpleType></xs:schema>");
        sheet.BindXml("E1", map, "/t");
        Is("a type based on itself", "5", (map.Import("<t>5</t>"), sheet["E1"].ToString()).Item2);

        // Many rows stop at the end of the sheet.
        map = book.XmlMaps.Add("<r><i>1</i><i>2</i></r>");
        sheet.BindXml("G1048570", map, "/r/i", repeating: true);
        Is("beyond the last row", XmlImportResult.ElementsTruncated, map.Import("<r>" + string.Concat(Enumerable.Range(1, 40).Select(i => $"<i>{i}</i>")) + "</r>"));
        Is("up to the last row", 6.0, sheet["G1048576"].Number);
    }

    /// <summary>Tables and cells bound by themselves are numbered together, each with a number of its own.</summary>
    void XmlNumbers()
    {
        using var book = Workbook.Create("One", "Two");
        var map = book.XmlMaps.Add("<shop><name>x</name><town>y</town><item no=\"1\">a</item><item no=\"2\">b</item></shop>");
        book.Sheets[0].BindXml("A1", map, "/shop/name");
        book.Sheets[1].BindXml("A1", map, "/shop/town");
        book.Sheets[1].BindXml("A3", map, "/shop/item/@no", repeating: true);
        book.Sheets[0].AddTable("E1:F3");
        var copy = book.CopySheet(book.Sheets[1]);
        copy.AddTable("K1:L3");
        copy.UnbindXml("A1");
        var file = book.ToArray();
        var numbers = new List<string>();
        using (var zip = new ZipArchive(new MemoryStream(file)))
        {
            foreach (var entry in zip.Entries.Where(e => e.FullName.StartsWith("xl/tables/", StringComparison.Ordinal) && e.FullName.EndsWith(".xml", StringComparison.Ordinal)))
            {
                using var stream = entry.Open();
                var root = System.Xml.Linq.XDocument.Load(stream).Root!;
                numbers.AddRange((root.Name.LocalName == "table" ? [root] : root.Elements()).Select(e => (string)e.Attribute("id")!));
            }
        }
        Is("numbers of tables and cells", (6, 6), (numbers.Count, numbers.Distinct().Count()));
    }

    /// <summary>A document opened as a workbook, and the maps of workbooks others made.</summary>
    void Opened()
    {
        using (var book = Workbook.FromXml("<shop xmlns=\"urn:s\"><item no=\"1\"><name>a</name></item><item no=\"2\"><name>b</name></item></shop>"))
        {
            var table = book.Tables.First();
            Is("a table of the document", ("A1:B3", 1, 2), (table.Range.ToString(), book.XmlMaps.Count, book.XmlMaps[0].Bindings.Count));
            Is("again in the file", XmlImportResult.Success, Workbook.Open(book.ToArray()).XmlMaps[0].Import("<shop xmlns=\"urn:s\"><item no=\"7\"><name>z</name></item></shop>"));
        }
        foreach (var name in (string[])["libreoffice/sc-unit-xlsx/tdf167689_xmlMaps_and_xmlColumnPr.xlsx", "poi/CustomXMLMappings.xlsx", "poi/CustomXMLMappings-complex-type.xlsx",
            "poi/CustomXMLMapping-singleattributenamespace.xlsx", "poi/55850.xlsx", "poi/59026.xlsx"])
        {
            var path = Path.Combine(Repo.External, name.Replace('/', Path.DirectorySeparatorChar));
            if (!File.Exists(path))
                continue;
            using var book = Workbook.Open(path);
            Is(name, true, book.XmlMaps.Count > 0);
            foreach (var map in book.XmlMaps)
            {
                var bound = map.Bindings;
                Is(name + " bound", true, bound.All(b => ReferenceEquals(b.Sheet.Workbook, book) && b.XPath.StartsWith('/')));
                _ = map.Import($"<{map.RootElement} xmlns=\"{map.RootNamespace}\"/>");
                map.Delete();
                Is(name + " deleted", 0, book.Sheets.Sum(s => bound.Count(b => s.XmlBinding(b.Range.TopLeft().ToString())?.Map == map)));
            }
            Is(name + " without maps", 0, Workbook.Open(book.ToArray()).XmlMaps.Count);
        }
    }

    static string Text(byte[] file, string part)
    {
        using var zip = new ZipArchive(new MemoryStream(file));
        using var reader = new StreamReader(zip.GetEntry(part)!.Open(), Encoding.UTF8);
        return reader.ReadToEnd();
    }

    static byte[] Replaced(byte[] file, string part, Func<string, string> change)
    {
        var text = change(Text(file, part));
        var stream = new MemoryStream();
        stream.Write(file);
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Update, true))
        {
            zip.GetEntry(part)!.Delete();
            using var writer = new StreamWriter(zip.CreateEntry(part).Open(), new UTF8Encoding(false));
            writer.Write(text);
        }
        return stream.ToArray();
    }
}

file static class Ranges
{
    public static CellRef TopLeft(this RangeRef range) => new(range.Row, range.Column);
}
