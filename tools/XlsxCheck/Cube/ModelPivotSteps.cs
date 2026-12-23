using System.Globalization;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Model;
using FreeSlate.Xlsx.Pivot;
using FreeSlate.Xlsx.Queries;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Cube;

/// <summary>
/// Pivot tables, slicers and timelines on the workbook's data model as its tables change: what the scripts of questions/make cannot ask, because each
/// of them makes one table and looks at the file.
/// </summary>
sealed class ModelPivotSteps : SmallSteps
{
    public override string Name => "modelpivots";

    public override void Run(string folder)
    {
        Refreshed();
        Reopened();
        Sliced();
        Timed();
        Converted();
        Shown();
        Queried();
    }

    /// <summary>A sheet "Data" with two tables that are in the model with a relationship and a measure, and a sheet "Report".</summary>
    static Workbook Book()
    {
        var book = Workbook.Create("Data", "Report");
        book.History.Begin("Data");
        var sheet = book.Sheets[0];
        Fill(sheet, 0, 0, "Product", "Qty", "Day");
        Fill(sheet, 1, 0, "Pens", 12, 45296);
        Fill(sheet, 2, 0, "Ink", 7, 45297);
        Fill(sheet, 3, 0, "Pens", 5, 45328);
        Fill(sheet, 4, 0, "Glue", 4, 45400);
        sheet.Format("C2:C9", new FormatChange { NumberFormat = "yyyy-mm-dd" });
        sheet.AddTable("A1:C5", "Sales");
        Fill(sheet, 0, 4, "Name", "Color");
        Fill(sheet, 1, 4, "Pens", "Blue");
        Fill(sheet, 2, 4, "Ink", "Black");
        Fill(sheet, 3, 4, "Glue", "White");
        Fill(sheet, 4, 4, "Chalk", "Yellow");
        sheet.AddTable("E1:F5", "Products");
        var (sales, products) = (book.Model.AddTable(book.Tables["Sales"]!), book.Model.AddTable(book.Tables["Products"]!));
        book.Model.Relate(sales["Product"]!, products["Name"]!);
        sales.AddMeasure("Total", "SUM(Sales[Qty])");
        return book;
    }

    static void Fill(Worksheet sheet, int row, int column, params object[] values)
    {
        foreach (var value in values)
            sheet[row, column++] = value is string text ? CellValue.From(text) : CellValue.From(Convert.ToDouble(value, CultureInfo.InvariantCulture));
    }

    /// <summary>What the cells of a sheet hold, row by row, without the empty ones.</summary>
    static string Text(Worksheet sheet, int rows = 12, int columns = 6)
    {
        var lines = new List<string>();
        for (var r = 0; r < rows; r++)
        {
            var cells = Enumerable.Range(0, columns).Select(c => sheet[r, c]).Where(v => !v.IsEmpty).Select(v => v.ToString()).ToList();
            if (cells.Count > 0)
                lines.Add(string.Join(" ", cells));
        }
        return string.Join("|", lines);
    }

    static PivotTable Report(Workbook book)
    {
        var table = book.Sheets[1].AddPivotTable("A3", book.Model, "Report");
        table.AddRowField("Products[Color]");
        table.AddDataField("[Total]");
        return table;
    }

    /// <summary>The table shows what the sheet's tables hold once it is refreshed, and each change is a step to take back.</summary>
    void Refreshed()
    {
        using var book = Book();
        var (data, report) = (book.Sheets[0], book.Sheets[1]);
        book.History.Begin("Pivot");
        var table = Report(book);
        const string first = "Row Labels Total|Black 7|Blue 17|White 4|Grand Total 28";
        Is("the table", first, Text(report));
        book.History.Begin("Type");
        data["B2"] = 20;
        Is("as it was until it is refreshed", first, Text(report));
        book.History.Begin("Refresh");
        table.Refresh();
        Is("the changed value", "Row Labels Total|Black 7|Blue 25|White 4|Grand Total 36", Text(report));
        Is("in the model too", 36.0, book.Model.Calculate("[Total]").Number);
        book.History.Begin("Type");
        data["F4"] = "Red";
        data["F2"] = "Violet";
        book.History.Begin("Refresh all");
        book.RefreshPivotTables();
        Is("other names, sorted", "Row Labels Total|Black 7|Red 4|Violet 25|Grand Total 36", Text(report));
        book.History.Undo();
        Is("undo the refresh", "Row Labels Total|Black 7|Blue 25|White 4|Grand Total 36", Text(report));
        book.History.Undo();
        book.History.Undo();
        Is("undo the first refresh", first, Text(report));
        Is("in the model too", 28.0, book.Model.Calculate("[Total]").Number);
        book.History.Undo();
        book.History.Undo();
        Is("undo the table", "", Text(report));
        Is("no table", 0, report.PivotTables.Count);
        for (var i = 0; i < 5; i++)
            book.History.Redo();
        Is("all again", "Row Labels Total|Black 7|Red 4|Violet 25|Grand Total 36", Text(report));

        // A measure that is another one now, and one that is no more.
        book.Model.Measure("Total")!.Formula = "SUM(Sales[Qty])*10";
        book.Model.Refresh();
        Is("another formula", "Row Labels Total|Black 70|Red 40|Violet 250|Grand Total 360", Text(report));
        data["E1"] = "Title";
        data["B2"] = 1;
        book.Model.Refresh();
        Is("a table one of whose columns has another title", "Row Labels Total|Black 70|Red 40|Violet 60|Grand Total 170", Text(report));
    }

    /// <summary>A table read from a file is refreshed and changed as one just made.</summary>
    void Reopened()
    {
        byte[] file;
        using (var book = Book())
        {
            Report(book).AddColumnField("Sales[Product]");
            file = book.ToArray();
        }
        using var again = Workbook.Open(file);
        var (report, table) = (again.Sheets[1], again.Sheets[1].PivotTables[0]);
        Is("on the model", true, table.IsOnModel);
        var shown = Text(report);
        Is("its cells", "Total Column Labels|Row Labels Glue Ink Pens Grand Total|Black 7 7|Blue 17 17|White 4 4|Grand Total 4 7 17 28", shown);
        table.Refresh();
        Is("the same refreshed", shown, Text(report));
        table.Field("Sales[Product]")!.Orientation = PivotAxis.None;
        Is("without its columns", "Row Labels Total|Black 7|Blue 17|White 4|Grand Total 28", Text(report));
        table.Field("Products[Color]")!.ShowOnly("Blue", "Black");
        Is("two items", "Row Labels Total|Black 7|Blue 17|Grand Total 24", Text(report));
        using var third = Workbook.Open(again.ToArray());
        third.RefreshPivotTables();
        Is("two items of the file", "Row Labels Total|Black 7|Blue 17|Grand Total 24", Text(third.Sheets[1]));
    }

    /// <summary>A slicer on the model filters the table and the cube functions that name it.</summary>
    void Sliced()
    {
        using var book = Book();
        var (data, report) = (book.Sheets[0], book.Sheets[1]);
        book.History.Begin("Pivot");
        var table = report.AddPivotTable("A3", book.Model, "Report");
        table.AddRowField("Sales[Product]");
        table.AddDataField("[Total]");
        const string all = "Row Labels Total|Glue 4|Ink 7|Pens 17|Grand Total 28";
        Is("the table", all, Text(report));
        book.History.Begin("Slicer");
        var slicer = report.AddSlicer(table, "Products[Color]", 300, 10);
        Is("its name", "Slicer_Color", slicer.Cache.Name);
        Is("its title", "Color", slicer.Caption);
        Is("its items, those without data last", "Black Blue White Yellow-", string.Join(" ", slicer.Items.Select(i => i.Caption + (i.HasData ? "" : "-"))));
        Is("all of them", false, slicer.Cache.IsFiltered);
        report.SetFormula(0, 8, "CUBEVALUE(\"ThisWorkbookDataModel\",\"[Measures].[Total]\",Slicer_Color)");
        report.SetFormula(1, 8, "CUBESETCOUNT(Slicer_Color)");
        report.SetFormula(2, 8, "CUBERANKEDMEMBER(\"ThisWorkbookDataModel\",Slicer_Color,1)");
        book.Calculate();
        Is("the functions that name it", "28 1 All", Functions());

        book.History.Begin("Choose");
        slicer.Cache.Choose("Blue", "White");
        Is("two colors", "Row Labels Total|Glue 4|Pens 17|Grand Total 21", Text(report));
        book.Calculate();
        Is("the functions", "21 2 Blue", Functions());
        Is("what is chosen", "Blue White", string.Join(" ", slicer.Items.Where(i => i.Chosen).Select(i => i.Caption)));
        book.History.Begin("Choose");
        slicer.Cache.Item("White")!.Chosen = false;
        Is("one color", "Row Labels Total|Pens 17|Grand Total 17", Text(report));
        book.History.Undo();
        Is("undo one", "Row Labels Total|Glue 4|Pens 17|Grand Total 21", Text(report));
        book.History.Undo();
        Is("undo both", all, Text(report));
        Is("nothing is chosen again", false, slicer.Cache.IsFiltered);
        book.History.Redo();
        book.Calculate();
        Is("the functions again", "21 2 Blue", Functions());

        using (var again = Workbook.Open(book.ToArray()))
        {
            var (sheet, cache) = (again.Sheets[1], again.SlicerCaches[0]);
            Is("in the file", "Row Labels Total|Glue 4|Pens 17|Grand Total 21", Text(sheet));
            again.RefreshPivotTables();
            Is("refreshed with the choice", "Row Labels Total|Glue 4|Pens 17|Grand Total 21", Text(sheet));
            cache.Choose("Black");
            Is("another choice", "Row Labels Total|Ink 7|Grand Total 7", Text(sheet));
            again.Sheets[0]["B3"] = 70;
            again.RefreshPivotTables();
            Is("other values under it", "Row Labels Total|Ink 70|Grand Total 70", Text(sheet));
            again.Calculate();
            Is("the functions there", "70 1 Black", string.Join(" ", Enumerable.Range(0, 3).Select(r => sheet[r, 8].ToString())));
            cache.ClearFilter();
            Is("all again", "Row Labels Total|Glue 4|Ink 70|Pens 17|Grand Total 91", Text(sheet));
        }

        // A second table of another cache follows the same slicer. What was asked before a step was taken back is asked again.
        (table, slicer) = (report.PivotTables[0], report.Slicers[0]);
        var other = book.AddSheet("Other").AddPivotTable("A3", book.Model, "Other");
        other.AddDataField("[Total]");
        slicer.Cache.AddPivotTable(other);
        Is("the other table", "Total|21", Text(other.Sheet));
        slicer.Cache.Choose("Black");
        Is("both follow", "Total|7 Row Labels Total|Ink 7|Grand Total 7", Text(other.Sheet) + " " + Text(report));
        // The field on the rows takes the choice with it, and what is chosen there is the slicer's.
        table.AddRowField("Products[Color]");
        table.Field("Products[Color]")!.ShowOnly("Blue");
        Is("chosen in the table", "Blue", string.Join(" ", slicer.Items.Where(i => i.Chosen).Select(i => i.Caption)));
        Is("the other table with it", "Total|17", Text(other.Sheet));
        slicer.Cache.Delete();
        Is("no slicer", 0, book.SlicerCaches.Count);
        Is("no cache for slicers", 2, book.PivotCaches.Count);
        Is("the choice stays where the field shows", "Row Labels Total|Pens 17|Blue 17|Grand Total 17", Text(report));

        string Functions() => string.Join(" ", Enumerable.Range(0, 3).Select(r => report[r, 8].ToString()));
    }

    /// <summary>A timeline on a column of dates of the model.</summary>
    void Timed()
    {
        using var book = Book();
        var report = book.Sheets[1];
        book.History.Begin("Pivot");
        var table = Report(book);
        Refused<InvalidOperationException>("a timeline of texts", () => report.AddTimeline(table, "Sales[Product]", 300, 10));
        var timeline = report.AddTimeline(table, "Sales[Day]", 300, 10);
        Is("its name", "Timeline_Day", timeline.Cache.Name);
        Is("its years", "2024-01-01 2024-12-31", $"{timeline.Cache.Bounds.First:yyyy-MM-dd} {timeline.Cache.Bounds.Last:yyyy-MM-dd}");
        book.History.Begin("Choose");
        timeline.Cache.SetRange(new DateTime(2024, 1, 1), new DateTime(2024, 1, 31));
        Is("January", "Row Labels Total|Black 7|Blue 12|Grand Total 19", Text(report));
        report.SetFormula(0, 8, "CUBEVALUE(\"ThisWorkbookDataModel\",\"[Measures].[Total]\",Timeline_Day)");
        book.Calculate();
        Is("a function that names it", 19.0, report[0, 8].Number);
        using (var again = Workbook.Open(book.ToArray()))
        {
            again.RefreshPivotTables();
            Is("in the file", "Row Labels Total|Black 7|Blue 12|Grand Total 19", Text(again.Sheets[1]));
            Is("its period", "2024-01-01 2024-01-31", $"{again.TimelineCaches[0].Start:yyyy-MM-dd} {again.TimelineCaches[0].End:yyyy-MM-dd}");
            again.TimelineCaches[0].ClearFilter();
            Is("all again", "Row Labels Total|Black 7|Blue 17|White 4|Grand Total 28", Text(again.Sheets[1]));
        }
        timeline.Cache.Delete();
        Is("no timeline, no period", "Row Labels Total|Black 7|Blue 17|White 4|Grand Total 28", Text(report));
    }

    /// <summary>Cube functions in place of the table show the same.</summary>
    void Converted()
    {
        using var book = Book();
        var report = book.Sheets[1];
        book.History.Begin("Pivot");
        var table = Report(book);
        table.AddColumnField("Sales[Product]");
        var shown = Text(report);
        book.History.Begin("Convert");
        table.ConvertToFormulas();
        Is("no table", 0, report.PivotTables.Count);
        Is("the cells before they are calculated", shown, Text(report).Replace("  ", " ").Replace("  ", " "));
        book.Calculate();
        Is("the same cells", shown, Text(report).Replace("  ", " ").Replace("  ", " "));
        Is("a formula", "CUBEVALUE(\"ThisWorkbookDataModel\",$A$3,$A5,C$4)", report.Formula(4, 2)?.TrimStart('='));
        book.History.Undo();
        Is("undo", shown, Text(report));
        Is("a table again", 1, report.PivotTables.Count);
    }

    /// <summary>A query that loads into the model is refreshed with the workbook, and the pivot table on it with both.</summary>
    void Queried()
    {
        using var book = Workbook.Create("Data", "Report");
        var report = book.Sheets[1];
        book.History.Begin("Query");
        static string Rows(string rows) => $"#table(type table [Item = text, Count = Int64.Type, Price = Currency.Type, Day = date, Any = any], {{{rows}}})";
        var query = book.Queries.Add("Orders", Rows("{\"Pens\", 40, 1.25, #date(2024,1,5), 1}, {\"Ink\", 2, null, #date(2024,1,6), \"x\"}"));
        var loaded = query.Load(LoadPlace.Model);
        Is("the rows", (2, 0, null), (loaded.Rows, loaded.Errors, loaded.Error));
        var orders = loaded.ModelTable!;
        Is("the table", "Orders: Item Text, Count WholeNumber, Price Currency, Day Date, Any Text", $"{orders.Name}: {string.Join(", ", orders.Columns.Select(c => $"{c.Name} {c.Type}"))}");
        Is("where it comes from", (ModelSourceKind.Query, "Orders"), (orders.SourceKind, orders.Source));
        orders.AddMeasure("Total", "SUM(Orders[Count])");
        var table = report.AddPivotTable("A3", book.Model, "Report");
        table.AddRowField("Orders[Item]");
        table.AddDataField("[Total]");
        const string first = "Row Labels Total|Ink 2|Pens 40|Grand Total 42";
        Is("a pivot table on it", first, Text(report));
        Is("not refreshed in the background", false, book.Connections.First(c => c.Kind == ConnectionKind.Model).InBackground);
        book.History.Begin("Formula");
        query.Formula = Rows("{\"Pens\", 41, 1.25, #date(2024,1,5), 1}, {\"Glue\", 3, 2, #date(2024,1,7), 2}");
        book.History.Begin("Refresh");
        Is("the refresh", "Orders: 2 rows", string.Join("|", book.Refresh()));
        Is("the other rows", "Row Labels Total|Glue 3|Pens 41|Grand Total 44", Text(report));
        book.History.Undo();
        Is("undo", first, Text(report));
        Is("in the model too", 42.0, book.Model.Calculate("[Total]").Number);
        book.History.Redo();
        using var again = Workbook.Open(book.ToArray());
        Is("from the query still", (ModelSourceKind.Query, "Orders"), (again.Model["Orders"]!.SourceKind, again.Model["Orders"]!.Source));
        again.Queries["Orders"]!.Name = "Sold";
        again.Queries["Sold"]!.Formula = Rows("{\"Tape\", 7, 1, #date(2024,1,5), 1}");
        Is("the query under another name", "Orders: 1 rows", string.Join("|", again.Connections.First(c => c.Kind == ConnectionKind.Model).Refresh()));
        Is("its rows", "Row Labels Total|Tape 7|Grand Total 7", Text(again.Sheets[1]));
        again.Queries["Sold"]!.Formula = "Nothing";
        Is("a query that fails", true, again.Refresh()[0].Error != null);
        Is("the rows stay", "Row Labels Total|Tape 7|Grand Total 7", Text(again.Sheets[1]));
        using var third = Workbook.Open(again.ToArray());
        Is("the name in the file", "Sold", third.Model["Orders"]!.Source);
    }

    /// <summary>The rows of the model behind a value.</summary>
    void Shown()
    {
        using var book = Book();
        var report = book.Sheets[1];
        book.History.Begin("Pivot");
        var table = Report(book);
        book.History.Begin("Details");
        var sheet = table.ShowDetails("B5");
        Is("the rows of a value", "Data returned for Total, Blue (First 1000 rows).|Sales[Day] Sales[Product] Sales[Qty]|45296 Pens 12|45328 Pens 5", Text(sheet));
        Is("a table", "A3:C5", sheet.Tables.Single().Range.ToString());
        book.History.Undo();
        Is("undo", 2, book.Sheets.Count);
        var whole = table.ShowDetails("B7");
        Is("the rows of all", 4, whole.Tables.Single().Range.Rows - 1);
    }
}
