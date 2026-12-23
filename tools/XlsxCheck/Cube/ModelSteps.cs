using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Model;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Cube;

/// <summary>The data model of a workbook as its commands change it: tables put in, refreshed, taken out, each a step that can be taken back.</summary>
sealed class ModelSteps : SmallSteps
{
    public override string Name => "modeluse";

    public override void Run(string folder)
    {
        Added();
        Refreshed();
        Refused();
        Followed();
        Measures();
        Shaped();
    }

    static Workbook Book()
    {
        var book = Workbook.Create("Data");
        var sheet = book.Sheets[0];
        Fill(sheet, 0, 0, "Product", "Qty", "Day");
        Fill(sheet, 1, 0, "Pens", 12, 45296);
        Fill(sheet, 2, 0, "Ink", 7, 45297);
        Fill(sheet, 3, 0, "Pens", 5, 45328);
        sheet.Format("C2:C9", new FormatChange { NumberFormat = "yyyy-mm-dd" });
        sheet.AddTable("A1:C4", "Sales");
        Fill(sheet, 0, 4, "Name", "Color");
        Fill(sheet, 1, 4, "Pens", "Blue");
        Fill(sheet, 2, 4, "Ink", "Black");
        sheet.AddTable("E1:F3", "Products");
        return book;
    }

    static void Fill(Worksheet sheet, int row, int column, params object[] values)
    {
        foreach (var value in values)
            sheet[row, column++] = value is string text ? CellValue.From(text) : CellValue.From(Convert.ToDouble(value));
    }

    /// <summary>Tables put into the model and taken out again are steps; without a table the workbook has no model.</summary>
    void Added()
    {
        using var book = Book();
        Is("no model at first", false, book.HasModel);
        book.History.Begin("Add to Data Model");
        var sales = book.Model.AddTable(book.Tables["Sales"]!);
        Is("a model with the first table", true, book.HasModel);
        Is("its columns", "Product Text, Qty WholeNumber, Day Date", string.Join(", ", sales.Columns.Select(c => $"{c.Name} {c.Type}")));
        Is("its rows", 3, sales.Rows);
        Is("where they come from", "Sales", sales.Source);
        book.History.Begin("Add to Data Model");
        var products = book.Model.AddTable(book.Tables["Products"]!);
        book.Model.Relate(sales["Product"]!, products["Name"]!);
        sales.AddMeasure("Total", "SUM(Sales[Qty])");
        Is("a sum over a relationship", 17.0, book.Model.Calculate("CALCULATE([Total],Products[Color]=\"Blue\")").Number);
        Is("the names for the tables", "_xlcn.WorksheetConnection_Products=Products[] _xlcn.WorksheetConnection_Sales=Sales[]", Places(Saved(book)));
        Is("undo", true, book.History.Undo());
        Is("one table again", 1, book.Model.Tables.Count);
        Is("one name again", "_xlcn.WorksheetConnection_Sales=Sales[]", Places(Saved(book)));
        Is("undo the first", true, book.History.Undo());
        Is("no model again", false, book.HasModel);
        Is("no name in the file", "", Places(Saved(book)));
        book.History.Redo();
        book.History.Redo();
        Is("both back", 17.0, book.Model.Calculate("CALCULATE([Total],Products[Color]=\"Blue\")").Number);
        book.History.Begin("Remove from Data Model");
        book.Model.Remove(book.Model["Sales"]!);
        Is("no relationship without the table", 0, book.Model.Relationships.Count);
        Is("no measure without the table", 0, book.Model.Measures.Count());
        book.Model.Remove(book.Model["Products"]!);
        Is("nothing left in the file", "", Places(Saved(book)));
        book.History.Undo();
        Is("all back", 24.0, book.Model.Calculate("[Total]").Number);
        // A range has the name the workbook's language has for one, and a number from the second on.
        var sheet = book.Sheets[0];
        Is("a range", "Range Data!$A$1:$B$3", $"{book.Model.AddTable(sheet, "A1:B3").Name} {book.Model.Tables[^1].Source}");
        Is("another", "Range 1", book.Model.AddTable(sheet, "A1:B3").Name);
        Is("a table twice", "Sales 1", book.Model.AddTable(book.Tables["Sales"]!).Name);
        using var german = Book();
        german.Culture = Culture.Get("de-DE");
        Is("a range in German", "Bereich", german.Model.AddTable(german.Sheets[0], "A1:B3").Name);
    }

    /// <summary>Rows, columns and types follow the sheet; what is said about a column stays with it.</summary>
    void Refreshed()
    {
        using var book = Book();
        var sheet = book.Sheets[0];
        var model = book.Model;
        ModelTable sales = model.AddTable(book.Tables["Sales"]!), products = model.AddTable(book.Tables["Products"]!);
        model.Relate(sales["Product"]!, products["Name"]!);
        sales.AddColumn("Double", "[Qty]*2");
        sales["Qty"]!.Format = "#,0";
        var path = sales.AddHierarchy("Path");
        path.Levels.Add(new ModelLevel("Product", sales["Product"]!));
        path.Levels.Add(new ModelLevel("Day", sales["Day"]!));
        book.History.Begin("Refresh");
        Fill(sheet, 1, 0, "Ink", 20);
        sheet["B1"] = CellValue.From("Pieces");
        sheet["A5"] = CellValue.From("Pens");
        sheet["B5"] = CellValue.From(1.5);
        book.Tables["Sales"]!.Resize("A1:C5");
        sales.Refresh();
        Is("the new row", 4, sales.Rows);
        Is("the new name", "Product, Pieces, Day, Double", string.Join(", ", sales.Columns.Select(c => c.Name)));
        Is("the new type", ModelType.DecimalNumber, sales["Pieces"]!.Type);
        Is("the look stays", "#,0", sales["Pieces"]!.Format);
        Is("a formula with the old name has nothing", true, sales["Double"]!.Data[0].IsBlank);
        Is("the relationship stays", 6.5, model.Calculate("CALCULATE(SUM(Sales[Pieces]),Products[Color]=\"Blue\")").Number);
        book.History.Undo();
        Is("undone", "Product, Qty, Day, Double; 3; 34", $"{string.Join(", ", sales.Columns.Select(c => c.Name))}; {sales.Rows}; {model.Calculate("CALCULATE(SUM(Sales[Double]),Products[Color]=\"Blue\")").Whole}");
        book.History.Redo();
        Is("done again", 4, sales.Rows);
        // A column gone takes along what needs it.
        sheet["B1"] = CellValue.From("Qty");
        book.Tables["Sales"]!.Resize("A1:B5");
        model.Refresh();
        Is("the level is gone", "Product", string.Join(", ", path.Levels.Select(l => l.Name)));
        Is("the calculated column is back", 40L, sales["Double"]!.Data[0].Type == ModelType.WholeNumber ? sales["Double"]!.Data[0].Whole : (long)sales["Double"]!.Data[0].Number);
        // The refreshed model in a file: opened, it says the same.
        using var again = Workbook.Open(book.ToArray());
        Is("the rows in the file", 4, again.Model["Sales"]!.Rows);
        again.Sheets[0]["B2"] = CellValue.From(100);
        again.Model["Sales"]!.Refresh();
        Is("refreshed after opening", 200.0, again.Model["Sales"]!["Double"]!.Data[0].Number);
        // Formulas on the sheet are calculated before their values are read.
        sheet.SetFormula("B2", "=3*4");
        model.Refresh();
        Is("a formula's value", 12.0, sales["Qty"]!.Data[0].Number);
    }

    /// <summary>What Excel refuses leaves the model as it was.</summary>
    void Refused()
    {
        using var book = Book();
        var sheet = book.Sheets[0];
        var model = book.Model;
        ModelTable sales = model.AddTable(book.Tables["Sales"]!), products = model.AddTable(book.Tables["Products"]!);
        Refused<InvalidOperationException>("keys that are there twice", () => model.Relate(products["Name"]!, sales["Product"]!));
        Refused<InvalidOperationException>("columns of different types", () => model.Relate(sales["Qty"]!, products["Name"]!));
        model.Relate(sales["Product"]!, products["Name"]!);
        sales.AddMeasure("Pieces", "SUM(Sales[Qty])");
        sheet["E3"] = CellValue.From("Pens");
        sheet["B2"] = CellValue.From(1000);
        var version = Told(model);
        Refused<InvalidOperationException>("a key twice after a refresh", products.Refresh);
        Refused<InvalidOperationException>("a key twice after a refresh of all", () => model.Refresh());
        Is("no table is refreshed then", version, Told(model));
        sheet["E3"] = CellValue.From("Ink");
        sheet["B1"] = CellValue.From("Pieces");
        Refused<InvalidOperationException>("a column called as a measure", sales.Refresh);
        Is("the others are refreshed", "Sales", string.Join(", ", model.Refresh().Select(f => f.Table.Name)));
        Is("the table kept its columns", "Product, Qty, Day", string.Join(", ", sales.Columns.Select(c => c.Name)));
        sheet["B1"] = CellValue.From("Qty");
        Is("nothing refused", 0, model.Refresh().Count);
        Is("the new value", 1012.0, model.Calculate("[Pieces]").Number);
        Refused<InvalidOperationException>("a header that shows nothing", () => model.AddTable(sheet, "H1:H3"));
        Refused<InvalidOperationException>("headers alone", () => model.AddTable(sheet, "A1:B1"));
        using var other = Book();
        Refused<InvalidOperationException>("a table of another workbook", () => model.AddTable(other.Tables["Sales"]!));
        Refused<InvalidOperationException>("a sheet of another workbook", () => model.AddTable(other.Sheets[0], "A1:B3"));

        static string Told(DataModel model) => string.Join("|", model.Tables.Select(t => string.Join(",", t.Columns.Select(c => c.Name + string.Join(";", Enumerable.Range(0, t.Rows).Select(r => c.Data[r]))))));
    }

    /// <summary>Tables are found again wherever sheets and tables go.</summary>
    void Followed()
    {
        using var book = Book();
        var sheet = book.Sheets[0];
        var model = book.Model;
        ModelTable sales = model.AddTable(book.Tables["Sales"]!), range = model.AddTable(sheet, "A1:B3");
        book.RenameSheet(sheet, "New name");
        sheet.InsertRows(0, 2);
        Is("a range after rows and a new name", "'New name'!$A$3:$B$5", range.Source);
        book.Tables["Sales"]!.Name = "Orders";
        Is("a table with a new name", "Orders", sales.Source);
        Is("the model's keeps its own", "Sales", sales.Name);
        sheet["B4"] = CellValue.From(50);
        Is("both refreshed", 0, model.Refresh().Count);
        Is("the table", 50.0, sales["Qty"]!.Data[0].Number);
        Is("the range", 50.0, range["Qty"]!.Data[0].Number);
        // A copied sheet has no part in the model; Excel gives its names no copy.
        book.CopySheet(sheet, null);
        Is("names after copying the sheet", 2, book.Names.Count(n => n.Name.StartsWith("_xlcn.", StringComparison.Ordinal)));
        book.Tables["Orders"]!.ConvertToRange();
        Is("a table made a range", "'New name'!$A$3:$C$6", sales.Source);
        sheet["B4"] = CellValue.From(51);
        sales.Refresh();
        Is("it is refreshed on", "Product, Qty, Day: 51", $"{string.Join(", ", sales.Columns.Select(c => c.Name))}: {sales["Qty"]!.Data[0].Whole}");
        book.DeleteSheet(sheet);
        Is("the sheet deleted, the rows stay", 3, sales.Rows);
        Is("both without a source", 2, model.Refresh().Count);
        Refused<InvalidOperationException>("refreshed alone", sales.Refresh);
        // Excel does not open a file whose hidden names are errors.
        Is("no error in the file", "_xlcn.WorksheetConnection_DataA1B3=DataA1B3 _xlcn.WorksheetConnection_Sales=Sales", Places(book.ToArray()));
        using var again = Workbook.Open(book.ToArray());
        Is("the rows in the file", 3, again.Model["Sales"]!.Rows);
    }

    /// <summary>What a measure may be called and have for a formula.</summary>
    void Measures()
    {
        using var book = Book();
        var model = book.Model;
        var sales = model.AddTable(book.Tables["Sales"]!);
        var products = model.AddTable(book.Tables["Products"]!);
        var total = sales.AddMeasure("Total", "  SUM(Sales[Qty]) ");
        Is("blanks around a formula go", "SUM(Sales[Qty])", total.Formula);
        Refused<InvalidOperationException>("the name of another measure", () => products.AddMeasure("total", "1"));
        Refused<InvalidOperationException>("the name of a column", () => sales.AddMeasure("qty", "1"));
        Is("the name of another table's column", "Color", sales.AddMeasure("Color", "1").Name);
        Refused<InvalidOperationException>("a formula that breaks off", () => sales.AddMeasure("One", "SUM("));
        Refused<InvalidOperationException>("an equals sign", () => sales.AddMeasure("One", "=1"));
        Refused<InvalidOperationException>("a measure that needs itself", () => sales.AddMeasure("One", "[One]+1"));
        var twice = sales.AddMeasure("Twice", "[Total]*2");
        Refused<InvalidOperationException>("a circle of two", () => total.Formula = "[Twice]/2");
        Is("the formula as it was", 48.0, model.Calculate("[Twice]").Number);
        Is("names nobody has are taken", "SUM(None[x])", sales.AddMeasure("Later", "SUM(None[x])").Formula);
        Refused<InvalidOperationException>("renamed to one there is", () => twice.Name = "TOTAL");
        twice.Name = "Double";
        Is("renamed", 48.0, model.Calculate("[Double]").Number);
        total.Name = "Sum";
        Refused<InvalidOperationException>("others keep the old name", () => model.Calculate("[Double]"));
    }

    /// <summary>Orders, dates and columns taken out.</summary>
    void Shaped()
    {
        using var book = Book();
        var model = book.Model;
        ModelTable sales = model.AddTable(book.Tables["Sales"]!), products = model.AddTable(book.Tables["Products"]!);
        Refused<InvalidOperationException>("an order with two values for one", () => sales["Product"]!.SortBy = sales["Qty"]);
        Refused<InvalidOperationException>("an order by another table", () => sales["Product"]!.SortBy = products["Name"]);
        products["Name"]!.SortBy = products["Color"];
        Refused<InvalidOperationException>("dates that are none", () => sales.DateColumn = sales["Qty"]);
        sales.DateColumn = sales["Day"];
        // A refresh may bring a day twice, and another color for the pens: the first row counts then.
        var sheet = book.Sheets[0];
        sheet["C3"] = CellValue.From(45296);
        sheet["E4"] = CellValue.From("Pens");
        sheet["F4"] = CellValue.From("Alabaster");
        book.Tables["Products"]!.Resize("E1:F4");
        Is("refreshed", 0, model.Refresh().Count);
        Is("still a table of dates", "Day", sales.DateColumn?.Name);
        Is("still sorted", "Color", products["Name"]!.SortBy?.Name);
        using var again = Workbook.Open(book.ToArray());
        Is("the order in the file", "Ink, Pens", string.Join(", ", again.Model.EvaluateMdx("SELECT [Products].[Name].[Name].Members ON COLUMNS FROM [Model]").Axes[0].Tuples.Select(t => t[0].Caption)));
        products.Remove(products["Color"]!);
        Is("no order without its column", null, products["Name"]!.SortBy);
        sales.Remove(sales["Day"]!);
        Is("no dates without their column", null, sales.DateColumn);
    }

    static byte[] Saved(Workbook book) => book.ToArray();

    /// <summary>The hidden names by which a file finds the model's tables.</summary>
    static string Places(byte[] file)
    {
        using var book = Workbook.Open(file);
        return string.Join(" ", book.Names.Where(n => n.Name.StartsWith("_xlcn.", StringComparison.Ordinal)).OrderBy(n => n.Name, StringComparer.Ordinal).Select(n => $"{n.Name}={n.Formula.TrimStart('=')}"));
    }
}
