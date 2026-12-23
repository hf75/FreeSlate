using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using XlsxCheck.Checks;
using XlsxCheck.Excel;

namespace XlsxCheck.Binary;

/// <summary>
/// Workbooks Excel makes itself and saves as .xlsx and as .xlsb in one go, with what the workbooks of others rarely
/// have: reports with calculated items, filters and groups, slicers, a data model, sparklines, rules, protection,
/// scenarios, imports of text. The two files say the same, which shows the record each element is written as. A file
/// named instead of one of these is opened and saved in both formats, for markup that is made by hand.
/// </summary>
[SupportedOSPlatform("windows")]
static class FeatureBooks
{
    // XlFileFormat
    const int Xlsx = 51, Xlsm = 52, Xlsb = 50;

    static readonly (string Name, Action<dynamic, dynamic> Make)[] books =
    [
        ("pivot-calculated", Calculated), ("pivot-items", Items), ("pivot-filters", Filters), ("pivot-layout", Layout), ("pivot-shows", Shows), ("pivot-groups", Groups), ("pivot-formats", Formats),
        ("slicers", Slicers), ("table-slicers", TableSlicers), ("model", Model), ("sparklines", Sparklines), ("rules", Rules), ("protect", Protect), ("whatif", WhatIf), ("filters", Sorting),
        ("imports", Imports), ("tables", Tables), ("names", Names), ("published", Published), ("macros", Macros), ("views", Views), ("texts", Texts),
    ];

    public static string Folder(string name) => XlsbBooks.Folder("made/" + name);

    public static IEnumerable<string> Made() => Directory.Exists(Folder("")) ? Directory.GetDirectories(Folder("")).Select(f => Path.GetFileName(f)!).Where(n => File.Exists(Path.Combine(Folder(n), "excel.xlsb"))).Order(StringComparer.Ordinal) : [];

    /// <summary>Has Excel make the books that are not there yet, or those named.</summary>
    public static int Run(List<string> names)
    {
        var files = names.Where(File.Exists).ToDictionary(n => Path.GetFileNameWithoutExtension(n)!, Path.GetFullPath);
        var work = new Queue<(string Name, Action<dynamic, dynamic> Make)>(files.Keys.Select(n => (n, (Action<dynamic, dynamic>)((_, _) => { })))
            .Concat(books.Where(b => names.Count > 0 ? names.Contains(b.Name) : !File.Exists(Path.Combine(Folder(b.Name), "excel.xlsb")))));
        var failed = 0;
        while (work.Count > 0)
        {
            using var turn = new ExcelTurn();
            turn.WaitOne();
            var time = System.Diagnostics.Stopwatch.StartNew();
            using var excel = new ExcelSession { StepLimit = TimeSpan.FromMinutes(2) };
            while (work.Count > 0 && time.Elapsed < TimeSpan.FromMinutes(2) && !excel.Broken)
            {
                var (name, make) = work.Dequeue();
                try
                {
                    Console.WriteLine($"  {name}: {excel.Step(() => Make(excel, name, make, files.GetValueOrDefault(name)))}");
                }
                catch (Exception e) when (Said(e))
                {
                    failed++;
                    Console.WriteLine($"  {name}: {(e.InnerException ?? e).Message} {e.StackTrace?.Split('\n').FirstOrDefault(l => l.Contains("FeatureBooks", StringComparison.Ordinal))?.Trim()}");
                }
            }
        }
        return failed == 0 ? 0 : 1;
    }

    /// <summary>Has Excel open its own .xlsb of each and save it as .xlsx: what it finds in the format by itself (own.xlsx).</summary>
    public static int Own(bool ask)
    {
        var open = Made().Where(n => n != "macros").Select(n => (Path.Combine(Path.GetFullPath(Folder(n)), "excel.xlsb"), Path.Combine(Path.GetFullPath(Folder(n)), "own.xlsx"))).Where(f => File.Exists(f.Item1) && !File.Exists(f.Item2)).ToList();
        if (!ask || open.Count == 0)
            return 0;
        foreach (var (file, answer) in XlsbTruth.Open(open).Where(a => a.Value.ContainsKey("error")))
            Console.WriteLine($"  Excel does not open its own {file}: {answer["error"]}");
        return 0;
    }

    static List<string> notes = [];

    /// <summary>Whether an exception is an answer of Excel's.</summary>
    static bool Said(Exception e) => e is COMException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException or InvalidCastException or ArgumentException
        or System.Reflection.TargetInvocationException or System.Reflection.TargetParameterCountException or NotImplementedException;

    /// <summary>Takes a step that another Excel may refuse; what it says is noted.</summary>
    static void Try(string what, Action step)
    {
        try
        {
            step();
        }
        catch (Exception e) when (Said(e))
        {
            var line = e.StackTrace?.Split('\n').FirstOrDefault(l => l.Contains("FeatureBooks", StringComparison.Ordinal))?.Trim() ?? "";
            notes.Add($"{what}: {(e.InnerException ?? e).Message} {line[(line.LastIndexOf(':') + 1)..]}");
        }
    }

    static string Make(ExcelSession excel, string name, Action<dynamic, dynamic> make, string? file)
    {
        notes = [];
        var folder = Path.GetFullPath(Folder(name));
        Directory.CreateDirectory(folder);
        dynamic app = excel.Application;
        dynamic book = file != null ? excel.Open(file) : app.Workbooks.Add();
        if (file != null)
            notes.Add("caption " + (string)app.Caption);
        try
        {
            if (file == null)
                app.Calculation = -4105;
            Try("made", () => make(app, book));
            if (file == null)
                Try("calculated", () => app.Calculate());
            var markup = Path.Combine(folder, "excel.xlsx");
            var binary = Path.Combine(folder, "excel.xlsb");
            File.Delete(markup);
            File.Delete(binary);
            if (name == "macros")
            {
                // A workbook with macro sheets is no .xlsx.
                var macros = Path.Combine(folder, "excel.xlsm");
                File.Delete(macros);
                book.SaveAs(Filename: macros, FileFormat: Xlsm);
                File.Copy(macros, markup);
            }
            else
                book.SaveAs(Filename: markup, FileFormat: Xlsx);
            book.SaveAs(Filename: binary, FileFormat: Xlsb);
        }
        finally
        {
            if (file == null)
                app.Calculation = -4135;
            book.Close(SaveChanges: false);
        }
        return "made" + (notes.Count == 0 ? "" : "; " + string.Join("; ", notes));
    }

    // ----------------------------------------------------------------------------------------------------------------
    // Data

    static readonly string[] regions = ["North", "South", "East Side", "West"], products = ["Apples", "Pears", "Plums"];

    /// <summary>Sales by region, product and day.</summary>
    static dynamic Data(dynamic book)
    {
        dynamic sheet = book.Worksheets[1];
        sheet.Name = "Data";
        var cells = new object[61, 7];
        var heads = new[] { "Region", "Product", "Day", "Units", "Unit price", "Paid", "Note" };
        for (var c = 0; c < heads.Length; c++)
            cells[0, c] = heads[c];
        for (var r = 1; r <= 60; r++)
        {
            cells[r, 0] = regions[r % 4];
            cells[r, 1] = products[r % 3];
            cells[r, 2] = new DateTime(2025, 1, 1).AddDays(r * 9).ToOADate();
            cells[r, 3] = (double)(r * 7 % 23 + 1);
            cells[r, 4] = 0.5 + r % 5 * 0.25;
            cells[r, 5] = r % 2 == 0;
            cells[r, 6] = r % 6 == 0 ? "" : "n" + r % 6;
        }
        sheet.Range["A1:G61"].Value2 = cells;
        sheet.Range["C2:C61"].NumberFormat = "yyyy-mm-dd";
        for (var r = 7; r <= 61; r += 6)
            sheet.Cells[r, 7].ClearContents();
        return sheet;
    }

    static dynamic Sheet(dynamic book, string name)
    {
        dynamic sheet = book.Worksheets.Add(After: book.Worksheets[book.Worksheets.Count]);
        sheet.Name = name;
        return sheet;
    }

    static dynamic Cache(dynamic book) => book.PivotCaches().Create(SourceType: 1, SourceData: "Data!R1C1:R61C7", Version: 8);

    static dynamic Pivot(dynamic cache, dynamic sheet, string place, string name) => cache.CreatePivotTable(TableDestination: sheet.Range[place], TableName: name);

    // XlPivotFieldOrientation
    const int Hidden = 0, Row = 1, Column = 2, Page = 3, Values = 4;

    static dynamic Field(dynamic table, string name, int place, int position = 0)
    {
        dynamic field = table.PivotFields(name);
        field.Orientation = place;
        if (position > 0)
            field.Position = position;
        return field;
    }

    // XlConsolidationFunction
    const int Sum = -4157, Count = -4112, Average = -4106, Max = -4136, Min = -4139, Product = -4149, CountNums = -4113, StDev = -4155, StDevP = -4156, Var = -4164, VarP = -4165;

    static dynamic Value(dynamic table, string name, string caption, int function = Sum) => table.AddDataField(table.PivotFields(name), caption, function);

    // ----------------------------------------------------------------------------------------------------------------
    // Reports

    static void Calculated(dynamic app, dynamic book)
    {
        Data(book);
        dynamic sheet = Sheet(book, "Report");
        dynamic table = Pivot(Cache(book), sheet, "A3", "Fields");
        Field(table, "Region", Row);
        table.CalculatedFields().Add("Turnover", "=Units*'Unit price'", true);
        table.CalculatedFields().Add("Twice", "=IF(Turnover>10,Turnover*2,0)", true);
        table.CalculatedFields().Add("Sums", "=SUM(Units,3)+MAX(Units,'Unit price')", true);
        Value(table, "Turnover", "Sum of turnover");
        Value(table, "Twice", "Sum of twice");
        Value(table, "Sums", "Sum of sums");
        Value(table, "Units", "Sum of units");
    }

    static void Items(dynamic app, dynamic book)
    {
        Data(book);
        dynamic sheet = Sheet(book, "Report");
        dynamic table = Pivot(Cache(book), sheet, "A3", "Items");
        dynamic region = Field(table, "Region", Row);
        dynamic product = Field(table, "Product", Column);
        Value(table, "Units", "Sum of units");
        Try("both", () => region.CalculatedItems().Add("Both", "=North+South", true));
        Try("named", () => region.CalculatedItems().Add("Named", "=Region[North]-Region['East Side']*2", true));
        Try("quoted", () => region.CalculatedItems().Add("Quoted", "='East Side'/2", true));
        Try("sum", () => region.CalculatedItems().Add("Summed", "=SUM(North,South,West)", true));
        Try("next", () => region.CalculatedItems().Add("Next", "=Region[-1]+Region[1]", true));
        Try("fruit", () => product.CalculatedItems().Add("Fruit", "=ROUND(Apples+Pears,0)", true));
        dynamic second = Pivot(Cache(book), sheet, "A25", "More");
        dynamic other = Field(second, "Region", Row);
        Field(second, "Product", Row);
        Value(second, "Units", "Sum of units");
        Try("solve", () => other.CalculatedItems().Add("Half", "=West/2", true));
        Try("order", () => second.PivotFormulas[1].Index = 1);
    }

    static void Filters(dynamic app, dynamic book)
    {
        Data(book);
        dynamic sheet = Sheet(book, "Report");
        dynamic cache = Cache(book);
        // XlPivotFilterType
        var filters = new (string Name, string Field, int Type, object? First, object? Second)[]
        {
            ("TopCount", "Region", 1, 2, null), ("BottomCount", "Region", 2, 2, null), ("TopPercent", "Region", 3, 40, null), ("TopSum", "Region", 5, 100, null),
            ("Equals", "Region", 7, 50, null), ("Greater", "Region", 9, 100, null), ("Between", "Region", 13, 100, 200), ("NotBetween", "Region", 14, 100, 200),
            ("CaptionEquals", "Region", 15, "North", null), ("CaptionNot", "Region", 16, "North", null), ("Begins", "Region", 17, "N", null), ("NotBegins", "Region", 18, "N", null),
            ("Ends", "Region", 19, "h", null), ("Contains", "Region", 21, "t", null), ("NotContains", "Region", 22, "t", null), ("After", "Region", 23, "F", null), ("CaptionBetween", "Region", 27, "F", "P"),
            ("Date", "Day", 29, "2025-03-04", null), ("Before", "Day", 31, "2025-03-04", null), ("DateBetween", "Day", 35, "2025-02-01", "2025-05-01"),
            ("Today", "Day", 38, null, null), ("ThisMonth", "Day", 44, null, null), ("LastYear", "Day", 51, null, null), ("YearToDate", "Day", 52, null, null), ("Quarter2", "Day", 54, null, null), ("March", "Day", 59, null, null),
        };
        var row = 3;
        foreach (var (name, on, type, first, second) in filters)
        {
            dynamic table = Pivot(cache, sheet, "A" + row, name);
            dynamic field = Field(table, on, Row);
            dynamic value = Value(table, "Units", "Sum of units");
            Try(name, () =>
            {
                var arguments = new List<(string, object)> { ("Type", type) };
                if (type <= 14)
                    arguments.Add(("DataField", (object)value));
                if (first != null)
                    arguments.Add(("Value1", first));
                if (second != null)
                    arguments.Add(("Value2", second));
                ExcelSession.Call((object)field.PivotFilters, "Add2", [.. arguments]);
            });
            row += 70;
        }
        dynamic pages = Pivot(cache, sheet, "J3", "Pages");
        dynamic page = Field(pages, "Region", Page);
        dynamic paid = Field(pages, "Paid", Page);
        dynamic note = Field(pages, "Note", Row);
        Value(pages, "Units", "Sum of units");
        Try("EnableMultiplePageItems", () => page.EnableMultiplePageItems = true);
        Try("Visible", () => page.PivotItems("West").Visible = false);
        Try("page", () => paid.CurrentPage = "TRUE");
        Try("page", () => paid.CurrentPage = "WAHR");
        Try("Visible", () => note.PivotItems("n3").Visible = false);
        Try("IncludeNewItemsInFilter", () => note.IncludeNewItemsInFilter = true);
        dynamic sorted = Pivot(cache, sheet, "J40", "Sorted");
        dynamic region = Field(sorted, "Region", Row);
        dynamic product = Field(sorted, "Product", Row);
        Field(sorted, "Paid", Column);
        Value(sorted, "Units", "Sum of units");
        Value(sorted, "Units", "Number of units", Count);
        Try("AutoSort", () => region.AutoSort(2, "Sum of units"));
        Try("AutoSort", () => product.AutoSort(1, "Product"));
        Try("sort by a column", () => product.AutoSort(1, "Sum of units", sorted.PivotColumnAxis.PivotLines[2], 1));
        Try("ShowDetail", () => region.PivotItems("South").ShowDetail = false);
        Try("AutoShow", () => region.AutoShow(-4105, 1, 2, "Sum of units"));
    }

    static void Layout(dynamic app, dynamic book)
    {
        Data(book);
        dynamic sheet = Sheet(book, "Report");
        dynamic cache = Cache(book);
        dynamic tabular = Pivot(cache, sheet, "A5", "Tabular");
        dynamic region = Field(tabular, "Region", Row);
        dynamic product = Field(tabular, "Product", Row);
        Field(tabular, "Note", Row);
        Field(tabular, "Paid", Page);
        Value(tabular, "Units", "Sum of units");
        Try("RowAxisLayout", () => tabular.RowAxisLayout(1));
        Try("RepeatAllLabels", () => tabular.RepeatAllLabels(2));
        Try("Subtotals", () => region.Subtotals = new[] { false, true, true, true, true, true, true, true, true, true, true, true });
        Try("LayoutBlankLine", () => region.LayoutBlankLine = true);
        Try("LayoutPageBreak", () => region.LayoutPageBreak = true);
        Try("RepeatLabels", () => product.RepeatLabels = false);
        Try("SubtotalName", () => product.SubtotalName = "Total of ?");
        Try("ShowAllItems", () => product.ShowAllItems = true);
        Try("MergeLabels", () => tabular.MergeLabels = true);
        Try("ErrorString", () => tabular.ErrorString = "error");
        Try("DisplayErrorString", () => tabular.DisplayErrorString = true);
        Try("NullString", () => tabular.NullString = "none");
        Try("GrandTotalName", () => tabular.GrandTotalName = "All of it");
        Try("Tag", () => tabular.Tag = "a mark");
        Try("PageFieldOrder", () => tabular.PageFieldOrder = 2);
        Try("PageFieldWrapCount", () => tabular.PageFieldWrapCount = 1);
        Try("PrintTitles", () => tabular.PrintTitles = true);
        Try("RepeatItemsOnEachPrintedPage", () => tabular.RepeatItemsOnEachPrintedPage = false);
        Try("TableStyle2", () => tabular.TableStyle2 = "PivotStyleMedium9");
        Try("ShowTableStyleRowStripes", () => tabular.ShowTableStyleRowStripes = true);
        Try("ShowTableStyleColumnStripes", () => tabular.ShowTableStyleColumnStripes = true);
        Try("ShowTableStyleRowHeaders", () => tabular.ShowTableStyleRowHeaders = false);
        Try("ShowTableStyleLastColumn", () => tabular.ShowTableStyleLastColumn = false);
        Try("alternative text", () => { tabular.AlternativeText = "A title"; tabular.Summary = "What it shows"; });
        dynamic outline = Pivot(cache, sheet, "J5", "Outline");
        dynamic other = Field(outline, "Region", Row);
        Field(outline, "Product", Row);
        Field(outline, "Paid", Column);
        Value(outline, "Units", "Sum of units");
        Value(outline, "Unit price", "Average price", Average).NumberFormat = "0.00";
        Try("RowAxisLayout", () => outline.RowAxisLayout(2));
        Try("Orientation", () => outline.DataPivotField.Orientation = Row);
        Try("Position", () => outline.DataPivotField.Position = 1);
        Try("LayoutSubtotalLocation", () => other.LayoutSubtotalLocation = 2);
        Try("Caption", () => other.Caption = "The region");
        Try("SubtotalLocation", () => outline.SubtotalLocation(2));
        Try("RowGrand", () => outline.RowGrand = false);
        Try("ColumnGrand", () => outline.ColumnGrand = false);
        Try("HasAutoFormat", () => outline.HasAutoFormat = false);
        Try("PreserveFormatting", () => outline.PreserveFormatting = false);
        Try("DisplayFieldCaptions", () => outline.DisplayFieldCaptions = false);
        Try("ShowDrillIndicators", () => outline.ShowDrillIndicators = false);
        Try("EnableDrilldown", () => outline.EnableDrilldown = false);
        Try("EnableWizard", () => outline.EnableWizard = false);
        Try("EnableFieldList", () => outline.EnableFieldList = false);
        Try("EnableFieldDialog", () => outline.EnableFieldDialog = false);
        Try("InGridDropZones", () => outline.InGridDropZones = true);
        Try("CompactLayoutRowHeader", () => outline.CompactLayoutRowHeader = "The rows");
        Try("CompactLayoutColumnHeader", () => outline.CompactLayoutColumnHeader = "The columns");
        Try("DisplayContextTooltips", () => outline.DisplayContextTooltips = false);
        Try("DisplayNullString", () => outline.DisplayNullString = false);
        Try("AllowMultipleFilters", () => outline.AllowMultipleFilters = true);
        Try("SortUsingCustomLists", () => outline.SortUsingCustomLists = false);
        Try("FieldListSortAscending", () => outline.FieldListSortAscending = true);
        Try("PrintDrillIndicators", () => outline.PrintDrillIndicators = true);
        Try("ViewCalculatedMembers", () => outline.ViewCalculatedMembers = false);
        Try("ToString", () => outline.CacheIndex.ToString());
        Try("DragToPage", () => other.DragToPage = false);
        Try("DragToHide", () => other.DragToHide = false);
        Try("EnableItemSelection", () => other.EnableItemSelection = false);
        dynamic compact = Pivot(cache, sheet, "T5", "Compact");
        Field(compact, "Region", Row);
        dynamic inner = Field(compact, "Product", Row);
        Value(compact, "Units", "Sum of units");
        Try("CompactRowIndent", () => compact.CompactRowIndent = 3);
        Try("Caption", () => inner.PivotItems("Pears").Caption = "Pears and more");
        Try("Position", () => inner.PivotItems("Plums").Position = 1);
        Try("ManualUpdate", () => compact.ManualUpdate = false);
        dynamic empty = Pivot(cache, sheet, "Z5", "Empty");
        Try("DisplayImmediateItems", () => empty.DisplayImmediateItems = false);
        dynamic columns = Pivot(cache, sheet, "Z40", "Columns");
        Field(columns, "Region", Column);
        Field(columns, "Product", Column);
        Value(columns, "Units", "Sum of units");
        Try("MissingItemsLimit", () => cache.MissingItemsLimit = 0);
        Try("RefreshOnFileOpen", () => cache.RefreshOnFileOpen = false);
        Try("EnableRefresh", () => cache.EnableRefresh = true);
    }

    static void Shows(dynamic app, dynamic book)
    {
        Data(book);
        dynamic sheet = Sheet(book, "Report");
        dynamic table = Pivot(Cache(book), sheet, "A3", "Shows");
        Field(table, "Region", Row);
        Field(table, "Product", Row);
        // XlPivotFieldCalculation
        var shows = new (int Kind, string? Field, object? Item)[]
        {
            (-4143, null, null), (2, "Region", "North"), (2, "Region", 0), (3, "Region", "South"), (4, "Region", "South"), (5, "Region", null), (6, null, null), (7, null, null), (8, null, null), (9, null, null),
            (10, null, null), (11, null, null), (12, "Region", null), (13, "Region", null), (14, "Region", null), (15, "Region", null),
        };
        var functions = new[] { Sum, Count, Average, Max, Min, Product, CountNums, StDev, StDevP, Var, VarP };
        for (var i = 0; i < shows.Length; i++)
        {
            var (kind, on, item) = shows[i];
            var number = i;
            Try($"shows {kind}", () =>
            {
                dynamic value = Value(table, "Units", "Value " + number, functions[number % functions.Length]);
                value.Calculation = kind;
                if (on != null)
                    value.BaseField = on;
                if (item is 0)
                    value.BaseItem = "(previous)";
                else if (item != null)
                    value.BaseItem = item;
            });
        }
    }

    static void Groups(dynamic app, dynamic book)
    {
        Data(book);
        dynamic sheet = Sheet(book, "Report");
        dynamic days = Pivot(Cache(book), sheet, "A3", "Days");
        Field(days, "Day", Row);
        Value(days, "Units", "Sum of units");
        Try("months", () => sheet.Range["A5"].Group(Start: true, End: true, Periods: new[] { false, false, false, false, true, true, true }));
        dynamic weeks = Pivot(Cache(book), sheet, "E3", "Weeks");
        Field(weeks, "Day", Row);
        Value(weeks, "Units", "Sum of units");
        Try("weeks", () => sheet.Range["E5"].Group(Start: new DateTime(2025, 1, 6), End: new DateTime(2025, 12, 28), By: 7, Periods: new[] { false, false, false, true, false, false, false }));
        dynamic numbers = Pivot(Cache(book), sheet, "I3", "Numbers");
        Field(numbers, "Units", Row);
        Value(numbers, "Paid", "Number of paid", Count);
        Try("numbers", () => sheet.Range["I5"].Group(Start: 0, End: 20, By: 5));
        dynamic automatic = Pivot(Cache(book), sheet, "M3", "Automatic");
        Field(automatic, "Units", Row);
        Value(automatic, "Paid", "Number of paid", Count);
        Try("numbers alone", () => sheet.Range["M5"].Group(Start: true, End: true, By: 4));
        dynamic groups = Pivot(Cache(book), sheet, "Q3", "Groups");
        Field(groups, "Region", Row);
        Field(groups, "Product", Column);
        Value(groups, "Units", "Sum of units");
        Try("items", () => sheet.Range["Q6:Q7"].Group());
        Try("groups", () => app.Union(sheet.Range["Q6"], sheet.Range["Q9"]).Group());
        Try("name", () => groups.PivotFields("Region2").Caption = "Half");
    }

    static void Formats(dynamic app, dynamic book)
    {
        Data(book);
        dynamic sheet = Sheet(book, "Report");
        dynamic table = Pivot(Cache(book), sheet, "A5", "Formats");
        dynamic region = Field(table, "Region", Row);
        Field(table, "Product", Row);
        Field(table, "Paid", Column);
        Field(table, "Note", Page);
        Value(table, "Units", "Sum of units");
        Value(table, "Unit price", "Average price", Average);
        sheet.Activate();
        // XlPTSelectionMode
        var parts = new (string Name, int Mode)[]
        {
            ("Region[All]", 1), ("Region[North]", 0), ("Region['East Side';Data,Sum]", 0), ("'Column Grand Total'", 0), ("'Row Grand Total'", 0), ("Product[Pears]", 2), ("North", 1), ("Region[All;Total]", 0),
            ("'Sum of units'", 2), ("Paid[All]", 1), ("Note", 15), ("Region", 15),
        };
        var color = 3;
        foreach (var (name, mode) in parts)
        {
            Try("select " + name, () =>
            {
                table.PivotSelect(name, mode, true);
                app.Selection.Interior.ColorIndex = color++;
                app.Selection.Font.Bold = color % 2 == 0;
            });
        }
        region.PivotItems("South").LabelRange.Font.Italic = true;
        table.DataBodyRange.Cells[2, 2].Font.Color = 255;
        table.ColumnRange.Font.Underline = 2;
        Try("condition", () =>
        {
            dynamic scale = table.DataBodyRange.Cells[2, 1].FormatConditions.AddColorScale(3);
            scale.ScopeType = 1;
        });
        Try("condition of a field", () =>
        {
            dynamic bar = table.DataBodyRange.Cells[2, 3].FormatConditions.AddDatabar();
            bar.ScopeType = 2;
        });
        Try("condition of cells", () => table.DataBodyRange.Cells[3, 1].FormatConditions.Add(1, 5, "=10").Font.Bold = true);
        Try("chart", () =>
        {
            dynamic shape = sheet.Shapes.AddChart2(201, 51, 500, 10, 300, 200);
            shape.Chart.SetSourceData(table.TableRange1);
            shape.Chart.FullSeriesCollection(1).Format.Fill.ForeColor.RGB = 255;
            shape.Chart.FullSeriesCollection(2).Points(1).Format.Fill.ForeColor.RGB = 65280;
        });
        Try("field buttons", () => table.PivotSelect("Region", 0, true));
    }

    // ----------------------------------------------------------------------------------------------------------------
    // Slicers, the data model

    static void Slicers(dynamic app, dynamic book)
    {
        Data(book);
        dynamic sheet = Sheet(book, "Report");
        dynamic cache = Cache(book);
        dynamic first = Pivot(cache, sheet, "A3", "First");
        Field(first, "Region", Row);
        Field(first, "Note", Row);
        Value(first, "Units", "Sum of units");
        dynamic second = Pivot(cache, sheet, "E3", "Second");
        Field(second, "Product", Row);
        Value(second, "Units", "Sum of units");
        dynamic regionCache = book.SlicerCaches.Add2(first, "Region");
        dynamic slicer = regionCache.Slicers.Add(sheet, Name: "Regions", Caption: "The regions", Top: 10, Left: 400, Width: 150, Height: 150);
        Try("NumberOfColumns", () => slicer.NumberOfColumns = 2);
        Try("Style", () => slicer.Style = "SlicerStyleDark3");
        Try("RowHeight", () => slicer.RowHeight = 20);
        Try("AddPivotTable", () => regionCache.PivotTables.AddPivotTable(second));
        Try("Selected", () => regionCache.SlicerItems("West").Selected = false);
        Try("Selected", () => regionCache.SlicerItems("North").Selected = false);
        dynamic noteCache = book.SlicerCaches.Add2(first, "Note");
        dynamic notes = noteCache.Slicers.Add(sheet, Name: "Notes", Caption: "The notes", Top: 10, Left: 600, Width: 100, Height: 150);
        Try("DisplayHeader", () => notes.DisplayHeader = false);
        Try("Locked", () => notes.Locked = false);
        Try("hide", () => noteCache.ShowAllItems = false);
        Try("cross filter", () => noteCache.CrossFilterType = 1);
        Try("sort", () => noteCache.SortItems = 3);
        Try("custom lists", () => noteCache.SortUsingCustomLists = false);
        Try("second of a cache", () => noteCache.Slicers.Add(sheet, Name: "Notes again", Caption: "Again", Top: 200, Left: 600, Width: 100, Height: 150));
        Try("timeline", () =>
        {
            dynamic days = book.SlicerCaches.Add2(first, "Day", "Days", 2);
            dynamic line = days.Slicers.Add(sheet, Name: "Days", Caption: "The days", Top: 200, Left: 400, Width: 250, Height: 130);
            days.TimelineState.SetFilterDateRange(new DateTime(2025, 2, 1), new DateTime(2025, 8, 31));
            line.TimelineViewState.Level = 1;
            line.TimelineViewState.ShowSelectionLabel = false;
            line.Style = "TimeSlicerStyleDark2";
        });
        Try("own style", () =>
        {
            dynamic style = book.TableStyles.Add("My slicer");
            style.ShowAsAvailableSlicerStyle = true;
            style.TableStyleElements[1].Interior.Color = 0x336699;
            style.TableStyleElements[28].Font.Bold = true;
            slicer.Style = "My slicer";
        });
        Try("own timeline style", () =>
        {
            dynamic style = book.TableStyles.Add("My timeline");
            style.ShowAsAvailableTimelineStyle = true;
            style.TableStyleElements[1].Interior.Color = 0x99CC66;
        });
    }

    static void TableSlicers(dynamic app, dynamic book)
    {
        dynamic sheet = Data(book);
        dynamic table = sheet.ListObjects.Add(1, sheet.Range["A1:G61"], null, 1);
        table.Name = "Sales";
        dynamic cache = book.SlicerCaches.Add2(table, "Region");
        cache.Slicers.Add(sheet, Name: "Region", Caption: "Region", Top: 10, Left: 500, Width: 100, Height: 150);
        cache.SlicerItems("West").Selected = false;
        dynamic other = book.SlicerCaches.Add2(table, "Note");
        other.Slicers.Add(sheet, Name: "Note", Caption: "Note", Top: 200, Left: 500, Width: 100, Height: 150);
        Try("sort", () => other.SortItems = 3);
        Try("cross filter", () => other.CrossFilterType = 1);
    }

    static void Model(dynamic app, dynamic book)
    {
        dynamic sheet = Data(book);
        dynamic sales = sheet.ListObjects.Add(1, sheet.Range["A1:G61"], null, 1);
        sales.Name = "Sales";
        sheet.Range["J1:K1"].Value2 = new object[,] { { "Region", "Manager" } };
        for (var i = 0; i < 4; i++)
        {
            sheet.Cells[i + 2, 10].Value2 = regions[i];
            sheet.Cells[i + 2, 11].Value2 = i < 2 ? "Anna" : "Ben";
        }
        dynamic managers = sheet.ListObjects.Add(1, sheet.Range["J1:K5"], null, 1);
        managers.Name = "Managers";
        foreach (var name in new[] { "Sales", "Managers" })
            book.Connections.Add2("WorksheetConnection_" + name, "", "WORKSHEET;" + (string)book.FullName, "Data!" + name, 7, true, false);
        dynamic model = book.Model;
        Try("relationship", () => model.ModelRelationships.Add(model.ModelTables("Sales").ModelTableColumns("Region"), model.ModelTables("Managers").ModelTableColumns("Region")));
        Try("measure", () => model.ModelMeasures.Add("Units sold", model.ModelTables("Sales"), "SUM(Sales[Units])", model.ModelFormatWholeNumber, "How many"));
        dynamic report = Sheet(book, "Report");
        dynamic cache = book.PivotCaches().Create(SourceType: 2, SourceData: book.Connections("ThisWorkbookDataModel"), Version: 8);
        dynamic table = cache.CreatePivotTable(TableDestination: report.Range["A3"], TableName: "Cube");
        Try("rows", () => table.CubeFields("[Managers].[Manager]").Orientation = Row);
        Try("rows of rows", () => table.CubeFields("[Sales].[Region]").Orientation = Row);
        Try("columns", () => table.CubeFields("[Sales].[Product]").Orientation = Column);
        Try("page", () => table.CubeFields("[Sales].[Paid]").Orientation = Page);
        Try("value", () => table.AddDataField(table.CubeFields("[Measures].[Units sold]")));
        Try("own value", () =>
        {
            dynamic sum = table.CubeFields.GetMeasure("[Sales].[Unit price]", Average, "Average price");
            table.AddDataField(sum, "Average price");
        });
        Try("distinct", () =>
        {
            dynamic distinct = table.CubeFields.GetMeasure("[Sales].[Note]", 11, "Different notes");
            table.AddDataField(distinct, "Different notes");
        });
        Try("member", () => table.CalculatedMembers.AddCalculatedMember("[Measures].[Half]", "[Measures].[Units sold]/2", 0, 2, "Folder", "Units sold", "", 0));
        Try("set", () =>
        {
            table.CalculatedMembers.Add("[Two]", "{[Sales].[Region].&[North],[Sales].[Region].&[South]}", 0, 1);
            table.CubeFields.AddSet("[Two]", "Two");
        });
        Try("hidden item", () => table.PivotFields("[Sales].[Region].[Region]").VisibleItemsList = new[] { "[Sales].[Region].&[North]", "[Sales].[Region].&[South]" });
        Try("slicer", () =>
        {
            dynamic slicers = book.SlicerCaches.Add2(table, "[Sales].[Product]");
            slicers.Slicers.Add(report, "[Sales].[Product].[Product]", "Products", "Products", 10, 600, 120, 150);
            slicers.VisibleSlicerItemsList = new[] { "[Sales].[Product].&[Pears]", "[Sales].[Product].&[Plums]" };
        });
        Try("timeline", () =>
        {
            dynamic days = book.SlicerCaches.Add2(table, "[Sales].[Day]", "ModelDays", 2);
            days.Slicers.Add(report, "", "ModelDays", "Days", 200, 600, 250, 130);
        });
        report.Range["A40"].Formula = "=CUBEVALUE(\"ThisWorkbookDataModel\",\"[Measures].[Units sold]\")";
        report.Range["A41"].Formula = "=CUBEMEMBER(\"ThisWorkbookDataModel\",\"[Sales].[Region].&[North]\")";
        report.Range["A42"].Formula = "=CUBEVALUE(\"ThisWorkbookDataModel\",\"[Measures].[Units sold]\",A41)";
        report.Range["A43"].Formula = "=CUBESET(\"ThisWorkbookDataModel\",\"[Sales].[Region].[Region]\",\"Regions\",2,\"[Measures].[Units sold]\")";
        report.Range["A44"].Formula = "=CUBERANKEDMEMBER(\"ThisWorkbookDataModel\",A43,1)";
        report.Range["A45"].Formula = "=CUBESETCOUNT(A43)";
        app.CalculateUntilAsyncQueriesDone();
    }

    // ----------------------------------------------------------------------------------------------------------------
    // Sheets

    static void Sparklines(dynamic app, dynamic book)
    {
        dynamic sheet = Data(book);
        dynamic lines = sheet.Range["I2:I9"].SparklineGroups.Add(1, "Data!D2:E9");
        Try("Visible", () => lines.Points.Markers.Visible = true);
        Try("Visible", () => lines.Points.Negative.Visible = true);
        Try("Visible", () => lines.Points.Highpoint.Visible = true);
        Try("Color", () => lines.Points.Highpoint.Color.Color = 255);
        Try("LineWeight", () => lines.LineWeight = 1.5);
        Try("Visible", () => lines.Axes.Horizontal.Axis.Visible = true);
        Try("RightToLeftPlotOrder", () => lines.Axes.Horizontal.RightToLeftPlotOrder = true);
        Try("MinScaleType", () => lines.Axes.Vertical.MinScaleType = 2);
        Try("MaxScaleType", () => lines.Axes.Vertical.MaxScaleType = 2);
        Try("DisplayBlanksAs", () => lines.DisplayBlanksAs = 3);
        dynamic columns = sheet.Range["J2:J9"].SparklineGroups.Add(2, "Data!D2:E9");
        Try("MinScaleType", () => columns.Axes.Vertical.MinScaleType = 3);
        Try("CustomMinScaleValue", () => columns.Axes.Vertical.CustomMinScaleValue = -2.5);
        Try("MaxScaleType", () => columns.Axes.Vertical.MaxScaleType = 3);
        Try("CustomMaxScaleValue", () => columns.Axes.Vertical.CustomMaxScaleValue = 40);
        Try("ThemeColor", () => columns.SeriesColor.ThemeColor = 6);
        Try("TintAndShade", () => columns.SeriesColor.TintAndShade = 0.4);
        Try("DisplayHidden", () => columns.DisplayHidden = true);
        Try("DisplayBlanksAs", () => columns.DisplayBlanksAs = 1);
        Try("Visible", () => columns.Points.Firstpoint.Visible = true);
        Try("Visible", () => columns.Points.Lastpoint.Visible = true);
        Try("Visible", () => columns.Points.Lowpoint.Visible = true);
        dynamic wins = sheet.Range["K2"].SparklineGroups.Add(3, "Data!D2:D9");
        Try("DateRange", () => wins.DateRange = "Data!C2:C9");
        sheet.Range["L2:L3"].SparklineGroups.Add(1, "Data!D2:E3");
    }

    static void Rules(dynamic app, dynamic book)
    {
        dynamic sheet = Data(book);
        dynamic other = Sheet(book, "Other");
        other.Range["A1:B3"].Value2 = new object[,] { { 5, 20 }, { "a", 2 }, { "b", 3 } };
        object On(string cells) => (object)sheet.Range[cells].FormatConditions;
        Try("other sheet", () => ((dynamic)ExcelSession.Call(On("D2:D20"), "Add", [("Type", 2), ("Formula1", "=D2>Other!$A$1")])!).Interior.Color = 0x99CCFF);
        Try("between", () => ((dynamic)ExcelSession.Call(On("D2:D20"), "Add", [("Type", 1), ("Operator", 1), ("Formula1", "=Other!$A$1"), ("Formula2", "=Other!$B$1")])!).Font.Bold = true);
        Try("text", () => ((dynamic)ExcelSession.Call(On("A2:A20"), "Add", [("Type", 9), ("String", "=Other!$A$2"), ("TextOperator", 0)])!).Font.Italic = true);
        Try("begins", () => ((dynamic)ExcelSession.Call(On("A2:A20"), "Add", [("Type", 9), ("String", "No"), ("TextOperator", 2)])!).Font.Color = 255);
        Try("period", () => ((dynamic)ExcelSession.Call(On("C2:C20"), "Add", [("Type", 11), ("DateOperator", 6)])!).Font.Color = 255);
        Try("average", () =>
        {
            dynamic average = sheet.Range["E2:E40"].FormatConditions.AddAboveAverage();
            average.AboveBelow = 5;
            average.NumStdDev = 2;
            average.Borders[4].LineStyle = 1;
        });
        Try("unique", () => { dynamic unique = sheet.Range["G2:G40"].FormatConditions.AddUniqueValues(); unique.DupeUnique = 1; unique.NumberFormat = "@"; });
        Try("bars", () =>
        {
            dynamic bar = sheet.Range["D2:D40"].FormatConditions.AddDatabar();
            bar.MinPoint.Modify(0, -3);
            bar.MaxPoint.Modify(4, "=Other!$B$1");
            bar.BarFillType = 0;
            bar.BarBorder.Type = 1;
            bar.BarBorder.Color.Color = 0x336699;
            bar.NegativeBarFormat.ColorType = 0;
            bar.NegativeBarFormat.Color.Color = 0xFF00FF;
            bar.NegativeBarFormat.BorderColorType = 0;
            bar.NegativeBarFormat.BorderColor.Color = 0x00FF00;
            bar.AxisPosition = 1;
            bar.AxisColor.Color = 0x111111;
            bar.Direction = -5004;
            bar.ShowValue = false;
        });
        Try("plain bars", () => sheet.Range["E2:E40"].FormatConditions.AddDatabar());
        Try("icons", () =>
        {
            dynamic icons = sheet.Range["E2:E40"].FormatConditions.AddIconSetCondition();
            icons.IconSet = book.IconSets[18];
            icons.ReverseOrder = true;
            icons.IconCriteria[2].Type = 4;
            icons.IconCriteria[2].Value = "=Other!$A$1";
            icons.IconCriteria[2].Operator = 5;
        });
        Try("own icons", () =>
        {
            dynamic icons = sheet.Range["D41:D60"].FormatConditions.AddIconSetCondition();
            icons.IconSet = book.IconSets[4];
            icons.ShowIconOnly = true;
            icons.IconCriteria[1].Icon = -1;
            icons.IconCriteria[3].Icon = 12;
        });
        Try("scale", () =>
        {
            dynamic scale = sheet.Range["D41:D60"].FormatConditions.AddColorScale(3);
            scale.ColorScaleCriteria[2].Type = 4;
            scale.ColorScaleCriteria[2].Value = "=Other!$A$1";
        });
        object Check(string cells) => (object)sheet.Range[cells].Validation;
        Try("list of another sheet", () => ExcelSession.Call(Check("A2:A20"), "Add", [("Type", 3), ("AlertStyle", 2), ("Formula1", "=Other!$A$2:$A$3")]));
        Try("own list", () => ExcelSession.Call(Check("B2:B20"), "Add", [("Type", 3), ("AlertStyle", 1), ("Formula1", "Apples,Pears,Plums")]));
        Try("number", () =>
        {
            ExcelSession.Call(Check("D2:D20,F2"), "Add", [("Type", 1), ("AlertStyle", 3), ("Operator", 2), ("Formula1", "=Other!$A$1"), ("Formula2", "10")]);
            sheet.Range["D2"].Validation.InputTitle = "A title";
            sheet.Range["D2"].Validation.InputMessage = "A message";
            sheet.Range["D2"].Validation.ErrorTitle = "No";
            sheet.Range["D2"].Validation.ErrorMessage = "Not so";
            sheet.Range["D2:D20"].Validation.IMEMode = 3;
        });
        Try("formula", () => ExcelSession.Call(Check("G2:G9"), "Add", [("Type", 7), ("AlertStyle", 1), ("Formula1", "=LEN(G2)<D2")]));
        Try("ignored", () => { sheet.Range["A1:B5"].Errors[3].Ignore = true; sheet.Range["D8"].Errors[1].Ignore = true; });
    }

    static void Protect(dynamic app, dynamic book)
    {
        dynamic sheet = Data(book);
        dynamic ranges = sheet.Protection.AllowEditRanges;
        Try("Add", () => ranges.Add(Title: "Free", Range: sheet.Range["A1:B3"]));
        Try("Add", () => ranges.Add(Title: "Secret", Range: sheet.Range["C1:D3"], Password: "abc"));
        Try("Protect", () => sheet.Protect(Password: "abc", DrawingObjects: true, Contents: true, Scenarios: true, AllowFormattingCells: true, AllowSorting: true, AllowFiltering: true));
        Try("EnableSelection", () => sheet.EnableSelection = 1);
        dynamic other = Sheet(book, "Plain");
        Try("Protect", () => other.Protect(DrawingObjects: false, Contents: true, Scenarios: false, AllowUsingPivotTables: true, AllowInsertingRows: true));
        dynamic third = Sheet(book, "Open");
        third.Range["A1"].Value2 = 1;
        dynamic chart = book.Charts.Add(After: book.Worksheets[book.Worksheets.Count]);
        Try("SetSourceData", () => chart.SetSourceData(sheet.Range["D1:E9"]));
        Try("Protect", () => chart.Protect(Password: "abc", DrawingObjects: true, Contents: true));
        dynamic open = book.Charts.Add(After: chart);
        Try("SetSourceData", () => open.SetSourceData(sheet.Range["D1:D9"]));
        Try("Protect", () => open.Protect(DrawingObjects: false, Contents: true));
        Try("Protect", () => book.Protect(Password: "abc", Structure: true, Windows: false));
        Try("password of writing", () => book.WritePassword = "abc");
        Try("read-only", () => book.ReadOnlyRecommended = true);
    }

    static void WhatIf(dynamic app, dynamic book)
    {
        dynamic sheet = Data(book);
        sheet.Range["J1:J3"].Value2 = new object[,] { { 1 }, { 2 }, { 3 } };
        sheet.Range["K1"].Formula = "=J1*J2+J3";
        Try("Add", () => sheet.Names.Add("Free", "=Data!$J$1"));
        Try("scenario", () => sheet.Scenarios().Add("Best", sheet.Range["J1:J2"], new object[] { 10, 20 }, "the best", true, false));
        Try("scenario", () => sheet.Scenarios().Add("Worst", sheet.Range["J1,J3"], new object[] { -1, "text" }, "", false, true));
        sheet.Range["M1"].Formula = "=K1";
        for (var i = 1; i <= 4; i++)
        {
            sheet.Cells[1, 13 + i].Value2 = i;
            sheet.Cells[1 + i, 13].Value2 = i * 10;
        }
        sheet.Range["M1:Q5"].Table(sheet.Range["J1"], sheet.Range["J2"]);
        sheet.Range["S1"].Value2 = "";
        sheet.Range["T1"].Formula = "=K1";
        sheet.Range["S2:S4"].Value2 = new object[,] { { 1 }, { 2 }, { 3 } };
        sheet.Range["S1:T4"].Table(Type.Missing, sheet.Range["J3"]);
        dynamic sum = Sheet(book, "Consolidated");
        Try("consolidation", () => sum.Range["A1"].Consolidate(new[] { "Data!R1C2:R30C4", "Data!R31C2:R61C4" }, Average, true, true, true));
        Try("watch", () => app.Watches.Add(sheet.Range["K1"]));
        Try("watch", () => app.Watches.Add(sheet.Range["M2"]));
        Try("ForceFullCalculation", () => book.ForceFullCalculation = false);
        Try("Iteration", () => app.Iteration = true);
        Try("MaxIterations", () => app.MaxIterations = 50);
        Try("MaxChange", () => app.MaxChange = 0.01);
        Try("PrecisionAsDisplayed", () => book.PrecisionAsDisplayed = false);
        Try("outline", () => { sheet.Range["A2:A10"].EntireRow.Group(); sheet.Range["B:D"].EntireColumn.Group(); sheet.Outline.ShowLevels(1, 1); sheet.Outline.SummaryRow = 0; sheet.Outline.AutomaticStyles = true; });
        Try("transition", () => { sheet.TransitionExpEval = true; sheet.TransitionFormEntry = true; });
        Try("Iteration", () => app.Iteration = false);
    }

    static void Sorting(dynamic app, dynamic book)
    {
        dynamic sheet = Data(book);
        for (var r = 2; r <= 61; r += 4)
        {
            sheet.Cells[r, 1].Interior.Color = 0x99CCFF;
            sheet.Cells[r, 2].Font.Color = 255;
        }
        sheet.Range["D2:D61"].FormatConditions.AddIconSetCondition();
        dynamic Another(string name)
        {
            sheet.Copy(After: book.Worksheets[book.Worksheets.Count]);
            dynamic copy = book.Worksheets[book.Worksheets.Count];
            copy.Name = name;
            return copy;
        }
        // XlAutoFilterOperator: the dynamic ones take XlDynamicFilterCriteria.
        Try("color", () => Another("Color").Range["A1:G61"].AutoFilter(1, 0x99CCFF, 8));
        Try("font", () => Another("Font").Range["A1:G61"].AutoFilter(2, 255, 9));
        Try("icon", () => Another("Icon").Range["A1:G61"].AutoFilter(4, book.IconSets[1].Item(3), 10));
        Try("top", () => Another("Top").Range["A1:G61"].AutoFilter(4, "5", 3));
        Try("bottom percent", () => Another("Bottom").Range["A1:G61"].AutoFilter(4, "10", 6));
        Try("average", () => Another("Average").Range["A1:G61"].AutoFilter(4, 33, 11));
        Try("quarter", () => Another("Quarter").Range["A1:G61"].AutoFilter(3, 18, 11));
        Try("two", () => Another("Two").Range["A1:G61"].AutoFilter(4, ">5", 2, "<>8"));
        Try("texts", () => Another("Texts").Range["A1:G61"].AutoFilter(1, "=N*", 2, "=*t?"));
        Try("values", () => Another("Values").Range["A1:G61"].AutoFilter(1, new[] { "North", "West" }, 7));
        Try("dates", () => Another("Dates").Range["A1:G61"].AutoFilter(3, Type.Missing, 7, new object[] { 1, "3/4/2025", 0, "1/1/2026" }));
        Try("blank", () => Another("Blank").Range["A1:G61"].AutoFilter(7, "="));
        Try("not blank", () => Another("Full").Range["A1:G61"].AutoFilter(7, "<>"));
        Try("button", () => Another("Button").Range["A1:G61"].AutoFilter(1, "North", 1, Type.Missing, false));
        Try("sort", () =>
        {
            dynamic copy = Another("Sorted");
            copy.Range["A1:G61"].AutoFilter();
            dynamic sort = copy.AutoFilter.Sort;
            sort.SortFields.Clear();
            sort.SortFields.Add2(Key: copy.Range["A1:A61"], SortOn: 1, Order: 1).SortOnValue.Color = 0x99CCFF;
            sort.SortFields.Add2(Key: copy.Range["B1:B61"], SortOn: 2, Order: 2).SortOnValue.Color = 255;
            sort.SortFields.Add2(Key: copy.Range["D1:D61"], SortOn: 3, Order: 1).SetIcon(book.IconSets[1].Item(2));
            sort.SortFields.Add2(Key: copy.Range["B1:B61"], SortOn: 0, Order: 1, CustomOrder: "Plums,Apples,Pears");
            sort.SortFields.Add2(Key: copy.Range["C1:C61"], SortOn: 0, Order: 2, DataOption: 1);
            sort.Header = 1;
            sort.MatchCase = true;
            sort.Apply();
        });
        Try("sort of a sheet", () =>
        {
            dynamic copy = Another("Across");
            dynamic sort = copy.Sort;
            sort.SortFields.Clear();
            sort.SortFields.Add2(Key: copy.Range["A2:G2"], SortOn: 0, Order: 1);
            sort.SetRange(copy.Range["A1:G9"]);
            sort.Orientation = 2;
            sort.SortMethod = 2;
            sort.Apply();
        });
        Try("advanced", () =>
        {
            dynamic copy = Another("Advanced");
            copy.Range["J1:J2"].Value2 = new object[,] { { "Region" }, { "North" } };
            copy.Range["A1:G61"].AdvancedFilter(1, copy.Range["J1:J2"], Type.Missing, true);
        });
    }

    static void Imports(dynamic app, dynamic book)
    {
        var folder = Path.GetFullPath(Folder("imports"));
        dynamic sheet = book.Worksheets[1];
        var column = 1;
        foreach (var (page, delimiter) in new[] { (1252, "tab"), (65001, "comma"), (850, "semicolon"), (932, "space"), (1200, "other"), (437, "fixed"), (10000, "tab"), (28591, "comma"), (2, "tab"), (20127, "tab") })
        {
            var path = Path.Combine(folder, $"text{page}.txt");
            File.WriteAllText(path, "Name\tValue,More;Rest\r\nabc\t1,2;3\r\ndef\t4,5;6\r\n", page == 1200 ? System.Text.Encoding.Unicode : System.Text.Encoding.ASCII);
            Try("text " + page, () =>
            {
                dynamic query = sheet.QueryTables.Add(Connection: "TEXT;" + path, Destination: sheet.Cells[1, column]);
                query.Name = "text" + page;
                query.FieldNames = page != 850;
                query.RowNumbers = page == 850;
                query.FillAdjacentFormulas = page == 850;
                query.PreserveFormatting = page != 850;
                query.RefreshOnFileOpen = false;
                query.RefreshStyle = page == 932 ? 0 : page == 850 ? 2 : 1;
                query.SavePassword = false;
                query.SaveData = page != 1200;
                query.AdjustColumnWidth = page != 932;
                query.RefreshPeriod = page == 850 ? 5 : 0;
                query.TextFilePlatform = page;
                query.TextFileStartRow = page == 850 ? 2 : 1;
                query.TextFileParseType = delimiter == "fixed" ? 2 : 1;
                query.TextFileTextQualifier = page == 850 ? 2 : page == 932 ? -4142 : 1;
                query.TextFileConsecutiveDelimiter = page == 932;
                if (delimiter == "fixed")
                {
                    query.TextFileFixedColumnWidths = new[] { 3, 2 };
                    query.TextFileColumnDataTypes = new[] { 2, 1, 9 };
                }
                else
                {
                    query.TextFileTabDelimiter = delimiter == "tab";
                    query.TextFileSemicolonDelimiter = delimiter == "semicolon";
                    query.TextFileCommaDelimiter = delimiter == "comma";
                    query.TextFileSpaceDelimiter = delimiter == "space";
                    if (delimiter == "other")
                        query.TextFileOtherDelimiter = "|";
                    query.TextFileColumnDataTypes = new[] { 1, 2, 5, 9 };
                }
                query.TextFileTrailingMinusNumbers = page != 850;
                if (page == 850)
                {
                    query.TextFileDecimalSeparator = ",";
                    query.TextFileThousandsSeparator = ".";
                }
                query.Refresh(false);
                // Set now, as it would ask for the file.
                query.TextFilePromptOnRefresh = page == 932;
            });
            column += 6;
        }
        Try("web", () =>
        {
            dynamic web = sheet.QueryTables.Add(Connection: "URL;file:///" + Path.Combine(folder, "page.htm").Replace('\\', '/'), Destination: sheet.Cells[20, 1]);
            web.Name = "page";
            web.WebSelectionType = 3;
            web.WebTables = "1,\"two\"";
            web.WebFormatting = 1;
            web.WebPreFormattedTextToColumns = true;
            web.WebConsecutiveDelimitersAsOne = false;
            web.WebSingleBlockTextImport = true;
            web.WebDisableDateRecognition = true;
        });
        Try("database", () =>
        {
            dynamic base1 = book.Connections.Add2("Base", "A database", new[] { "OLEDB;Provider=SQLOLEDB;Data Source=nowhere;Initial Catalog=none" }, "SELECT * FROM nothing", 2);
            base1.OLEDBConnection.RefreshPeriod = 7;
            base1.OLEDBConnection.SavePassword = true;
            base1.OLEDBConnection.BackgroundQuery = false;
            base1.OLEDBConnection.MaintainConnection = false;
            base1.OLEDBConnection.ServerCredentialsMethod = 2;
            base1.OLEDBConnection.RetrieveInOfficeUILang = false;
            base1.RefreshWithRefreshAll = false;
        });
        Try("odbc", () =>
        {
            dynamic base2 = book.Connections.Add2("Other", "Another", new[] { "ODBC;DSN=nowhere" }, "SELECT * FROM nothing WHERE a=?", 2);
            base2.ODBCConnection.RefreshOnFileOpen = false;
        });
        Try("parameters", () =>
        {
            dynamic asked = sheet.QueryTables.Add(Connection: "ODBC;DSN=nowhere", Destination: sheet.Cells[30, 1], Sql: "SELECT * FROM nothing WHERE a=? AND b=? AND c=?");
            asked.Parameters.Add("first", 12).SetParam(1, "constant");
            asked.Parameters.Add("second", 4).SetParam(2, sheet.Range["A1"]);
            asked.Parameters.Add("third", 12).SetParam(0, "Which?");
        });
    }

    static void Tables(dynamic app, dynamic book)
    {
        dynamic sheet = Data(book);
        dynamic table = sheet.ListObjects.Add(1, sheet.Range["A1:G61"], null, 1);
        Try("Name", () => table.Name = "Sales");
        Try("ShowTotals", () => table.ShowTotals = true);
        for (var i = 1; i <= 7; i++)
        {
            var number = i;
            Try("total", () => table.ListColumns[number].TotalsCalculation = new[] { 0, 1, 2, 3, 4, 5, 6, 7 }[number]);
        }
        table.ListColumns[7].Total.Formula = "=SUM([Units])*2";
        table.ListColumns[1].Total.Value2 = "All";
        dynamic added = table.ListColumns.Add();
        Try("Name", () => added.Name = "Turn\nover's [1] #");
        Try("Formula", () => added.DataBodyRange.Formula = "=[@Units]*[@[Unit price]]");
        dynamic array = table.ListColumns.Add();
        Try("Name", () => array.Name = "Array");
        Try("array", () => array.DataBodyRange.Cells[1, 1].FormulaArray = "=SUM([@Units]*2)");
        Try("TableStyle", () => table.TableStyle = "TableStyleLight9");
        Try("ShowTableStyleFirstColumn", () => table.ShowTableStyleFirstColumn = true);
        Try("ShowTableStyleLastColumn", () => table.ShowTableStyleLastColumn = true);
        Try("ShowTableStyleRowStripes", () => table.ShowTableStyleRowStripes = false);
        Try("ShowTableStyleColumnStripes", () => table.ShowTableStyleColumnStripes = true);
        Try("AlternativeText", () => table.AlternativeText = "A title");
        Try("Summary", () => table.Summary = "What it shows");
        Try("Comment", () => table.Comment = "a comment");
        Try("Style", () => table.HeaderRowRange.Style = "Heading 2");
        table.ListColumns[4].DataBodyRange.Style = "Good";
        table.ListColumns[5].Range.Font.Bold = true;
        Try("Color", () => table.Range.Borders.Color = 0x336699);
        Try("AutoFilter", () => table.Range.AutoFilter(1, "North"));
        dynamic other = Sheet(book, "More");
        other.Range["A1:B4"].Value2 = new object[,] { { "a", "b" }, { 1, 2 }, { 3, 4 }, { 5, 6 } };
        dynamic plain = other.ListObjects.Add(1, other.Range["A1:B4"], null, 1);
        Try("ShowAutoFilterDropDown", () => plain.ShowAutoFilterDropDown = false);
        Try("TableStyle", () => plain.TableStyle = "");
        dynamic headless = other.ListObjects.Add(1, other.Range["D1:E4"], null, 2);
        Try("ShowHeaders", () => headless.ShowHeaders = false);
        Try("own style", () =>
        {
            dynamic style = book.TableStyles.Add("Mine");
            style.ShowAsAvailableTableStyle = true;
            style.ShowAsAvailablePivotTableStyle = false;
            style.TableStyleElements[1].Interior.Color = 0x336699;
            style.TableStyleElements[5].StripeSize = 2;
            style.TableStyleElements[5].Interior.Color = 0x99CCFF;
            style.TableStyleElements[2].Borders[3].LineStyle = 1;
            headless.TableStyle = "Mine";
            book.DefaultTableStyle = "Mine";
        });
    }

    static void Names(dynamic app, dynamic book)
    {
        dynamic sheet = Data(book);
        dynamic names = book.Names;
        Try("Comment", () => names.Add("Zone", "=Data!$A$1:$B$9").Comment = "a comment");
        Try("Add", () => names.Add("Alpha", "=Data!$C$1"));
        Try("Add", () => names.Add("beta", "=SUM(Data!$D$2:$D$61)"));
        Try("Add", () => names.Add("Unseen", "=1", false));
        Try("Add", () => names.Add("Rows", "=IF(Data!$D$2:$D$9>5,1,0)"));
        Try("Add", () => names.Add("Twice", "=LAMBDA(x,x*2)"));
        Try("Add", () => names.Add("Text", "=\"a \"\"text\"\"\""));
        Try("Add", () => names.Add("Relative", "=Data!A1"));
        Try("Add", () => names.Add(Name: "Order", RefersTo: "=Data!$A$1", MacroType: 2, ShortcutKey: "q"));
        Try("Add", () => names.Add(Name: "Function", RefersTo: "=Data!$A$2", MacroType: 1, Category: 3));
        Try("Add", () => sheet.Names.Add("Local", "=Data!$E$1"));
        sheet.Range["I1"].Formula = "=beta+Twice(4)+Local";
        Try("PrintArea", () => sheet.PageSetup.PrintArea = "$A$1:$D$20,$F$1:$G$9");
        Try("PrintTitleRows", () => sheet.PageSetup.PrintTitleRows = "$1:$2");
        Try("PrintTitleColumns", () => sheet.PageSetup.PrintTitleColumns = "$A:$B");
        sheet.Range["A1:G61"].AutoFilter(1, "North");
    }

    static void Published(dynamic app, dynamic book)
    {
        dynamic sheet = Data(book);
        dynamic shape = sheet.Shapes.AddChart2(201, 51, 500, 10, 300, 200);
        Try("SetSourceData", () => shape.Chart.SetSourceData(sheet.Range["D1:E9"]));
        var file = Path.Combine(Path.GetFullPath(Folder("published")), "page.htm");
        dynamic items = book.PublishObjects;
        Try("range", () => { dynamic item = items.Add(4, file, "Data", "$A$1:$C$9", 0, "part1", "A range"); item.AutoRepublish = true; item.Publish(true); });
        Try("sheet", () => items.Add(1, file, "Data", "", 0, "part2", "").Publish(false));
        Try("chart", () => items.Add(5, file, "Data", shape.Name, 0, "part3", "A chart").Publish(false));
        dynamic web = book.WebOptions;
        Try("RelyOnCSS", () => web.RelyOnCSS = false);
        Try("OrganizeInFolder", () => web.OrganizeInFolder = false);
        Try("UseLongFileNames", () => web.UseLongFileNames = false);
        Try("RelyOnVML", () => web.RelyOnVML = true);
        Try("AllowPNG", () => web.AllowPNG = true);
        Try("ScreenSize", () => web.ScreenSize = 5);
        Try("PixelsPerInch", () => web.PixelsPerInch = 72);
        Try("Encoding", () => web.Encoding = 65001);
    }

    static void Macros(dynamic app, dynamic book)
    {
        dynamic sheet = Data(book);
        Try("macro sheet", () =>
        {
            dynamic macro = book.Sheets.Add(Type: 3);
            macro.Name = "Old";
            macro.Range["A1"].Value2 = "Start";
            macro.Range["A2"].Formula = "=ALERT(\"never\")";
            macro.Range["A3"].Formula = "=RETURN()";
        });
        Try("dialog sheet", () => { dynamic dialog = book.DialogSheets.Add(); dialog.Name = "Asks"; });
        Try("button", () => sheet.Buttons().Add(300, 10, 80, 20).OnAction = "Start");
    }

    static void Views(dynamic app, dynamic book)
    {
        dynamic sheet = Data(book);
        Try("views", () =>
        {
            sheet.Range["A1:G61"].AutoFilter(1, "North");
            app.ActiveWindow.SplitRow = 1;
            app.ActiveWindow.SplitColumn = 2;
            app.ActiveWindow.FreezePanes = true;
            sheet.PageSetup.CenterHorizontally = true;
            sheet.PageSetup.Orientation = 2;
            sheet.HPageBreaks.Add(sheet.Range["A20"]);
            sheet.VPageBreaks.Add(sheet.Range["E1"]);
            book.CustomViews.Add("Northern", true, true);
            sheet.AutoFilterMode = false;
            app.ActiveWindow.FreezePanes = false;
            app.ActiveWindow.Split = false;
            app.ActiveWindow.DisplayGridlines = false;
            app.ActiveWindow.DisplayHeadings = false;
            app.ActiveWindow.Zoom = 80;
            sheet.Range["3:5"].EntireRow.Hidden = true;
            sheet.Range["C:C"].EntireColumn.Hidden = true;
            book.CustomViews.Add("Hidden parts", false, true);
        });
        dynamic other = Sheet(book, "Page");
        Try("Activate", () => other.Activate());
        Try("View", () => app.ActiveWindow.View = 2);
        Try("LeftHeader", () => other.PageSetup.LeftHeader = "&P of &N");
        Try("OddAndEvenPagesHeaderFooter", () => other.PageSetup.OddAndEvenPagesHeaderFooter = true);
        Try("Text", () => other.PageSetup.EvenPage.CenterFooter.Text = "&D");
        Try("DifferentFirstPageHeaderFooter", () => other.PageSetup.DifferentFirstPageHeaderFooter = true);
        Try("Text", () => other.PageSetup.FirstPage.RightHeader.Text = "First");
        Try("FirstPageNumber", () => other.PageSetup.FirstPageNumber = 7);
        Try("PrintErrors", () => other.PageSetup.PrintErrors = 2);
        Try("PrintComments", () => other.PageSetup.PrintComments = 1);
        Try("BlackAndWhite", () => other.PageSetup.BlackAndWhite = true);
        Try("Draft", () => other.PageSetup.Draft = true);
        Try("Order", () => other.PageSetup.Order = 2);
        Try("PrintGridlines", () => other.PageSetup.PrintGridlines = true);
        Try("PrintHeadings", () => other.PageSetup.PrintHeadings = true);
        Try("Zoom", () => other.PageSetup.Zoom = false);
        Try("FitToPagesWide", () => other.PageSetup.FitToPagesWide = 2);
        Try("FitToPagesTall", () => other.PageSetup.FitToPagesTall = false);
        Try("ThemeColor", () => other.Tab.ThemeColor = 5);
        Try("TintAndShade", () => other.Tab.TintAndShade = 0.4);
        dynamic third = Sheet(book, "Layout");
        Try("Activate", () => third.Activate());
        Try("View", () => app.ActiveWindow.View = 3);
        Try("DisplayRuler", () => app.ActiveWindow.DisplayRuler = false);
        Try("DisplayWhitespace", () => app.ActiveWindow.DisplayWhitespace = false);
        Try("DisplayRightToLeft", () => third.DisplayRightToLeft = true);
        Try("DisplayZeros", () => app.ActiveWindow.DisplayZeros = false);
        Try("DisplayFormulas", () => app.ActiveWindow.DisplayFormulas = true);
        Try("GridlineColor", () => app.ActiveWindow.GridlineColor = 255);
        dynamic hidden = Sheet(book, "Unseen");
        Try("Visible", () => hidden.Visible = 2);
        dynamic second = book.NewWindow();
        Try("WindowState", () => second.WindowState = -4143);
        Try("Activate", () => sheet.Activate());
        Try("TabRatio", () => app.ActiveWindow.TabRatio = 0.4);
        Try("DisplayHorizontalScrollBar", () => app.ActiveWindow.DisplayHorizontalScrollBar = false);
        Try("AutoFilterDateGrouping", () => app.ActiveWindow.AutoFilterDateGrouping = false);
    }

    static void Texts(dynamic app, dynamic book)
    {
        dynamic sheet = book.Worksheets[1];
        sheet.Range["A1"].Value2 = "東京 and 大阪";
        Try("phonetic", () => sheet.Range["A1"].Phonetics.Add(1, 2, "トウキョウ"));
        Try("phonetic", () => sheet.Range["A1"].Phonetics.Add(8, 2, "オオサカ"));
        Try("look", () => { sheet.Range["A1"].Phonetics.CharacterType = 2; sheet.Range["A1"].Phonetics.Alignment = 3; sheet.Range["A1"].Phonetics.Visible = true; });
        sheet.Range["A2"].Value2 = "two fonts and more";
        sheet.Range["A2"].Characters(5, 5).Font.Bold = true;
        sheet.Range["A2"].Characters(5, 5).Font.ThemeColor = 5;
        sheet.Range["A2"].Characters(11, 3).Font.Superscript = true;
        sheet.Range["A2"].Characters(11, 3).Font.Name = "Arial";
        sheet.Range["A2"].Font.Size = 14;
        sheet.Range["A3"].Value2 = "tab\tline\nend";
        sheet.Range["A4"].Value2 = new string('x', 32767);
        sheet.Range["A5"].Value2 = "_x0041_ & <b>";
        sheet.Range["A6"].Value2 = "";
        sheet.Range["A7"].Formula = "=\"\"";
        sheet.Range["A8"].Formula = "=REPT(\"long \",6000)";
        sheet.Range["A9"].Formula = "=\"a\"&CHAR(1)";
        sheet.Range["A2"].AddComment("Anna:\nsays so").Visible = true;
        sheet.Range["A2"].Comment.Shape.TextFrame.Characters(1, 5).Font.Bold = true;
        sheet.Range["A3"].AddComment("");
        Try("comments", () => { dynamic thread = sheet.Range["A5"].AddCommentThreaded("What is this?"); thread.AddReply("A text"); });
        Try("links", () =>
        {
            sheet.Hyperlinks.Add(sheet.Range["B1"], "https://example.com/a?b=c", "part", "A tip", "Shown");
            sheet.Hyperlinks.Add(sheet.Range["B2"], "", "Sheet1!A1", "", "Here");
        });
    }
}
