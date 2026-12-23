using System.IO.Compression;
using System.Runtime.Versioning;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Pivot;
using FreeSlate.Xlsx.Styles;
using XlsxCheck.Checks;
using XlsxCheck.Excel;
using XlsxCheck.Pivots;

namespace XlsxCheck.Make;

/// <summary>
/// The words about pivot tables in the scripts of questions/make, for what the other lines of a script do to one
/// (formats, borders, rows and columns, undoing) and what cells look like afterwards:
/// <code>
/// pivot cube "row A" "column C" "value N"   the data of a name (PivotData) on the sheet Data, a table of it at P!A3 …
/// pivot refresh "hide A Ax"                 … and further lines of the scripts of questions/pivot, a word for each
/// pivot-format "A[Ax] 'Total N'" 0 fill=#FFFF00   the cells PivotSelect names by a mode get a look
/// pivot-scope B5 data for=rows              the last conditional format of the cell is for all values of the data field
/// pivot-details B5                          the records of a value on a sheet of their own
/// label-details A5 false                    an item closed or opened by its label
/// pivot-shown                               the colors the cells of the table show, their conditional formats and all, on a sheet Shown
/// pivot-shown A1:G9                         the colors these cells of the table's sheet show
/// clear-all A3:D8                           cells cleared of all they have
/// clear-contents A3:D8                      cells cleared of what stands in them
/// border-all B5:C7 thin                     Range.Borders as a whole gets a style
/// insert-rows 1:2 North                     rows inserted above these, of the sheet the tables stand on or of another one
/// rename-sheet North Nord                   a sheet, or a table (rename-table), gets another name, or goes (delete-sheet)
/// copy-table-sheet Copy                     the tables' sheet copied to the end, under a name
/// pivot-ranges "field A" "item A Ax"        the ranges Excel names of the table, of fields and items as texts on a sheet Ranges
/// pivot-done                                the data's sheet deleted: what cells look like is told of the table's sheet alone
/// pivot-done values                         the same, and what the table's cells hold and what its cache says is told as well
/// </code>
/// A script's workbook begins with the sheet P ("base P").
/// </summary>
sealed class PivotMake : MakeWords
{
    // The player of the block that is played: the words of one say nothing about others.
    (object Book, object Player)? last;

    T Player<T>(object book, Func<T> make) where T : class
    {
        if (last is not { } known || !ReferenceEquals(known.Book, book) || known.Player is not T)
            last = (book, make());
        return (T)last!.Value.Player;
    }

    /// <summary>The steps of a line: the first word of a block's first line names the data the table is made of.</summary>
    static IEnumerable<PivotStep> Steps(MakeLine line, bool made) => line.Words.Skip(made ? 0 : 1).Select(word => PivotScript.Step(word, line.Number));

    /// <summary>The first steps of a table: its data, and where it stands; the ranges it consolidates come before it.</summary>
    static IEnumerable<PivotStep> Begin(MakeLine line)
    {
        if (line.Words.Exists(w => w.StartsWith("consolidate ", StringComparison.Ordinal)))
            return [];
        using var source = PivotData.All[line[0]]();
        return [PivotScript.Step($"source Data!A1:{source.Sheets[0].UsedRange!.Value.Last}", line.Number), PivotScript.Step("place P!A3", line.Number)];
    }

    /// <summary>The sheet the values of whose cells are told, too.</summary>
    const string Told = "Values";

    /// <summary>The sheet of the colors the table's cells show.</summary>
    const string Shown = "Shown";

    /// <summary>The sheet of the names of ranges.</summary>
    const string Ranges = "Ranges";

    public override bool Engine(Workbook book, Worksheet sheet, MakeLine line)
    {
        // Some of the words other scripts have too, and mean something of their own by them.
        if (book.Sheet("P") == null)
            return false;
        var made = last is { } known && ReferenceEquals(known.Book, book);
        switch (line.Op)
        {
            case "pivot":
                if (!made)
                {
                    using var source = PivotData.All[line[0]]();
                    // Copied into Excel's workbook the sheets keep the margins and widths they were made with.
                    var culture = book.Culture;
                    book.Culture = source.Culture;
                    var sheets = source.Sheets.Select(s => book.AddSheet(s.Name, after: book.Sheets[^1])).ToList();
                    book.Culture = culture;
                    foreach (var (from, data) in source.Sheets.Zip(sheets))
                    {
                        var used = from.UsedRange!.Value;
                        for (var r = 0; r <= used.LastRow; r++)
                        {
                            for (var c = 0; c <= used.LastColumn; c++)
                            {
                                data.SetValue(r, c, from[r, c]);
                                if (from.Style(r, c).NumberFormatCode is { Length: > 0 } format && format != "General")
                                    data.SetNumberFormat(r, c, format);
                            }
                        }
                    }
                }
                var player = Player(book, () => new PivotCheck.ApiPlayer(book));
                foreach (var step in made ? [] : Begin(line))
                    player.Do(step);
                foreach (var step in Steps(line, made))
                    player.Do(step);
                return true;
            case "border-all":
                sheet.SetBorder(line[0], BorderSides.All, BorderStyle.Thin);
                return true;
            case "insert-rows":
                (line.Words.Count > 1 ? book.Sheet(line[1])! : sheet).InsertRows(RangeRef.Parse(line[0]).Row, RangeRef.Parse(line[0]).Rows);
                return true;
            case "rename-sheet":
                book.RenameSheet(book.Sheet(line[0])!, line[1]);
                return true;
            case "delete-sheet":
                book.DeleteSheet(book.Sheet(line[0])!);
                return true;
            case "copy-table-sheet":
                {
                    // Excel brings a copy to the front.
                    var copy = book.CopySheet(book.Sheet("P")!, after: book.Sheets[^1]);
                    book.RenameSheet(copy, line[0]);
                    book.ActiveSheet = copy;
                    return true;
                }
            case "rename-table":
                book.Tables[line[0]]!.Name = line[1];
                return true;
            case "pivot-ranges":
                {
                    var shown = book.AddSheet(after: book.Sheets[^1]);
                    shown.Name = Ranges;
                    var row = 0;
                    foreach (var text in EngineRanges(book.Sheet("P")!.PivotTables[0], line))
                        shown.SetValue(row++, 0, text);
                    return true;
                }
            case "clear-all":
                sheet.ClearCells(RangeRef.Parse(line[0]));
                return true;
            case "clear-contents":
                sheet.ClearCells(RangeRef.Parse(line[0]), CellClear.Contents);
                return true;
            case "pivot-scope":
                {
                    // The last one of the rules of the cell, as Range.FormatConditions counts them.
                    var table = sheet.PivotTables[0];
                    var cell = CellRef.Parse(line[0]);
                    var condition = table.Conditions.LastOrDefault(c => c.Areas.SelectMany(table.Ranges).Any(r => r.Contains(cell))) ?? throw new InvalidOperationException("The cell has no conditional format of the table.");
                    var scope = line[1] switch { "selection" => PivotConditionScope.Cells, "fields" => PivotConditionScope.Fields, "data" => PivotConditionScope.Values, _ => throw new FormatException(line[1]) };
                    // One after the other as in Excel, where the scope stays when the groups are refused.
                    table.SetConditionScope(condition.Priority, scope);
                    if (line.Get("for") is { } of)
                        table.SetConditionScope(condition.Priority, scope, of switch { "all" => PivotConditionGroups.All, "rows" => PivotConditionGroups.Rows, "columns" => PivotConditionGroups.Columns, _ => throw new FormatException(of) });
                    return true;
                }
            case "pivot-details":
                book.Sheet("P")!.PivotTableAt(CellRef.Parse(line[0]).Row, CellRef.Parse(line[0]).Column)!.ShowDetails(line[0]);
                return true;
            case "label-details":
                book.Sheet("P")!.PivotTableAt(CellRef.Parse(line[0]).Row, CellRef.Parse(line[0]).Column)!.ShowDetail(line[0], line[1] == "true");
                return true;
            case "pivot-shown":
                {
                    var from = book.Sheet("P")!;
                    var shown = book.AddSheet(after: book.Sheets[^1]);
                    shown.Name = Shown;
                    var range = line.Words.Count > 0 ? RangeRef.Parse(line[0]) : from.PivotTables[0].Location;
                    for (var r = range.Row; r <= range.LastRow; r++)
                    {
                        for (var c = range.Column; c <= range.LastColumn; c++)
                        {
                            if (from.DisplayFormat(r, c).Fill is { Pattern: FillPattern.Solid, Foreground: { } color })
                                shown.SetValue(r, c, (double)(book.Styles.Resolve(color) ?? 0));
                        }
                    }
                    return true;
                }
            case "pivot-format":
                {
                    var table = book.Sheet("P")!.PivotTables[0];
                    var mode = int.Parse(line[1], System.Globalization.CultureInfo.InvariantCulture);
                    table.Format(line[0], MakeEngine.Look(line), (PivotAreaCells)(mode & 255));
                    return true;
                }
            case "pivot-done":
                foreach (var data in DataSheets)
                {
                    if (book.Sheet(data) is { } gone)
                        book.DeleteSheet(gone);
                }
                if (line.Words is ["values"])
                    book.Sheet("P")!.Name = Told;
                return true;
            default:
                return false;
        }
    }

    /// <summary>The names of the sheets the data of all sets stand on.</summary>
    static readonly string[] DataSheets = ["Data", "North", "South", "West"];

    static IEnumerable<string> EngineRanges(PivotTable table, MakeLine line)
    {
        var filters = table.FilterRange;
        foreach (var (name, range) in TableRanges.Zip([table.Location, table.TableRange, table.RowRange, table.ColumnRange, table.DataRange, table.DataLabelRange, filters, filters]))
            yield return $"{name} {Address(range is { } found ? [found] : [])}";
        foreach (var word in line.Words)
        {
            var parts = word.Split(' ');
            var (labels, data) = parts[0] switch
            {
                "field" when table.Field(parts[1]) is { } field => (field.LabelRanges, field.DataRanges),
                "data" when table.DataField(parts[1]) is { } field => (field.LabelRanges, field.DataRanges),
                "item" when table.Field(parts[1])?.Item(parts[2]) is { } item => (item.LabelRanges, item.DataRanges),
                "values" when table.RowFields.Concat(table.ColumnFields).FirstOrDefault(f => f.IsValues) is { } field => (field.LabelRanges, field.DataRanges),
                _ => throw new FormatException(word),
            };
            yield return $"{word}: labels {Address(labels)}, data {Address(data)}";
        }

        static string Address(IReadOnlyList<RangeRef> ranges) => ranges.Count == 0 ? "none" : string.Join(",", ranges);
    }

    [SupportedOSPlatform("windows")]
    bool Ask(object app, object book, MakeLine line)
    {
        if (!Mine(book))
            return false;
        var made = last is { } known && ReferenceEquals(known.Book, book);
        switch (line.Op)
        {
            case "pivot":
                if (!made)
                {
                    // The data as the engine writes them, their sheet copied into the workbook.
                    var path = Path.Combine(Path.GetTempPath(), $"FreeSlate-pivot-data-{Environment.ProcessId}.xlsx");
                    using (var source = PivotData.All[line[0]]())
                        source.Save(path);
                    var sheets = Com.Get(book, "Worksheets");
                    var from = Com.Call(Com.Get(app, "Workbooks"), "Open", path, 0, true)!;
                    for (var i = 1; i <= (int)Com.Get(Com.Get(from, "Worksheets"), "Count")!; i++)
                        Com.Call(Com.Get(Com.Get(from, "Worksheets"), "Item", i), "Copy", Type.Missing, Com.Get(sheets, "Item", (int)Com.Get(sheets, "Count")!)!);
                    Com.Call(from, "Close", false);
                    Com.Call(Com.Get(sheets, "Item", "P"), "Activate");
                }
                var player = Player(book, () => new PivotTruth.Player(book));
                foreach (var step in made ? [] : Begin(line))
                    player.Do(step);
                foreach (var step in Steps(line, made))
                    player.Do(step);
                return true;
            case "border-all":
                Com.Set(Com.Get(Table("Range", line[0]), "Borders"), "LineStyle", 1);
                return true;
            case "insert-rows":
                Com.Call(Com.Get(line.Words.Count > 1 ? Com.Get(Com.Get(Com.Get(book, "Worksheets"), "Item", line[1]), "Range", line[0]) : Table("Range", line[0]), "EntireRow"), "Insert");
                return true;
            case "rename-sheet":
                Com.Set(Com.Get(Com.Get(book, "Worksheets"), "Item", line[0]), "Name", line[1]);
                return true;
            case "delete-sheet":
                Com.Call(Com.Get(Com.Get(book, "Worksheets"), "Item", line[0]), "Delete");
                return true;
            case "copy-table-sheet":
                {
                    var sheets = Com.Get(book, "Worksheets");
                    Com.Call(Com.Get(sheets, "Item", "P"), "Copy", Type.Missing, Com.Get(sheets, "Item", (int)Com.Get(sheets, "Count")!)!);
                    Com.Set(Com.Get(sheets, "Item", (int)Com.Get(sheets, "Count")!), "Name", line[0]);
                    return true;
                }
            case "rename-table":
                foreach (var of in (System.Collections.IEnumerable)Com.Get(book, "Worksheets")!)
                {
                    foreach (var list in (System.Collections.IEnumerable)Com.Get(of, "ListObjects")!)
                    {
                        if ((string)Com.Get(list, "Name")! == line[0])
                        {
                            Com.Set(list, "Name", line[1]);
                            return true;
                        }
                    }
                }
                throw new FormatException("no table " + line[0]);
            case "pivot-ranges":
                {
                    var table = Player(book, () => new PivotTruth.Player(book)).Table;
                    var texts = ExcelRanges(table, line).ToList();
                    var sheets = Com.Get(book, "Worksheets");
                    var shown = Com.Call(sheets, "Add", Type.Missing, Com.Get(sheets, "Item", (int)Com.Get(sheets, "Count")!)!)!;
                    Com.Set(shown, "Name", Ranges);
                    for (var i = 0; i < texts.Count; i++)
                        Com.Set(Com.Get(Com.Get(shown, "Cells"), "Item", i + 1, 1), "Value", texts[i]);
                    Com.Call(Com.Get(sheets, "Item", "P"), "Activate");
                    return true;
                }
            case "pivot-scope":
                {
                    var conditions = Com.Get(Table("Range", line[0]), "FormatConditions")!;
                    var condition = Com.Get(conditions, "Item", (int)Com.Get(conditions, "Count")!);
                    Com.Set(condition, "ScopeType", line[1] switch { "selection" => 0, "fields" => 1, "data" => 2, _ => throw new FormatException(line[1]) });
                    if (line.Get("for") is { } of)
                        Com.Set(condition, "CalcFor", of switch { "all" => 0, "rows" => 1, "columns" => 2, _ => throw new FormatException(of) });
                    return true;
                }
            case "pivot-details":
                Com.Set(Table("Range", line[0]), "ShowDetail", true);
                return true;
            case "label-details":
                Com.Set(Table("Range", line[0]), "ShowDetail", line[1] == "true");
                return true;
            case "clear-all":
                Com.Call(Table("Range", line[0]), "Clear");
                return true;
            case "clear-contents":
                Com.Call(Table("Range", line[0]), "ClearContents");
                return true;
            case "pivot-shown":
                {
                    var from = line.Words.Count > 0 ? Table("Range", line[0]) : Com.Get(Player(book, () => new PivotTruth.Player(book)).Table, "TableRange1")!;
                    var sheets = Com.Get(book, "Worksheets");
                    var shown = Com.Call(sheets, "Add", Type.Missing, Com.Get(sheets, "Item", (int)Com.Get(sheets, "Count")!)!)!;
                    Com.Set(shown, "Name", Shown);
                    foreach (var cell in (System.Collections.IEnumerable)Com.Get(from, "Cells")!)
                    {
                        var interior = Com.Get(Com.Get(cell, "DisplayFormat"), "Interior");
                        const int none = -4142;
                        if (Convert.ToInt32(Com.Get(interior, "Pattern")) == none)
                            continue;
                        // Excel's colors have the red in their lowest byte.
                        var color = Convert.ToInt32(Com.Get(interior, "Color"));
                        Com.Set(Com.Get(Com.Get(shown, "Cells"), "Item", (int)Com.Get(cell, "Row")!, (int)Com.Get(cell, "Column")!), "Value", (double)((color & 255) << 16 | color & 0xFF00 | color >> 16 & 255));
                    }
                    Com.Call(Com.Get(sheets, "Item", "P"), "Activate");
                    return true;
                }
            case "pivot-format":
                {
                    var table = Player(book, () => new PivotTruth.Player(book)).Table;
                    Com.Call(Com.Get(Com.Get(book, "Worksheets"), "Item", "P"), "Activate");
                    Com.Call(table, "PivotSelect", line[0], int.Parse(line[1], System.Globalization.CultureInfo.InvariantCulture), true);
                    MakeExcel.Look(Com.Get(app, "Selection")!, line);
                    return true;
                }
            case "pivot-done":
                {
                    var sheets = Com.Get(book, "Worksheets");
                    for (var i = (int)Com.Get(sheets, "Count")!; i >= 1; i--)
                    {
                        if (DataSheets.Contains((string)Com.Get(Com.Get(sheets, "Item", i), "Name")!))
                            Com.Call(Com.Get(sheets, "Item", i), "Delete");
                    }
                    if (line.Words is ["values"])
                        Com.Set(Com.Get(sheets, "Item", "P"), "Name", Told);
                    return true;
                }
            default:
                return false;
        }

        // Something of the sheet the tables stand on.
        object Table(string member, params object[] arguments) => Com.Get(Com.Get(Com.Get(book, "Worksheets"), "Item", "P"), member, arguments)!;
    }

    /// <summary>The ranges Excel names: those of the table, then those of the fields and items a line asks for.</summary>
    static readonly string[] TableRanges = ["TableRange1", "TableRange2", "RowRange", "ColumnRange", "DataBodyRange", "DataLabelRange", "PageRange", "PageRangeCells"];

    [SupportedOSPlatform("windows")]
    static IEnumerable<string> ExcelRanges(object table, MakeLine line)
    {
        foreach (var name in TableRanges)
            yield return $"{name} {Address(() => Com.Get(table, name))}";
        foreach (var word in line.Words)
        {
            var parts = word.Split(' ');
            var of = parts[0] switch
            {
                "field" => Com.Call(table, "PivotFields", parts[1]),
                "data" => Com.Get(Com.Get(table, "DataFields"), "Item", parts[1]),
                "values" => Com.Get(table, "DataPivotField"),
                "item" => Com.Call(Com.Call(table, "PivotFields", parts[1]), "PivotItems", parts[2]),
                _ => throw new FormatException(word),
            };
            yield return $"{word}: labels {Address(() => Com.Get(of, "LabelRange"))}, data {Address(() => Com.Get(of, "DataRange"))}";
        }

        static string Address(Func<object?> range)
        {
            try
            {
                return range() is { } found ? (string)Com.Get(found, "Address", false, false)! : "none";
            }
            catch (Exception e) when (Com.Refused(e))
            {
                return "none";
            }
        }
    }

    /// <summary>Whether a workbook is one of these scripts: some of the words other scripts have too, and mean something of their own by them.</summary>
    [SupportedOSPlatform("windows")]
    static bool Mine(object book)
    {
        var sheets = Com.Get(book, "Worksheets")!;
        return Enumerable.Range(1, (int)Com.Get(sheets, "Count")!).Any(i => (string)Com.Get(Com.Get(sheets, "Item", i), "Name")! == "P");
    }

    public override bool Excel(dynamic app, dynamic book, dynamic sheet, MakeLine line) => OperatingSystem.IsWindows() && Ask((object)app, (object)book, line);

    /// <summary>
    /// What a table's definition says beside its layout: its own attributes, its place, the number formats of its data
    /// fields, its formats, and its conditional formats with the numbers of their rules. Excel writes a format for each
    /// property a call changes, the engine one for all of them: those of one area are told together.
    /// </summary>
    public override IEnumerable<string> Facts(ZipArchive file)
    {
        const string main = "xl/workbook.xml";
        var relations = MakeFacts.Relations(file, main);
        var pivots = file.Entries.Any(e => e.FullName.StartsWith("xl/pivot", StringComparison.Ordinal));
        List<XElement>? looks = null;
        Dictionary<string, string>? codes = null;
        var names = MakeFacts.Xml(file, main)!.Descendants().Where(e => e.Name.LocalName == "sheet")
            .ToDictionary(e => relations[(string)e.Attributes().First(a => a.Name.LocalName == "id" && a.Name.NamespaceName.Length > 0)].Target, e => (string)e.Attribute("name")!);
        // Workbooks of other scripts with pivot tables, those about slicers, tell of them in their own way.
        if (!names.ContainsValue("P") && (!names.ContainsValue(Told) || !pivots))
            yield break;
        if (names.ContainsValue(Told))
        {
            foreach (var fact in relations.Values.Where(r => r.Type.EndsWith("/pivotCacheDefinition", StringComparison.Ordinal)).OrderBy(r => r.Target, StringComparer.Ordinal).SelectMany(r => Cache(file, r.Target)))
                yield return fact;
        }
        foreach (var (part, sheet) in names)
        {
            if (names.ContainsValue(Told) || sheet is Shown or Ranges)
            {
                foreach (var row in Values(file, relations, MakeFacts.Xml(file, part)!, places: sheet == Shown))
                    yield return $"{sheet}: {row}";
            }
            foreach (var relation in MakeFacts.Relations(file, part).Values.Where(r => r.Type.EndsWith("/pivotTable", StringComparison.Ordinal)).OrderBy(r => r.Target, StringComparer.Ordinal))
            {
                if (looks == null || codes == null)
                {
                    var styles = MakeFacts.Xml(file, relations.Values.First(r => r.Type.EndsWith("/styles", StringComparison.Ordinal)).Target)!;
                    looks = [.. styles.Elements().Where(e => e.Name.LocalName == "dxfs").Elements()];
                    codes = styles.Elements().Where(e => e.Name.LocalName == "numFmts").Elements().ToDictionary(e => (string)e.Attribute("numFmtId")!, e => (string)e.Attribute("formatCode")!);
                }
                var root = MakeFacts.Xml(file, relation.Target)!;
                // Excel counts the names it gives tables on through its session.
                var name = $"{sheet}: pivot {(sheet is "P" or Told ? (string?)root.Attribute("name") : "table")}";
                yield return $"{name} {Own(root)}";
                if (names.ContainsValue(Told))
                {
                    var place = 0;
                    foreach (var field in root.Elements().Where(e => e.Name.LocalName == "pivotFields").Elements())
                        yield return $"{name} field {place++} {string.Join(" ", field.Attributes().Select(a => $"{a.Name.LocalName}={a.Value}").Order(StringComparer.Ordinal))}: {string.Join(" ", field.Elements().Select(e => MakeFacts.Canonical(e)))}";
                }
                foreach (var element in root.Elements())
                {
                    if (names.ContainsValue(Told) && element.Name.LocalName is "pageFields" or "rowFields" or "colFields" or "filters" or "rowHierarchiesUsage")
                        yield return $"{name} {MakeFacts.Canonical(element)}";
                    if (names.ContainsValue(Told) && element.Name.LocalName == "extLst")
                    {
                        foreach (var extension in element.Elements().Elements().Where(e => e.HasAttributes))
                            yield return $"{name} extension {MakeFacts.Canonical(extension)}";
                    }
                    if (element.Name.LocalName is "location" or "pivotTableStyleInfo")
                        yield return $"{name} {MakeFacts.Canonical(element)}";
                    else if (element.Name.LocalName == "dataFields")
                    {
                        foreach (var field in element.Elements().Where(f => (string?)f.Attribute("numFmtId") is not (null or "0")))
                            yield return $"{name} data field {(string?)field.Attribute("name")} number '{codes.GetValueOrDefault((string)field.Attribute("numFmtId")!, (string)field.Attribute("numFmtId")!)}'";
                    }
                    else if (element.Name.LocalName == "formats")
                    {
                        var said = new List<(string Area, XElement Look)>();
                        foreach (var format in element.Elements())
                        {
                            var area = ((string?)format.Attribute("action") is { } action and not "formatting" ? action + " " : "") + PivotAreaFile.Text(format.Elements().First());
                            var look = int.TryParse((string?)format.Attribute("dxfId"), out var number) && number < looks.Count ? looks[number] : new XElement("dxf");
                            if (said.FindIndex(s => s.Area == area) is >= 0 and var at)
                                Over(said[at].Look, look);
                            else
                                said.Add((area, new XElement(look)));
                        }
                        foreach (var (area, look) in said)
                            yield return $"{name} format {area} => {Said(look)}";
                    }
                    else if (element.Name.LocalName == "conditionalFormats")
                    {
                        foreach (var format in element.Elements())
                            yield return $"{name} conditional format {string.Join(" ", format.Attributes().Select(a => $"{a.Name.LocalName}={a.Value}"))}: {string.Join(" + ", format.Descendants().Where(e => e.Name.LocalName == "pivotArea").Select(PivotAreaFile.Text))}";
                    }
                    else if (element.Name.LocalName == "extLst")
                    {
                        foreach (var format in element.Descendants().Where(e => e.Name.LocalName == "conditionalFormat"))
                            yield return $"{name} x14 conditional format {string.Join(" ", format.Attributes().Where(a => a.Name.LocalName != "id").Select(a => $"{a.Name.LocalName}={a.Value}"))}: {string.Join(" + ", format.Descendants().Where(e => e.Name.LocalName == "pivotArea").Select(PivotAreaFile.Text))}";
                    }
                }
            }
            // The tables the details of a value are shown as, with what stands in them.
            foreach (var relation in MakeFacts.Relations(file, part).Values.Where(r => pivots && !names.ContainsValue(Told) && r.Type.EndsWith("/table", StringComparison.Ordinal)).OrderBy(r => r.Target, StringComparer.Ordinal))
            {
                // A column names the format of its data by a number of the workbook: its number format is told in place of it.
                var table = MakeFacts.Xml(file, relation.Target)!;
                if (table.Descendants().Attributes("dataDxfId").ToList() is { Count: > 0 } named)
                {
                    var styles = MakeFacts.Xml(file, relations.Values.First(r => r.Type.EndsWith("/styles", StringComparison.Ordinal)).Target)!;
                    var formats = styles.Elements().Where(e => e.Name.LocalName == "dxfs").Elements().ToList();
                    foreach (var id in named)
                    {
                        // The built-in formats of dates and times are written with the code they have in the language of the program.
                        var code = (string?)formats[(int)id].Elements().FirstOrDefault(e => e.Name.LocalName == "numFmt")?.Attribute("formatCode") ?? "none";
                        id.Value = code switch { "m/d/yyyy" or "dd/mm/yyyy" => "14", "h:mm:ss" or "hh:mm:ss" => "21", "m/d/yyyy h:mm" or "dd/mm/yyyy\\ hh:mm" => "22", _ => code };
                    }
                }
                yield return $"{sheet}: table {MakeFacts.Canonical(table)}";
                foreach (var row in Values(file, relations, MakeFacts.Xml(file, part)!))
                    yield return $"{sheet}: {row}";
            }
        }
    }

    /// <summary>What a cache's definition says: its own attributes, its source, its fields with their items, and its records.</summary>
    static IEnumerable<string> Cache(ZipArchive file, string part)
    {
        var root = MakeFacts.Xml(file, part)!;
        yield return "cache " + string.Join(" ", root.Attributes().Where(a => !a.IsNamespaceDeclaration && a.Name.NamespaceName.Length == 0 && a.Name.LocalName is not ("refreshedBy" or "refreshedDate" or "refreshedDateIso"))
            .Select(a => $"{a.Name.LocalName}={a.Value}").Order(StringComparer.Ordinal));
        foreach (var element in root.Elements())
        {
            if (element.Name.LocalName == "cacheFields")
            {
                foreach (var field in element.Elements())
                {
                    // The first and last date Excel names of a field that holds other values too are none of its own.
                    foreach (var mixed in field.Elements().Where(e => (string?)e.Attribute("containsMixedTypes") is "1"))
                        mixed.Attributes().Where(a => a.Name.LocalName is "minDate" or "maxDate").Remove();
                    foreach (var number in field.Descendants().Where(e => e.Name.LocalName == "n").Attributes("v"))
                        number.Value = Plain(number.Value);
                    yield return "cache " + MakeFacts.Canonical(field);
                }
            }
            else if (element.Name.LocalName != "extLst")
                yield return "cache " + MakeFacts.Canonical(element);
        }
        var records = MakeFacts.Relations(file, part).Values.FirstOrDefault(r => r.Type.EndsWith("/pivotCacheRecords", StringComparison.Ordinal));
        if (records.Target == null)
        {
            yield return "cache without records";
            yield break;
        }
        var count = 0;
        foreach (var record in MakeFacts.Xml(file, records.Target)!.Elements().Take(60))
        {
            foreach (var number in record.Elements().Where(e => e.Name.LocalName == "n").Attributes("v"))
                number.Value = Plain(number.Value);
            yield return $"cache record {++count}: {string.Concat(record.Elements().Select(e => MakeFacts.Canonical(e)))}";
        }
    }

    /// <summary>The values of a sheet, a line for each row.</summary>
    /// <param name="places">Whether each value stands behind its cell.</param>
    static IEnumerable<string> Values(ZipArchive file, Dictionary<string, MakeFacts.Relation> relations, XElement sheet, bool places = false)
    {
        var texts = relations.Values.FirstOrDefault(r => r.Type.EndsWith("/sharedStrings", StringComparison.Ordinal)).Target is { } strings
            ? MakeFacts.Xml(file, strings)!.Elements().Select(si => string.Concat(si.Descendants().Where(e => e.Name.LocalName == "t").Select(e => e.Value))).ToList() : [];
        foreach (var row in sheet.Descendants().Where(e => e.Name.LocalName == "row"))
        {
            // Cells without a value are told by their formats alone.
            var filled = row.Elements().Where(e => e.Name.LocalName == "c" && e.Elements().Any(v => v.Name.LocalName is "v" or "is")).ToList();
            if (filled.Count == 0)
                continue;
            var cells = filled.Select(c =>
            {
                var value = c.Elements().FirstOrDefault(e => e.Name.LocalName == "v")?.Value ?? string.Concat(c.Descendants().Where(e => e.Name.LocalName == "t").Select(e => e.Value));
                if (places)
                    return $"{(string?)c.Attribute("r")}={int.Parse(value, System.Globalization.CultureInfo.InvariantCulture):X6}";
                return (string?)c.Attribute("t") is "s" ? Quoted(texts[int.Parse(value, System.Globalization.CultureInfo.InvariantCulture)]) : (string?)c.Attribute("t") is "inlineStr" or "str" ? Quoted(value) : Plain(value);
            });
            yield return $"values {(string?)row.Attribute("r")}: {string.Join(" | ", cells)}";
        }

        // Sentences are Excel's in its words and the engine's in its own: that there is one is told, not what it says.
        static string Quoted(string text) => text.Length > 50 ? "a sentence" : $"\"{text}\"";
    }

    /// <summary>A number with the 15 digits Excel shows of one: it writes some with 17, and a sum's last ones depend on the order it is made in.</summary>
    static string Plain(string value) => double.TryParse(value, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var number)
        ? number.ToString("G15", System.Globalization.CultureInfo.InvariantCulture) : value;

    /// <summary>Lays one differential format over another.</summary>
    static void Over(XElement own, XElement look)
    {
        foreach (var attribute in look.Attributes())
            own.SetAttributeValue(attribute.Name, attribute.Value);
        foreach (var part in look.Elements())
        {
            if (own.Element(part.Name) is not { } before)
                own.Add(new XElement(part));
            else if (part.Name.LocalName is "font" or "fill" or "patternFill" or "border" or "alignment" or "protection")
                Over(before, part);
            else
                before.ReplaceWith(new XElement(part));
        }
    }

    /// <summary>What a differential format says, its parts in order: a solid fill is its background, a family and a scheme go with the font's name.</summary>
    static string Said(XElement look)
    {
        var plain = new XElement(look);
        foreach (var fill in plain.Descendants().Where(e => e.Name.LocalName == "patternFill" && (string?)e.Attribute("patternType") == "solid"))
            fill.Attribute("patternType")!.Remove();
        plain.Descendants().Where(e => e.Name.LocalName is "family" or "charset" || e.Name.LocalName == "scheme" && (string?)e.Attribute("val") == "none").ToList().ForEach(e => e.Remove());
        foreach (var part in plain.Descendants().Where(e => e.Name.LocalName is "font" or "border" or "patternFill").ToList())
            part.ReplaceNodes(part.Elements().OrderBy(e => e.Name.LocalName, StringComparer.Ordinal).ToList());
        return "{" + string.Concat(plain.Elements().OrderBy(e => e.Name.LocalName, StringComparer.Ordinal).Select(e => MakeFacts.Canonical(e))) + "}";
    }

    // Numbers given anew with each saving, what is so without them, and what Excel notes by itself of a cache saved without its data.
    static readonly HashSet<string> Usual =
    [
        "asteriskTotals=1", "outline=0", "outlineData=0", "compact=1", "compactData=1", "useAutoFormatting=0", "dataOnRows=0", "rowGrandTotals=1", "colGrandTotals=1", "showDrill=1", "printDrill=0", "preserveFormatting=1", "multipleFieldFilters=1", "itemPrintTitles=0", "fieldPrintTitles=0",
    ];

    static string Own(XElement root) => string.Join(" ", root.Attributes().Where(a => !a.IsNamespaceDeclaration && a.Name.LocalName is not ("uid" or "Ignorable" or "cacheId" or "name" or "createdVersion" or "updatedVersion" or "minRefreshableVersion"))
        .Select(a => $"{a.Name.LocalName}={(a.Value is "true" ? "1" : a.Value is "false" ? "0" : a.Value)}").Where(t => !Usual.Contains(t)).Order(StringComparer.Ordinal));
}
