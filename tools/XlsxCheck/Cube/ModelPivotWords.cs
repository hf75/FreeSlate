using System.Globalization;
using System.IO.Compression;
using System.Reflection;
using System.Runtime.Versioning;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Model;
using FreeSlate.Xlsx.Pivot;
using XlsxCheck.Make;
using XlsxCheck.Pivots;

namespace XlsxCheck.Cube;

/// <summary>
/// The words about pivot tables on the data model in the scripts of questions/make that begin with 41 and 55 to 59 (more of them stand in ModelPivotWords.More.cs):
/// <code>
/// given shop                                 the model of questions/cube/models/shop.txt in the workbook the block begins with
/// olap "row Products[Color]" "value [Total]" the table P!A3 made, or changed: a step for each word (see the methods Step)
/// </code>
/// A file tells of them what stands in the table's sheet and what the definitions of the table and its cache say.
/// </summary>
sealed partial class ModelPivotWords : MakeWords
{
    public override string? Scripts => "41- 55- 56- 57- 58- 59-";

    // ---------------------------------------------------------------- the engine

    public override bool Engine(Workbook book, Worksheet sheet, MakeLine line)
    {
        switch (line.Op)
        {
            case "shop":
                book.WriteModel(CubeBook.Read("shop").Build());
                return true;
            case "olap":
                foreach (var word in line.Words)
                    Step(book, sheet, Split(word));
                return true;
            default:
                return More(book, sheet, line);
        }
    }

    static void Step(Workbook book, Worksheet sheet, string[] step)
    {
        var table = sheet.PivotTables.FirstOrDefault() ?? Behind(sheet);
        if (table == null)
        {
            // Excel's object model says of a new table's form nothing, as its commands do.
            table = sheet.AddPivotTable("A3", book.Model, "Pivot");
            table.Root.SetAttributeValue("outline", null);
            table.Root.SetAttributeValue("outlineData", null);
            table.Write();
        }
        PivotField Of(string name) => table.Field(name) ?? throw new InvalidOperationException($"no field {name}");
        PivotDataField Data(string name) => table.DataFields.First(d => d.SourceField.SourceName == Unique(name));
        double Number(int at) => double.Parse(step[at], CultureInfo.InvariantCulture);
        switch (step[0])
        {
            case "row":
                step.Skip(1).ToList().ForEach(n => table.AddRowField(n));
                return;
            case "column":
                step.Skip(1).ToList().ForEach(n => table.AddColumnField(n));
                return;
            case "page":
                step.Skip(1).ToList().ForEach(n => table.AddPageField(n));
                return;
            case "off":
                if (step[1].StartsWith('['))
                    Data(step[1]).Remove();
                else
                    Of(step[1]).Orientation = PivotAxis.None;
                return;
            case "place":
                Of(step[1]).Position = int.Parse(step[2], CultureInfo.InvariantCulture);
                return;
            case "value":
                if (step[1].StartsWith('['))
                    table.AddDataField(step[1], caption: step.ElementAtOrDefault(2));
                else
                    table.AddDataField(step[2], Summing(step[1]));
                return;
            case "values":
                table.ValuesField.Orientation = step[1] == "rows" ? PivotAxis.Row : PivotAxis.Column;
                return;
            case "layout":
                table.SetForm(step[1] == "compact" ? PivotForm.Compact : step[1] == "tabular" ? PivotForm.Tabular : PivotForm.Outline);
                return;
            case "grand":
                if (step[1] == "rows")
                    table.RowGrandTotals = step[2] == "on";
                else
                    table.ColumnGrandTotals = step[2] == "on";
                return;
            case "subtotals":
                if (step[1] is "top" or "bottom")
                    table.PlaceSubtotals(step[1] == "top");
                else
                    Of(step[1]).AutomaticSubtotal = step[2] == "on";
                return;
            case "show":
            case "several":
                Of(step[1]).ShowOnly([.. step.Skip(2)]);
                return;
            case "hide":
                Of(step[1]).Hide([.. step.Skip(2)]);
                return;
            case "choose":
                Of(step[1]).ChosenItem = step[2];
                return;
            case "top":
            case "bottom":
                Of(step[1]).FilterTop(Data(step[3]), Number(2), step.Length < 5 ? PivotTopFilter.Items : step[4] == "percent" ? PivotTopFilter.Percent : PivotTopFilter.Sum, step[0] == "bottom");
                return;
            case "values-between":
                Of(step[1]).FilterValues(Data(step[2]), PivotValueFilter.Between, Number(3), Number(4));
                return;
            case "greater":
                Of(step[1]).FilterValues(Data(step[2]), PivotValueFilter.GreaterThan, Number(3));
                return;
            case "begins":
                Of(step[1]).FilterLabels(PivotLabelFilter.BeginsWith, step[2]);
                return;
            case "labels":
                if (int.Parse(step[2], CultureInfo.InvariantCulture) is >= 29 and var date)
                    Of(step[1]).FilterDates((PivotDateFilter)(date - 29), DateTime.Parse(step[3], CultureInfo.InvariantCulture), step.Length > 4 ? DateTime.Parse(step[4], CultureInfo.InvariantCulture) : null);
                else
                    Of(step[1]).FilterLabels((PivotLabelFilter)(int.Parse(step[2], CultureInfo.InvariantCulture) - 15), step[3], step.ElementAtOrDefault(4));
                return;
            case "clear":
                Of(step[1]).ClearFilters();
                return;
            case "function":
                Data(step[1]).Function = Summing(step[2]);
                return;
            case "format":
                Data(step[1]).NumberFormat = step[2];
                return;
            case "remove":
                Data(step[1]).Remove();
                return;
            case "sort":
                Of(step[1]).Sort(step[2] == "down" ? PivotSortOrder.Descending : PivotSortOrder.Ascending, step.Length > 3 ? Data(step[3]) : null);
                return;
            case "closed":
            case "open":
                Of(step[1]).Items.First(i => i.UniqueName == Member(step[1], step[2])).ShowDetail = step[0] == "open";
                return;
            case "closed-all":
            case "open-all":
                Of(step[1]).ShowDetail(step[0] == "open-all");
                return;
            case "show-as":
                {
                    // XlPivotFieldCalculation.
                    var kind = int.Parse(step[2], CultureInfo.InvariantCulture) switch
                    {
                        2 => PivotShowAs.Difference, 5 => PivotShowAs.RunningTotal, 7 => PivotShowAs.PercentOfColumn, 8 => PivotShowAs.PercentOfTotal, 10 => PivotShowAs.PercentOfParentRow,
                        15 => PivotShowAs.RankDescending, _ => throw new FormatException(step[2]),
                    };
                    if (step.Length > 4)
                        Data(step[1]).ShowToPrevious(kind, Of(step[3]));
                    else
                        Data(step[1]).Show(kind, step.Length > 3 ? Of(step[3]) : null);
                    return;
                }
            case "caption":
                if (step[1].StartsWith('['))
                    Data(step[1]).Caption = step.ElementAtOrDefault(2) ?? "";
                else
                    Of(step[1]).Caption = step.ElementAtOrDefault(2) ?? "";
                return;
            case "set":
                if (step[1] == "HasAutoFormat")
                    table.AutoFit = step[2] == "true";
                else if (step[1] == "DisplayEmptyRow")
                    table.ShowEmptyRows = step[2] == "true";
                else
                    throw new NotSupportedException(step[1]);
                return;
            case "refresh":
                table.Refresh();
                return;
            case "formulas":
                table.ConvertToFormulas(step.Length > 1 && step[1] == "filters");
                return;
            case "details":
                table.ShowDetails(step[1]);
                return;
            case "slicer":
                table.Sheet.AddSlicer(book.AddSlicerCache(table, step[1], step[2]), 300, 20, 144, 180, step[1], step[1], table.Meant(step[1]).Level);
                return;
            case "timeline":
                table.Sheet.AddTimeline(book.AddTimelineCache(table, step[1], step[2]), 300, 220, 262.5, 108, step[1], step[1]);
                return;
            case "slice":
                {
                    var filter = book.SlicerCaches.First(c => c.Name == step[1]);
                    filter.Choose(filter.Items.Where(i => step.Skip(3).Any(n => i.UniqueName == Member(step[2], n))));
                    return;
                }
            case "span":
                book.TimelineCaches.First(c => c.Name == step[1]).SetRange(DateTime.Parse(step[2], CultureInfo.InvariantCulture), DateTime.Parse(step[3], CultureInfo.InvariantCulture));
                return;
            case "mdx":
                book.ActiveSheet = book.AddSheet("Query", after: book.Sheets[^1]);
                book.ActiveSheet["A1"] = table.Mdx!;
                return;
            default:
                More(book, table, step);
                return;
        }
    }

    static PivotFunction Summing(string name) => name switch
    {
        "sum" => PivotFunction.Sum, "count" => PivotFunction.Count, "average" => PivotFunction.Average, "max" => PivotFunction.Max, "min" => PivotFunction.Min, "product" => PivotFunction.Product,
        "numbers" => PivotFunction.CountNumbers, "distinct" => PivotFunction.DistinctCount, "stddev" => PivotFunction.StdDev, "stddevp" => PivotFunction.StdDevP, "var" => PivotFunction.Var,
        "varp" => PivotFunction.VarP, _ => throw new FormatException(name),
    };

    /// <summary>The words of a step: "value sum Sales[Qty] 'Pieces of all'".</summary>
    static string[] Split(string step)
    {
        var words = new List<string>();
        var word = new StringBuilder();
        var (quoted, brackets) = (false, 0);
        foreach (var c in step)
        {
            if (c == '\'' && brackets == 0)
                quoted = !quoted;
            else if (c == ' ' && !quoted && brackets == 0)
            {
                if (word.Length > 0)
                    words.Add(word.ToString());
                word.Clear();
            }
            else
            {
                brackets += c == '[' ? 1 : c == ']' ? -1 : 0;
                word.Append(c);
            }
        }
        if (word.Length > 0)
            words.Add(word.ToString());
        return [.. words];
    }

    /// <summary>What MDX calls a column, a hierarchy or a measure: Products[Color] is [Products].[Color], as Dates[Calendar][Year] is [Dates].[Calendar], [Total] is [Measures].[Total].</summary>
    static string Unique(string name)
    {
        var (bracket, end) = (name.IndexOf('['), name.IndexOf(']') + 1);
        return bracket == 0 ? "[Measures]." + name : $"[{name[..bracket]}].{name[bracket..end]}";
    }

    /// <summary>A member of a column, [Products].[Color].&amp;[Red], or of a hierarchy's level, [Dates].[Calendar].[Year].&amp;[2023].</summary>
    static string Member(string name, string item) => (name.IndexOf(']') + 1 < name.Length ? Field(name) : Unique(name)) + "." + item;

    /// <summary>The field of a column, [Products].[Color].[Color], or of a hierarchy's level, [Dates].[Calendar].[Year].</summary>
    static string Field(string name)
    {
        var (bracket, end) = (name.IndexOf('['), name.IndexOf(']') + 1);
        return Unique(name) + "." + (end < name.Length ? name[end..] : name[bracket..]);
    }

    // ---------------------------------------------------------------- Excel

    public override bool Excel(dynamic app, dynamic book, dynamic sheet, MakeLine line) => OperatingSystem.IsWindows() && Ask((object)book, (object)sheet, line);

    [SupportedOSPlatform("windows")]
    static bool Ask(object book, object sheet, MakeLine line)
    {
        if (line.Op != "olap")
            return More(book, sheet, line);
        foreach (var word in line.Words)
            Step(book, sheet, Split(word), line);
        return true;
    }

    [SupportedOSPlatform("windows")]
    static void Step(object book, object sheet, string[] step, MakeLine line)
    {
        const int version = 8;
        var behind = Behind(sheet);
        if (behind == null && (int)Com.Get(Com.Get(sheet, "PivotTables"), "Count")! == 0)
        {
            var connection = Com.Get(Com.Get(book, "Connections"), "Item", "ThisWorkbookDataModel")!;
            var cache = Com.Call(Com.Get(book, "PivotCaches"), "Create", 2, connection, version);
            Com.Call(cache, "CreatePivotTable", Com.Get(sheet, "Range", "A3")!, "Pivot", true, version);
        }
        var table = behind ?? Com.Call(sheet, "PivotTables", 1)!;
        object Cube(string name) => Com.Get(Com.Get(table, "CubeFields"), "Item", Unique(name))!;
        object Of(string name) => Com.Call(table, "PivotFields", name.StartsWith('[') ? Unique(name) : Field(name))!;
        const int row = 1, column = 2, page = 3;
        switch (step[0])
        {
            case "row":
            case "column":
            case "page":
                foreach (var name in step.Skip(1))
                    Com.Set(Cube(name), "Orientation", step[0] == "row" ? row : step[0] == "column" ? column : page);
                return;
            case "off":
                Com.Set(Cube(step[1]), "Orientation", 0);
                return;
            case "place":
                Com.Set(Cube(step[1]), "Position", int.Parse(step[2], CultureInfo.InvariantCulture));
                return;
            case "value":
                if (step[1].StartsWith('['))
                    Com.Call(table, "AddDataField", step.Length > 2 ? [Cube(step[1]), step[2]] : [Cube(step[1])]);
                else
                {
                    var measure = Com.Call(Com.Get(table, "CubeFields"), "GetMeasure", step.Length > 3 ? [Unique(step[2]), Function(step[1]), step[3]] : [Unique(step[2]), Function(step[1])])!;
                    Com.Call(table, "AddDataField", measure);
                }
                return;
            case "values":
                Com.Set(Com.Get(table, "DataPivotField"), "Orientation", step[1] == "rows" ? row : column);
                return;
            case "layout":
                Com.Call(table, "RowAxisLayout", step[1] == "compact" ? 0 : step[1] == "tabular" ? 1 : 2);
                return;
            case "grand":
                Com.Set(table, step[1] == "rows" ? "RowGrand" : "ColumnGrand", step[2] == "on");
                return;
            case "subtotals":
                if (step[1] is "top" or "bottom")
                    Com.Call(table, "SubtotalLocation", step[1] == "top" ? 1 : 2);
                else
                {
                    var field = Of(step[1]);
                    Com.Busy(() => field.GetType().InvokeMember("Subtotals", BindingFlags.SetProperty, null, field, [1, step[2] == "on"]));
                }
                return;
            case "slicer":
            case "timeline":
                {
                    var filter = Com.Call(Com.Get(book, "SlicerCaches"), "Add2", table, Unique(step[1]), step[2], step[0] == "slicer" ? 1 : 2)!;
                    Com.Call(Com.Get(filter, "Slicers"), "Add", step[0] == "slicer"
                        ? [sheet, Field(step[1]), step[1], step[1], 20, 300, 144, 180] : [sheet, Type.Missing, step[1], step[1], 220, 300, 262.5, 108]);
                    return;
                }
            case "slice":
                Com.Set(Com.Get(Com.Get(book, "SlicerCaches"), "Item", step[1])!, "VisibleSlicerItemsList", step.Skip(3).Select(i => (object)Member(step[2], i)).ToArray());
                return;
            case "span":
                Com.Call(Com.Get(Com.Get(Com.Get(book, "SlicerCaches"), "Item", step[1])!, "TimelineState"), "SetFilterDateRange", DateTime.Parse(step[2], CultureInfo.InvariantCulture), DateTime.Parse(step[3], CultureInfo.InvariantCulture));
                return;
            case "show":
                Com.Set(Of(step[1]), "VisibleItemsList", step.Skip(2).Select(i => (object)Member(step[1], i)).ToArray());
                return;
            case "hide":
                Com.Set(Cube(step[1]), "IncludeNewItemsInFilter", true);
                Com.Set(Of(step[1]), "HiddenItemsList", step.Skip(2).Select(i => (object)Member(step[1], i)).ToArray());
                return;
            case "choose":
                Com.Set(Of(step[1]), "CurrentPageName", Member(step[1], step[2]));
                return;
            case "several":
                Com.Set(Cube(step[1]), "EnableMultiplePageItems", true);
                Com.Set(Of(step[1]), "VisibleItemsList", step.Skip(2).Select(i => (object)Member(step[1], i)).ToArray());
                return;
            case "top":
            case "bottom":
                // Items, percent, sum: xlTopCount … xlBottomSum.
                Com.Call(Com.Get(Of(step[1]), "PivotFilters"), "Add2", (step[0] == "top" ? 1 : 2) + (step.Length < 5 ? 0 : step[4] == "percent" ? 2 : 4), Cube(step[3]), int.Parse(step[2], CultureInfo.InvariantCulture));
                return;
            case "values-between":
                Com.Call(Com.Get(Of(step[1]), "PivotFilters"), "Add2", 13, Cube(step[2]), double.Parse(step[3], CultureInfo.InvariantCulture), double.Parse(step[4], CultureInfo.InvariantCulture));
                return;
            case "greater":
                Com.Call(Com.Get(Of(step[1]), "PivotFilters"), "Add2", 9, Cube(step[2]), double.Parse(step[3], CultureInfo.InvariantCulture));
                return;
            case "begins":
                Com.Call(Com.Get(Of(step[1]), "PivotFilters"), "Add2", 17, Type.Missing, step[2]);
                return;
            case "labels":
                Com.Call(Com.Get(Of(step[1]), "PivotFilters"), "Add2", step.Length > 4 ? [int.Parse(step[2], CultureInfo.InvariantCulture), Type.Missing, step[3], step[4]] : [int.Parse(step[2], CultureInfo.InvariantCulture), Type.Missing, step[3]]);
                return;
            case "period":
                Com.Call(Com.Get(Of(step[1]), "PivotFilters"), "Add2", int.Parse(step[2], CultureInfo.InvariantCulture));
                return;
            case "clear":
                Com.Call(Of(step[1]), "ClearAllFilters");
                return;
            case "function":
                Com.Set(Of(step[1]), "Function", Function(step[2]));
                return;
            case "format":
                Com.Set(Of(step[1]), "NumberFormat", step[2]);
                return;
            case "remove":
                Com.Set(Cube(step[1]), "Orientation", 0);
                return;
            case "sort":
                Com.Call(Of(step[1]), "AutoSort", step[2] == "down" ? 2 : 1, step.Length > 3 ? Unique(step[3]) : Field(step[1]));
                return;
            case "closed":
            case "open":
                Com.Set(Com.Call(Of(step[1]), "PivotItems", Member(step[1], step[2])), "DrilledDown", step[0] == "open");
                return;
            case "closed-all":
            case "open-all":
                Com.Set(Of(step[1]), "DrilledDown", step[0] == "open-all");
                return;
            case "show-as":
                Com.Set(Of(step[1]), "Calculation", int.Parse(step[2], CultureInfo.InvariantCulture));
                if (step.Length > 3)
                    Com.Set(Of(step[1]), "BaseField", Field(step[3]));
                if (step.Length > 4)
                    Com.Set(Of(step[1]), "BaseItem", step[4]);
                return;
            case "caption":
                Com.Set(Of(step[1]), "Caption", step.ElementAtOrDefault(2) ?? "");
                return;
            case "set":
                Com.Set(table, step[1], step[2] switch { "true" => true, "false" => false, var text when double.TryParse(text, CultureInfo.InvariantCulture, out var number) => number, var text => text });
                return;
            case "refresh":
                Com.Call(table, "RefreshTable");
                return;
            case "formulas":
                Com.Call(table, "ConvertToFormulas", step.Length > 1 && step[1] == "filters");
                return;
            case "details":
                Com.Set(Com.Get(sheet, "Range", step[1]), "ShowDetail", true);
                return;
            case "mdx":
                {
                    var sheets = Com.Get(book, "Worksheets");
                    var query = Com.Call(sheets, "Add", Type.Missing, Com.Get(sheets, "Item", (int)Com.Get(sheets, "Count")!)!);
                    Com.Set(query, "Name", "Query");
                    Com.Set(Com.Get(query, "Range", "A1"), "Value2", Com.Get(table, "MDX")!);
                    return;
                }
            default:
                More(book, sheet, table, step, line);
                return;
        }
    }

    static int Function(string name) => name switch
    {
        "sum" => -4157, "count" => -4112, "average" => -4106, "max" => -4136, "min" => -4139, "product" => -4149, "numbers" => -4112, "distinct" => 11,
        "stddev" => -4155, "stddevp" => -4156, "var" => -4164, "varp" => -4165, _ => throw new FormatException(name),
    };

    // ---------------------------------------------------------------- what a file says

    /// <summary>What names a user or a moment, or says no more than which program wrote the file.</summary>
    static readonly HashSet<string> Left = ["refreshedBy", "refreshedDate", "uid", "id", "createdVersion", "updatedVersion", "refreshedVersion", "minRefreshableVersion", "applyNumberFormats", "applyBorderFormats",
        "applyFontFormats", "applyPatternFormats", "applyAlignmentFormats", "applyWidthHeightFormats", "connectionId", "Ignorable", "cacheId", "pivotCacheId", "minimalRefreshVersion", "lastRefreshVersion", "chartFormat"];

    /// <summary>
    /// Whether a line says what is so in all tables: what the model has is told by the block whose table shows nothing; of the others only what a
    /// table uses of it. The hidden counts of rows stand in an order of Excel's own.
    /// </summary>
    static bool IsKnown(XElement element, bool all) => element.Name.LocalName switch
    {
        // Newer versions note that the source needs no cleaning.
        "ext" => (string?)element.Attribute("uri") == "{F4336242-56EE-4DD3-A5F7-E900642BF6E9}",
        "extLst" => element.Parent is { Name.LocalName: "cacheField" } field && IsUnnamed(field),
        "cacheHierarchy" when element.Parent?.Name.LocalName == "cacheHierarchies" => ((string?)element.Attribute("uniqueName"))?.StartsWith("[Measures].[__XL_Count ", StringComparison.Ordinal) == true || !all && !element.HasElements,
        "dimensions" or "measureGroups" or "maps" => !all,
        // Under which numbers Excel keeps the looks of a chart's series: more of them the more was changed.
        "chartFormats" => true,
        "pivotHierarchy" => !all && !element.HasElements && element.Attributes().All(a => a.Name.LocalName.StartsWith("drag", StringComparison.Ordinal)),
        _ => false,
    };

    /// <summary>
    /// Whether Excel leaves out the names of members in the cache: it does for a model of nothing but tables, and writes them for the shop (what of
    /// the shop is the reason is not known: neither its hierarchies, orders, formats, dates nor its hidden table). The engine writes them always.
    /// </summary>
    static bool IsUnnamed(XElement field) => ((string?)field.Attribute("name"))?.StartsWith("[Orders].", StringComparison.Ordinal) == true;

    public override IEnumerable<string> Facts(ZipArchive file)
    {
        if (file.GetEntry("xl/model/item.data") == null || !file.Entries.Any(e => e.FullName.StartsWith("xl/pivot", StringComparison.Ordinal)) && !Asks(file))
            yield break;
        var strings = MakeFacts.Xml(file, "xl/sharedStrings.xml")?.Elements().Select(e => string.Concat(e.Descendants().Where(t => t.Name.LocalName == "t").Select(t => t.Value))).ToList() ?? [];
        foreach (var entry in file.Entries.Where(e => e.FullName.StartsWith("xl/worksheets/sheet", StringComparison.Ordinal)).OrderBy(e => e.FullName, StringComparer.Ordinal))
        {
            foreach (var cell in MakeFacts.Xml(file, entry.FullName)!.Descendants().Where(e => e.Name.LocalName == "c"))
            {
                var (value, formula) = (cell.Elements().FirstOrDefault(e => e.Name.LocalName == "v")?.Value, cell.Elements().FirstOrDefault(e => e.Name.LocalName == "f")?.Value);
                // What cube functions show Excel had not asked for yet when it saved its files.
                if (formula?.StartsWith("CUBE", StringComparison.Ordinal) == true)
                {
                    yield return $"{entry.Name[..^4]} {(string?)cell.Attribute("r")} = {formula}";
                    continue;
                }
                if (value == null)
                    continue;
                var shown = (string?)cell.Attribute("t") switch
                {
                    "s" => $"\"{strings[int.Parse(value, CultureInfo.InvariantCulture)]}\"",
                    "str" => $"\"{value}\"",
                    "b" => value == "1" ? "TRUE" : "FALSE",
                    "e" => value,
                    _ => double.Parse(value, CultureInfo.InvariantCulture).ToString("G12", CultureInfo.InvariantCulture),
                };
                // Members chosen by hand are asked in the order they were chosen in as long as Excel has the table open, which no file says.
                shown = Regex.Replace(shown, @"\(\{([^{}()]*, [^{}()]*)\}\)", m => "({" + string.Join(", ", m.Groups[1].Value.Split(", ").Order(StringComparer.Ordinal)) + "})");
                yield return $"{entry.Name[..^4]} {(string?)cell.Attribute("r")} {shown}" + (formula != null ? $" = {formula}" : "");
            }
        }
        foreach (var entry in file.Entries.Where(e => (e.FullName.StartsWith("xl/pivot", StringComparison.Ordinal) || e.FullName.StartsWith("xl/slicerCaches", StringComparison.Ordinal) || e.FullName.StartsWith("xl/timelineCaches", StringComparison.Ordinal)) && !e.FullName.Contains("_rels")).OrderBy(e => e.FullName, StringComparer.Ordinal))
        {
            var root = MakeFacts.Xml(file, entry.FullName)!;
            foreach (var fact in Told(root, Numbered(file, entry), all: !root.Descendants().Any(e => e.Name.LocalName is "cacheField" or "pivotField")))
                yield return fact;
        }
    }

    /// <summary>Whether a sheet has cube functions, which stand where pivot tables stood.</summary>
    static bool Asks(ZipArchive file) => file.Entries.Where(e => e.FullName.StartsWith("xl/worksheets/sheet", StringComparison.Ordinal))
        .Any(e => MakeFacts.Xml(file, e.FullName)!.Descendants().Any(f => f.Name.LocalName == "f" && f.Value.StartsWith("CUBE", StringComparison.Ordinal)));

    /// <summary>Numbers of items without the places only their storage has: 2.2 for 2.2000000000000002.</summary>
    static string Written(XElement element, XAttribute attribute) => element.Name.LocalName == "n" && attribute.Name.LocalName == "v"
        ? double.Parse(attribute.Value, CultureInfo.InvariantCulture).ToString("R", CultureInfo.InvariantCulture) : attribute.Value;

    /// <summary>A line for each element, with its way down and its attributes.</summary>
    static IEnumerable<string> Told(XElement element, string way, bool all)
    {
        if (IsKnown(element, all))
            yield break;
        var attributes = element.Attributes().Where(a => !a.IsNamespaceDeclaration && !Left.Contains(a.Name.LocalName)).OrderBy(a => a.Name.LocalName, StringComparer.Ordinal).Select(a => $"{a.Name.LocalName}={Written(element, a).Replace("\n", "\\n")}");
        // The numbers a table without a sheet keeps are sums whose last places depend on the order of the summands.
        var said = element.Name.LocalName == "v" && double.TryParse(element.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? number.ToString("G12", CultureInfo.InvariantCulture) : element.Value;
        yield return way + string.Concat(attributes.Select(a => " " + a)) + (element.HasElements || said.Length == 0 ? "" : $" '{said.Replace("\n", "\\n")}'");
        var places = new Dictionary<string, int>();
        foreach (var child in element.Elements())
        {
            var name = child.Name.LocalName;
            if (IsKnown(child, all) && name == "ext")
                continue;
            places[name] = places.GetValueOrDefault(name) + 1;
            foreach (var fact in Told(child, $"{way}/{name}{(element.Elements(child.Name).Where(e => name != "ext" || !IsKnown(e, all)).Skip(1).Any() ? places[name].ToString(CultureInfo.InvariantCulture) : "")}", all))
                yield return fact;
        }
    }
}
