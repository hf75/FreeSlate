using System.Globalization;
using System.IO.Compression;
using System.Runtime.Versioning;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Pivot;
using FreeSlate.Xlsx.Styles;
using XlsxCheck.Excel;
using CellBorder = FreeSlate.Xlsx.Styles.CellBorder;

namespace XlsxCheck.Make;

/// <summary>
/// The words of the scripts about the rules of conditional formats one by one (34-rules), a workbook's own styles for tables and
/// pivot tables and the formats tables give new rows (35-table-styles), and how a file is shared (36-sharing).
/// </summary>
public sealed class OwnWords : MakeWords
{
    static readonly CultureInfo Invariant = CultureInfo.InvariantCulture;
    static readonly object Missing = Type.Missing;

    static int Whole(string text) => int.Parse(text, Invariant);

    // ---------------------------------------------------------------- the engine

    static ConditionalFormat Rule(Worksheet sheet, MakeLine line) => sheet.ConditionalRules.First(r => r.Priority == Whole(line[0]));

    static Table List(Workbook book, string name) => book.Tables[name] ?? throw new ArgumentException("no table " + name);

    static PivotTable Report(Workbook book, string name) => book.PivotTable(name) ?? throw new ArgumentException("no report " + name);

    static TableStyle Style(Workbook book, string name) => book.Styles.TableStyle(name) ?? throw new ArgumentException("no style " + name);

    static readonly Dictionary<string, int> Edges = new() { ["left"] = 7, ["top"] = 8, ["bottom"] = 9, ["right"] = 10, ["inside-v"] = 11, ["inside-h"] = 12 };

    /// <summary>The lines of a part: "left+right:thin:#FF0000;inside-h:medium:4".</summary>
    static IEnumerable<(string Side, string Style, string Color)> Lines(MakeLine line) => (line.Get("lines") ?? "").Split(';', StringSplitOptions.RemoveEmptyEntries)
        .Select(l => l.Split(':')).SelectMany(l => l[0].Split('+').Select(side => (side, l[1], l[2])));

    public override bool Engine(Workbook book, Worksheet sheet, MakeLine line)
    {
        switch (line.Op)
        {
            case "rule-move":
                sheet.MoveConditionalFormat(Rule(sheet, line), Whole(line[1]));
                return true;
            case "rule-last":
                sheet.MoveConditionalFormat(Rule(sheet, line), int.MaxValue);
                return true;
            case "rule-gone":
                sheet.RemoveConditionalFormat(Rule(sheet, line));
                return true;
            case "rule-cells":
                sheet.SetConditionalRanges(Rule(sheet, line), line[1]);
                return true;
            case "rule-look":
                {
                    var rule = Rule(sheet, line);
                    sheet.ReplaceConditionalFormat(rule, rule.Rule with { Look = MakeEngine.Look(line), StopIfTrue = line.Flag("stop") ?? rule.Rule.StopIfTrue });
                    return true;
                }
            case "own-list":
                sheet.AddTable(line[0], line[1]);
                return true;
            case "own-report":
                {
                    var table = sheet.AddPivotTable(line[2], line[1], line[0]);
                    table.AddRowField(line[3]);
                    table.AddDataField(line[4], PivotFunction.Sum, "Sum of " + line[4]);
                    return true;
                }
            case "own-style":
                {
                    var style = book.AddTableStyle(line[0], line.Get("from") is { } from ? Style(book, from) : null);
                    // One made by a program is offered for nothing until it says so.
                    if (line.Get("from") == null)
                        (style.ForTables, style.ForPivotTables) = (line.Flag("tables") ?? false, line.Flag("pivots") ?? false);
                    else
                        (style.ForTables, style.ForPivotTables) = (line.Flag("tables") ?? style.ForTables, line.Flag("pivots") ?? style.ForPivotTables);
                    return true;
                }
            case "own-part":
                {
                    var style = Style(book, line[0]);
                    var part = Enum.Parse<TableStylePart>(line[1]);
                    if (line.Flag("none") == true)
                        style.Format(part, null);
                    CellBorder? border = null;
                    foreach (var (side, kind, color) in Lines(line))
                    {
                        border ??= new CellBorder();
                        var edge = new BorderEdge(MakeEngine.LineStyle(kind), MakeEngine.Color(color));
                        border = side switch
                        {
                            "left" => border with { Left = edge }, "right" => border with { Right = edge }, "top" => border with { Top = edge }, "bottom" => border with { Bottom = edge },
                            "inside-v" => border with { Vertical = edge }, _ => border with { Horizontal = edge },
                        };
                    }
                    var look = MakeEngine.Look(new MakeLine().With(line, "bold", "italic", "strike", "underline", "color", "fill", "pattern", "ink", "font", "size"));
                    style.Format(part, look with { Border = border });
                    if (line.Get("stripe") is { } stripe)
                        style.SetStripeSize(part, Whole(stripe));
                    return true;
                }
            case "own-default":
                {
                    var name = line[0] == "none" ? null : line[0];
                    if (line.Flag("pivots") == true)
                        book.DefaultPivotStyle = name;
                    else
                        book.DefaultTableStyle = name;
                    return true;
                }
            case "own-gone":
                book.DeleteTableStyle(Style(book, line[0]));
                return true;
            case "own-table":
                {
                    var table = List(book, line[0]);
                    if (line.Get("style") is { } style)
                        table.StyleName = style == "none" ? null : style;
                    if (line.Flag("stripes") is { } stripes)
                        table.ShowRowStripes = stripes;
                    if (line.Flag("columns") is { } columns)
                        table.ShowColumnStripes = columns;
                    if (line.Flag("first") is { } first)
                        table.ShowFirstColumn = first;
                    if (line.Flag("last") is { } last)
                        table.ShowLastColumn = last;
                    if (line.Flag("totals") is { } totals)
                        table.ShowTotals = totals;
                    if (line.Flag("headers") is { } headers)
                        table.ShowHeaders = headers;
                    return true;
                }
            case "own-row":
                List(book, line[0]).AddRow(line.Words.Count > 1 ? Whole(line[1]) - 1 : null);
                return true;
            case "own-rows-gone":
                {
                    var table = List(book, line[0]);
                    while (!table.IsEmpty)
                        table.DeleteRow(0);
                    return true;
                }
            case "own-column":
                List(book, line[0]).AddColumn();
                return true;
            case "own-resize":
                List(book, line[0]).Resize(line[1]);
                return true;
            case "own-total":
                List(book, line[0]).Column(line[1]).TotalsFunction = Enum.Parse<TotalsFunction>(line[2], ignoreCase: true);
                return true;
            case "own-typed":
                sheet.Enter(line[0], line[1]);
                return true;
            case "own-pivot":
                Report(book, line[0]).StyleName = line.Get("style") is "none" ? null : line.Get("style");
                return true;
            case "share":
                if (line.Has("password"))
                    book.ReserveWriting(line.Get("password"), "someone");
                if (line.Flag("recommended") is { } recommended)
                    book.ReadOnlyRecommended = recommended;
                return true;
            case "final":
                book.IsFinal = line.Words.Count == 0 || line[0] != "no";
                return true;
        }
        return false;
    }

    // ---------------------------------------------------------------- Excel

    public override bool Excel(dynamic app, dynamic book, dynamic sheet, MakeLine line)
    {
        try
        {
            return OperatingSystem.IsWindows() && Asked(app, book, sheet, line);
        }
        catch (ArgumentException e) when (e.HResult == unchecked((int)0x80070057))
        {
            // A name or a size Excel refuses comes as an argument that is wrong.
            throw new System.Runtime.InteropServices.COMException(e.Message, e.HResult);
        }
    }

    [SupportedOSPlatform("windows")]
    static bool Asked(dynamic app, dynamic book, dynamic sheet, MakeLine line)
    {
        switch (line.Op)
        {
            case "rule-move":
                Condition(sheet, line).Priority = Whole(line[1]);
                return true;
            case "rule-last":
                Condition(sheet, line).SetLastPriority();
                return true;
            case "rule-gone":
                Condition(sheet, line).Delete();
                return true;
            case "rule-cells":
                {
                    dynamic? cells = null;
                    foreach (var area in line[1].Split(','))
                        cells = cells == null ? sheet.Range[area] : app.Union(cells, sheet.Range[area]);
                    Condition(sheet, line).ModifyAppliesToRange(cells);
                    return true;
                }
            case "rule-look":
                {
                    dynamic condition = Condition(sheet, line);
                    MakeExcel.Look(condition, line, condition: true);
                    if (line.Flag("stop") is { } stop)
                        condition.StopIfTrue = stop;
                    return true;
                }
            case "own-list":
                sheet.ListObjects.Add(1, sheet.Range[line[0]], Missing, 1).Name = line[1];
                return true;
            case "own-report":
                {
                    dynamic cache = book.PivotCaches().Create(1, line[1]);
                    dynamic table = cache.CreatePivotTable(sheet.Range[line[2]], line[0]);
                    table.PivotFields(line[3]).Orientation = 1;
                    table.AddDataField(table.PivotFields(line[4]), "Sum of " + line[4], -4157);
                    return true;
                }
            case "own-style":
                {
                    dynamic style = line.Get("from") is { } from ? book.TableStyles[from].Duplicate(line[0]) : book.TableStyles.Add(line[0]);
                    if (line.Flag("tables") is { } tables)
                        style.ShowAsAvailableTableStyle = tables;
                    if (line.Flag("pivots") is { } pivots)
                        style.ShowAsAvailablePivotTableStyle = pivots;
                    return true;
                }
            case "own-part":
                {
                    dynamic part = book.TableStyles[line[0]].TableStyleElements[(int)Enum.Parse<TableStylePart>(line[1])];
                    if (line.Flag("none") == true)
                        part.Clear();
                    // The fill comes first: given to a part that has none, it takes the font and the lines away that the part was given through the object model before.
                    foreach (var look in new[] { new MakeLine().With(line, "fill", "pattern", "ink"), new MakeLine().With(line, "bold", "italic", "strike", "underline", "color", "font", "size") })
                    {
                        if (look.Named.Count > 0)
                            MakeExcel.Look(part, look, condition: true);
                    }
                    foreach (var (side, kind, color) in Lines(line))
                    {
                        dynamic border = part.Borders[Edges[side]];
                        (border.LineStyle, border.Weight) = (MakeExcel.Lines[kind].Line, MakeExcel.Lines[kind].Weight);
                        MakeExcel.Color(border, color);
                    }
                    if (line.Get("stripe") is { } stripe)
                        part.StripeSize = Whole(stripe);
                    return true;
                }
            case "own-default":
                if (line.Flag("pivots") == true)
                    book.DefaultPivotTableStyle = line[0] == "none" ? "" : line[0];
                else
                    book.DefaultTableStyle = line[0] == "none" ? "" : line[0];
                return true;
            case "own-gone":
                book.TableStyles[line[0]].Delete();
                return true;
            case "own-table":
                {
                    dynamic table = Object(book, line[0]);
                    if (line.Get("style") is { } style)
                        table.TableStyle = style == "none" ? "" : style;
                    if (line.Flag("stripes") is { } stripes)
                        table.ShowTableStyleRowStripes = stripes;
                    if (line.Flag("columns") is { } columns)
                        table.ShowTableStyleColumnStripes = columns;
                    if (line.Flag("first") is { } first)
                        table.ShowTableStyleFirstColumn = first;
                    if (line.Flag("last") is { } last)
                        table.ShowTableStyleLastColumn = last;
                    if (line.Flag("totals") is { } totals)
                        table.ShowTotals = totals;
                    if (line.Flag("headers") is { } headers)
                        table.ShowHeaders = headers;
                    return true;
                }
            case "own-row":
                Object(book, line[0]).ListRows.Add(line.Words.Count > 1 ? (object)Whole(line[1]) : Missing);
                return true;
            case "own-rows-gone":
                Object(book, line[0]).DataBodyRange.Delete();
                return true;
            case "own-column":
                Object(book, line[0]).ListColumns.Add();
                return true;
            case "own-resize":
                Object(book, line[0]).Resize(sheet.Range[line[1]]);
                return true;
            case "own-total":
                Object(book, line[0]).ListColumns[line[1]].TotalsCalculation = line[2] switch { "sum" => 1, "average" => 2, "count" => 3, "countNums" => 4, "min" => 5, "max" => 6, _ => 0 };
                return true;
            case "own-typed":
                sheet.Range[line[0]].FormulaLocal = line[1];
                return true;
            case "own-pivot":
                foreach (dynamic one in book.Worksheets)
                {
                    for (var i = 1; i <= (int)one.PivotTables().Count; i++)
                    {
                        dynamic table = one.PivotTables(i);
                        if ((string)table.Name == line[0])
                            table.TableStyle2 = line.Get("style") is "none" ? "" : line.Get("style");
                    }
                }
                return true;
            case "share":
                // An empty password takes the one there is away when the file is saved, not as the property.
                if (line.Get("password") is "")
                    book.SaveAs(Filename: Path.Combine(Path.GetDirectoryName((string)book.FullName)!, "Shared.xlsx"), FileFormat: 51, WriteResPassword: "", AddToMru: false);
                else if (line.Get("password") is { } password)
                    book.WritePassword = password;
                if (line.Flag("recommended") is { } recommended)
                    book.ReadOnlyRecommended = recommended;
                return true;
            case "final":
                // Excel saves a workbook it marks as final, which one opened for reading alone does not let it.
                if ((bool)book.ReadOnly && !(bool)book.Final)
                    book.SaveAs(Filename: Path.Combine(Path.GetDirectoryName((string)book.FullName)!, "Final.xlsx"), FileFormat: 51, AddToMru: false);
                book.Final = line.Words.Count == 0 || line[0] != "no";
                return true;
        }
        return false;
    }

    static dynamic Object(dynamic book, string name)
    {
        foreach (dynamic sheet in book.Worksheets)
        {
            foreach (dynamic table in sheet.ListObjects)
            {
                if ((string)table.Name == name)
                    return table;
            }
        }
        throw new InvalidOperationException("no table " + name);
    }

    /// <summary>A rule by its number in the order they are looked at.</summary>
    static dynamic Condition(dynamic sheet, MakeLine line)
    {
        foreach (dynamic condition in sheet.Cells.FormatConditions)
        {
            if ((int)condition.Priority == Whole(line[0]))
                return condition;
        }
        throw new InvalidOperationException("no rule " + line[0]);
    }

    // ---------------------------------------------------------------- what the file says

    /// <summary>What a workbook with a sheet "Own", which only these scripts have, says of its styles for tables, of its tables and pivot tables, and of how it is shared.</summary>
    public override IEnumerable<string> Facts(ZipArchive file)
    {
        const string main = "xl/workbook.xml";
        var book = MakeFacts.Xml(file, main)!;
        var sheets = Named(book, "sheets").Elements().Select(e => (Name: (string?)e.Attribute("name") ?? "", Rel: e.Attributes().First(a => a.Name.LocalName == "id" && a.Name.Namespace != XNamespace.None).Value)).ToList();
        if (!sheets.Exists(s => s.Name == "Own"))
            yield break;
        if (Named(book, "fileSharing").FirstOrDefault() is { } sharing)
        {
            // The salt is by chance and the name the user's: that there are such, and which kind of hash, is what counts.
            yield return "sharing " + string.Join(' ', sharing.Attributes().Select(a => a.Name.LocalName is "hashValue" or "saltValue" or "userName" ? a.Name.LocalName : $"{a.Name.LocalName}={a.Value}").Order(StringComparer.Ordinal));
        }
        if (file.GetEntry("docProps/app.xml") != null && MakeFacts.Xml(file, "docProps/app.xml")!.Elements().FirstOrDefault(e => e.Name.LocalName == "DocSecurity")?.Value is { } security and not "0")
            yield return "security " + security;
        var root = MakeFacts.Xml(file, "xl/styles.xml")!;
        var formats = Named(root, "dxfs").Elements().ToList();
        string Format(XAttribute? number, bool column = false) => number != null && Whole(number.Value) is var id && id >= 0 && id < formats.Count ? MakeFacts.Canonical(Plain(formats[id], column)) : "?";
        if (Named(root, "tableStyles").FirstOrDefault() is { } styles)
        {
            // Excel writes the element into every file, the engine into those that say something in it.
            if ($"default styles {(string?)styles.Attribute("defaultTableStyle")} {(string?)styles.Attribute("defaultPivotStyle")}" is var usual && usual != "default styles TableStyleMedium2 PivotStyleLight16")
                yield return usual;
            foreach (var style in styles.Elements())
            {
                var name = $"own style {(string?)style.Attribute("name")}";
                yield return $"{name} pivot={(string?)style.Attribute("pivot") ?? "1"} table={(string?)style.Attribute("table") ?? "1"} count={(string?)style.Attribute("count")}";
                foreach (var part in style.Elements())
                    yield return $"{name} {(string?)part.Attribute("type")} size={(string?)part.Attribute("size") ?? "1"} {(part.Attribute("dxfId") is { } used ? Format(used) : "")}";
            }
        }
        // Excel's own styles have their names in the user's language in what a German Excel writes: their numbers name them.
        var numbers = Named(root, "cellStyles").Elements().Where(e => e.Attribute("builtinId") != null && e.Attribute("name") != null).GroupBy(e => e.Attribute("name")!.Value).ToDictionary(g => g.Key, g => $"[{g.First().Attribute("builtinId")!.Value}]", StringComparer.OrdinalIgnoreCase);
        var relations = MakeFacts.Relations(file, main);
        foreach (var sheet in sheets)
        {
            foreach (var relation in MakeFacts.Relations(file, relations[sheet.Rel].Target).Values.OrderBy(r => r.Target, StringComparer.Ordinal))
            {
                if (relation.Type.EndsWith("/table", StringComparison.Ordinal))
                {
                    var table = MakeFacts.Xml(file, relation.Target)!;
                    var name = $"list {(string?)table.Attribute("displayName")}";
                    yield return $"{name} {(string?)table.Attribute("ref")} headers={(string?)table.Attribute("headerRowCount") ?? "1"} totals={(string?)table.Attribute("totalsRowCount") ?? "0"} {string.Concat(Named(table, "tableStyleInfo").Select(e => MakeFacts.Canonical(e)))}";
                    if (!sheets.Exists(s => s.Name == "Looks"))
                        continue;
                    foreach (var (element, of) in new[] { (table, name) }.Concat(Named(table, "tableColumns").Elements().Select((e, i) => (e, $"{name} column {i + 1}"))))
                    {
                        foreach (var attribute in element.Attributes().Where(a => a.Name.LocalName.EndsWith("DxfId", StringComparison.Ordinal) || a.Name.LocalName.EndsWith("CellStyle", StringComparison.Ordinal)))
                            yield return $"{of} {attribute.Name.LocalName} {(attribute.Name.LocalName.EndsWith("DxfId", StringComparison.Ordinal) ? Format(attribute, column: true).Replace("<color theme=1/>", "", StringComparison.Ordinal) : numbers.GetValueOrDefault(attribute.Value) ?? attribute.Value)}";
                    }
                }
                else if (relation.Type.EndsWith("/pivotTable", StringComparison.Ordinal))
                {
                    var table = MakeFacts.Xml(file, relation.Target)!;
                    yield return $"report {(string?)table.Attribute("name")} {string.Concat(Named(table, "pivotTableStyleInfo").Select(e => MakeFacts.Canonical(e)))}";
                }
            }
        }
    }

    static IEnumerable<XElement> Named(XElement root, string name) => root.Elements().Where(e => e.Name.LocalName == name);

    /// <summary>A format without what says nothing: what is off, sides without a line, and the pattern of a plain fill, whose color is that of its ground.</summary>
    static XElement Plain(XElement format, bool column)
    {
        var plain = new XElement(format);
        foreach (var fill in plain.Descendants().Where(e => e.Name.LocalName == "patternFill" && (string?)e.Attribute("patternType") is null or "solid").ToList())
        {
            fill.SetAttributeValue("patternType", null);
            if (Named(fill, "bgColor").Any())
                Named(fill, "fgColor").Remove();
        }
        plain.Descendants().Where(e => e.Name.LocalName is "b" or "i" or "strike" or "condense" or "extend" or "outline" or "shadow" && (string?)e.Attribute("val") is "0" or "false").Remove();
        plain.Descendants().Where(e => e.Parent!.Name.LocalName == "border" && e.Attribute("style") == null).Remove();
        plain.Descendants().Attributes("outline").Remove();
        // Which font a workbook begins with says nothing here, and neither does the number a format of numbers gets.
        plain.Descendants().Where(e => e.Name.LocalName is "sz" or "name" or "family" or "scheme" or "charset" || e.Name.LocalName == "u" && (string?)e.Attribute("val") == "none" || e.Name.LocalName == "vertAlign" && (string?)e.Attribute("val") == "baseline").Remove();
        plain.Descendants().Attributes("numFmtId").Remove();
        // The line between the rows of a table's column is the one above and below each: Excel names it at one time and at another not.
        if (column)
        {
            foreach (var border in Named(plain, "border").ToList())
            {
                if (Named(border, "horizontal").FirstOrDefault() is { } inside && Named(border, "top").FirstOrDefault() is { } top && string.Concat(inside.Attributes()) + string.Concat(inside.Nodes()) == string.Concat(top.Attributes()) + string.Concat(top.Nodes()))
                    inside.Remove();
            }
        }
        plain.Elements().Where(e => e.Name.LocalName is "border" or "font" && !e.HasElements).Remove();
        return plain;
    }
}

static class MakeLines
{
    /// <summary>A line with some of another one's named words, to give them to what knows no others.</summary>
    public static MakeLine With(this MakeLine line, MakeLine from, params string[] keys)
    {
        (line.Number, line.Op) = (from.Number, from.Op);
        foreach (var key in keys)
        {
            if (from.Get(key) is { } value)
                line.Named[key] = value;
        }
        return line;
    }
}
