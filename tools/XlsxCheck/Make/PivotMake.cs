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
/// border-all B5:C7 thin                     Range.Borders as a whole gets a style
/// insert-rows 1:2                           rows inserted above these
/// pivot-done                                the data's sheet deleted: what cells look like is told of the table's sheet alone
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

    /// <summary>The first steps of a table: its data, and where it stands.</summary>
    static IEnumerable<PivotStep> Begin(MakeLine line)
    {
        using var source = PivotData.All[line[0]]();
        return [PivotScript.Step($"source Data!A1:{source.Sheets[0].UsedRange!.Value.Last}", line.Number), PivotScript.Step("place P!A3", line.Number)];
    }

    public override bool Engine(Workbook book, Worksheet sheet, MakeLine line)
    {
        var made = last is { } known && ReferenceEquals(known.Book, book);
        switch (line.Op)
        {
            case "pivot":
                if (!made)
                {
                    using var source = PivotData.All[line[0]]();
                    var from = source.Sheets[0];
                    var data = book.AddSheet(after: book.Sheets[^1]);
                    data.Name = "Data";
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
                sheet.InsertRows(RangeRef.Parse(line[0]).Row, RangeRef.Parse(line[0]).Rows);
                return true;
            case "pivot-format":
                {
                    var table = book.Sheet("P")!.PivotTables[0];
                    var mode = int.Parse(line[1], System.Globalization.CultureInfo.InvariantCulture);
                    table.Format(line[0], MakeEngine.Look(line), (PivotAreaCells)(mode & 255));
                    return true;
                }
            case "pivot-done":
                book.DeleteSheet(book.Sheet("Data")!);
                return true;
            default:
                return false;
        }
    }

    [SupportedOSPlatform("windows")]
    bool Ask(object app, object book, MakeLine line)
    {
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
                    Com.Call(Com.Get(Com.Get(from, "Worksheets"), "Item", 1), "Copy", Type.Missing, Com.Get(sheets, "Item", (int)Com.Get(sheets, "Count")!)!);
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
                Com.Call(Com.Get(Table("Range", line[0]), "EntireRow"), "Insert");
                return true;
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
            case "pivot-format":
                {
                    var table = Player(book, () => new PivotTruth.Player(book)).Table;
                    Com.Call(Com.Get(Com.Get(book, "Worksheets"), "Item", "P"), "Activate");
                    Com.Call(table, "PivotSelect", line[0], int.Parse(line[1], System.Globalization.CultureInfo.InvariantCulture), true);
                    MakeExcel.Look(Com.Get(app, "Selection")!, line);
                    return true;
                }
            case "pivot-done":
                Com.Call(Com.Get(Com.Get(book, "Worksheets"), "Item", "Data"), "Delete");
                return true;
            default:
                return false;
        }

        // Something of the sheet the tables stand on.
        object Table(string member, params object[] arguments) => Com.Get(Com.Get(Com.Get(book, "Worksheets"), "Item", "P"), member, arguments)!;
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
        var pivots = file.Entries.Any(e => e.FullName.StartsWith("xl/pivotTables/", StringComparison.Ordinal));
        List<XElement>? looks = null;
        Dictionary<string, string>? codes = null;
        var names = MakeFacts.Xml(file, main)!.Descendants().Where(e => e.Name.LocalName == "sheet")
            .ToDictionary(e => relations[(string)e.Attributes().First(a => a.Name.LocalName == "id" && a.Name.NamespaceName.Length > 0)].Target, e => (string)e.Attribute("name")!);
        foreach (var (part, sheet) in names)
        {
            foreach (var relation in MakeFacts.Relations(file, part).Values.Where(r => r.Type.EndsWith("/pivotTable", StringComparison.Ordinal)).OrderBy(r => r.Target, StringComparer.Ordinal))
            {
                if (looks == null || codes == null)
                {
                    var styles = MakeFacts.Xml(file, relations.Values.First(r => r.Type.EndsWith("/styles", StringComparison.Ordinal)).Target)!;
                    looks = [.. styles.Elements().Where(e => e.Name.LocalName == "dxfs").Elements()];
                    codes = styles.Elements().Where(e => e.Name.LocalName == "numFmts").Elements().ToDictionary(e => (string)e.Attribute("numFmtId")!, e => (string)e.Attribute("formatCode")!);
                }
                var root = MakeFacts.Xml(file, relation.Target)!;
                var name = $"{sheet}: pivot {(string?)root.Attribute("name")}";
                yield return $"{name} {Own(root)}";
                foreach (var element in root.Elements())
                {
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
            foreach (var relation in MakeFacts.Relations(file, part).Values.Where(r => pivots && r.Type.EndsWith("/table", StringComparison.Ordinal)).OrderBy(r => r.Target, StringComparer.Ordinal))
            {
                yield return $"{sheet}: table {MakeFacts.Canonical(MakeFacts.Xml(file, relation.Target)!)}";
                foreach (var row in Values(file, relations, MakeFacts.Xml(file, part)!))
                    yield return $"{sheet}: {row}";
            }
        }
    }

    /// <summary>The values of a sheet, a line for each row.</summary>
    static IEnumerable<string> Values(ZipArchive file, Dictionary<string, MakeFacts.Relation> relations, XElement sheet)
    {
        var texts = relations.Values.FirstOrDefault(r => r.Type.EndsWith("/sharedStrings", StringComparison.Ordinal)) is { } strings
            ? MakeFacts.Xml(file, strings.Target)!.Elements().Select(si => string.Concat(si.Descendants().Where(e => e.Name.LocalName == "t").Select(e => e.Value))).ToList() : [];
        foreach (var row in sheet.Descendants().Where(e => e.Name.LocalName == "row"))
        {
            var cells = row.Elements().Where(e => e.Name.LocalName == "c").Select(c =>
            {
                var value = c.Elements().FirstOrDefault(e => e.Name.LocalName == "v")?.Value ?? string.Concat(c.Descendants().Where(e => e.Name.LocalName == "t").Select(e => e.Value));
                return (string?)c.Attribute("t") is "s" ? $"\"{texts[int.Parse(value, System.Globalization.CultureInfo.InvariantCulture)]}\"" : (string?)c.Attribute("t") is "inlineStr" or "str" ? $"\"{value}\"" : value;
            });
            yield return $"values {(string?)row.Attribute("r")}: {string.Join(" | ", cells)}";
        }
    }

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
        foreach (var part in plain.Elements().Where(e => e.Name.LocalName is "font" or "border").ToList())
            part.ReplaceNodes(part.Elements().OrderBy(e => e.Name.LocalName, StringComparer.Ordinal).ToList());
        return "{" + string.Concat(plain.Elements().OrderBy(e => e.Name.LocalName, StringComparer.Ordinal).Select(e => MakeFacts.Canonical(e))) + "}";
    }

    // Numbers given anew with each saving, and what is so without them.
    static readonly HashSet<string> Usual =
    [
        "outline=0", "outlineData=0", "compact=1", "compactData=1", "useAutoFormatting=0", "dataOnRows=0", "rowGrandTotals=1", "colGrandTotals=1", "showDrill=1", "printDrill=0", "preserveFormatting=1", "multipleFieldFilters=1", "itemPrintTitles=0", "fieldPrintTitles=0",
    ];

    static string Own(XElement root) => string.Join(" ", root.Attributes().Where(a => !a.IsNamespaceDeclaration && a.Name.LocalName is not ("uid" or "Ignorable" or "cacheId" or "name" or "createdVersion" or "updatedVersion" or "minRefreshableVersion"))
        .Select(a => $"{a.Name.LocalName}={(a.Value is "true" ? "1" : a.Value is "false" ? "0" : a.Value)}").Where(t => !Usual.Contains(t)).Order(StringComparer.Ordinal));
}
