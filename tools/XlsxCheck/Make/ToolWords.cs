using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Pivot;
using XlsxCheck.Excel;

namespace XlsxCheck.Make;

/// <summary>
/// The words of the scripts 30 to 33: scenarios, consolidating, custom views and XML maps. What the user of Excel is
/// called, and the day it was asked, are left out of what is kept.
/// </summary>
public sealed partial class ToolWords : MakeWords
{
    static readonly CultureInfo Invariant = CultureInfo.InvariantCulture;
    const int Automatic = -4105;

    /// <summary>A value as a script writes it: a text in quotes, a logical value, a number.</summary>
    static object Plain(MakeLine line, int word) =>
        line.Quoted.Contains(word) ? line[word] : line[word] is "TRUE" or "FALSE" ? line[word] == "TRUE" : double.TryParse(line[word], NumberStyles.Float, Invariant, out var number) ? number : line[word];

    static object[] Plain(MakeLine line, int from, int to) => [.. Enumerable.Range(from, Math.Max(0, to - from)).Select(i => Plain(line, i))];

    static CellValue Value(object plain) => plain switch { double number => number, bool logical => logical, _ => (string)plain };

    static List<RangeRef> Ranges(string text) => [.. text.Split(',').Select(a => RangeRef.Parse(a))];

    public override bool Engine(Workbook book, Worksheet sheet, MakeLine line)
    {
        Scenario Named() => sheet.Scenarios[line[0]] ?? throw new InvalidOperationException($"There is no scenario {line[0]}.");
        List<CellValue>? Values(int from) => line.Words.Count > from ? [.. Plain(line, from, line.Words.Count).Select(Value)] : null;
        const string user = "U";
        switch (line.Op)
        {
            // scenario Best B1:B2,D4 200 "5%" comment="…" locked=0 hidden=1: the cells take what they hold where no value is given.
            case "scenario":
                sheet.Scenarios.Add(line[0], line[1], Values(2), line.Get("comment"), line.Flag("locked"), line.Flag("hidden") ?? false, user);
                return true;
            case "scenario-change":
                Named().Change(line[1], Values(2), user);
                return true;
            case "scenario-show":
                Named().Show();
                book.Recalculate();
                return true;
            case "scenario-delete":
                Named().Delete();
                return true;
            case "scenario-merge":
                sheet.Scenarios.Merge(book.Sheet(line[0])!);
                return true;
            // scenario-summary B6:B7,D2
            case "scenario-summary":
                sheet.Scenarios.CreateSummary([.. line.Words.SelectMany(w => Ranges(w))]);
                return true;
        }
        return Edited(book, sheet, line) || Consolidated(book, sheet, line) || Viewed(book, sheet, line) || Mapped(book, sheet, line) || NamedViews(sheet, line);
    }

    /// <summary>
    /// rows A1 "Item" "Jan" / "Pens" 1 / "Ink" _ puts values in, row by row; consolidate A1 function=sum top=1 left=1
    /// links=1 "Q1!A1:D4" "Q2!A1:D5" puts ranges together.
    /// </summary>
    static bool Consolidated(Workbook book, Worksheet sheet, MakeLine line)
    {
        switch (line.Op)
        {
            case "rows":
                foreach (var (row, column, value) in Rows(line))
                {
                    if (value is string text && text.StartsWith('='))
                        sheet.SetFormula(row, column, text);
                    else
                        sheet.SetValue(row, column, value is "" ? CellValue.Empty : Value(value));
                }
                book.Recalculate();
                return true;
            case "consolidate":
                // Rows of links tell the workbook by its file, which the check calls so.
                book.FileName ??= "Book.xlsx";
                sheet.Consolidate(line[0], [.. line.Words.Skip(1)], FunctionOf(line), line.Flag("top") ?? false, line.Flag("left") ?? false, line.Flag("links") ?? false);
                book.Recalculate();
                return true;
        }
        return false;
    }

    /// <summary>
    /// custom-view "Name" print=0 rows=0 keeps what the sheets look like, show-view "Name" shows it, delete-view "Name"
    /// takes it away; filter A1:D20 2 a b lets rows through by a column's values, filter A1:D20 puts the arrows there
    /// alone, unfilter takes the filter away.
    /// </summary>
    static bool Viewed(Workbook book, Worksheet sheet, MakeLine line)
    {
        CustomView Named() => book.CustomViews[line[0]] ?? throw new InvalidOperationException($"There is no view {line[0]}.");
        switch (line.Op)
        {
            case "custom-view":
                book.CustomViews.Add(line[0], line.Flag("print") ?? true, line.Flag("rows") ?? true);
                return true;
            case "show-view":
                Named().Show();
                return true;
            case "delete-view":
                Named().Delete();
                return true;
            case "filter":
                if (line.Words.Count > 1)
                    sheet.AutoFilter(line[0], int.Parse(line[1], Invariant), ColumnFilter.Equal([.. line.Words.Skip(2)]));
                else
                    sheet.AutoFilter(line[0]);
                return true;
            case "unfilter":
                sheet.RemoveAutoFilter();
                return true;
        }
        return false;
    }

    static bool ViewedExcel(dynamic book, dynamic sheet, MakeLine line)
    {
        switch (line.Op)
        {
            case "custom-view":
                book.CustomViews.Add(line[0], line.Flag("print") ?? true, line.Flag("rows") ?? true);
                return true;
            case "show-view":
                book.CustomViews.Item(line[0]).Show();
                return true;
            case "delete-view":
                book.CustomViews.Item(line[0]).Delete();
                return true;
            case "filter":
                if (line.Words.Count > 1)
                    sheet.Range[line[0]].AutoFilter(int.Parse(line[1], Invariant), line.Words.Skip(2).Select(w => (object)w).ToArray(), 7);
                else
                    sheet.Range[line[0]].AutoFilter();
                return true;
            case "unfilter":
                sheet.AutoFilterMode = false;
                return true;
        }
        return false;
    }

    static IEnumerable<(int Row, int Column, object Value)> Rows(MakeLine line)
    {
        var start = RangeRef.Parse(line[0]);
        var (row, column) = (start.Row, start.Column);
        for (var i = 1; i < line.Words.Count; i++)
        {
            if (!line.Quoted.Contains(i) && line[i] == "/")
                (row, column) = (row + 1, start.Column);
            else if (!line.Quoted.Contains(i) && line[i] == "_")
                column++;
            else
                yield return (row, column++, Plain(line, i));
        }
    }

    /// <summary>The functions as files name them, with Excel's numbers for them.</summary>
    static readonly (string Name, PivotFunction Function, int Number)[] functions =
    [
        ("sum", PivotFunction.Sum, -4157), ("count", PivotFunction.Count, -4112), ("average", PivotFunction.Average, -4106), ("max", PivotFunction.Max, -4136),
        ("min", PivotFunction.Min, -4139), ("product", PivotFunction.Product, -4149), ("countNums", PivotFunction.CountNumbers, -4113), ("stdDev", PivotFunction.StdDev, -4155),
        ("stdDevp", PivotFunction.StdDevP, -4156), ("var", PivotFunction.Var, -4164), ("varp", PivotFunction.VarP, -4165),
    ];

    static PivotFunction FunctionOf(MakeLine line) => functions.First(f => f.Name == (line.Get("function") ?? "sum")).Function;

    /// <summary>A source as Excel's Consolidate takes it: in rows and columns by their numbers.</summary>
    static string Numbered(string source)
    {
        var at = source.LastIndexOf('!') + 1;
        if (!RangeRef.TryParse(source.AsSpan(at), out var range))
            return source;
        var cells = range.Rows == Grid.Rows ? $"C{range.Column + 1}:C{range.LastColumn + 1}" : range.IsSingleCell ? $"R{range.Row + 1}C{range.Column + 1}" : $"R{range.Row + 1}C{range.Column + 1}:R{range.LastRow + 1}C{range.LastColumn + 1}";
        return source[..at] + cells;
    }

    /// <summary>Edits, to see what follows them: insert-lines 1:2, delete-lines C:C, move-cells B2 D9, rename-sheet "New", sheet-copy Data, delete-sheet Data.</summary>
    static bool Edited(Workbook book, Worksheet sheet, MakeLine line)
    {
        switch (line.Op)
        {
            case "insert-lines" or "delete-lines":
                {
                    var (insert, area) = (line.Op[0] == 'i', RangeRef.Parse(line[0]));
                    if (char.IsDigit(line[0][0]))
                        (insert ? (Action<int, int>)sheet.InsertRows : sheet.DeleteRows)(area.Row, area.Rows);
                    else
                        (insert ? (Action<int, int>)sheet.InsertColumns : sheet.DeleteColumns)(area.Column, area.Columns);
                    return true;
                }
            case "move-cells":
                sheet.MoveCells(line[0], line.Words.Count > 2 ? book.Sheet(line[2])! : sheet, line[1]);
                return true;
            case "copy-cells":
                sheet.CopyCells(line[0], line[1]);
                return true;
            case "rename-sheet":
                book.RenameSheet(sheet, line[0]);
                return true;
            case "sheet-copy":
                // Excel shows a copy at once.
                book.CopySheet(sheet, before: sheet).Activate();
                return true;
            case "delete-sheet":
                book.DeleteSheet(book.Sheet(line[0])!);
                return true;
        }
        return false;
    }

    static bool EditedExcel(dynamic book, dynamic sheet, MakeLine line)
    {
        switch (line.Op)
        {
            case "insert-lines":
                sheet.Range[line[0]].Insert();
                return true;
            case "delete-lines":
                sheet.Range[line[0]].Delete();
                return true;
            case "move-cells":
                {
                    dynamic target = line.Words.Count > 2 ? book.Worksheets[line[2]] : sheet;
                    sheet.Range[line[0]].Cut(target.Range[line[1]]);
                    return true;
                }
            case "copy-cells":
                sheet.Range[line[0]].Copy(sheet.Range[line[1]]);
                return true;
            case "rename-sheet":
                sheet.Name = line[0];
                return true;
            case "sheet-copy":
                sheet.Copy(sheet);
                return true;
            case "delete-sheet":
                book.Worksheets[line[0]].Delete();
                return true;
        }
        return false;
    }

    public override bool Excel(dynamic app, dynamic book, dynamic sheet, MakeLine line)
    {
        dynamic Range(int word)
        {
            dynamic? all = null;
            foreach (var area in line[word].Split(','))
                all = all == null ? sheet.Range[area] : app.Union(all, sheet.Range[area]);
            return all!;
        }
        object Values(int from) => line.Words.Count > from ? Plain(line, from, line.Words.Count) : Type.Missing;
        void Calculated(Action step)
        {
            app.Calculation = Automatic;
            try { step(); }
            finally { app.Calculation = -4135; }
        }
        switch (line.Op)
        {
            case "scenario":
                sheet.Scenarios().Add(line[0], Range(1), Values(2), line.Get("comment") is { } comment ? comment : Type.Missing, line.Flag("locked") is { } locked ? locked : Type.Missing, line.Flag("hidden") is { } hidden ? hidden : Type.Missing);
                return true;
            case "scenario-change":
                sheet.Scenarios(line[0]).ChangeScenario(Range(1), Values(2));
                return true;
            case "scenario-show":
                Calculated(() => sheet.Scenarios(line[0]).Show());
                return true;
            case "scenario-delete":
                sheet.Scenarios(line[0]).Delete();
                return true;
            case "scenario-merge":
                sheet.Scenarios().Merge(book.Worksheets[line[0]]);
                return true;
            case "scenario-summary":
                Calculated(() =>
                {
                    if (line.Words.Count > 0)
                        sheet.Scenarios().CreateSummary(1, Range(0));
                    else
                        sheet.Scenarios().CreateSummary(1);
                });
                return true;
        }
        switch (line.Op)
        {
            case "rows":
                foreach (var (row, column, value) in Rows(line))
                {
                    if (value is string text && text.StartsWith('='))
                        sheet.Cells[row + 1, column + 1].Formula2 = text;
                    else
                        sheet.Cells[row + 1, column + 1].Value2 = value;
                }
                return true;
            case "consolidate":
                Calculated(() => ExcelSession.Call((object)Range(0), "Consolidate",
                    [("Sources", line.Words.Skip(1).Select(s => (object)Numbered(s)).ToArray()), ("Function", functions.First(f => f.Name == (line.Get("function") ?? "sum")).Number),
                     ("TopRow", line.Flag("top") ?? false), ("LeftColumn", line.Flag("left") ?? false), ("CreateLinks", line.Flag("links") ?? false)]));
                return true;
        }
        return EditedExcel(book, sheet, line) || ViewedExcel(book, sheet, line) || MappedExcel(book, sheet, line) || NamedViewsExcel(sheet, line);
    }

    // ---------------------------------------------------------------- what the files say

    [GeneratedRegex(@"\b\d{1,2}\.\d{1,2}\.20\d\d\b")]
    private static partial Regex Day();

    [GeneratedRegex("^(Erstellt|Modifiziert) von .*? am D$", RegexOptions.Multiline)]
    private static partial Regex Author();

    /// <summary>A note without the name of the user and the day.</summary>
    static string Blank(string text) => Author().Replace(Day().Replace(text, "D"), "$1 von U am D").Replace("\n", "\\n");

    static XElement? Part(ZipArchive file, string name)
    {
        if (file.GetEntry(name) is not { } entry)
            return null;
        using var stream = entry.Open();
        return XDocument.Load(stream).Root;
    }

    static IEnumerable<XElement> Children(XElement? parent, string name) => parent?.Elements().Where(e => e.Name.LocalName == name) ?? [];

    static string Decoded(string? text) => Regex.Replace(text ?? "", "_x([0-9A-Fa-f]{4})_", m => ((char)int.Parse(m.Groups[1].Value, NumberStyles.HexNumber, Invariant)).ToString());

    public override IEnumerable<string> Facts(ZipArchive file)
    {
        var book = Part(file, "xl/workbook.xml")!;
        var targets = Children(Part(file, "xl/_rels/workbook.xml.rels"), "Relationship").ToDictionary(r => (string)r.Attribute("Id")!, r => "xl/" + ((string)r.Attribute("Target")!).Replace("/xl/", ""));
        var sheets = Children(Children(book, "sheets").First(), "sheet")
            .Select(s => (Name: (string)s.Attribute("name")!, Root: Part(file, targets[(string)s.Attributes().First(a => a.Name.LocalName == "id")])!)).ToList();
        var facts = new List<string>();
        foreach (var (name, root) in sheets)
            facts.AddRange(Children(root, "scenarios").SelectMany(ScenarioFacts).Select(f => $"{name}: {f}"));
        if (facts.Count > 0 || sheets.Any(s => s.Root.Elements().Any(e => e.Name.LocalName is "dataConsolidate")) || file.GetEntry("xl/xmlMaps.xml") != null)
            facts.AddRange(Cells(file, sheets));
        var parts = Children(Children(book, "sheets").First(), "sheet").ToDictionary(s => (string)s.Attribute("name")!, s => targets[(string)s.Attributes().First(a => a.Name.LocalName == "id")]);
        facts.AddRange(XmlFacts(file, sheets, parts));
        facts.AddRange(NamedViewFacts(file, parts));
        facts.AddRange(ViewFacts(book, sheets));
        return facts;
    }

    /// <summary>
    /// The custom views under their names: what the workbook, its hidden names and each sheet hold of them. Whether page
    /// breaks are shown is no setting of a sheet in a file, so it is left out.
    /// </summary>
    static IEnumerable<string> ViewFacts(XElement book, List<(string Name, XElement Root)> sheets)
    {
        var names = new Dictionary<string, string>();
        var numbers = Children(Children(book, "sheets").First(), "sheet").ToDictionary(s => (string)s.Attribute("sheetId")!, s => (string)s.Attribute("name")!);
        foreach (var view in Children(book, "customWorkbookViews").Elements())
        {
            var name = Decoded((string?)view.Attribute("name"));
            names[(string)view.Attribute("guid")!] = name;
            var says = new[] { "includePrintSettings", "includeHiddenRowCol", "showHorizontalScroll", "showVerticalScroll", "showSheetTabs", "tabRatio" }.Where(a => view.Attribute(a) != null).Select(a => $" {a}={(string?)view.Attribute(a)}");
            yield return $"custom view '{name}'{string.Concat(says)} front={numbers.GetValueOrDefault((string)view.Attribute("activeSheetId")!, "(gone)")}";
        }
        var order = names.Keys.ToList();
        foreach (var name in Children(book, "definedNames").Elements().Where(n => ((string)n.Attribute("name")!).Contains("_.wvu.", StringComparison.Ordinal)))
        {
            var text = (string)name.Attribute("name")!;
            var view = names.FirstOrDefault(n => text.StartsWith("Z_" + n.Key.Trim('{', '}').Replace('-', '_') + "_", StringComparison.OrdinalIgnoreCase)).Value ?? "(gone)";
            yield return $"custom view '{view}' {text[text.IndexOf("wvu.", StringComparison.Ordinal)..]} of {(string?)name.Attribute("localSheetId")}{((string?)name.Attribute("hidden") is "1" ? "" : " not hidden")}: {name.Value}";
        }
        foreach (var (sheet, root) in sheets)
        {
            foreach (var view in Children(root, "customSheetViews").Elements())
            {
                var copy = new XElement(view);
                copy.SetAttributeValue("showPageBreaks", null);
                copy.SetAttributeValue("guid", null);
                yield return $"{sheet}: custom view '{names.GetValueOrDefault((string)view.Attribute("guid")!, "(gone)")}' {MakeFacts.Canonical(copy)}";
            }
        }
    }

    static IEnumerable<string> ScenarioFacts(XElement all)
    {
        yield return "scenarios" + string.Concat(new[] { "current", "show", "sqref" }.Select(a => (string?)all.Attribute(a) is { } value ? $" {a}={value}" : ""));
        foreach (var scenario in all.Elements())
        {
            var inputs = Children(scenario, "inputCells").Select(i => $"{(string?)i.Attribute("r")}='{Decoded((string?)i.Attribute("val"))}'{((string?)i.Attribute("numFmtId") is { } id ? $" ({id})" : "")}{((string?)i.Attribute("deleted") is "1" ? " deleted" : "")}");
            yield return $"scenario '{Blank(Decoded((string?)scenario.Attribute("name")))}'{((string?)scenario.Attribute("locked") is "1" ? " locked" : "")}{((string?)scenario.Attribute("hidden") is "1" ? " hidden" : "")}"
                         + $" count={(string?)scenario.Attribute("count")} comment='{Blank(Decoded((string?)scenario.Attribute("comment")))}': {string.Join(", ", inputs)}";
        }
    }

    /// <summary>What the cells of all sheets hold: values and formulas.</summary>
    static IEnumerable<string> Cells(ZipArchive file, List<(string Name, XElement Root)> sheets)
    {
        var texts = Children(Part(file, "xl/sharedStrings.xml"), "si").Select(s => string.Concat(s.Descendants().Where(t => t.Name.LocalName == "t" && t.Parent!.Name.LocalName != "rPh").Select(t => t.Value))).ToList();
        foreach (var (name, root) in sheets)
        {
            foreach (var cell in root.Elements().Where(e => e.Name.LocalName == "sheetData").Elements().Elements())
            {
                var formula = Children(cell, "f").FirstOrDefault();
                var raw = Children(cell, "v").FirstOrDefault()?.Value;
                var text = (string?)cell.Attribute("t") switch
                {
                    "s" => $"'{Blank(Decoded(texts[int.Parse(raw!, Invariant)]))}'",
                    "str" => $"'{Blank(Decoded(raw))}'",
                    "inlineStr" => $"'{Blank(Decoded(string.Concat(cell.Descendants().Where(t => t.Name.LocalName == "t").Select(t => t.Value))))}'",
                    "b" => raw == "1" ? "TRUE" : "FALSE",
                    "e" => raw,
                    _ => raw == null ? null : double.Parse(raw, Invariant).ToString("G12", Invariant),
                };
                if (formula != null)
                    yield return $"{name}: value {(string?)cell.Attribute("r")} ={formula.Value} -> {text}";
                else if (text != null)
                    yield return $"{name}: value {(string?)cell.Attribute("r")} {text}";
            }
        }
    }
}
