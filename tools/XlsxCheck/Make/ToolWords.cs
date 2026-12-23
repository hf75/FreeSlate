using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Xlsx;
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
        return Edited(book, sheet, line);
    }

    /// <summary>Edits, to see what follows them: insert-lines 1:2, delete-lines C:C, move-cells B2 D9, rename-sheet "New", copy-sheet Data, delete-sheet Data.</summary>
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
            case "rename-sheet":
                book.RenameSheet(sheet, line[0]);
                return true;
            case "copy-sheet":
                book.CopySheet(sheet, before: sheet);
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
            case "rename-sheet":
                sheet.Name = line[0];
                return true;
            case "copy-sheet":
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
        return EditedExcel(book, sheet, line);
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
        if (facts.Count > 0)
            facts.AddRange(Cells(file, sheets));
        return facts;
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
