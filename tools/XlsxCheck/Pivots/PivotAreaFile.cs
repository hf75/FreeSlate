using System.Security.Cryptography;
using System.Text;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Pivot;
using XlsxCheck.Checks;

namespace XlsxCheck.Pivots;

/// <summary>
/// Questions about the parts of a pivot table (tests/corpus/xlsx/questions/pivot/areas): a file makes one table in the
/// words of the other scripts (<see cref="PivotScript"/>), placed at P!…, and asks line by line, each time of a copy of the
/// table on a sheet of its own:
/// <code>
/// area dataOnly=0 labelOnly=1 0:1,2      which cells a format of the table with this area gets when the table is laid out:
///                                        the attributes of pivotArea, then its references: a field (-2 the values), its
///                                        items (* for none named) and, in parentheses, the reference's attributes:
///                                        0(defaultSubtotal):1
/// blank 0:1                              which cells an area takes the format of that blanks them, after a fill of the whole table
/// cells B5:C7                            which areas Excel makes of cells that are filled
/// pick "Region[All]" 1                   what PivotSelect selects by a name and a mode, and the areas of a fill given to it
/// </code>
/// </summary>
sealed class PivotAreaFile
{
    public required string Name { get; init; }
    public required string Path { get; init; }
    public required PivotScript Script { get; init; }
    public List<PivotStep> Steps { get; } = [];
    public List<PivotStep> Questions { get; } = [];

    public static string Folder => System.IO.Path.Combine(PivotScript.Folder, "areas");

    /// <summary>The fill the questions are asked with, as a differential format has it.</summary>
    public const string Fill = "<fill><patternFill><bgColor rgb=\"FFFFFF00\"/></patternFill></fill>";

    public string Hash => Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(Script.Text)))[..16];

    public static List<PivotAreaFile> All(IEnumerable<string> filters)
    {
        var wanted = filters.ToList();
        return !Directory.Exists(Folder) ? [] : Directory.GetFiles(Folder, "*.txt").Order(StringComparer.Ordinal)
            .Where(f => wanted.Count == 0 || wanted.Any(w => System.IO.Path.GetFileName(f).Contains(w, StringComparison.OrdinalIgnoreCase))).Select(Read).ToList();
    }

    static PivotAreaFile Read(string path)
    {
        var script = PivotScript.Read(path);
        var file = new PivotAreaFile { Name = script.Name, Path = path, Script = script };
        foreach (var step in script.Steps)
            (step.Verb is "area" or "blank" or "cells" or "pick" ? file.Questions : file.Steps).Add(step);
        return file;
    }

    /// <summary>The table made by the engine, and a sheet Q1, Q2 … with a copy of it for each question.</summary>
    public (Workbook Book, List<PivotTable> Tables) Make()
    {
        var book = PivotData.All[Script.Data]();
        book.Culture = Culture.DeDE;
        var player = new PivotCheck.ApiPlayer(book);
        foreach (var step in Steps)
            player.Do(step);
        var sheet = book.Sheet("P")!;
        var tables = new List<PivotTable>();
        for (var i = 1; i <= Questions.Count; i++)
        {
            var copy = book.CopySheet(sheet, after: book.Sheets[^1]);
            copy.Name = "Q" + i.ToString(System.Globalization.CultureInfo.InvariantCulture);
            tables.Add(copy.PivotTables[0]);
        }
        return (book, tables);
    }

    /// <summary>Gives a table the one format of a question: its fill for the area; before one that blanks cells a fill for all of them.</summary>
    public static void Give(PivotTable table, PivotStep question)
    {
        var x = table.Root.Name.Namespace;
        XElement Filled(params string[] area) => new(x + "format", new XAttribute("dxfId", table.Workbook.Styles.AddDifferentialFormat(Fill)), Area(area, x));
        List<XElement> formats = question.Verb == "blank" ? [Filled("type=all", "dataOnly=0", "outline=0"), new XElement(x + "format", new XAttribute("action", "blank"), Area(question.Args, x))] : [Filled(question.Args)];
        PivotMarkup.Replace(table.Root, "formats", new XElement(x + "formats", new XAttribute("count", formats.Count), formats), PivotMarkup.TableOrder);
        table.Write();
    }

    /// <summary>An area written in a question's words.</summary>
    public static XElement Area(IReadOnlyList<string> words, XNamespace x)
    {
        var area = new XElement(x + "pivotArea");
        XElement? references = null;
        foreach (var word in words)
        {
            var colon = word.IndexOf(':');
            if (colon < 0 || word.IndexOf('=') is var equals && equals >= 0 && equals < colon && !word.Contains('('))
            {
                var cut = word.IndexOf('=');
                area.SetAttributeValue(word[..cut], word[(cut + 1)..]);
                continue;
            }
            if (references == null)
                area.Add(references = new XElement(x + "references"));
            var open = word.IndexOf('(');
            var close = word.IndexOf(')');
            if (open > colon)
                open = -1;
            if (open >= 0)
                colon = word.IndexOf(':', close);
            var field = int.Parse(open < 0 ? word[..colon] : word[..open], System.Globalization.CultureInfo.InvariantCulture);
            var items = word[(colon + 1)..] == "*" ? [] : word[(colon + 1)..].Split(',');
            var reference = new XElement(x + "reference", new XAttribute("field", unchecked((uint)field)), new XAttribute("count", items.Length));
            foreach (var flag in open < 0 ? [] : word[(open + 1)..close].Split(','))
                reference.SetAttributeValue(flag.Split('=')[0], flag.Contains('=') ? flag.Split('=')[1] : "1");
            foreach (var item in items)
                reference.Add(new XElement(x + "x", new XAttribute("v", item)));
            references.Add(reference);
        }
        references?.SetAttributeValue("count", references.Elements().Count());
        return area;
    }

    /// <summary>An area of a file in the words questions write it in.</summary>
    public static string Text(XElement area)
    {
        var words = area.Attributes().Where(a => !a.IsNamespaceDeclaration && a.Name.Namespace == XNamespace.None).Select(a => $"{a.Name.LocalName}={a.Value}").ToList();
        foreach (var reference in area.Descendants().Where(e => e.Name.LocalName == "reference"))
        {
            var field = (string?)reference.Attribute("field") ?? "";
            var flags = reference.Attributes().Where(a => a.Name.LocalName is not ("field" or "count") && a.Name.Namespace == XNamespace.None)
                .Select(a => a.Value == "1" ? a.Name.LocalName : $"{a.Name.LocalName}={a.Value}").ToList();
            var items = reference.Elements().Where(e => e.Name.LocalName == "x").Select(e => (string?)e.Attribute("v") ?? "0").ToList();
            words.Add($"{(field == "4294967294" ? "-2" : field)}{(flags.Count > 0 ? $"({string.Join(",", flags)})" : "")}:{(items.Count > 0 ? string.Join(",", items) : "*")}");
        }
        return string.Join(" ", words);
    }

    /// <summary>The formats of a table's definition, each by its area (one that blanks cells by its action before it).</summary>
    public static List<string> Formats(XElement definition) =>
        definition.Elements().Where(e => e.Name.LocalName == "formats").Elements()
            .Select(f => ((string?)f.Attribute("action") is { } action and not "formatting" ? action + " " : "") + Text(f.Elements().First(e => e.Name.LocalName == "pivotArea"))).ToList();

    /// <summary>The cells of a sheet that show the questions' fill, as ranges from the top on.</summary>
    public static string Filled(Worksheet sheet, RangeRef within)
    {
        var ranges = new List<(int Row, int Column, int LastRow, int LastColumn)>();
        for (var r = within.Row; r <= within.LastRow; r++)
        {
            for (var c = within.Column; c <= within.LastColumn; c++)
            {
                if (!Yellow(sheet, r, c))
                    continue;
                var from = c;
                while (c < within.LastColumn && Yellow(sheet, r, c + 1))
                    c++;
                var above = ranges.FindIndex(x => x.LastRow == r - 1 && x.Column == from && x.LastColumn == c);
                if (above >= 0)
                    ranges[above] = ranges[above] with { LastRow = r };
                else
                    ranges.Add((r, from, r, c));
            }
        }
        return ranges.Count == 0 ? "none" : string.Join(",", ranges.Select(x => new RangeRef(x.Row, x.Column, x.LastRow, x.LastColumn).ToString()));

        static bool Yellow(Worksheet sheet, int row, int column) =>
            sheet.Style(row, column).Fill is { Pattern: FreeSlate.Xlsx.Styles.FillPattern.Solid } fill && (fill.Foreground?.Argb & 0xFFFFFF) == 0xFFFF00;
    }

    // ---------------------------------------------------------------- answers

    string AnswerPath => System.IO.Path.ChangeExtension(Path, ".answers");

    public bool Answered => File.Exists(AnswerPath) && File.ReadLines(AnswerPath).Skip(1).FirstOrDefault() == "# " + Hash;

    /// <summary>Excel's answers, a list of lines for each question in their order; null where the file was asked in other words or never.</summary>
    public List<List<string>>? Answers()
    {
        if (!Answered)
            return null;
        var all = new List<List<string>>();
        foreach (var line in File.ReadLines(AnswerPath).Skip(2))
        {
            if (line.StartsWith("== ", StringComparison.Ordinal))
                all.Add([]);
            else
                all[^1].Add(line);
        }
        return all;
    }

    public void Save(List<List<string>> answers, string version)
    {
        using var writer = new StreamWriter(AnswerPath, false, new UTF8Encoding(false)) { NewLine = "\n" };
        writer.WriteLine("# " + version);
        writer.WriteLine("# " + Hash);
        for (var i = 0; i < Questions.Count; i++)
        {
            writer.WriteLine("== " + Questions[i].Text);
            foreach (var line in answers[i])
                writer.WriteLine(line);
        }
    }
}
