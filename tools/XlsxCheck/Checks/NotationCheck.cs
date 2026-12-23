using System.Globalization;
using System.Text.Json;
using System.Text.RegularExpressions;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formulas;
using XlsxCheck.Excel;

namespace XlsxCheck.Checks;

/// <summary>
/// Holds the engine against the way Excel reads and writes formulas that name cells by numbers (R1C1, in German Z1S1):
/// tests/corpus/xlsx/questions/r1c1, questions and answers on one line, columns separated by tabs (\t, \n and \\ in
/// them written out). `r1c1 ask` puts the questions to Excel anew, `r1c1 collect` chooses the formulas of formulas.tsv
/// from the recorded answers of all other questions. known.tsv names the questions the engine answers otherwise and why
/// that stays so: they are counted apart, and one that is answered as in Excel by now counts as a fault of the list.
/// </summary>
public sealed partial class NotationCheck : ICheckCommand
{
    public string Name => "r1c1";

    public string Help => "r1c1 [file…]               formulas, names and addresses with cells named by numbers against Excel's answers; r1c1 ask [file…] asks them, r1c1 collect chooses formulas";

    /// <summary>The sheets of the workbook the questions are asked in, the first the one with the values.</summary>
    internal static readonly string[] Sheets = ["Data", "Two", "My Sheet"];

    /// <summary>The sheets beside them for sheets.tsv, whose names read as something else, each with a number of its own in A1 and A2.</summary>
    internal static readonly string[] Named =
    [
        "2024", "2025", "R", "C", "RC", "R1", "C1", "R1C1", "R1x", "RCx", "Z", "S", "ZS", "Z1", "Z1S1", "Z1x", "TRUE", "WAHR", "1Two", "1.5", "1E5", "0x", "1", "5", "A1", "End",
    ];

    /// <summary>The members of a cell a line of typed.tsv and sheets.tsv tells, in this order; the cell's value follows.</summary>
    internal static readonly string[] Shown = ["Formula2", "Formula2Local", "Formula2R1C1", "Formula2R1C1Local"];

    /// <summary>The active cells from which a line of refers.tsv tells a name's formula, and the members of the name it tells for each.</summary>
    internal static readonly string[] Actives = ["D30", "F40", "A1"];
    internal static readonly string[] Referring = ["RefersTo", "RefersToLocal", "RefersToR1C1", "RefersToR1C1Local"];

    static string Folder => Path.Combine(Repo.Root, "tests", "corpus", "xlsx", "questions", "r1c1");

    public int Run(List<string> words, List<string> options)
    {
        var word = words.FirstOrDefault();
        if (word == "collect")
            return Collect(words.Count > 1 ? int.Parse(words[1], CultureInfo.InvariantCulture) : 6000);
        var files = words.Skip(word == "ask" ? 1 : 0).Select(w => File.Exists(w) ? w : Path.Combine(Folder, w + ".tsv")).ToList();
        var known = Path.Combine(Folder, "known.tsv");
        if (files.Count == 0)
            files = [.. Directory.GetFiles(Folder, "*.tsv").Where(f => f != known).Order(StringComparer.Ordinal)];
        if (word == "ask")
            return OperatingSystem.IsWindows() ? NotationTruth.Run(files) : 1;
        var results = new Dictionary<string, string>(StringComparer.Ordinal);
        var wrong = 0;
        var expected = File.Exists(known) ? File.ReadAllLines(known).Where(l => l.Length > 0 && l[0] != '#').ToHashSet(StringComparer.Ordinal) : [];
        foreach (var file in files)
        {
            var kind = Path.GetFileNameWithoutExtension(file);
            var lines = File.ReadAllLines(file).Where(l => l.Length > 0 && l[0] != '#').ToList();
            using var book = Book(MoreSheets(kind, lines));
            var otherwise = new List<string>();
            var apart = 0;
            foreach (var line in lines)
            {
                var parts = line.Split('\t').Select(Entries.Unescape).ToArray();
                string? fault;
                try
                {
                    fault = Fault(book, kind, parts);
                }
                catch (Exception e) when (e is not OutOfMemoryException)
                {
                    fault = $"failed: {e.GetType().Name}: {e.Message}";
                }
                var question = kind + "\t" + string.Join('\t', line.Split('\t').Take(Asked(kind)));
                if (expected.Contains(question))
                {
                    apart++;
                    if (fault == null)
                        otherwise.Add(question + " is as in Excel: known.tsv need not name it");
                }
                else if (fault != null)
                    otherwise.Add($"{string.Join(" | ", parts)}\n      {fault}");
            }
            foreach (var one in options.Contains("--verbose") ? otherwise : otherwise.Take(40))
                Console.WriteLine("  " + one);
            Console.WriteLine($"r1c1: {kind}: {lines.Count} questions, {lines.Count - apart - otherwise.Count} as Excel, {apart} known to differ, {otherwise.Count} otherwise");
            results[kind] = $"{(otherwise.Count == 0 ? "ok" : "otherwise")} {lines.Count - apart - otherwise.Count} of {lines.Count}";
            wrong += otherwise.Count;
        }
        Baseline.Update("r1c1", results);
        return wrong == 0 ? 0 : 1;
    }

    /// <summary>How many columns of a line are the question; Excel's answers follow.</summary>
    static int Asked(string kind) => kind switch { "names" => 1, "refers" or "formulas" => 2, "typed" or "sheets" or "fields" => 3, _ => 5 };

    /// <summary>The sheets a kind of questions needs beside the three of all.</summary>
    internal static IReadOnlyCollection<string> MoreSheets(string kind, IEnumerable<string> lines) => kind switch { "formulas" => SheetsOf(lines), "sheets" => Named, _ => [] };

    /// <summary>The workbook of the questions: values and a table on Data, the name Total, more sheets.</summary>
    internal static Workbook Book(IReadOnlyCollection<string> more)
    {
        var book = Workbook.Create([.. Sheets, .. more]);
        book.Culture = Culture.Get("de-DE");
        // Of the year the questions were asked in: a name given 1.5 is the first of May of it.
        book.Clock = () => new DateTime(2026, 12, 23);
        var data = book.Sheets[0];
        for (var r = 0; r < 5; r++)
        {
            for (var c = 0; c < 5; c++)
                data[r, c] = (r + 1) * (c + 1);
        }
        string[] headers = ["Item", "Qty", "Price", "Amount"];
        for (var c = 0; c < headers.Length; c++)
            data[9, 7 + c] = headers[c];
        for (var r = 10; r < 14; r++)
        {
            data[r, 7] = "x" + (r + 1).ToString(CultureInfo.InvariantCulture);
            for (var c = 8; c < 11; c++)
                data[r, c] = r + c + 2;
        }
        for (var i = 0; i < Named.Length; i++)
        {
            if (book.Sheet(Named[i]) is { } named)
                (named[0, 0], named[1, 0]) = (100 + i, 200 + i);
        }
        data.AddTable("H10:K14", "Sales");
        book.FillTableFormulas = false;
        book.Names.Set("Total", "=Data!$A$1:$A$5");
        return book;
    }

    static string? Fault(Workbook book, string kind, string[] line)
    {
        var data = book.Sheets[0];
        switch (kind)
        {
            case "typed" or "sheets" or "fields":
                {
                    var (at, wanted) = (CellRef.Parse(line[1]), line[3..]);
                    string[] got;
                    try
                    {
                        // Beside the table the cell becomes one of its own, as in Excel.
                        TableEditor.Type(data, at.Row, at.Column, line[2], () => Type(data, at, line[0], line[2]));
                        book.Calculate();
                        got = [.. Shown.Select(p => Showing(data, at, p)), Value(data[at])];
                        // What a formula that names its own cell comes to is no question of how it is written.
                        if (FormulaParser.TryParse(data.Formula(at.Row, at.Column) ?? "", at.Row, at.Column) is { } parsed
                            && new FreeSlate.Xlsx.Checking.CheckedFormula(parsed).References.Exists(r => r.Cells.Sheet == null && r.Cells.Resolve(at.Row, at.Column).Contains(at.Row, at.Column)))
                            got[^1] = wanted[^1];
                    }
                    catch (FormatException)
                    {
                        got = ["refused"];
                    }
                    data[at] = CellValue.Empty;
                    return Compare(wanted, got);
                }
            case "names":
                {
                    string got;
                    try
                    {
                        book.Names.Set(line[0], "=1");
                        book.Names.Remove(line[0]);
                        got = "taken";
                    }
                    catch (ArgumentException)
                    {
                        got = "refused";
                    }
                    return Compare(line[1..], [got]);
                }
            case "refers":
                {
                    string[] got;
                    try
                    {
                        // Code gives Excel a formula in A1 as it reads at the first cell, whatever the active one. The members
                        // of a name without "Local" read the letters for rows and columns of the user's language all the
                        // same (RefersToR1C1 = "=Z1S1" in a German Excel, where "=R1C1" is refused).
                        var name = book.Names.SetLocal("nn", line[1], data, default, null, line[0].Contains("R1C1", StringComparison.Ordinal) ? ReferenceStyle.R1C1 : ReferenceStyle.A1);
                        got = [.. Actives.SelectMany(a => Referring.Select(p => name.RefersToLocal(CellRef.Parse(a), p.Contains("R1C1", StringComparison.Ordinal) ? ReferenceStyle.R1C1 : ReferenceStyle.A1,
                            p.EndsWith("Local", StringComparison.Ordinal) ? null : Culture.EnUS)))];
                    }
                    catch (FormatException)
                    {
                        got = ["refused"];
                    }
                    book.Names.Remove("nn");
                    return Compare(line[2..], got);
                }
            case "addresses":
                {
                    var range = RangeRef.Parse(line[0]);
                    var style = Style(line[3]);
                    var from = line[4].Length > 0 ? CellRef.Parse(line[4]) : default;
                    string Address(Culture? culture) => range.Address(line[1] == "1", line[2] == "1", style, from, culture);
                    if (Compare(line[5..], [Address(null), Address(book.Culture)]) is { } fault)
                        return fault;
                    return RangeRef.TryParse(line[6], style, out var read, from, book.Culture) && (read == range || style == ReferenceStyle.A1 && range.IsWholeColumns && range.IsWholeRows)
                        ? null : $"read again {read}";
                }
            case "converted":
                {
                    string got;
                    try
                    {
                        got = data.ConvertFormula(line[0], Style(line[1]), Style(line[2]), CellRef.Parse(line[4]),
                            line[3] switch { "1" => (true, true), "2" => (true, false), "3" => (false, true), "4" => (false, false), _ => null });
                    }
                    catch (FormatException)
                    {
                        got = "refused";
                    }
                    // Excel names the workbook before a sheet, the engine leaves it out.
                    return Compare([line[5].Replace("[]", "")], [got]);
                }
            case "formulas":
                return Both(data, line);
            default:
                return "no questions of this kind";
        }
    }

    /// <summary>A formula of formulas.tsv in both notations and both languages, there and back.</summary>
    static string? Both(Worksheet data, string[] line)
    {
        var (at, a1, r1c1) = (CellRef.Parse(line[0]), line[1], line[2]);
        try
        {
            Type(data, at, "Formula2", a1);
        }
        catch (FormatException e)
        {
            return r1c1 == "refused" ? null : "refused: " + e.Message;
        }
        if (r1c1 == "refused")
            return "taken";
        var file = data.Formula(at.Row, at.Column);
        if (Compare(line[2..4], [Showing(data, at, "Formula2R1C1"), Showing(data, at, "Formula2R1C1Local")]) is { } fault)
            return fault;
        if (line.Length > 4)
        {
            // What Excel itself reads otherwise than it wrote it, or refuses: LET(r,…) names a row there.
            try
            {
                Type(data, at, "Formula2R1C1", r1c1);
                return Compare(line[4..], [Showing(data, at, "Formula2")]);
            }
            catch (FormatException)
            {
                data[at] = CellValue.Empty;
                return Compare(line[4..], ["refused"]);
            }
        }
        foreach (var (way, text) in new[] { ("Formula2R1C1", r1c1), ("Formula2R1C1Local", line[3]) })
        {
            // Excel refuses its own text in German where LET or LAMBDA name a value z or s (measured in typed.tsv).
            if (way.EndsWith("Local", StringComparison.Ordinal) && GermanLetters().IsMatch(text))
                continue;
            data[at] = CellValue.Empty;
            Type(data, at, way, text);
            if (data.Formula(at.Row, at.Column) is var again && again != file)
                return $"{way} read again: {again} for {file}";
        }
        var numbers = data.Formula(at.Row, at.Column, ReferenceStyle.R1C1)!;
        data[at] = CellValue.Empty;
        data.SetFormula(at.Row, at.Column, numbers, ReferenceStyle.R1C1);
        var written = data.Formula(at.Row, at.Column);
        data[at] = CellValue.Empty;
        return written == file ? null : $"the file's words by numbers {numbers} read again: {written} for {file}";
    }

    static ReferenceStyle Style(string text) => text == "R1C1" ? ReferenceStyle.R1C1 : ReferenceStyle.A1;

    /// <summary>Gives a cell a formula the way one of Excel's members does.</summary>
    static void Type(Worksheet sheet, CellRef at, string way, string text)
    {
        var style = way.Contains("R1C1", StringComparison.Ordinal) ? ReferenceStyle.R1C1 : ReferenceStyle.A1;
        var local = way.EndsWith("Local", StringComparison.Ordinal);
        if (way.StartsWith("Formula2", StringComparison.Ordinal))
            sheet.SetFormulaLocal(at.Row, at.Column, text, style, local ? null : Culture.EnUS);
        else if (local)
            sheet.SetFormula(at.Row, at.Column, sheet.FormulaFromLocal(text, at, null, style));
        else
            sheet.SetFormula(at.Row, at.Column, text, style);
    }

    static string Showing(Worksheet sheet, CellRef at, string member) =>
        sheet.FormulaLocal(at.Row, at.Column, member.Contains("R1C1", StringComparison.Ordinal) ? ReferenceStyle.R1C1 : ReferenceStyle.A1,
            member.EndsWith("Local", StringComparison.Ordinal) ? null : Culture.EnUS) ?? "";

    static string Value(CellValue value) => value.Kind switch
    {
        ValueKind.Number => value.Number.ToString("R", CultureInfo.InvariantCulture),
        ValueKind.Logical => value.Logical ? "TRUE" : "FALSE",
        ValueKind.Error => value.Error.Text(),
        ValueKind.Text => value.Text,
        _ => "",
    };

    static string? Compare(string[] wanted, string[] got) =>
        wanted.SequenceEqual(got) ? null : $"Excel  {string.Join(" | ", wanted)}\n      engine {string.Join(" | ", got)}";

    /// <summary>The sheets the formulas of formulas.tsv name besides those of every workbook of questions.</summary>
    internal static IReadOnlyCollection<string> SheetsOf(IEnumerable<string> lines)
    {
        var names = new SortedSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var line in lines.Where(l => l.Length > 0 && l[0] != '#'))
        {
            var parts = line.Split('\t');
            if (FormulaParser.TryParse(Entries.Unescape(parts[1]), 0, 0) is not { } parsed)
                continue;
            foreach (var sheet in Mentions.Of(parsed).Sheets)
            {
                names.Add(sheet.First ?? "");
                names.Add(sheet.Last ?? "");
            }
        }
        names.Remove("");
        names.ExceptWith(Sheets);
        return names;
    }

    /// <summary>
    /// Chooses formulas for formulas.tsv from what Excel showed for the questions of the other folders: those with
    /// references, one of each shape (numbers and texts aside), written for cells in the middle, at the first, at the
    /// last and beyond the first columns of a sheet, where references go around its edges.
    /// </summary>
    static int Collect(int most)
    {
        var shapes = new Dictionary<string, string>(StringComparer.Ordinal);
        var root = Path.GetDirectoryName(Folder)!;
        foreach (var file in Directory.GetFiles(root, "*.json", SearchOption.AllDirectories).Order(StringComparer.Ordinal))
        {
            // An answer a line; the first line and the files of other checks tell of the run.
            foreach (var line in File.ReadLines(file).Where(l => l.StartsWith("{\"q\":", StringComparison.Ordinal)))
            {
                using var answer = JsonDocument.Parse(line);
                if (!answer.RootElement.TryGetProperty("f", out var shown) || shown.GetString() is not { Length: > 1 and < 1000 } formula || formula[0] != '=')
                    continue;
                // Nothing that asks the network or another program, and no other workbook.
                if (Outside().IsMatch(formula) || FormulaParser.TryParse(formula, 0, 0) is not { } parsed)
                    continue;
                var mentions = Mentions.Of(parsed);
                if (!Referring(parsed.Root) || mentions.Tables || mentions.Sheets.Any(s => s.Book != null))
                    continue;
                shapes.TryAdd(Texts().Replace(Numbers().Replace(formula, "0"), "\"\""), formula);
            }
        }
        string[] cells = ["D30", "A1", "XFD1048576", "ZZ1001", "B2"];
        // All with signs of their own between the references, and of the plain ones as many as there is room for.
        var chosen = shapes.Values.Where(f => Signs().IsMatch(f)).ToList();
        var plain = shapes.Values.Where(f => !Signs().IsMatch(f)).ToList();
        var step = Math.Max(1, plain.Count / Math.Max(1.0, most - chosen.Count));
        for (var i = 0; (int)(i * step) < plain.Count && chosen.Count < most; i++)
            chosen.Add(plain[(int)(i * step)]);
        File.WriteAllText(Path.Combine(Folder, "formulas.tsv"), string.Concat(chosen.Select((f, i) => cells[i % cells.Length] + "\t" + Entries.Escape(f) + "\n")));
        Console.WriteLine($"r1c1: {chosen.Count} of {shapes.Count} shapes chosen");
        return 0;

        static bool Referring(Node node) => node is RefNode || Parts(node).Any(Referring);
    }

    static IEnumerable<Node> Parts(Node node) => node switch
    {
        BinaryNode binary => [binary.Left, binary.Right],
        UnaryNode unary => [unary.Operand],
        PostfixNode postfix => [postfix.Operand],
        ParenNode paren => [paren.Inner],
        FunctionNode function => function.Arguments,
        CallNode call => [call.Target, .. call.Arguments],
        _ => [],
    };

    [GeneratedRegex(@"\b(WEBSERVICE|FILTERXML|RTD|CUBE\w+|IMAGE|STOCKHISTORY|TRANSLATE|DETECTLANGUAGE|COPILOT|PY|CALL|REGISTER(\.ID)?|SQL\.REQUEST|EUROCONVERT)\s*\(", RegexOptions.IgnoreCase)]
    private static partial Regex Outside();

    /// <summary>Sheets, fixed cells, spills, whole columns and rows, names given by the formula, ranges between calls, areas and what two share.</summary>
    [GeneratedRegex(@"[!$#%^]|LET\(|LAMBDA\(|[(,][A-Z]+:[A-Z]+[,)]|[(,]\d+:\d+[,)]|\):|:[A-Z.]+\(|\(\(|[A-Z0-9] +[A-Z]|\)\(")]
    private static partial Regex Signs();

    [GeneratedRegex(@"(LET|LAMBDA)\([^()]*(?<=[(;\[])[ZS](?=[;\]])", RegexOptions.IgnoreCase)]
    private static partial Regex GermanLetters();

    [GeneratedRegex(@"\d+")]
    private static partial Regex Numbers();

    [GeneratedRegex("\"([^\"]|\"\")*\"")]
    private static partial Regex Texts();
}
