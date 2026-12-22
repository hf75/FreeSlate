using FreeSlate;
using FreeSlate.Xlsx;
using XlsxCheck.Edits;

namespace XlsxCheck.Checks;

/// <summary>
/// Holds the engine against what Excel changed when it edited workbooks (tests/corpus/xlsx/questions/edits.tsv, made
/// by `XlsxCheck edits`): each edit is made with the engine on a fresh copy of the workbook; the formulas that changed,
/// the values of the cells a range edit wrote and the lists of facts of the saved result (see <see cref="Facts"/>)
/// have to be Excel's, and where Excel refused an edit the engine has to refuse it. With --open Excel opens the
/// engine's results, which it has to take without repairing them, and reads the formulas Excel changed from them.
/// </summary>
public static partial class EditedCheck
{
    [System.Text.RegularExpressions.GeneratedRegex(@"[A-Za-z_\\][A-Za-z0-9_.]*\[@")]
    private static partial System.Text.RegularExpressions.Regex OwnRow();

    [System.Text.RegularExpressions.GeneratedRegex(@"(?<=[(,])[A-Za-z_\\][A-Za-z0-9_.]*(?=\[[^#@])")]
    private static partial System.Text.RegularExpressions.Regex OwnTable();

    [System.Text.RegularExpressions.GeneratedRegex(@"(?<![A-Za-z0-9_.$])(\$?[A-Z]{1,3})\$?1:(\$?[A-Z]{1,3})\$?1048576(?![0-9])")]
    private static partial System.Text.RegularExpressions.Regex WholeColumns();

    [System.Text.RegularExpressions.GeneratedRegex(@"(?<![A-Za-z0-9_.$])\$?A(\$?)([0-9]+):\$?XFD(\$?)([0-9]+)(?![0-9])")]
    private static partial System.Text.RegularExpressions.Regex WholeRows();

    [System.Text.RegularExpressions.GeneratedRegex(@"'([^':!]+):([^':!]+)'!")]
    private static partial System.Text.RegularExpressions.Regex QuotedSpan();

    [System.Text.RegularExpressions.GeneratedRegex(@"(?<=^|[^A-Za-z0-9_.\]\x27])\[[0-9]+\](?=[A-Za-z_\x27])")]
    private static partial System.Text.RegularExpressions.Regex BookNumber();

    [System.Text.RegularExpressions.GeneratedRegex(@"'\[[^\]']+\]((?:[^']|'')+)'!")]
    private static partial System.Text.RegularExpressions.Regex QuotedBook();

    /// <summary>The workbook itself before a name of it: [0]! as files write it, 'Book.xlsx'! as Excel shows it.</summary>
    [System.Text.RegularExpressions.GeneratedRegex(@"(?<=^|[^A-Za-z0-9_.\]\x27])(?:\[0\]|\x27[^\x27\[\]!]+\.xl[a-z]{1,2}\x27)!", System.Text.RegularExpressions.RegexOptions.IgnoreCase)]
    private static partial System.Text.RegularExpressions.Regex OwnBook();

    /// <summary>A column of the formula's own row as files write it, [[#This Row],[Amount]].</summary>
    [System.Text.RegularExpressions.GeneratedRegex(@"\[\[#This Row\],\[((?:[^\[\]\x27]|\x27.)*)\]\]", System.Text.RegularExpressions.RegexOptions.IgnoreCase)]
    private static partial System.Text.RegularExpressions.Regex ThisRow();

    /// <summary>A column of the formula's own row as Excel shows it where it needs no brackets, [@Amount].</summary>
    [System.Text.RegularExpressions.GeneratedRegex(@"\[@([^\[\]]+)\]")]
    private static partial System.Text.RegularExpressions.Regex ShortRow();

    [System.Text.RegularExpressions.GeneratedRegex(@"(?<=^|[^A-Za-z0-9_.\]\x27])\[[^\]\x27\[]+\.[A-Za-z]{2,4}\](?=[A-Za-z_])")]
    private static partial System.Text.RegularExpressions.Regex BookName();

    sealed class Tally
    {
        public int Edits, Alike, Otherwise, RefusedAlike, RefusedOtherwise, NotDone, Failed;
        public int Formulas, FormulasOtherwise, Facts, FactsOtherwise, FactsApart, Values, ValuesOtherwise;
        public readonly List<string> Lines = [];
        public readonly Dictionary<string, int> NotDoneKinds = new(StringComparer.Ordinal);
    }

    /// <summary>An engine's result kept for Excel to open (--open).</summary>
    public sealed record Saved(string Book, EditAnswer Answer, string Path);

    public static int Run(List<string> filters, bool verbose, bool open, bool keep = false)
    {
        var cases = EditCases.All(filters).ToDictionary(c => c.Name, StringComparer.Ordinal);
        var books = AnswerFile.Load().Where(b => cases.ContainsKey(b.Name)).ToList();
        var tally = new Tally();
        var folder = open || keep ? Path.Combine(Path.GetTempPath(), "FreeSlate-edited-" + Environment.ProcessId) : null;
        var saved = new List<Saved>();
        if (folder != null)
            Directory.CreateDirectory(folder);
        try
        {
            foreach (var book in books)
            {
                var edit = cases[book.Name];
                byte[] bytes;
                SortedDictionary<string, List<string>> factsBefore;
                Dictionary<string, Dictionary<CellRef, (string Text, string Shown)>> before;
                List<string> sheetsBefore;
                try
                {
                    bytes = edit.Bytes();
                    factsBefore = Facts.Read(bytes);
                    using var original = Workbook.Open(bytes);
                    before = Formulas(original);
                    sheetsBefore = original.Sheets.Select(s => s.Name).ToList();
                }
                catch (Exception e) when (e is not OutOfMemoryException)
                {
                    tally.Failed += book.Answers.Count;
                    tally.Lines.Add($"{book.Name}: {ReadCheck.Short(e.Message)}");
                    continue;
                }
                var apart = Apart(book, factsBefore);
                if (apart.Count > 0)
                    tally.Lines.Add($"{book.Name}: lists Excel writes otherwise to begin with: {string.Join(", ", apart.Select(k => k.Replace('\t', ' ').TrimEnd()))}");
                foreach (var answer in book.Answers)
                {
                    tally.Edits++;
                    try
                    {
                        Check(book.Name, answer, book.Before, bytes, before, sheetsBefore, factsBefore, apart, tally, folder, saved);
                    }
                    catch (Exception e) when (e is not OutOfMemoryException)
                    {
                        tally.Failed++;
                        tally.Lines.Add($"{book.Name}: {answer.Op}: failed: {ReadCheck.Short(e.GetType().Name + ": " + e.Message)}");
                    }
                }
            }
            foreach (var line in verbose ? tally.Lines : tally.Lines.Take(120))
                Console.WriteLine("  " + line);
            if (!verbose && tally.Lines.Count > 120)
                Console.WriteLine($"  … {tally.Lines.Count - 120} more (--verbose)");
            if (tally.NotDoneKinds.Count > 0)
                Console.WriteLine("  not done by the engine: " + string.Join(", ", tally.NotDoneKinds.OrderBy(k => k.Key, StringComparer.Ordinal).Select(k => $"{k.Key} {k.Value}")));
            Console.WriteLine($"edited: {books.Count} workbooks, {tally.Edits} edits: {tally.Alike} as Excel made them, {tally.Otherwise} otherwise; "
                              + $"{tally.RefusedAlike} refused as Excel refused them, {tally.RefusedOtherwise} refused by one side only; "
                              + $"{tally.NotDone} not done by the engine, {tally.Failed} failed");
            Console.WriteLine($"  formulas changed {tally.Formulas}, {tally.FormulasOtherwise} otherwise; lists of facts {tally.Facts}, {tally.FactsOtherwise} otherwise, {tally.FactsApart} that Excel writes otherwise to begin with; "
                              + $"values {tally.Values}, {tally.ValuesOtherwise} otherwise");
            var result = tally.Otherwise + tally.RefusedOtherwise + tally.Failed == 0 ? 0 : 1;
            if (open && saved.Count > 0)
            {
                if (!OperatingSystem.IsWindows())
                {
                    Console.Error.WriteLine("edited --open needs Excel and therefore Windows.");
                    return 1;
                }
                result |= XlsxCheck.Excel.Edits.Reopen(saved, verbose);
            }
            return result;
        }
        finally
        {
            if (keep && folder != null)
                Console.WriteLine($"  the engine's results are kept in {folder}");
            else if (folder != null)
            {
                try { Directory.Delete(folder, recursive: true); }
                catch (IOException) { }
                catch (UnauthorizedAccessException) { }
            }
        }
    }

    static void Check(string name, EditAnswer answer, IReadOnlyDictionary<string, (int Count, string Hash)> asked, byte[] bytes, Dictionary<string, Dictionary<CellRef, (string Text, string Shown)>> before,
        List<string> sheetsBefore, SortedDictionary<string, List<string>> factsBefore, HashSet<string> apart, Tally tally, string? folder, List<Saved> saved)
    {
        var op = answer.Op;
        using var book = Workbook.Open(bytes);
        // Excel answered in German: the names it gives new sheets and table columns are German.
        book.Culture = Culture.DeDE;
        string? refused = null;
        try
        {
            if (!Apply(book, op))
            {
                tally.NotDone++;
                tally.NotDoneKinds[op.Kind] = tally.NotDoneKinds.GetValueOrDefault(op.Kind) + 1;
                return;
            }
        }
        catch (InvalidOperationException e)
        {
            refused = e.Message;
        }
        if (answer.Refused != null || refused != null)
        {
            if (answer.Refused != null && refused != null)
                tally.RefusedAlike++;
            else
            {
                tally.RefusedOtherwise++;
                tally.Lines.Add($"{name}: {op}: {(refused == null ? "Excel refused: " + answer.Refused : "the engine refused: " + refused)}");
            }
            return;
        }
        var lines = new List<string>();

        // The formulas that changed, on both sides.
        var after = Formulas(book);
        var changes = Changes(op, before, after, sheetsBefore);
        var excel = answer.Formulas.ToDictionary(f => (f.Sheet.ToUpperInvariant(), f.Cell), f => (f.Formula, f.Formula2));
        if (answer.FormulaHash is var (count, hash))
        {
            tally.Formulas++;
            var mine = EditAnswer.Hash(changes.Select(c => (c.Key.Sheet, c.Key.Cell, c.Value?.Text)));
            if (changes.Count != count || mine != hash)
            {
                tally.FormulasOtherwise++;
                lines.Add($"formulas: Excel changed {count}, the engine {changes.Count}{(changes.Count == count ? " (others)" : "")}");
                foreach (var (sheet, cell, formula, formula2) in answer.Formulas.Take(12))
                {
                    var engine = after.GetValueOrDefault(sheet)?.GetValueOrDefault(cell);
                    if (!Alike(formula, formula2, engine))
                        lines.Add($"  {sheet}!{cell}: Excel {formula ?? "-"}, engine {engine?.Text ?? "-"}");
                }
            }
        }
        else
        {
            var keys = excel.Keys.Union(changes.Keys.Select(k => (k.Sheet.ToUpperInvariant(), k.Cell))).ToList();
            foreach (var key in keys)
            {
                tally.Formulas++;
                var sheetName = answer.Formulas.FirstOrDefault(f => f.Sheet.ToUpperInvariant() == key.Item1 && f.Cell == key.Cell).Sheet
                                ?? changes.Keys.First(k => k.Sheet.ToUpperInvariant() == key.Item1 && k.Cell == key.Cell).Sheet;
                var engine = Find(after, sheetName, key.Cell);
                if (excel.TryGetValue(key, out var made))
                {
                    if (Alike(made.Formula, made.Formula2, engine))
                        continue;
                    tally.FormulasOtherwise++;
                    lines.Add($"{sheetName}!{key.Cell}: Excel {made.Formula ?? "-"}{(made.Formula2 != null ? " | " + made.Formula2 : "")}, engine {engine?.Text ?? "-"}");
                }
                else
                {
                    var held = op.Source(sheetName, key.Cell.Row, key.Cell.Column, sheetsBefore) is var (s, r, c) ? Find(before, s, new CellRef(r, c)) : null;
                    // Excel shows a table's own cells without the table's name: a new name changes nothing to be seen there.
                    if (held is { } shown && engine is { } made2 && Bare(shown.Shown) == Bare(made2.Shown))
                        continue;
                    tally.FormulasOtherwise++;
                    var was = held?.Text;
                    lines.Add($"{sheetName}!{key.Cell}: Excel kept {was ?? "-"}, engine {engine?.Text ?? "-"}");
                }
            }
        }

        // The lists of facts of the saved result.
        using var output = new MemoryStream();
        book.Save(output);
        var result = output.ToArray();
        if (Environment.GetEnvironmentVariable("FREESLATE_EDITS") is { Length: > 0 } kept)
            File.WriteAllBytes(Path.Combine(kept, $"{name.Replace('/', '-')}-{Facts.Hash([op.ToString()])[..6]}.xlsx"), result);
        var factsAfter = Facts.Read(result);
        // Answers of old do not say what tables say of their columns.
        var columns = asked.Keys.Any(k => k.StartsWith("columns\t", StringComparison.Ordinal));
        foreach (var key in answer.Facts.Keys.Union(factsBefore.Keys.Union(factsAfter.Keys).Where(k => !Same(factsBefore.GetValueOrDefault(k), factsAfter.GetValueOrDefault(k)))))
        {
            if (!columns && key.StartsWith("columns\t", StringComparison.Ordinal))
                continue;
            if (apart.Contains(Origin(key, op, sheetsBefore)))
            {
                tally.FactsApart++;
                continue;
            }
            tally.Facts++;
            var mine = (factsAfter.GetValueOrDefault(key) ?? []).Order(StringComparer.Ordinal).ToList();
            var label = key.Replace('\t', ' ').TrimEnd();
            if (answer.Facts.TryGetValue(key, out var made))
            {
                if (made.Items != null ? made.Items.SequenceEqual(mine) : made.Count == mine.Count && made.Hash == Facts.Hash(mine))
                    continue;
                tally.FactsOtherwise++;
                if (made.Items == null)
                    lines.Add($"{label}: Excel {made.Count} items, the engine {mine.Count}");
                else
                {
                    foreach (var item in made.Items.Except(mine).Take(8))
                        lines.Add($"{label}: Excel  {item}");
                    foreach (var item in mine.Except(made.Items).Take(8))
                        lines.Add($"{label}: engine {item}");
                    if (made.Items.Count != mine.Count && made.Items.Except(mine).Concat(mine.Except(made.Items)).Count() == 0)
                        lines.Add($"{label}: Excel {made.Items.Count} items, the engine {mine.Count}");
                }
            }
            else
            {
                tally.FactsOtherwise++;
                var was = (factsBefore.GetValueOrDefault(key) ?? []).Order(StringComparer.Ordinal).ToList();
                foreach (var item in was.Except(mine).Take(8))
                    lines.Add($"{label}: Excel kept {item}");
                foreach (var item in mine.Except(was).Take(8))
                    lines.Add($"{label}: engine     {item}");
            }
        }

        // The values of the cells a range edit wrote: those that hold no formula (Excel calculates by hand here, so
        // what a formula copied shows is not yet its value).
        if (answer.Values.Count > 0)
        {
            book.Calculate();
            foreach (var (sheet, cell, value) in answer.Values)
            {
                if (book.Sheet(sheet) is { } holder && holder.HasFormula(cell.Row, cell.Column))
                    continue;
                tally.Values++;
                var mine = book.Sheet(sheet) is { } target ? Value(target[cell.Row, cell.Column]) : "-";
                if (mine == value)
                    continue;
                tally.ValuesOtherwise++;
                lines.Add($"{sheet}!{cell}: Excel {value}, engine {mine}");
            }
        }

        if (lines.Count == 0)
            tally.Alike++;
        else
        {
            tally.Otherwise++;
            tally.Lines.Add($"{name}: {op}");
            tally.Lines.AddRange(lines.Take(30).Select(l => "    " + l));
            if (lines.Count > 30)
                tally.Lines.Add($"    … {lines.Count - 30} more");
        }
        if (folder != null)
        {
            var path = Path.Combine(folder, $"{saved.Count:D5}{(Path.GetExtension(name) is { Length: > 0 } extension ? extension : ".xlsx")}");
            File.WriteAllBytes(path, result);
            saved.Add(new Saved(name, answer, path));
        }
    }

    /// <summary>
    /// The lists of facts Excel writes otherwise than the workbook says them before any edit (a height of 25 points as
    /// 24.95, say): what the engine keeps of the file cannot be held against what Excel writes of them.
    /// </summary>
    static HashSet<string> Apart(EditBook book, SortedDictionary<string, List<string>> facts)
    {
        var apart = new HashSet<string>(StringComparer.Ordinal);
        if (book.Before.Count == 0)
            return apart;
        foreach (var key in book.Before.Keys.Union(facts.Keys))
        {
            var mine = (facts.GetValueOrDefault(key) ?? []).Order(StringComparer.Ordinal).ToList();
            (int Count, string Hash) theirs = book.Before.TryGetValue(key, out var before) ? before : (0, Facts.Hash([]));
            if (theirs.Count != mine.Count || theirs.Hash != Facts.Hash(mine))
                apart.Add(key);
        }
        return apart;
    }

    static bool Same(List<string>? a, List<string>? b) =>
        (a ?? []).Order(StringComparer.Ordinal).SequenceEqual((b ?? []).Order(StringComparer.Ordinal));

    static (string Text, string Shown)? Find(Dictionary<string, Dictionary<CellRef, (string Text, string Shown)>> formulas, string sheet, CellRef cell) =>
        formulas.TryGetValue(sheet, out var cells) && cells.TryGetValue(cell, out var formula) ? formula : null;

    /// <summary>A formula as shown with the own table's name left out of what it names of its row.</summary>
    static string Bare(string shown) => OwnRow().Replace(Facts.Formula(shown) ?? "", "[@");

    /// <summary>Whether the engine's formula (as the file writes it, or as Excel shows it) is Excel's (Formula, or Formula2).</summary>
    public static bool Alike(string? formula, string? formula2, (string Text, string Shown)? engine)
    {
        if (formula == null || engine == null)
            return formula == null && engine == null;
        var (text, shown) = engine.Value;
        // Inside its table Excel shows a reference to the formula's own row without the table's name ([@Qty] for Sales[@Qty]).
        // Excel shows a reference to a table without its name in the table's own cells (SUBTOTAL(109,[Units]) in its totals).
        var mine = new[] { Facts.Formula(text), Facts.Formula(shown), OwnRow().Replace(Facts.Formula(shown), "[@"), OwnTable().Replace(Facts.Formula(shown), "") }
            .Select(Plain).ToArray();
        return mine.Contains(Plain(Facts.Formula(formula))) || formula2 != null && mine.Contains(Plain(Facts.Formula(formula2)));
    }

    /// <summary>
    /// A formula as Excel shows what a file may write otherwise: an area down all rows as columns (A1:A1048576 as
    /// A:A), one across all columns as rows (A1:XFD1 as 1:1), a range of sheets without quotes it does not need; and
    /// what Excel shows in its own way: a data table in the words of its language (MEHRFACHOPERATION for TABLE), a
    /// reference to another book without the book, by number or name ([1]Feuil8!A1 and '[Book.xlsx]Feuil8'!A1 as
    /// Feuil8!A1; the answers keep no folders), a name of the workbook itself without it, a column of the own row of a
    /// table in one way ([@Amount], [@[Amount]] and [[#This Row],[Amount]] alike).
    /// </summary>
    static string Plain(string formula)
    {
        if (formula.StartsWith("MEHRFACHOPERATION(", StringComparison.Ordinal))
            formula = "TABLE(" + formula["MEHRFACHOPERATION(".Length..];
        formula = QuotedBook().Replace(formula, m => m.Groups[1].Value.Replace("''", "'") is var sheet && FreeSlate.Xlsx.Culture.EnUS.SheetName(sheet) == sheet ? sheet + "!" : "'" + m.Groups[1].Value + "'!");
        formula = BookName().Replace(formula, "");
        formula = BookNumber().Replace(formula, "");
        formula = OwnBook().Replace(formula, "");
        formula = ThisRow().Replace(formula, "[@[$1]]");
        formula = ShortRow().Replace(formula, "[@[$1]]");
        // Across all columns and down all rows the area is whole rows (A1:XFD1048576 is 1:1048576).
        formula = WholeRows().Replace(formula, "$1$2:$3$4");
        formula = WholeColumns().Replace(formula, "$1:$2");
        return QuotedSpan().Replace(formula, m => FreeSlate.Xlsx.Culture.EnUS.SheetName(m.Groups[1].Value) == m.Groups[1].Value && FreeSlate.Xlsx.Culture.EnUS.SheetName(m.Groups[2].Value) == m.Groups[2].Value
            ? $"{m.Groups[1].Value}:{m.Groups[2].Value}!" : m.Value);
    }

    /// <summary>The list of facts before the edit a list after it comes from: that of the sheet renamed or copied.</summary>
    static string Origin(string key, EditOp op, List<string> sheetsBefore)
    {
        var tab = key.IndexOf('\t');
        if (tab < 0)
            return key;
        var sheet = key[(tab + 1)..];
        if (op.Kind == "rename-sheet" && string.Equals(sheet, op.Args[1], StringComparison.OrdinalIgnoreCase))
            return key[..(tab + 1)] + op.Args[0];
        if (op.Kind == "copy-sheet" && sheet.Length > 0 && !sheetsBefore.Contains(sheet, StringComparer.OrdinalIgnoreCase))
            return key[..(tab + 1)] + op.Args[0];
        return key;
    }

    /// <summary>Makes an edit with the engine; false for one it does not make yet.</summary>
    internal static bool Apply(Workbook book, EditOp op)
    {
        Worksheet Sheet(string name) => book.Sheet(name) ?? throw new InvalidDataException($"no sheet {name}");
        switch (op.Kind)
        {
            case "insert-rows":
                {
                    var (first, count) = op.Lines;
                    Sheet(op.Sheet).InsertRows(first, count);
                    return true;
                }
            case "delete-rows":
                {
                    var (first, count) = op.Lines;
                    Sheet(op.Sheet).DeleteRows(first, count);
                    return true;
                }
            case "insert-columns":
                {
                    var (first, count) = op.Lines;
                    Sheet(op.Sheet).InsertColumns(first, count);
                    return true;
                }
            case "delete-columns":
                {
                    var (first, count) = op.Lines;
                    Sheet(op.Sheet).DeleteColumns(first, count);
                    return true;
                }
            case "insert-cells":
                Sheet(op.Sheet).InsertCells(op.Range, op.Args[2] == "down" ? CellShift.Down : CellShift.Right);
                return true;
            case "delete-cells":
                Sheet(op.Sheet).DeleteCells(op.Range, op.Args[2] == "up" ? CellShift.Up : CellShift.Left);
                return true;
            case "add-sheet":
                book.AddSheet(op.Args[0] == "before" ? Sheet(op.Args[1]) : null, op.Args[0] == "after" ? Sheet(op.Args[1]) : null);
                return true;
            case "delete-sheet":
                book.DeleteSheet(Sheet(op.Sheet));
                return true;
            case "rename-sheet":
                book.RenameSheet(Sheet(op.Sheet), op.Args[1]);
                return true;
            case "move-sheet":
                book.MoveSheet(Sheet(op.Sheet), op.Args[1] == "before" ? Sheet(op.Args[2]) : null, op.Args[1] == "after" ? Sheet(op.Args[2]) : null);
                return true;
            case "copy-sheet":
                book.CopySheet(Sheet(op.Sheet), op.Args[1] == "before" ? Sheet(op.Args[2]) : null, op.Args[1] == "after" ? Sheet(op.Args[2]) : null);
                return true;
            case "copy-range":
                Sheet(op.Sheet).CopyCells(op.Range, Sheet(op.Args[2]), RangeRef.Parse(op.Args[3]));
                return true;
            case "move-range":
                Sheet(op.Sheet).MoveCells(op.Range, Sheet(op.Args[2]), CellRef.Parse(op.Args[3]));
                return true;
            case "fill":
                try
                {
                    Sheet(op.Sheet).Fill(op.Args[1], op.Args[2], OperationSteps.Kind(op.Args[3]));
                }
                catch (ArgumentException e)
                {
                    throw new InvalidOperationException(e.Message, e);
                }
                return true;
            case "op":
                foreach (var part in op.Args[1].Split(" ; "))
                {
                    var at = part.IndexOf(' ');
                    OperationSteps.Do(book, Sheet(op.Sheet), part[..at], OperationLine.Parse(part[(at + 1)..], 0));
                }
                return true;
            case "fill-lines":
                {
                    var (sheet, range) = (Sheet(op.Sheet), op.Range);
                    switch (op.Args[2])
                    {
                        case "down": sheet.FillDown(range); break;
                        case "up": sheet.FillUp(range); break;
                        case "left": sheet.FillLeft(range); break;
                        default: sheet.FillRight(range); break;
                    }
                    return true;
                }
            case "clear":
                Sheet(op.Sheet).ClearCells(op.Range, op.Args[2] switch { "contents" => CellClear.Contents, "formats" => CellClear.Formats, _ => CellClear.All });
                return true;
            default:
                return false;
        }
    }

    /// <summary>The formulas of the workbook's cells: as the file writes them, and as Excel shows them in English.</summary>
    static Dictionary<string, Dictionary<CellRef, (string Text, string Shown)>> Formulas(Workbook book)
    {
        var formulas = new Dictionary<string, Dictionary<CellRef, (string, string)>>(StringComparer.OrdinalIgnoreCase);
        foreach (var sheet in book.Sheets)
        {
            if (!sheet.HasCells)
                continue;
            var cells = new Dictionary<CellRef, (string, string)>();
            formulas[sheet.Name] = cells;
            foreach (var cell in sheet.FilledCells())
            {
                if (sheet.Formula(cell.Row, cell.Column) is not { } text)
                    continue;
                cells[cell.Cell] = (text, sheet.Shown(cell.Row, cell.Column, Culture.EnUS, braces: false) ?? text);
            }
        }
        return formulas;
    }

    /// <summary>The cells whose formula the edit changed (null: none any more), the cells of before taken to where the edit moved them.</summary>
    static Dictionary<(string Sheet, CellRef Cell), (string Text, string Shown)?> Changes(EditOp op,
        Dictionary<string, Dictionary<CellRef, (string Text, string Shown)>> before,
        Dictionary<string, Dictionary<CellRef, (string Text, string Shown)>> after, List<string> sheetsBefore)
    {
        var changes = new Dictionary<(string, CellRef), (string, string)?>();
        foreach (var (sheet, cells) in after)
        {
            foreach (var (cell, now) in cells)
            {
                var was = op.Source(sheet, cell.Row, cell.Column, sheetsBefore) is var (s, r, c) ? Find(before, s, new CellRef(r, c)) : null;
                // A formula written anew in the engine's words is no change: A1:A1048576 is A:A for Excel too.
                if (was == null || was.Value.Text != now.Text && Plain(Facts.Formula(was.Value.Text)) != Plain(Facts.Formula(now.Text)))
                    changes[(sheet, cell)] = now;
            }
        }
        foreach (var (sheet, cells) in before)
        {
            foreach (var cell in cells.Keys)
            {
                if (op.Target(sheet, cell.Row, cell.Column) is not var (s, r, c))
                    continue;
                if (Find(after, s, new CellRef(r, c)) == null)
                    changes[(after.Keys.FirstOrDefault(k => string.Equals(k, s, StringComparison.OrdinalIgnoreCase)) ?? s, new CellRef(r, c))] = null;
            }
        }
        return changes;
    }

    /// <summary>A cell's value as the answers keep it (see <see cref="EditAnswer.Value"/>).</summary>
    static string Value(CellValue value) =>
        value.IsEmpty ? "-"
        : value.IsError ? "e" + CellErrors.Text(value.Error)
        : EditAnswer.Value(value.IsNumber ? value.Number : value.IsLogical ? value.Number != 0 : value.IsText ? value.Text : null);
}
