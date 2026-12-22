using XlsxCheck.Checks;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using FreeSlate.Xlsx;
using XlsxCheck.Edits;

namespace XlsxCheck.Excel;

/// <summary>
/// Asks Excel to edit workbooks (see <see cref="EditCases"/>) and keeps what changed: each edit is made on a fresh copy
/// of the workbook, read-only from a folder of its own; the cells' formulas are read from Excel before and after
/// (Formula, and Formula2 where it reads otherwise), the rest from the markup of a copy Excel saves (see
/// <see cref="Facts"/>). What changed goes to tests/corpus/xlsx/questions/edits.tsv (see <see cref="AnswerFile"/>),
/// which `XlsxCheck edited` holds the engine against. Excel is used in turns with other runs (the mutex of
/// <see cref="Entries"/>), a few workbooks at a time.
/// </summary>
[SupportedOSPlatform("windows")]
public static class Edits
{
    // XlDirection and XlInsertShiftDirection.
    const int ShiftDown = -4121, ShiftRight = -4161, ShiftUp = -4162, ShiftLeft = -4159;

    /// <summary>Workbooks asked about in one turn with Excel.</summary>
    const int Batch = 6;

    /// <summary>Formulas that changed beyond this many are kept as their number and a hash, with the first ones for a look.</summary>
    const int MostFormulas = 150, KeptFormulas = 40;

    sealed record Cell(string Formula, string Formula2);

    sealed class State
    {
        public readonly List<string> Sheets = [];
        public readonly Dictionary<string, Dictionary<CellRef, Cell>> Formulas = new(StringComparer.OrdinalIgnoreCase);
    }

    public static int Run(List<string> filters, bool verbose)
    {
        var cases = EditCases.All(filters);
        // Answers kept for workbooks no case names any more go.
        var known = EditCases.Names();
        var books = AnswerFile.Load().Where(b => known.Contains(b.Name)).ToDictionary(b => b.Name, StringComparer.Ordinal);
        var folder = Path.Combine(Path.GetTempPath(), "FreeSlate-edits-" + Environment.ProcessId);
        Directory.CreateDirectory(folder);
        var version = "";
        var clock = System.Diagnostics.Stopwatch.StartNew();
        var (edits, refused, failed) = (0, 0, 0);
        try
        {
            for (var start = 0; start < cases.Count; start += Batch)
            {
                // One Excel at a time: sessions of several working trees ask in turn.
                using var turn = new Mutex(false, "Local\\FreeSlate-XlsxCheck-Excel");
                try
                {
                    if (!turn.WaitOne(TimeSpan.FromMinutes(60)))
                    {
                        Console.Error.WriteLine("edits: another run has held Excel for an hour; try again.");
                        return 1;
                    }
                }
                catch (AbandonedMutexException)
                {
                }
                try
                {
                    ExcelSession? excel = null;
                    try
                    {
                        foreach (var edit in cases.Skip(start).Take(Batch))
                        {
                            excel ??= new ExcelSession { StepLimit = TimeSpan.FromMinutes(4) };
                            version = excel.Version;
                            var book = new EditBook(edit.Name);
                            try
                            {
                                Ask(excel, edit, folder, book, verbose);
                            }
                            catch (Exception e) when (e is not OutOfMemoryException)
                            {
                                Console.WriteLine($"  {edit.Name}: {XlsxCheck.Checks.ReadCheck.Short(e.Message)}");
                                failed++;
                                if (excel.Broken)
                                    excel = null;
                                else
                                {
                                    try { excel.CloseAll(); }
                                    catch (Exception) { excel.Dispose(); excel = null; }
                                }
                                continue;
                            }
                            edits += book.Answers.Count;
                            refused += book.Answers.Count(a => a.Refused != null);
                            books[edit.Name] = book;
                            if (excel.Broken)
                                excel = null;
                        }
                    }
                    finally
                    {
                        excel?.Dispose();
                    }
                }
                finally
                {
                    turn.ReleaseMutex();
                }
                AnswerFile.Save(books.Values, $"Excel {version}");
                Console.WriteLine($"  {Math.Min(start + Batch, cases.Count)} of {cases.Count} workbooks, {clock.Elapsed.TotalSeconds:F0} s");
            }
        }
        finally
        {
            try { Directory.Delete(folder, recursive: true); }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }
        Console.WriteLine($"edits: {cases.Count} workbooks, {edits} edits asked, {refused} refused by Excel, {failed} workbooks failed; {clock.Elapsed.TotalSeconds:F0} s");
        return 0;
    }

    static void Ask(ExcelSession excel, EditCase edit, string folder, EditBook book, bool verbose)
    {
        // The workbook under its own name (formulas that name their own file show it), copied: the corpus is never written to.
        var path = Path.Combine(folder, edit.FileName);
        File.WriteAllBytes(path, edit.Bytes());
        var saved = Path.Combine(folder, "saved" + Path.GetExtension(edit.FileName));
        try
        {
            var before = excel.Step(() =>
            {
                dynamic workbook = excel.Open(path);
                try
                {
                    if (Repaired(workbook) is { } caption)
                        throw new InvalidOperationException($"Excel repaired the workbook: {caption}");
                    var state = Read(workbook);
                    workbook.SaveCopyAs(saved);
                    return state;
                }
                finally
                {
                    ExcelSession.Close(workbook);
                }
            });
            var factsBefore = Facts.Read(File.ReadAllBytes(saved));
            foreach (var (key, items) in factsBefore)
                book.Before[key] = (items.Count, Facts.Hash(items.Order(StringComparer.Ordinal)));
            foreach (var op in edit.Ops)
            {
                var answer = new EditAnswer(op);
                State? after = null;
                try
                {
                    excel.Step(() =>
                    {
                        dynamic workbook = excel.Open(path);
                        try
                        {
                            try
                            {
                                Apply(workbook, op);
                            }
                            catch (COMException e)
                            {
                                answer.Refused = e.Message.Split('\n')[0].Trim();
                                return 0;
                            }
                            after = Read(workbook);
                            foreach (var (sheet, range) in op.Touched())
                            {
                                if (range.Count > 400)
                                    continue;
                                dynamic cells = workbook.Worksheets[sheet].Range[range.ToString()];
                                object? values = cells.Value2;
                                for (var r = 0; r < range.Rows; r++)
                                    for (var c = 0; c < range.Columns; c++)
                                    {
                                        var value = values is Array grid ? grid.GetValue(r + 1, c + 1) : values;
                                        answer.Values.Add((sheet, new CellRef(range.Row + r, range.Column + c), value is int error ? ErrorText(error) : EditAnswer.Value(value)));
                                    }
                            }
                            workbook.SaveCopyAs(saved);
                            if (Environment.GetEnvironmentVariable("FREESLATE_EDITS") is { Length: > 0 } kept)
                                File.Copy(saved, Path.Combine(kept, $"{edit.Name.Replace('/', '-')}-{book.Answers.Count:D3}{Path.GetExtension(edit.FileName)}"), overwrite: true);
                        }
                        finally
                        {
                            ExcelSession.Close(workbook);
                        }
                        return 0;
                    });
                }
                catch (Exception e) when (e is not OutOfMemoryException && !excel.Broken)
                {
                    Console.WriteLine($"  {edit.Name}: {op}: {XlsxCheck.Checks.ReadCheck.Short(e.Message)}");
                    try { excel.CloseAll(); }
                    catch (Exception) { }
                    continue;
                }
                if (answer.Refused == null && after != null)
                    Compare(answer, before, after, factsBefore, Facts.Read(File.ReadAllBytes(saved)));
                book.Answers.Add(answer);
                if (verbose)
                    Console.WriteLine($"  {edit.Name}: {op}: {(answer.Refused != null ? "refused: " + answer.Refused : $"{answer.Formulas.Count} formulas, {answer.Facts.Count} lists changed")}");
            }
        }
        finally
        {
            File.Delete(path);
            File.Delete(saved);
        }
    }

    /// <summary>
    /// Has Excel open the engine's results of edits (`XlsxCheck edited --open`): each has to open without being
    /// repaired, and the cells whose formulas Excel changed have to read in it as they read in Excel's own result.
    /// </summary>
    public static int Reopen(List<XlsxCheck.Checks.EditedCheck.Saved> saved, bool verbose)
    {
        var (opened, repaired, failed, formulas, otherwise) = (0, 0, 0, 0, 0);
        var lines = new List<string>();
        const int Turn = 40;
        for (var start = 0; start < saved.Count; start += Turn)
        {
            using var turn = new Mutex(false, "Local\\FreeSlate-XlsxCheck-Excel");
            try
            {
                if (!turn.WaitOne(TimeSpan.FromMinutes(60)))
                {
                    Console.Error.WriteLine("edited --open: another run has held Excel for an hour; try again.");
                    return 1;
                }
            }
            catch (AbandonedMutexException)
            {
            }
            try
            {
                ExcelSession? excel = null;
                try
                {
                    foreach (var item in saved.Skip(start).Take(Turn))
                    {
                        excel ??= new ExcelSession { StepLimit = TimeSpan.FromMinutes(4) };
                        try
                        {
                            excel.Step(() =>
                            {
                                dynamic workbook = excel.Open(item.Path);
                                try
                                {
                                    if (Repaired(workbook) is { } caption)
                                    {
                                        repaired++;
                                        lines.Add($"{item.Book}: {item.Answer.Op}: Excel repaired the engine's result: {caption}");
                                        return 0;
                                    }
                                    opened++;
                                    foreach (var (sheet, cell, formula, formula2) in item.Answer.Formulas)
                                    {
                                        formulas++;
                                        dynamic range = workbook.Worksheets[sheet].Range[cell.ToString()];
                                        var has = range.HasFormula is bool flag && flag;
                                        (string, string)? now = has ? ((string)range.Formula, (string)range.Formula2) : null;
                                        var alike = formula == null
                                            ? now == null
                                            : now is var (f, f2) && (Facts.Formula(f) == Facts.Formula(formula) || formula2 != null && Facts.Formula(f2) == Facts.Formula(formula2));
                                        if (alike)
                                            continue;
                                        otherwise++;
                                        lines.Add($"{item.Book}: {item.Answer.Op}: {sheet}!{cell}: Excel made {formula ?? "-"}, reads {now?.Item1 ?? "-"} from the engine's result");
                                    }
                                }
                                finally
                                {
                                    ExcelSession.Close(workbook);
                                }
                                return 0;
                            });
                        }
                        catch (Exception e) when (e is not OutOfMemoryException)
                        {
                            failed++;
                            lines.Add($"{item.Book}: {item.Answer.Op}: {XlsxCheck.Checks.ReadCheck.Short(e.Message)}");
                            if (excel.Broken)
                                excel = null;
                            else
                            {
                                try { excel.CloseAll(); }
                                catch (Exception) { excel.Dispose(); excel = null; }
                            }
                        }
                    }
                }
                finally
                {
                    excel?.Dispose();
                }
            }
            finally
            {
                turn.ReleaseMutex();
            }
        }
        foreach (var line in verbose ? lines : lines.Take(60))
            Console.WriteLine("  " + line);
        Console.WriteLine($"edited --open: {saved.Count} results of the engine, {opened} opened by Excel as they were, {repaired} repaired, {failed} failed; "
                          + $"{formulas} formulas read, {otherwise} otherwise");
        return repaired + failed + otherwise == 0 ? 0 : 1;
    }

    /// <summary>The caption of a workbook Excel had to repair, which says so (in its language: "Repaired", "Repariert" …); null for one it took as it was.</summary>
    public static string? Repaired(dynamic workbook)
    {
        try
        {
            var caption = (string)workbook.Windows[1].Caption;
            return caption.Contains("Repar", StringComparison.OrdinalIgnoreCase) ? caption : null;
        }
        catch (Exception e) when (e is COMException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException)
        {
            return null;
        }
    }

    static string ErrorText(int error)
    {
        var code = error - unchecked((int)0x800A0000) - 2000;
        return code is >= 0 and < 256 && Enum.IsDefined((CellError)code) ? "e" + CellErrors.Text((CellError)code) : "e#" + code;
    }

    /// <summary>The worksheets in order and the formulas of their cells, as Excel shows them.</summary>
    static State Read(dynamic workbook)
    {
        var state = new State();
        foreach (dynamic sheet in workbook.Worksheets)
        {
            var name = (string)sheet.Name;
            state.Sheets.Add(name);
            var cells = new Dictionary<CellRef, Cell>();
            state.Formulas[name] = cells;
            dynamic used = sheet.UsedRange;
            if ((long)(int)used.Rows.Count * (int)used.Columns.Count <= 250_000)
            {
                ReadArea(used, cells);
                continue;
            }
            // A large used range is read where it holds formulas, which Excel finds.
            dynamic found;
            try
            {
                found = used.SpecialCells(FormulaCells);
            }
            catch (COMException)
            {
                continue;
            }
            foreach (dynamic area in found.Areas)
            {
                if ((long)(int)area.Rows.Count * (int)area.Columns.Count > 3_000_000)
                    throw new InvalidOperationException($"{name}: too many formulas to read");
                ReadArea(area, cells);
            }
        }
        return state;
    }

    // XlCellType
    const int FormulaCells = -4123;

    static void ReadArea(dynamic range, Dictionary<CellRef, Cell> cells)
    {
        int row = (int)range.Row, column = (int)range.Column, rows = (int)range.Rows.Count, columns = (int)range.Columns.Count;
        var formulas = Grid(range.Formula);
        var formulas2 = Grid(range.Formula2);
        var values = Grid(range.Value2);
        for (var i = 0; i < rows; i++)
            for (var j = 0; j < columns; j++)
            {
                var formula = formulas.GetValue(i + 1, j + 1) as string;
                if (formula is not { Length: > 1 } || formula[0] != '=' || values.GetValue(i + 1, j + 1) is string same && same == formula)
                    continue;
                var formula2 = formulas2.GetValue(i + 1, j + 1) as string ?? formula;
                cells[new CellRef(row - 1 + i, column - 1 + j)] = new Cell(Facts.Pathless(formula), Facts.Pathless(formula2));
            }
    }

    static Array Grid(object? values)
    {
        if (values is Array grid)
            return grid;
        var single = Array.CreateInstance(typeof(object), [1, 1], [1, 1]);
        single.SetValue(values, 1, 1);
        return single;
    }

    static void Apply(dynamic workbook, EditOp op)
    {
        dynamic Sheet(string name) => workbook.Sheets[name];
        switch (op.Kind)
        {
            case "insert-rows" or "delete-rows" or "insert-columns" or "delete-columns":
                {
                    var (first, count) = op.Lines;
                    var rows = op.Kind.EndsWith("rows", StringComparison.Ordinal);
                    var lines = rows ? $"{first + 1}:{first + count}" : $"{CellRef.ColumnName(first)}:{CellRef.ColumnName(first + count - 1)}";
                    dynamic range = Sheet(op.Sheet).Range[lines];
                    dynamic whole = rows ? range.EntireRow : range.EntireColumn;
                    if (op.Kind.StartsWith("insert", StringComparison.Ordinal))
                        whole.Insert(Shift: rows ? ShiftDown : ShiftRight);
                    else
                        whole.Delete(Shift: rows ? ShiftUp : ShiftLeft);
                    break;
                }
            case "insert-cells":
                Sheet(op.Sheet).Range[op.Args[1]].Insert(Shift: op.Args[2] == "down" ? ShiftDown : ShiftRight);
                break;
            case "delete-cells":
                Sheet(op.Sheet).Range[op.Args[1]].Delete(Shift: op.Args[2] == "up" ? ShiftUp : ShiftLeft);
                break;
            case "add-sheet":
                if (op.Args[0] == "before")
                    workbook.Worksheets.Add(Before: Sheet(op.Args[1]));
                else if (op.Args[0] == "after")
                    workbook.Worksheets.Add(After: Sheet(op.Args[1]));
                else
                    workbook.Worksheets.Add(After: workbook.Sheets[(int)workbook.Sheets.Count]);
                break;
            case "delete-sheet":
                Sheet(op.Sheet).Delete();
                break;
            case "rename-sheet":
                Sheet(op.Sheet).Name = op.Args[1];
                break;
            case "move-sheet" or "copy-sheet":
                {
                    dynamic sheet = Sheet(op.Sheet), other = Sheet(op.Args[2]);
                    if (op.Kind == "move-sheet")
                    {
                        if (op.Args[1] == "before")
                            sheet.Move(Before: other);
                        else
                            sheet.Move(After: other);
                    }
                    else if (op.Args[1] == "before")
                        sheet.Copy(Before: other);
                    else
                        sheet.Copy(After: other);
                    break;
                }
            case "copy-range" or "move-range":
                {
                    dynamic source = Sheet(op.Sheet).Range[op.Args[1]];
                    dynamic target = Sheet(op.Args[2]).Range[op.Args[3]];
                    if (op.Kind == "copy-range")
                        source.Copy(Destination: target);
                    else
                        source.Cut(Destination: target);
                    break;
                }
            case "fill":
                {
                    dynamic range = Sheet(op.Sheet).Range[op.Args[1]];
                    range.AutoFill(Sheet(op.Sheet).Range[op.Args[2]], Array.IndexOf(Oracle.FillKinds, op.Args[3]));
                    break;
                }
            case "op":
                foreach (var part in op.Args[1].Split(" ; "))
                {
                    var at = part.IndexOf(' ');
                    Oracle.Operate(Sheet(op.Sheet), part[..at], OperationLine.Parse(part[(at + 1)..], 0));
                }
                break;
            case "fill-lines":
                {
                    dynamic range = Sheet(op.Sheet).Range[op.Args[1]];
                    switch (op.Args[2])
                    {
                        case "down": range.FillDown(); break;
                        case "up": range.FillUp(); break;
                        case "left": range.FillLeft(); break;
                        default: range.FillRight(); break;
                    }
                    break;
                }
            case "clear":
                {
                    dynamic range = Sheet(op.Sheet).Range[op.Args[1]];
                    switch (op.Args[2])
                    {
                        case "contents": range.ClearContents(); break;
                        case "formats": range.ClearFormats(); break;
                        default: range.Clear(); break;
                    }
                    break;
                }
            default:
                throw new InvalidOperationException($"An edit of an unknown kind: {op.Kind}");
        }
    }

    /// <summary>What reads otherwise after the edit than before, the cells of before taken to where the edit moved them.</summary>
    static void Compare(EditAnswer answer, State before, State after, SortedDictionary<string, List<string>> factsBefore, SortedDictionary<string, List<string>> factsAfter)
    {
        var op = answer.Op;
        var changes = new List<(string Sheet, CellRef Cell, string? Formula, string? Formula2)>();
        foreach (var (sheet, cells) in after.Formulas)
        {
            foreach (var (cell, now) in cells)
            {
                var source = op.Source(sheet, cell.Row, cell.Column, before.Sheets);
                Cell? was = null;
                if (source is var (s, r, c) && before.Formulas.TryGetValue(s, out var old))
                    old.TryGetValue(new CellRef(r, c), out was);
                if (was == null || was.Formula != now.Formula || was.Formula2 != now.Formula2)
                    changes.Add((sheet, cell, now.Formula, now.Formula2 != now.Formula ? now.Formula2 : null));
            }
        }
        foreach (var (sheet, cells) in before.Formulas)
        {
            foreach (var cell in cells.Keys)
            {
                if (op.Target(sheet, cell.Row, cell.Column) is not var (s, r, c))
                    continue;
                if (!after.Formulas.TryGetValue(s, out var now) || !now.ContainsKey(new CellRef(r, c)))
                    changes.Add((s, new CellRef(r, c), null, null));
            }
        }
        changes.Sort((a, b) => string.CompareOrdinal(a.Sheet, b.Sheet) is var by and not 0 ? by : a.Cell.CompareTo(b.Cell));
        if (changes.Count > MostFormulas)
        {
            answer.FormulaHash = (changes.Count, EditAnswer.Hash(changes.Select(x => (x.Sheet, x.Cell, x.Formula))));
            answer.Formulas.AddRange(changes.Take(KeptFormulas));
        }
        else
            answer.Formulas.AddRange(changes);
        foreach (var key in factsBefore.Keys.Union(factsAfter.Keys))
        {
            var was = (factsBefore.GetValueOrDefault(key) ?? []).Order(StringComparer.Ordinal).ToList();
            var now = (factsAfter.GetValueOrDefault(key) ?? []).Order(StringComparer.Ordinal).ToList();
            if (was.SequenceEqual(now))
                continue;
            answer.Facts[key] = now.Count > Facts.Largest ? (null, now.Count, Facts.Hash(now)) : (now, now.Count, "");
        }
    }
}
