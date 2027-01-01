using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using XlsxCheck.Checks;

namespace XlsxCheck.Excel;

// What Excel hands over is dynamic: whether something is there shows when it is asked.
#nullable disable warnings

/// <summary>
/// Puts questions to Excel: a file of lines that fill the cells of a new workbook and ask for the results of formulas
/// (the format is described in tests/corpus/xlsx/questions/README.md and read by <see cref="Questions"/>). Excel's
/// answers are written next to the file, one JSON line per question; the check `functions` holds the engine against
/// them without Excel. One Excel at a time answers, however many of these run.
/// </summary>
[SupportedOSPlatform("windows")]
public static partial class Oracle
{
    const int CalculationAutomatic = -4105, CalculationManual = -4135;

    public static int Run(List<string> arguments, bool redo)
    {
        Console.OutputEncoding = Encoding.UTF8;
        var formulas = arguments.Where(a => a.StartsWith('=')).ToList();
        var files = new List<string>();
        foreach (var argument in arguments.Where(a => !a.StartsWith('=')))
        {
            if (Directory.Exists(argument))
                files.AddRange(Directory.GetFiles(argument, "*.txt", SearchOption.AllDirectories).OrderBy(f => f, StringComparer.Ordinal));
            else if (File.Exists(argument))
                files.Add(argument);
            else
            {
                Console.Error.WriteLine($"No such file or folder: {argument}");
                return 1;
            }
        }
        var work = new List<(string? File, Questions Questions)>();
        if (formulas.Count > 0)
            work.Add((null, Questions.Parse(formulas.Select(f => "? " + f))));
        var there = 0;
        foreach (var file in files)
        {
            Questions questions;
            try
            {
                questions = Questions.Parse(File.ReadAllLines(file));
            }
            catch (FormatException e)
            {
                Console.Error.WriteLine($"{file}: {e.Message}");
                return 1;
            }
            if (!redo && Questions.AnswersOf(file) is { } answers && File.Exists(answers) && Questions.HashOf(answers) == questions.Hash)
                there++;
            else
                work.Add((file, questions));
        }
        if (work.Count == 0)
        {
            Console.WriteLine($"oracle: {there} files answered before, nothing to ask");
            return 0;
        }
        // Runs of several working trees ask in turn.
        using var turn = new ExcelTurn();
        if (!turn.WaitOne(TimeSpan.FromMinutes(20)))
        {
            Console.Error.WriteLine("oracle: another run has held Excel for 20 minutes; try again.");
            return 1;
        }
        var failed = 0;
        try
        {
            ExcelSession? excel = null;
            try
            {
                foreach (var (file, questions) in work)
                {
                    excel ??= new ExcelSession { StepLimit = TimeSpan.FromSeconds(180) };
                    var session = excel;
                    List<string> lines;
                    try
                    {
                        lines = session.Step(() => Answer(session, questions, file == null ? null : Path.GetDirectoryName(Path.GetFullPath(file))));
                    }
                    catch (Exception e) when (e is not OutOfMemoryException)
                    {
                        failed++;
                        Console.Error.WriteLine($"{file ?? "formulas"}: Excel failed: {e.Message}");
                        if (!session.Broken)
                            session.Dispose();
                        excel = null;
                        continue;
                    }
                    if (file == null)
                    {
                        foreach (var line in lines.Skip(1))
                            Console.WriteLine(line);
                    }
                    else
                    {
                        File.WriteAllText(Questions.AnswersOf(file)!, string.Join("\n", lines) + "\n", new UTF8Encoding(false));
                        Console.WriteLine($"{file}: {questions.Asked.Count} questions answered");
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
            turn.Release();
        }
        if (files.Count > 0)
            Console.WriteLine($"oracle: {work.Count(w => w.File != null) - failed} files answered, {there} answered before, {failed} failed");
        return failed == 0 ? 0 : 1;
    }

    /// <summary>#BUSY! as Excel hands it to other programs.</summary>
    const int Busy = unchecked((int)0x800A0803);

    static bool Waits(dynamic cell)
    {
        try
        {
            return cell.Cells[1, 1].Value2 is int and Busy;
        }
        catch (Exception e) when (ExcelSession.IsBusy(e))
        {
            return true;
        }
    }

    /// <summary>
    /// Builds the workbook the questions describe in Excel (a new one, or the file they name, opened as it was saved)
    /// and reads the results: a head line, then a line per question.
    /// </summary>
    static List<string> Answer(ExcelSession excel, Questions questions, string? folder)
    {
        dynamic app = excel.Application;
        var given = questions.Steps.FirstOrDefault() is { Kind: StepKind.Book } named
            ? Path.GetFullPath(Path.Combine(folder ?? Directory.GetCurrentDirectory(), named.Text)) : null;
        if (given != null && !File.Exists(given))
            throw new FileNotFoundException($"No such workbook: {given}");
        dynamic book = given != null ? excel.Open(given) : app.Workbooks.Add();
        try
        {
            app.Calculation = CalculationAutomatic;
            var sheets = new Dictionary<string, dynamic>(StringComparer.OrdinalIgnoreCase);
            // The cells a format was tried on and refused: a question about one of them says so.
            var refused = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            dynamic Sheet(string name)
            {
                if (sheets.TryGetValue(name, out var found))
                    return found;
                dynamic sheet;
                if (given != null)
                {
                    // A workbook that is there has its sheets: "Sheet1" before any is named means its first.
                    sheet = questions.Steps.Any(s => s.Kind == StepKind.Sheet) || Has(book, name) ? book.Worksheets[name] : book.Worksheets[1];
                    sheets[name] = sheet;
                    return sheet;
                }
                if (sheets.Count == 0)
                {
                    sheet = book.Worksheets[1];
                    while ((int)book.Worksheets.Count > 1)
                        book.Worksheets[2].Delete();
                }
                else
                    sheet = book.Worksheets.Add(After: book.Worksheets[book.Worksheets.Count]);
                sheet.Name = name;
                sheets[name] = sheet;
                return sheet;
            }

            var answers = new Dictionary<int, string>();
            // The lines that sort or filter which Excel refused, with its words.
            var refusedSteps = new Dictionary<int, string>();
            var refusedOperations = new Dictionary<int, string>();
            foreach (var step in questions.Steps)
            {
                try
                {
                    // The workbook is named before any of its sheets is.
                    dynamic? sheet = step.Kind == StepKind.Book ? null : Sheet(step.Sheet);
                    switch (step.Kind)
                    {
                        case StepKind.Sheet or StepKind.Book:
                            break;
                        case StepKind.Iterate:
                            {
                                var parts = step.Text.Split(' ');
                                if (parts[0] == "off")
                                    app.Iteration = false;
                                else
                                {
                                    app.MaxIterations = int.Parse(parts[0], System.Globalization.CultureInfo.InvariantCulture);
                                    app.MaxChange = double.Parse(parts[1], System.Globalization.CultureInfo.InvariantCulture);
                                    app.Iteration = true;
                                }
                                break;
                            }
                        case StepKind.Lotus:
                            sheet!.TransitionExpEval = step.Text == "on";
                            break;
                        case StepKind.Compatibility:
                            book.CompatibilityVersion = step.Text == "1" ? 1 : 2;
                            break;
                        case StepKind.Calculation:
                            app.Calculation = step.Text == "manual" ? CalculationManual : CalculationAutomatic;
                            break;
                        case StepKind.Zoom:
                            sheet!.Activate();
                            book.Windows[1].Zoom = (double)step.Value!;
                            break;
                        case StepKind.Value:
                            Put(sheet.Range[step.Target], step.Value);
                            break;
                        case StepKind.Block:
                            {
                                // The first cell alone: an offset of the whole range would be a range of its size again, and each value would fill it.
                                dynamic first = sheet.Range[step.Target].Cells[1, 1];
                                var block = step.Block!;
                                for (var r = 0; r < block.Length; r++)
                                {
                                    for (var c = 0; c < block[r].Length; c++)
                                    {
                                        if (block[r][c] is { } item)
                                            Put(first.Offset[r, c], item);
                                    }
                                }
                                break;
                            }
                        case StepKind.Formula:
                            sheet.Range[step.Target].Formula2 = step.Text;
                            break;
                        case StepKind.LegacyFormula:
                            sheet.Range[step.Target].Formula = step.Text;
                            break;
                        case StepKind.ArrayFormula:
                            EnterArray(sheet.Range[step.Target], step.Text);
                            break;
                        case StepKind.Format or StepKind.LocalFormat:
                            for (var attempt = 0; ; attempt++)
                            {
                                try
                                {
                                    if (step.Kind == StepKind.Format)
                                        English(sheet.Range[step.Target], "NumberFormat", step.Text);
                                    else
                                        sheet.Range[step.Target].NumberFormatLocal = step.Text;
                                    refused.Remove(step.Sheet + "!" + step.Target);
                                }
                                catch (COMException e) when (ExcelSession.IsBusy(e) && attempt < 100)
                                {
                                    // Excel was not listening: that is no answer about the format.
                                    excel.WaitReady();
                                    continue;
                                }
                                catch (COMException e) when (step.Try && e.HResult == unchecked((int)0x800A03EC))
                                {
                                    refused.Add(step.Sheet + "!" + step.Target);
                                }
                                break;
                            }
                            break;
                        case StepKind.Width:
                            sheet.Range[step.Target].ColumnWidth = (double)step.Value!;
                            break;
                        case StepKind.Align:
                            {
                                var align = Alignment.Read(step.Text)!;
                                dynamic range = sheet.Range[step.Target];
                                range.HorizontalAlignment = Horizontals[Array.IndexOf(Alignment.Kinds, align.Horizontal)];
                                if (align.Indent > 0)
                                    range.IndentLevel = align.Indent;
                                if (align.Shrink)
                                    range.ShrinkToFit = true;
                                if (align.Wrap)
                                    range.WrapText = true;
                                if (align.Stacked)
                                    range.Orientation = Stacked;
                                else if (align.Rotate != 0)
                                    range.Orientation = align.Rotate;
                                break;
                            }
                        case StepKind.Merge:
                            sheet.Range[step.Target].Merge();
                            break;
                        case StepKind.Unlocked:
                            sheet.Range[step.Target].Locked = false;
                            break;
                        case StepKind.Height:
                            sheet.Range[step.Target].RowHeight = (double)step.Value!;
                            break;
                        case StepKind.Hide:
                            (char.IsLetter(step.Target[0]) ? sheet.Columns[step.Target] : sheet.Rows[step.Target]).Hidden = true;
                            break;
                        case StepKind.GoalSeek:
                            sheet.Range[step.Target].GoalSeek((double)step.Value!, sheet.Range[step.Text]);
                            break;
                        case StepKind.DataTable:
                            {
                                var inputs = step.Text.Split(',');
                                dynamic range = sheet.Range[step.Target];
                                if (inputs[0].Length > 0 && inputs[1].Length > 0)
                                    range.Table(sheet.Range[inputs[0]], sheet.Range[inputs[1]]);
                                else if (inputs[0].Length > 0)
                                    range.Table(RowInput: sheet.Range[inputs[0]]);
                                else
                                    range.Table(ColumnInput: sheet.Range[inputs[1]]);
                                break;
                            }
                        case StepKind.Font:
                            sheet.Range[step.Target].Font.Name = step.Text;
                            sheet.Range[step.Target].Font.Size = (double)step.Value!;
                            if (step.Bold)
                                sheet.Range[step.Target].Font.Bold = true;
                            if (step.Italic)
                                sheet.Range[step.Target].Font.Italic = true;
                            break;
                        case StepKind.Name:
                            {
                                // Names take their formulas in Excel's own language where those have separators
                                // (a function's arguments, an array's items): a cell far away translates the text.
                                dynamic far = sheet.Range["XFD1048576"];
                                far.Formula2 = step.Text;
                                var local = (string)far.Formula2Local;
                                far.ClearContents();
                                if (step.Local)
                                    sheet.Names.Add(Name: step.Target, RefersToLocal: local);
                                else
                                    book.Names.Add(Name: step.Target, RefersToLocal: local);
                                break;
                            }
                        case StepKind.Table:
                            {
                                var parts = step.Text.Split(';', StringSplitOptions.TrimEntries);
                                try
                                {
                                    dynamic table = sheet.ListObjects.Add(SourceType: 1, Source: sheet.Range[parts[0]], XlListObjectHasHeaders: parts.Contains("noheader") ? 2 : 1);
                                    table.Name = step.Target;
                                }
                                catch (System.Runtime.InteropServices.COMException e)
                                {
                                    refusedSteps[step.Line] = e.Message;
                                }
                                break;
                            }
                        case StepKind.Sort or StepKind.Filter or StepKind.ShowAll or StepKind.Reapply or StepKind.Unfilter or StepKind.Advanced:
                            SortFilter(book, sheet, step, refusedSteps);
                            break;
                        case StepKind.Operation:
                            Operate(book, sheet, step, refusedOperations);
                            break;
                        case StepKind.Make:
                            MakeStep(app, book, sheet, step, refusedOperations);
                            break;
                        case StepKind.Question when step.Mode == QuestionMode.Looks:
                            excel.WaitReady();
                            answers[step.Line] = Looks(step, sheet, refusedOperations);
                            break;
                        case StepKind.Question when step.Mode == QuestionMode.Cells:
                            excel.WaitReady();
                            answers[step.Line] = Cells(step, sheet, refusedOperations);
                            break;
                        case StepKind.Question when step.Mode == QuestionMode.Place:
                            excel.WaitReady();
                            answers[step.Line] = Place(step, sheet);
                            break;
                        case StepKind.Question when step.Mode is QuestionMode.Markup or QuestionMode.Tables:
                            excel.WaitReady();
                            answers[step.Line] = Markup(step, book, sheet, refusedSteps);
                            break;
                        case StepKind.Question when step.Mode == QuestionMode.Show:
                            excel.WaitReady();
                            answers[step.Line] = Show(step, sheet!.Range[step.Target], refused.Contains(step.Sheet + "!" + step.Target), ZoomOf(book, sheet));
                            break;
                        case StepKind.Question:
                            {
                                dynamic cell = sheet.Range[step.Target];
                                var files = Path.GetFullPath(folder ?? Directory.GetCurrentDirectory());
                                var text = step.Text.Replace(Questions.Files, files, StringComparison.Ordinal);
                                try
                                {
                                    if (step.Mode == QuestionMode.Array)
                                        EnterArray(cell, text);
                                    else if (step.Mode == QuestionMode.Legacy)
                                        cell.Formula = text;
                                    else
                                        cell.Formula2 = text;
                                    excel.WaitReady();
                                    // What is read from a file comes after the calculation.
                                    for (var i = 0; text != step.Text && i < 100 && Waits(cell); i++)
                                    {
                                        Thread.Sleep(100);
                                        excel.WaitReady();
                                    }
                                    answers[step.Line] = Read(step, cell, null);
                                    if (text != step.Text)
                                        answers[step.Line] = answers[step.Line].Replace(files.Replace("\\", "\\\\"), Questions.Files, StringComparison.Ordinal);
                                }
                                finally
                                {
                                    // The next question finds the sheet as the lines before left it.
                                    cell.ClearContents();
                                }
                                break;
                            }
                    }
                }
                catch (Exception e) when (e is COMException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException or ArgumentException or InvalidCastException && !ExcelSession.IsBusy(e))
                {
                    var problem = e is COMException { HResult: unchecked((int)0x800A03EC) } ? "Excel does not take it" : e.Message;
                    if (step.Kind == StepKind.Question)
                        answers[step.Line] = Read(step, null, problem);
                    else
                        throw new InvalidOperationException($"line {step.Line} ({step.Source}): {problem}");
                }
            }

            var lines = new List<string>();
            using (var buffer = new MemoryStream())
            {
                using (var json = new Utf8JsonWriter(buffer, new JsonWriterOptions { Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping }))
                {
                    json.WriteStartObject();
                    json.WriteString("hash", questions.Hash);
                    json.WriteString("excel", excel.Version);
                    // The clock NOW and TODAY read, and the year of a date written without one.
                    json.WriteString("asked", DateTime.Now.ToString("yyyy-MM-dd'T'HH:mm:ss", System.Globalization.CultureInfo.InvariantCulture));
                    json.WriteString("language", Convert.ToString(app.International[5], System.Globalization.CultureInfo.InvariantCulture) is "," ? "list separator ';'" : "list separator ','");
                    json.WriteString("decimal", Convert.ToString(app.International[3], System.Globalization.CultureInfo.InvariantCulture));
                    json.WriteEndObject();
                }
                lines.Add(Encoding.UTF8.GetString(buffer.ToArray()));
            }
            foreach (var step in questions.Steps.Where(s => s.Kind == StepKind.Question))
                lines.Add(answers[step.Line]);
            return lines;
        }
        finally
        {
            // The calculation's options are Excel's, not the workbook's: the next questions find them as Excel gives them.
            if (questions.Steps.Any(s => s.Kind is StepKind.Iterate or StepKind.Calculation))
            {
                try
                {
                    (app.Iteration, app.MaxIterations, app.MaxChange) = (false, 100, 0.001);
                    app.Calculation = CalculationAutomatic;
                }
                catch (COMException)
                {
                }
            }
            book.Close(SaveChanges: false);
            Marshal.FinalReleaseComObject(book);
        }
    }

    static readonly System.Globalization.CultureInfo UnitedStates = System.Globalization.CultureInfo.GetCultureInfo(1033);

    /// <summary>
    /// Reads or sets a property the way Visual Basic does: as English (United States). A number format is taken and
    /// given in English notation only that way; asked without a language, Excel answers in its own ("TT.MM.JJJJ").
    /// </summary>
    static object? English(object target, string property, object? value = null)
    {
        try
        {
            return target.GetType().InvokeMember(property, value == null ? System.Reflection.BindingFlags.GetProperty : System.Reflection.BindingFlags.SetProperty,
                null, target, value == null ? null : [value], UnitedStates);
        }
        catch (System.Reflection.TargetInvocationException e) when (e.InnerException is COMException inner)
        {
            throw inner;
        }
    }

    static bool Has(dynamic book, string sheet)
    {
        foreach (dynamic candidate in book.Worksheets)
        {
            if (string.Equals((string)candidate.Name, sheet, StringComparison.OrdinalIgnoreCase))
                return true;
        }
        return false;
    }

    /// <summary>
    /// What a cell holds and shows, as a JSON line: its value, the text it shows, its number format in English notation
    /// and in Excel's own language, how wide its column is (in characters of the default font, and in points), and its font.
    /// </summary>
    /// <summary>The zoom a sheet's window shows it at, in percent; 100 where Excel does not say.</summary>
    static double ZoomOf(dynamic book, dynamic sheet)
    {
        try
        {
            sheet.Activate();
            return Convert.ToDouble(book.Windows[1].Zoom, System.Globalization.CultureInfo.InvariantCulture);
        }
        catch (Exception e) when (e is COMException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException or InvalidCastException or FormatException && !ExcelSession.IsBusy(e))
        {
            return 100;
        }
    }

    /// <summary>Excel's numbers for the horizontal alignments, in the order of <see cref="Alignment.Kinds"/>, and for letters one below the other.</summary>
    static readonly int[] Horizontals = [1, -4131, -4108, -4152, 5, -4130, 7, -4117];
    const int Stacked = -4166;

    /// <summary>A cell's alignment as an align line writes it.</summary>
    static Alignment AlignmentOf(dynamic cell)
    {
        var invariant = System.Globalization.CultureInfo.InvariantCulture;
        var kind = Array.IndexOf(Horizontals, Convert.ToInt32(cell.HorizontalAlignment, invariant));
        var turned = Convert.ToInt32(cell.Orientation, invariant);
        // Excel answers -4128 for a text that lies as usual, -4171 and -4170 for one turned up or down.
        var degrees = turned switch { -4128 or Stacked => 0, -4171 => 90, -4170 => -90, _ => turned };
        return new Alignment(Alignment.Kinds[Math.Max(kind, 0)], Convert.ToInt32(cell.IndentLevel, invariant), cell.ShrinkToFit is true, cell.WrapText is true, degrees, turned == Stacked);
    }

    static string Show(Step step, dynamic cell, bool refused, double zoom)
    {
        var invariant = System.Globalization.CultureInfo.InvariantCulture;
        using var buffer = new MemoryStream();
        using (var json = new Utf8JsonWriter(buffer, new JsonWriterOptions { Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping }))
        {
            json.WriteStartObject();
            json.WriteString("q", step.Source);
            json.WriteString("at", step.Sheet + "!" + step.Target);
            if (refused)
                json.WriteString("refused", "format");
            json.WritePropertyName("v");
            Write(json, cell.Value2);
            json.WriteString("t", (string)cell.Text);
            json.WriteString("format", Convert.ToString(English(cell, "NumberFormat"), invariant) ?? "");
            json.WriteString("local", Convert.ToString(cell.NumberFormatLocal, invariant) ?? "");
            json.WriteNumber("width", Convert.ToDouble(cell.ColumnWidth, invariant));
            json.WriteNumber("points", Convert.ToDouble(cell.Width, invariant));
            json.WriteString("font", $"{Convert.ToString(cell.Font.Name, invariant)} {Convert.ToString(cell.Font.Size, invariant)}");
            if (cell.Font.Bold is true)
                json.WriteBoolean("bold", true);
            if (cell.Font.Italic is true)
                json.WriteBoolean("italic", true);
            if (zoom != 100)
                json.WriteNumber("zoom", zoom);
            var align = AlignmentOf(cell).ToString();
            if (align != "general")
                json.WriteString("align", align);
            if (cell.MergeCells is true)
            {
                // A merged cell is as wide as its columns together.
                json.WriteNumber("across", Convert.ToDouble(cell.MergeArea.Width, invariant));
            }
            if (align.Contains("rotate") || align.Contains("stacked"))
                json.WriteNumber("height", Convert.ToDouble(cell.MergeArea.Height, invariant));
            json.WriteEndObject();
        }
        return Encoding.UTF8.GetString(buffer.ToArray());
    }

    /// <summary>A question's answer as a JSON line: what its cell (or the cells it spilled into, or its array's range) holds, or why Excel refused it.</summary>
    static string Read(Step step, dynamic? cell, string? problem)
    {
        using var buffer = new MemoryStream();
        using (var json = new Utf8JsonWriter(buffer, new JsonWriterOptions { Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping }))
        {
            json.WriteStartObject();
            json.WriteString("q", step.Source);
            json.WriteString("at", step.Sheet + "!" + step.Target);
            if (problem != null || cell == null)
                json.WriteString("refused", problem ?? "");
            else
            {
                dynamic first = step.Mode == QuestionMode.Array ? cell.Cells[1, 1] : cell;
                dynamic range = cell;
                if (step.Mode != QuestionMode.Array)
                {
                    try
                    {
                        if (first.HasSpill is true)
                            range = first.SpillingToRange;
                    }
                    catch (Exception e) when (e is COMException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException)
                    {
                    }
                }
                int rows = (int)range.Rows.Count, columns = (int)range.Columns.Count;
                if (rows * (long)columns == 1)
                {
                    json.WritePropertyName("v");
                    Write(json, range.Value2);
                }
                else
                {
                    json.WriteNumber("rows", rows);
                    json.WriteNumber("columns", columns);
                    json.WriteStartArray("v");
                    var grid = (Array)range.Value2;
                    for (var r = 1; r <= rows; r++)
                    {
                        for (var c = 1; c <= columns; c++)
                            Write(json, grid.GetValue(r, c));
                    }
                    json.WriteEndArray();
                }
                json.WriteString("t", (string)first.Text);
                Rich(json, range, rows, columns);
                var formula = Convert.ToString(first.Formula2, System.Globalization.CultureInfo.InvariantCulture) ?? "";
                json.WriteString("f", formula);
                // The formula in Excel's own language, as the formula bar shows it and FORMULATEXT gives it.
                var own = Convert.ToString(first.Formula2Local, System.Globalization.CultureInfo.InvariantCulture) ?? "";
                if (own != formula)
                    json.WriteString("fl", own);
                var older = Convert.ToString(first.Formula, System.Globalization.CultureInfo.InvariantCulture) ?? "";
                if (older != formula)
                    json.WriteString("older", older);
                // The format Excel gave the cell with the formula (a date's, a percentage's); the general one is named in Excel's language.
                var format = Convert.ToString(first.NumberFormat, System.Globalization.CultureInfo.InvariantCulture) ?? "";
                if (format != "General" && format != Convert.ToString(first.Application.International[26], System.Globalization.CultureInfo.InvariantCulture))
                    json.WriteString("format", format);
            }
            json.WriteEndObject();
        }
        return Encoding.UTF8.GetString(buffer.ToArray());
    }

    /// <summary>
    /// The texts of the cells that hold rich values (entities, pictures, links, numbers with a format of their own), whose
    /// values are errors or plain ones: a text for a single cell, a list of them for several, null among them for a plain value.
    /// </summary>
    static void Rich(Utf8JsonWriter json, dynamic range, int rows, int columns)
    {
        if (range.HasRichDataType is false)
            return;
        json.WritePropertyName("rich");
        if (rows * (long)columns == 1)
        {
            json.WriteStringValue(RichText(range));
            return;
        }
        json.WriteStartArray();
        for (var r = 1; r <= rows; r++)
        {
            for (var c = 1; c <= columns; c++)
            {
                if (RichText(range.Cells[r, c]) is string text)
                    json.WriteStringValue(text);
                else
                    json.WriteNullValue();
            }
        }
        json.WriteEndArray();
    }

    /// <summary>What a cell shows that holds a rich value, a picture its alternative text; null for a plain value.</summary>
    static string? RichText(dynamic cell) =>
        cell.HasRichDataType is not true ? null : (string)cell.Text is { Length: > 0 } text || cell.HasFormula is true ? (string)cell.Text : Convert.ToString(cell.Formula2, System.Globalization.CultureInfo.InvariantCulture);

    /// <summary>
    /// Enters an array formula for a range. FormulaArray reads its text in Excel's own language (function names,
    /// separators), unlike the other formula properties: the first cell translates it.
    /// </summary>
    static void EnterArray(dynamic range, string formula)
    {
        dynamic first = range.Cells[1, 1];
        first.Formula2 = formula;
        var local = (string)first.Formula2Local;
        first.ClearContents();
        range.FormulaArray = local;
    }

    /// <summary>Gives a cell a constant: texts with the apostrophe in front that keeps Excel from reading them as something else.</summary>
    static void Put(dynamic cell, object value)
    {
        switch (value)
        {
            case string text:
                cell.Value2 = "'" + text;
                break;
            case FreeSlate.Xlsx.CellError error:
                cell.Value2 = new ErrorWrapper(unchecked((int)0x800A0000) + 2000 + (int)error);
                break;
            default:
                cell.Value2 = value;
                break;
        }
    }

    /// <summary>
    /// A number in the fewest digits that read back as the same number: .NET's shortest form does not always (2^-25
    /// comes out as 2.980232238769531E-08, one step below), seventeen digits always do.
    /// </summary>
    internal static string Exact(double number)
    {
        var text = number.ToString("R", System.Globalization.CultureInfo.InvariantCulture);
        return double.Parse(text, System.Globalization.CultureInfo.InvariantCulture).Equals(number) ? text : number.ToString("G17", System.Globalization.CultureInfo.InvariantCulture);
    }

    /// <summary>A value as the answers write it: a number, a text, true or false, null for an empty cell, {"e": "#DIV/0!"} for an error.</summary>
    static void Write(Utf8JsonWriter json, object? value)
    {
        switch (value)
        {
            case null: json.WriteNullValue(); break;
            case double number: json.WriteRawValue(Exact(number)); break;
            case string text: json.WriteStringValue(text); break;
            case bool logical: json.WriteBooleanValue(logical); break;
            case int error:
                json.WriteStartObject();
                var code = error - unchecked((int)0x800A0000) - 2000;
                json.WriteString("e", code is >= 0 and < 256 && Enum.IsDefined((FreeSlate.Xlsx.CellError)code) ? FreeSlate.Xlsx.CellErrors.Text((FreeSlate.Xlsx.CellError)code) : $"#{code + 2000}");
                json.WriteEndObject();
                break;
            default: json.WriteStringValue(Convert.ToString(value, System.Globalization.CultureInfo.InvariantCulture)); break;
        }
    }
}
