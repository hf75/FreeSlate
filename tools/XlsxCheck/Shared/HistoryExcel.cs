using System.Globalization;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Formats;
using XlsxCheck.Excel;
using XlsxCheck.Make;

namespace XlsxCheck.Shared;

/// <summary>
/// Excel's side of the scripts in questions/history: it shares the workbook a block begins with, changes and saves it for each user
/// (their names are put into the file afterwards, Excel only knows its own), and answers the questions on copies of it.
/// </summary>
[SupportedOSPlatform("windows")]
sealed class HistoryExcel(ExcelSession excel, string folder)
{
    // XlSaveAsAccessMode, XlHighlightChangesTime, XlDirection, XlInsertShiftDirection and XlPattern of Excel's object model.
    const int Shared = 2, AllChanges = 2, SinceMyLastSave = 1, NotYetReviewed = 3, Down = -4121, Up = -4162, NoPattern = -4142;

    readonly dynamic app = excel.Application;

    /// <summary>The name of the user of this Excel, which goes into no answer.</summary>
    readonly string user = (string)excel.Application.UserName;

    string Path(string name) => System.IO.Path.Combine(folder, name);

    string Hide(string text) => user.Length == 0 ? text : text.Replace(user, HistoryBlock.Host, StringComparison.Ordinal);

    /// <summary>What Excel makes of a block's lines, and what it says of that: what it refused, and what the cells and names hold otherwise than before.</summary>
    public (byte[] File, List<string> Facts) Make(HistoryBlock block, byte[] from)
    {
        var (start, shared) = (Path("Base.xlsx"), Path("Shared.xlsx"));
        File.WriteAllBytes(start, from);
        File.Delete(shared);
        var facts = new List<string>();
        List<int> saves = [0];
        dynamic book = Open(start);
        try
        {
            book.SaveAs(Filename: shared, FileFormat: 51, AddToMru: false, AccessMode: Shared);
            SortedDictionary<string, string> before = Cells(book, block.Formats);
            for (var turn = 0; turn < block.Turns.Count; turn++)
            {
                var (by, lines) = block.Turns[turn];
                dynamic sheet = book.Worksheets[1];
                foreach (var line in lines)
                {
                    // Excel remembers more of what its own user did than the file does: the name a sheet had before it got its first one.
                    if (line.Op == "open")
                    {
                        ExcelSession.Close(book);
                        book = Open(shared);
                        sheet = book.Worksheets[1];
                        continue;
                    }
                    try { sheet = Do(book, sheet, line); }
                    catch (Exception e) when (IsRefusal(e)) { facts.Add($"refused {by}: {line.Source}"); }
                }
                book.Save();
                // Excel writes nothing for a turn that changed nothing.
                if (HistoryFacts.Count(Read(shared)) > saves.Count)
                    saves.Add(turn + 1);
            }
            facts.AddRange(HistoryFacts.Changed(before, Cells(book, block.Formats)));
        }
        finally { ExcelSession.Close(book); }
        return (HistoryFacts.Told(File.ReadAllBytes(shared), block, saves), facts);
    }

    static bool IsRefusal(Exception e) => e is COMException or System.Reflection.TargetInvocationException { InnerException: COMException } or ArgumentException && !ExcelSession.IsBusy(e) && !IsGone(e);

    /// <summary>
    /// Whether Excel ended over a question: nobody is there any more to answer (RPC_S_SERVER_UNAVAILABLE, RPC_S_CALL_FAILED, RPC_E_DISCONNECTED).
    /// It does so now and then as it makes a list, of a workbook it had listed before and lists again when asked anew.
    /// </summary>
    public static bool IsGone(Exception e) => (e.InnerException ?? e).HResult is unchecked((int)0x800706BA) or unchecked((int)0x800706BE) or unchecked((int)0x80010108);

    /// <summary>Opens a workbook that can be changed: Excel tells no history of one that is opened read-only.</summary>
    dynamic Open(string path)
    {
        dynamic book = app.Workbooks.Open(Filename: path, UpdateLinks: 0, ReadOnly: false, IgnoreReadOnlyRecommended: true, Notify: false, AddToMru: false);
        excel.WaitReady();
        return book;
    }

    /// <summary>What Excel says to a question about a file: to one command after the other on a copy of it.</summary>
    public List<string> Ask(HistoryBlock block, HistoryQuestion question, byte[] file)
    {
        var path = Path("Shared.xlsx");
        File.WriteAllBytes(path, file);
        var facts = new List<string>();
        dynamic? book = Open(path);
        void Close()
        {
            if (book != null)
                ExcelSession.Close(book);
            book = null;
        }
        try
        {
            if (Excel.Edits.Repaired(book) is string caption)
                throw new InvalidOperationException("Excel repairs the workbook: " + caption);
            foreach (var command in question.Commands)
            {
                object when = command.Get("when") switch { null => command.Op == "list" ? AllChanges : Type.Missing, "review" => NotYetReviewed, "saved" => SinceMyLastSave, var day => HistoryBlock.Day(day)!.Value.ToShortDateString() };
                object who = (object?)command.Get("who") ?? Type.Missing, where = (object?)command.Get("where") ?? Type.Missing;
                if (command.Op == "open")
                {
                    Close();
                    continue;
                }
                book ??= Open(path);
                // Excel takes a place for one of the sheet that is shown.
                if (command.Op == "sheet")
                {
                    book.Worksheets[command[0]].Activate();
                    continue;
                }
                if (command.Op == "list")
                {
                    facts.AddRange(List(book, when, who, where));
                    Close();
                    continue;
                }
                SortedDictionary<string, string> before = Cells(book, block.Formats);
                try
                {
                    if (command.Op == "accept")
                        book.AcceptAllChanges(when, who, where);
                    else
                        book.RejectAllChanges(when, who, where);
                }
                catch (Exception e) when (IsRefusal(e))
                {
                    facts.Add("refused " + command.Source);
                    continue;
                }
                facts.AddRange(HistoryFacts.Changed(before, Cells(book, block.Formats)));
                book.Save();
                var after = Read(path);
                facts.AddRange(HistoryEngine.Difference(file, after));
                file = after;
            }
        }
        finally
        {
            try { Close(); }
            catch (Exception e) when (IsGone(e)) { }
        }
        return facts.ConvertAll(Hide);
    }

    /// <summary>A file Excel has open.</summary>
    static byte[] Read(string path)
    {
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        using var buffer = new MemoryStream();
        stream.CopyTo(buffer);
        return buffer.ToArray();
    }

    /// <summary>The lines of the sheet "History" Excel makes; it goes when the workbook is closed.</summary>
    static List<string> List(dynamic book, object when, object who, object where)
    {
        var lines = new List<string>();
        int before = book.Worksheets.Count;
        book.HighlightChangesOptions(when, who, where);
        book.ListChangesOnNewSheet = true;
        if ((int)book.Worksheets.Count == before)
            return lines;
        // Number, date, time, who, change, sheet, place, new, old, type, to which; the last line says until when.
        dynamic list = book.Worksheets[book.Worksheets.Count].UsedRange;
        object[,] values = list.Value2;
        // A number is a number of the list with a format, a text one with an apostrophe where it could be taken for something else.
        string Held(int r, int c) => values[r, c] switch
        {
            double number => Format((object)list.Cells[r, c]).Format(number, Culture.DeDE).Text,
            bool logical => logical ? "WAHR" : "FALSCH",
            int => (string)list.Cells[r, c].Text,
            var other => Text(other) is var text && text.StartsWith('\'') ? text[1..] : text,
        };
        for (var r = 2; r <= values.GetLength(0) - 2; r++)
            lines.Add(HistoryFacts.Listed(new[] { 1, 4, 5, 6, 7, 8, 9, 10, 11 }.Select(c => Held(r, c))));
        return lines;
    }

    /// <summary>The number format of a cell, which Excel names by its American code.</summary>
    static NumberFormat Format(object cell) => NumberFormat.Entered((string)ExcelSession.Get(cell, "NumberFormat")!, Culture.DeDE) ?? NumberFormat.General;

    /// <summary>What a cell's format says (see <see cref="HistoryFacts.Look"/>).</summary>
    static string Look(dynamic cell)
    {
        uint? fill = (int)cell.Interior.Pattern == NoPattern ? null : (uint)(double)cell.Interior.Color;
        return HistoryFacts.Look(Format((object)cell), (bool)cell.Font.Bold, (bool)cell.Font.Italic, fill is { } color ? (color & 0xFF) << 16 | color & 0xFF00 | color >> 16 & 0xFF : null);
    }

    static string Text(object? value) => value switch
    {
        null => "", double number => number.ToString("R", CultureInfo.InvariantCulture), bool logical => logical ? "TRUE" : "FALSE", int error => CellErrors.Text((CellError)(error - unchecked((int)0x800A0000) - 2000)),
        var other => Convert.ToString(other, CultureInfo.InvariantCulture)!,
    };

    /// <summary>What the cells and names of a workbook hold (see <see cref="HistoryFacts.Cells"/>).</summary>
    public SortedDictionary<string, string> Cells(dynamic book, bool formats)
    {
        var facts = new SortedDictionary<string, string>(StringComparer.Ordinal);
        var sheets = new List<string>();
        foreach (dynamic sheet in book.Worksheets)
        {
            sheets.Add((string)sheet.Name);
            dynamic used = sheet.UsedRange;
            int row = used.Row, column = used.Column, rows = used.Rows.Count, columns = used.Columns.Count;
            object formulas = used.Formula2, values = used.Value2;
            for (var r = 0; r < rows; r++)
            {
                for (var c = 0; c < columns; c++)
                {
                    var (formula, value) = formulas is object[,] all ? (all[r + 1, c + 1], ((object[,])values)[r + 1, c + 1]) : (formulas, values);
                    var held = formula is string { Length: > 1 } text && text[0] == '=' ? text : Text(value);
                    HistoryFacts.Put(facts, $"{sheets[^1]}!{new CellRef(row + r - 1, column + c - 1)}", held, formats ? Look(used.Cells[r + 1, c + 1]) : "");
                }
            }
        }
        facts["sheets"] = string.Join(", ", sheets);
        foreach (dynamic name in book.Names)
        {
            // A name of a view of the workbook is none of the user's.
            if ((bool)name.Visible && !((string)name.Name).Contains(".wvu.", StringComparison.Ordinal))
                facts["name " + (string)name.Name] = (string)name.RefersTo;
        }
        return facts;
    }

    /// <summary>What Excel reads in the cells of a file.</summary>
    public SortedDictionary<string, string> Cells(byte[] file, bool formats)
    {
        var path = Path("Shared.xlsx");
        File.WriteAllBytes(path, file);
        dynamic book = Open(path);
        try { return Cells(book, formats); }
        finally { ExcelSession.Close(book); }
    }

    /// <summary>Does a line: the words of the scripts in questions/make, and those of <see cref="HistoryEngine"/>. Gives the sheet the next one is about.</summary>
    dynamic Do(dynamic book, dynamic sheet, MakeLine line)
    {
        dynamic Last() => book.Worksheets[book.Worksheets.Count];
        switch (line.Op)
        {
            case "sheet":
                return book.Worksheets[line[0]];
            case "insert" or "delete":
            {
                var area = RangeRef.Parse(line[0]);
                dynamic range = sheet.Range[line[0]];
                if (line.Op == "insert")
                    _ = area.IsWholeRows || area.IsWholeColumns ? range.Insert() : range.Insert(Down);
                else
                    _ = area.IsWholeRows || area.IsWholeColumns ? range.Delete() : range.Delete(Up);
                break;
            }
            case "move":
                sheet.Range[line[0]].Cut((line.Get("to") is { } to ? book.Worksheets[to] : sheet).Range[line[1]]);
                break;
            case "enter":
                sheet.Range[line[0]].FormulaLocal = line[1];
                break;
            case "clear":
                sheet.Range[line[0]].ClearContents();
                break;
            case "array":
                sheet.Range[line[0]].FormulaArray = line[1];
                break;
            case "add-sheet":
                sheet = book.Worksheets.Add(After: Last());
                sheet.Name = line[0];
                return sheet;
            case "rename":
                book.Worksheets[line[0]].Name = line[1];
                break;
            case "move-sheet":
                book.Worksheets[line[0]].Move(book.Worksheets[line[1]]);
                break;
            case "delete-sheet":
                book.Worksheets[line[0]].Delete();
                break;
            case "copy-sheet":
                book.Worksheets[line[0]].Copy(After: Last());
                break;
            case "sort":
                sheet.Range[line[0]].Sort(Key1: sheet.Range[line[0]].Cells[1, 1], Order1: 1, Header: 2);
                break;
            case "table":
                sheet.ListObjects.Add(1, sheet.Range[line[0]], Type.Missing, 1);
                break;
            case "duplicates":
                sheet.Range[line[0]].RemoveDuplicates(1, 2);
                break;
            case "split":
                sheet.Range[line[0]].TextToColumns();
                break;
            case "subtotal":
                sheet.Range[line[0]].Subtotal(1, -4157, new object[] { RangeRef.Parse(line[0]).Columns });
                break;
            case "data-table":
                sheet.Range[line[0]].Table(line.Get("row") is { } row ? sheet.Range[row] : Type.Missing, line.Get("column") is { } column ? sheet.Range[column] : Type.Missing);
                break;
            case "thread":
                sheet.Range[line[0]].AddCommentThreaded(line[1]);
                break;
            default:
                MakeExcel.Apply(app, book, sheet, line);
                break;
        }
        return sheet;
    }
}
