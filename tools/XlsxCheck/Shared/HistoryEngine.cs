using System.Globalization;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Pivot;
using FreeSlate.Xlsx.Sharing;
using XlsxCheck.Make;

namespace XlsxCheck.Shared;

/// <summary>The engine's side of the scripts in questions/history.</summary>
public static class HistoryEngine
{
    /// <summary>
    /// The workbook every block begins with: numbers in A1:A12 and texts beside them on the sheet Data, formulas that name some of them,
    /// one of them on the sheet More; and what the block does before it is shared.
    /// </summary>
    public static byte[] Base(HistoryBlock block)
    {
        using var book = Workbook.Create("Data", "More");
        book.Culture = Culture.DeDE;
        var data = book.Sheets[0];
        for (var r = 0; r < 12; r++)
        {
            data.SetValue(r, 0, r + 1);
            data.SetValue(r, 1, "t" + (r + 1).ToString(CultureInfo.InvariantCulture));
        }
        data.SetFormula("C2", "=A5*2");
        data.SetFormula("C3", "=SUM(A4:A6)");
        book.Sheets[1].SetFormula("A1", "=Data!A5+1");
        var sheet = data;
        foreach (var line in block.Before)
            Do(book, ref sheet, line);
        return book.ToArray();
    }

    /// <summary>The workbook shared and changed by one user after the other, and the lines that were refused.</summary>
    public static (byte[] File, List<string> Refused) Make(HistoryBlock block, byte[] from)
    {
        var refused = new List<string>();
        byte[] file;
        using (var book = Open(from, HistoryBlock.Host, 0))
        {
            if (!book.IsShared)
                book.Share();
            file = book.ToArray();
        }
        for (var turn = 0; turn < block.Turns.Count; turn++)
        {
            var (user, lines) = block.Turns[turn];
            using var book = Open(file, user, turn + 1);
            var sheet = book.Sheets[0];
            foreach (var line in lines)
            {
                try { Do(book, ref sheet, line); }
                catch (InvalidOperationException) { refused.Add($"refused {user}: {line.Source}"); }
            }
            file = book.ToArray();
        }
        return (file, refused);
    }

    /// <summary>What a block's workbook says of its changes: what was refused, what it holds otherwise than before, and its history.</summary>
    public static List<string> Facts(HistoryBlock block, byte[] start, byte[] file, List<string> refused)
    {
        using var before = Workbook.Open(start);
        using var after = Workbook.Open(file);
        return [.. refused, .. HistoryFacts.Changed(HistoryFacts.Cells(before, block.Formats), HistoryFacts.Cells(after, block.Formats)), .. HistoryFacts.Saves(file, 1).SelectMany(s => s)];
    }

    static Workbook Open(byte[] file, string user, int turn)
    {
        var book = Workbook.Open(file);
        book.UserName = user;
        book.FileName = "Shared.xlsx";
        book.Culture = Culture.DeDE;
        book.Clock = () => HistoryBlock.Time(turn);
        return book;
    }

    /// <summary>What a question says of a file: after each command of it the list it asks for, or what was changed.</summary>
    public static List<string> Ask(HistoryBlock block, HistoryQuestion question, byte[] file)
    {
        var facts = new List<string>();
        var shown = "Data";
        foreach (var command in question.Commands)
        {
            // The engine opens the workbook anew for each command.
            if (command.Op == "open")
                continue;
            if (command.Op == "sheet")
            {
                shown = command[0];
                continue;
            }
            using var book = Open(file, HistoryBlock.Host, block.Turns.Count + 10);
            var filter = new TrackedChangeFilter
            {
                Who = command.Get("who"), NotReviewed = command.Get("when") == "review", SinceSaveOf = command.Get("when") == "saved" ? HistoryBlock.Host : null,
                Since = HistoryBlock.Day(command.Get("when")),
            };
            if (command.Get("where") is { } where)
            {
                var cut = where.IndexOf('!');
                filter = filter with { Sheet = book.Sheet(cut < 0 ? shown : where[..cut]), Ranges = [RangeRef.Parse(where.AsSpan(cut + 1))] };
            }
            if (command.Op == "list")
            {
                facts.AddRange(book.TrackedChanges(filter).Where(c => c.Number > 0).Select(Listed));
                continue;
            }
            var before = HistoryFacts.Cells(book, block.Formats);
            _ = command.Op == "accept" ? book.AcceptChanges(filter) : book.RejectChanges(filter);
            facts.AddRange(HistoryFacts.Changed(before, HistoryFacts.Cells(book, block.Formats)));
            var after = book.ToArray();
            facts.AddRange(Difference(file, after));
            file = after;
        }
        return facts;
    }

    /// <summary>What a history has more than it had: saves with their records, and changes that are reviewed now.</summary>
    public static IEnumerable<string> Difference(byte[] before, byte[] after)
    {
        var (had, has) = (HistoryFacts.Saves(before, 0), HistoryFacts.Saves(after, 0));
        for (var i = 0; i < has.Count; i++)
        {
            if (i >= had.Count)
            {
                foreach (var line in has[i])
                    yield return line;
            }
            else if (has[i][0] != had[i][0])
                yield return $"now {i} {has[i][0]}";
        }
    }

    static string Listed(TrackedChange change)
    {
        return HistoryFacts.Listed([change.Number.ToString(CultureInfo.InvariantCulture), change.Who, change.Change, change.Kind == TrackedChangeKind.Name && change.SheetNames.Length == 0 ? "Shared.xlsx" : change.SheetNames, change.Place,
            change.New, change.Old, change.Result, string.Join(",", change.Losing)]);
    }

    /// <summary>Does a line: the words of the scripts in questions/make, and those of this file.</summary>
    internal static void Do(Workbook book, ref Worksheet sheet, MakeLine line)
    {
        switch (line.Op)
        {
            // The engine opens the workbook anew for each user.
            case "open":
                break;
            case "sheet":
                sheet = book.Sheet(line[0]) ?? throw new InvalidDataException($"Line {line.Number}: there is no sheet {line[0]}.");
                break;
            case "insert" or "delete":
            {
                var area = RangeRef.Parse(line[0]);
                switch (line.Op, area.IsWholeRows, area.IsWholeColumns)
                {
                    case ("insert", true, _): sheet.InsertRows(area.Row, area.Rows); break;
                    case ("insert", _, true): sheet.InsertColumns(area.Column, area.Columns); break;
                    case ("insert", _, _): sheet.InsertCells(area); break;
                    case (_, true, _): sheet.DeleteRows(area.Row, area.Rows); break;
                    case (_, _, true): sheet.DeleteColumns(area.Column, area.Columns); break;
                    default: sheet.DeleteCells(area); break;
                }
                break;
            }
            case "move":
                sheet.MoveCells(RangeRef.Parse(line[0]), line.Get("to") is { } to ? book.Sheet(to)! : sheet, CellRef.Parse(line[1]));
                break;
            case "enter":
                sheet.Enter(line[0], line[1]);
                break;
            case "clear":
                sheet.ClearCells(line[0], CellClear.Contents);
                break;
            case "array":
                sheet.SetArrayFormula(line[0], line[1]);
                break;
            case "add-sheet":
                sheet = book.AddSheet(line[0], after: book.Sheets[^1]);
                break;
            case "rename":
                book.RenameSheet(book.Sheet(line[0])!, line[1]);
                break;
            case "move-sheet":
                book.MoveSheet(book.Sheet(line[0])!, before: book.Sheet(line[1]));
                break;
            case "delete-sheet":
                book.DeleteSheet(book.Sheet(line[0])!);
                break;
            case "copy-sheet":
                book.CopySheet(book.Sheet(line[0])!, after: book.Sheets[^1]);
                break;
            case "sort":
                sheet.Sort(line[0], new SortField(RangeRef.Parse(line[0]).Column));
                break;
            case "table":
                sheet.AddTable(line[0]);
                break;
            case "duplicates":
                sheet.RemoveDuplicates(line[0], headers: false);
                break;
            case "split":
                sheet.TextToColumns(line[0]);
                break;
            case "subtotal":
                sheet.Subtotal(RangeRef.Parse(line[0]), RangeRef.Parse(line[0]).Column, PivotFunction.Sum, [RangeRef.Parse(line[0]).LastColumn]);
                break;
            case "data-table":
                sheet.SetDataTable(line[0], line.Get("row"), line.Get("column"));
                break;
            case "thread":
                sheet.AddComment(line[0], line[1], book.UserName!);
                break;
            default:
                MakeEngine.Apply(book, sheet, line);
                break;
        }
    }
}
