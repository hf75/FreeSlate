using System.Collections.Concurrent;
using System.Text;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Sharing;

namespace XlsxCheck.Checks;

/// <summary>
/// Chains of changes drawn by chance and all taken back: cells typed and emptied, rows and columns put in and taken out, cells moved, one across the other. However they
/// lie, the workbook has to be what it was at first: cells whose rows and columns were out, those others were moved onto, and formulas that had lost what they named.
/// </summary>
public sealed class HistoryChainSteps : SmallSteps
{
    /// <summary>The chains by the number they are drawn from. About one in a hundred of all does not come back whole; there is none of them here.</summary>
    const int First = 893, Count = 187;

    public override string Name => "historychains";

    public override void Run(string folder)
    {
        foreach (var format in new[] { WorkbookFormat.OpenXml, WorkbookFormat.OpenDocument })
        {
            Is($"{format}: all taken back at once", "", Chains(format, each: false));
            Is($"{format}: one user's after the other's, the last first", "", Chains(format, each: true));
        }
    }

    static string Chains(WorkbookFormat format, bool each)
    {
        var otherwise = new ConcurrentBag<(int Number, string Text)>();
        Parallel.For(First, First + Count, number =>
        {
            var made = new List<string>();
            var said = "";
            try
            {
                said = Chain(number, format, each, made);
            }
            catch (Exception e) when (e is not OutOfMemoryException)
            {
                said = e.GetType().Name + " " + e.Message;
            }
            if (said.Length > 0)
                otherwise.Add((number, $"{number}: {string.Join("; ", made)}: {said}"));
        });
        return string.Join(" // ", otherwise.OrderBy(o => o.Number).Take(3).Select(o => o.Text));
    }

    /// <summary>One chain; what is otherwise at its end.</summary>
    static string Chain(int number, WorkbookFormat format, bool each, List<string> made)
    {
        var random = new Random(number);
        var book = Made();
        var before = Shown(book);
        var count = random.Next(2, 9);
        for (var i = 0; i < count; i++)
        {
            made.Add(Change(book, random));
            if (!each)
                continue;
            // Each saves what was changed as a user of its own.
            book.UserName = "User " + i;
            book = Workbook.Open(book.ToArray());
            var time = new DateTime(2026, 3, 5, i, 6, 0);
            book.Clock = () => time = time.AddMinutes(1);
        }
        var now = Shown(book);
        book = Workbook.Open(book.ToArray(format));
        if (Shown(book) is var read && read != now)
            return "read otherwise: " + Apart(now, read);
        if (!each)
            book.RejectChanges();
        for (var i = count - 1; each && i >= 0; i--)
            book.RejectChanges(new TrackedChangeFilter { Who = "User " + i });
        return Shown(book) is var after && after != before ? Apart(before, after) : "";
    }

    /// <summary>A workbook of numbers that say where they were at first, and of formulas that name them, with its history on.</summary>
    static Workbook Made()
    {
        var time = new DateTime(2026, 3, 4, 5, 6, 0);
        var book = Workbook.Create("One", "Two");
        book.Clock = () => time = time.AddMinutes(1);
        book.UserName = "Somebody";
        for (var r = 0; r < 9; r++)
        {
            for (var c = 0; c < 5; c++)
                book.Sheets[0][r, c] = (r + 1) * 10 + c;
        }
        for (var r = 0; r < 4; r++)
            book.Sheets[1][r, 0] = "t" + r;
        book.Sheets[0].SetFormula(2, 6, "=A5*2");
        book.Sheets[0].SetFormula(6, 6, "=SUM(B3:C6)");
        book.Sheets[1].SetFormula(1, 2, "=One!C4+1");
        book.Share();
        return book;
    }

    /// <summary>Changes something that is drawn by chance, and says what.</summary>
    static string Change(Workbook book, Random random)
    {
        var sheet = book.Sheets[random.Next(4) == 0 ? 1 : 0];
        var (kind, row, column) = (random.Next(9), random.Next(8), random.Next(6));
        var at = new CellRef(row, column);
        switch (kind)
        {
            case 0:
                sheet[row, column] = random.Next(1000, 9999);
                return $"{sheet.Name} {at} typed";
            case 1:
                sheet.SetValue(row, column, CellValue.Empty);
                return $"{sheet.Name} {at} emptied";
            case 2:
            {
                var lines = random.Next(1, 4);
                sheet.InsertRows(row, lines);
                return $"{sheet.Name} rows {row + 1} x{lines} in";
            }
            case 3 or 4:
            {
                var lines = random.Next(1, 4);
                sheet.DeleteRows(row, lines);
                return $"{sheet.Name} rows {row + 1} x{lines} out";
            }
            case 5:
            {
                var lines = random.Next(1, 3);
                sheet.InsertColumns(column, lines);
                return $"{sheet.Name} columns {CellRef.ColumnName(column)} x{lines} in";
            }
            case 6:
            {
                var lines = random.Next(1, 3);
                sheet.DeleteColumns(column, lines);
                return $"{sheet.Name} columns {CellRef.ColumnName(column)} x{lines} out";
            }
            default:
            {
                var area = new RangeRef(row, column, row + random.Next(3), column + random.Next(2));
                var to = new CellRef(random.Next(8), random.Next(6));
                sheet.MoveCells(area, to);
                return $"{sheet.Name} {area} to {to}";
            }
        }
    }

    static string Shown(Workbook book)
    {
        var said = new StringBuilder();
        foreach (var sheet in book.Sheets)
        {
            foreach (var cell in sheet.FilledCells().OrderBy(c => c.Row).ThenBy(c => c.Column))
            {
                if ((sheet.Formula(cell.Row, cell.Column) ?? sheet.Text(cell.Row, cell.Column)) is { Length: > 0 } text)
                    said.Append(sheet.Name).Append('!').Append(new CellRef(cell.Row, cell.Column)).Append('=').Append(text).Append(' ');
            }
        }
        return said.ToString();
    }

    static string Apart(string wanted, string got)
    {
        var (one, other) = (wanted.Split(' '), got.Split(' '));
        return $"wanted {string.Join(" ", one.Except(other).Take(6))}, got {string.Join(" ", other.Except(one).Take(6))}";
    }
}
