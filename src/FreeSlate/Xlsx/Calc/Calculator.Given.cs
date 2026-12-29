using FreeSlate.Xlsx.Cells;

namespace FreeSlate.Xlsx.Calc;

// The values a file gives its formulas.
sealed partial class Calculator
{
    /// <summary>Where the workbook stood when the values it was opened with were taken to stand; null once they do no more.</summary>
    (int Revision, bool Formulas)? given;

    /// <summary>
    /// Takes the values the file gives to stand until something changes or a calculation is asked for, also where formulas in no cell
    /// read them, those of conditional formats and lists: what another program calculated otherwise is not shown half as its own and
    /// half as the engine's.
    /// </summary>
    public void Trust() => given = (Book.Revision, Book.FormulasChanged);

    bool Trusts
    {
        get
        {
            if (given is not null && (HasCalculated || given != (Book.Revision, Book.FormulasChanged)))
                given = null;
            return given is not null;
        }
    }

    /// <summary>
    /// Calculates the formulas the file gives no value of, with the values it gives of all others: programs that do not calculate
    /// leave them out, and what opens the file is to work them out.
    /// </summary>
    /// <param name="all">Whether the values the file gives of its formulas are none either.</param>
    public void Fill(bool all)
    {
        var cells = new List<(Worksheet Sheet, int Row, int Column)>();
        foreach (var sheet in Book.Sheets)
        {
            if (!sheet.HasCells)
                continue;
            sheet.Load();
            for (var r = 0; r < sheet.Cells.RowCount; r++)
            {
                for (var i = 0; sheet.Cells.Row(r) is { } row && i < row.Count; i++)
                {
                    if (!row.Cells[i].HasFormula || !all && row.Cells[i].Kind != ValueKind.Empty)
                        continue;
                    row.Items[i].Flags |= CellFlags.Dirty;
                    cells.Add((sheet, r, row.Cells[i].Column));
                }
            }
        }
        if (cells.Count == 0)
            return;
        Now = Book.Clock?.Invoke() ?? DateTime.Now;
        var journal = Book.Journal;
        journal?.Calculating = true;
        (looped, touched, spillsMoved) = (null, false, false);
        try
        {
            foreach (var (sheet, row, column) in cells)
                Settle(sheet, row, column);
            Loops();
        }
        finally
        {
            looped = null;
            moved.Clear();
            journal?.Calculating = false;
        }
    }
}
