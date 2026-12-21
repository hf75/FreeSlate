namespace FreeSlate.Xlsx.Cells;

/// <summary>Cells moved as rows and columns are put in and taken out, and as cells shift in a band (see Worksheet.InsertRows and the like).</summary>
sealed partial class CellStore
{
    /// <summary>Puts in empty rows at a place: the rows from there on move down; rows pushed beyond the sheet's last are dropped.</summary>
    public void InsertRows(int at, int count)
    {
        if (at >= RowCount || count <= 0)
            return;
        var end = (long)RowCount + count;
        var newCount = (int)Math.Min(Grid.Rows, end);
        if (rows.Length < newCount)
            Array.Resize(ref rows, Math.Min(Grid.Rows, Math.Max(newCount, rows.Length * 2)));
        // The rows that still fit move; the others fall off the sheet.
        var moving = Math.Min(RowCount - at, Grid.Rows - at - count);
        if (moving > 0)
            Array.Copy(rows, at, rows, at + count, moving);
        Array.Clear(rows, at, Math.Min(count, newCount - at));
        if (moving <= 0)
            Array.Clear(rows, at, newCount - at);
        RowCount = newCount;
        Settle();
    }

    /// <summary>Takes rows away: the rows after them move up.</summary>
    public void DeleteRows(int at, int count)
    {
        if (at >= RowCount || count <= 0)
            return;
        var end = (int)Math.Min(RowCount, (long)at + count);
        Array.Copy(rows, end, rows, at, RowCount - end);
        Array.Clear(rows, RowCount - (end - at), end - at);
        RowCount -= end - at;
        Settle();
    }

    /// <summary>
    /// Puts in or takes out columns in the rows of a band: the cells right of them move; cells pushed beyond the sheet's
    /// last column are dropped.
    /// </summary>
    public void ShiftColumns(int at, int count, bool insert, int firstRow, int lastRow)
    {
        for (var r = firstRow; r <= Math.Min(lastRow, RowCount - 1); r++)
        {
            if (rows[r] is not { Count: > 0 } row)
                continue;
            if (insert)
            {
                for (var i = row.Count - 1; i >= 0 && row.Cells[i].Column >= at; i--)
                {
                    var moved = row.Cells[i].Column + count;
                    if (moved >= Grid.Columns)
                        row.RemoveAt(i);
                    else
                        row.Cells[i].Column = (ushort)moved;
                }
            }
            else
            {
                var last = at + count - 1;
                for (var i = row.Count - 1; i >= 0 && row.Cells[i].Column >= at; i--)
                {
                    if (row.Cells[i].Column <= last)
                        row.RemoveAt(i);
                    else
                        row.Cells[i].Column = (ushort)(row.Cells[i].Column - count);
                }
            }
            if (row.IsBlank)
                rows[r] = null;
        }
        Settle();
    }

    /// <summary>
    /// Moves the cells of a band of columns down (cells put in at a row) or up (cells of rows taken out): the cells of
    /// the band from that row on change rows, the rest of each row stays.
    /// </summary>
    public void ShiftBand(int at, int count, bool insert, int firstColumn, int lastColumn)
    {
        var buffer = new List<Cell>();
        if (insert)
        {
            for (var r = RowCount - 1; r >= at; r--)
            {
                if (!Take(r, firstColumn, lastColumn, buffer))
                    continue;
                if (r + count < Grid.Rows)
                    Put(r + count, buffer);
            }
        }
        else
        {
            var last = at + count - 1;
            for (var r = at; r <= Math.Min(last, RowCount - 1); r++)
                Take(r, firstColumn, lastColumn, buffer);
            for (var r = last + 1; r < RowCount; r++)
            {
                if (Take(r, firstColumn, lastColumn, buffer))
                    Put(r - count, buffer);
            }
        }
        Settle();
    }

    /// <summary>Takes the cells of a band of columns out of a row into a buffer; false where the row has none there.</summary>
    bool Take(int r, int firstColumn, int lastColumn, List<Cell> buffer)
    {
        buffer.Clear();
        if (Row(r) is not { Count: > 0 } row)
            return false;
        var start = row.Find(firstColumn);
        if (start < 0)
            start = ~start;
        var end = start;
        while (end < row.Count && row.Cells[end].Column <= lastColumn)
            end++;
        if (end == start)
            return false;
        for (var i = start; i < end; i++)
            buffer.Add(row.Cells[i]);
        Array.Copy(row.Cells, end, row.Cells, start, row.Count - end);
        Array.Clear(row.Cells, row.Count - (end - start), end - start);
        row.Count -= end - start;
        if (row.IsBlank)
            rows[r] = null;
        return true;
    }

    /// <summary>Puts cells into a row, each into its column.</summary>
    void Put(int r, List<Cell> buffer)
    {
        var row = EnsureRow(r);
        foreach (var cell in buffer)
            row.Ensure(cell.Column) = cell;
    }

    /// <summary>Counts the rows anew after rows went: the last row there is ends them.</summary>
    void Settle()
    {
        while (RowCount > 0 && rows[RowCount - 1] == null)
            RowCount--;
    }

    /// <summary>Whether a row is there and says something: cells, or something given to the row itself.</summary>
    public bool Has(int row) => Row(row) is { IsBlank: false };

    /// <summary>Puts a row in place of what was there (null for none).</summary>
    public void SetRow(int r, Row? row)
    {
        if (row == null)
        {
            if (r < RowCount)
                rows[r] = null;
            Settle();
            return;
        }
        EnsureRow(r);
        rows[r] = row;
    }
}
