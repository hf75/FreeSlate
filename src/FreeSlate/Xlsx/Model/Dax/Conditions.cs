namespace FreeSlate.Xlsx.Model.Dax;

/// <summary>What a filter asks of the rows of a table.</summary>
abstract class Condition
{
    /// <summary>How many rows can meet it at most.</summary>
    public abstract long Estimate { get; }

    /// <summary>The rows that meet it, in their order.</summary>
    /// <param name="count">How many of the array's places they take.</param>
    public abstract int[] Rows(out int count);

    /// <summary>Leaves of some rows those that meet it.</summary>
    public abstract void Sieve(int[] rows, ref int count);

    /// <summary>Whether the row for keys without partner meets it.</summary>
    public abstract bool Blank { get; }
}

/// <summary>The value of a column of the table is one of some.</summary>
sealed class CodeCondition(CodeSet set, bool blank) : Condition
{
    public override bool Blank => blank;
    public override long Estimate => set.RowCount;

    public override int[] Rows(out int count)
    {
        var column = set.Column;
        if (set.Codes.Length == 1)
        {
            var found = column.RowsOf(set.Codes[0]).ToArray();
            count = found.Length;
            return found;
        }
        var expected = (int)set.RowCount;
        // Few rows: those of each value, put in order. Many: all rows, one after the other.
        if (expected < column.Codes.Length / 16)
        {
            var found = new int[expected];
            count = 0;
            foreach (var code in set.Codes)
            {
                var rows = column.RowsOf(code);
                rows.CopyTo(found.AsSpan(count));
                count += rows.Length;
            }
            Array.Sort(found);
            return found;
        }
        var (marks, codes) = (set.Marks, column.Codes);
        var all = new int[expected];
        count = 0;
        for (var row = 0; row < codes.Length && count < all.Length; row++)
        {
            all[count] = row;
            if (marks[codes[row]])
                count++;
        }
        return all;
    }

    public override void Sieve(int[] rows, ref int count)
    {
        var codes = set.Column.Codes;
        var left = 0;
        if (set.Codes.Length == 1)
        {
            var only = set.Codes[0];
            for (var i = 0; i < count; i++)
            {
                var row = rows[i];
                rows[left] = row;
                if (codes[row] == only)
                    left++;
            }
        }
        else
        {
            var marks = set.Marks;
            for (var i = 0; i < count; i++)
            {
                var row = rows[i];
                rows[left] = row;
                if (marks[codes[row]])
                    left++;
            }
        }
        count = left;
    }
}

/// <summary>The row is one of some.</summary>
sealed class RowsCondition(RowSet set) : Condition
{
    public override bool Blank => set.Blank;
    public override long Estimate => set.Count;

    public override int[] Rows(out int count)
    {
        count = set.Count;
        return set.ToArray(false);
    }

    public override void Sieve(int[] rows, ref int count)
    {
        if (set.List == null)
            return;
        var marks = set.Marks;
        var left = 0;
        for (var i = 0; i < count; i++)
        {
            var row = rows[i];
            rows[left] = row;
            if (marks[row])
                left++;
        }
        count = left;
    }
}

/// <summary>Several values of the row go together as they do in one of some rows.</summary>
sealed class TupleCondition(TupleIndex index, CodeReader[] readers, TableStore table) : Condition
{
    public override bool Blank => Has(table.Rows);
    public override long Estimate => table.Rows;

    bool Has(int row)
    {
        var id = index.Count == 0 ? -1 : 0;
        for (var i = 0; i < readers.Length && id >= 0; i++)
            id = index.Next(i, id, readers[i][row]);
        return id >= 0;
    }

    public override int[] Rows(out int count)
    {
        var rows = new int[table.Rows];
        for (var i = 0; i < rows.Length; i++)
            rows[i] = i;
        count = rows.Length;
        Sieve(rows, ref count);
        return rows;
    }

    public override void Sieve(int[] rows, ref int count)
    {
        var left = 0;
        for (var i = 0; i < count; i++)
        {
            var row = rows[i];
            rows[left] = row;
            if (Has(row))
                left++;
        }
        count = left;
    }
}
