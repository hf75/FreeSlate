namespace FreeSlate.Xlsx.Model.Dax;

/// <summary>Some of a table's rows, in their order, and whether the row for keys without partner is among them.</summary>
sealed class RowSet
{
    public readonly TableStore Table;

    /// <summary>The rows; null where it is all of them.</summary>
    public readonly int[]? List;

    /// <summary>How many rows there are, without the one for keys without partner.</summary>
    public readonly int Count;

    /// <summary>Whether the row for keys without partner is there; never for a table that has none.</summary>
    public readonly bool Blank;

    bool[]? marks;

    public RowSet(TableStore table, int[]? list, int count, bool blank)
    {
        (Table, List, Count, Blank) = (table, list, list == null ? table.Rows : count, blank && table.HasBlankRow);
        if (list != null && count == table.Rows)
            List = null;
    }

    public static RowSet Everything(TableStore table) => new(table, null, table.Rows, true);

    /// <summary>The rows of a table that stand in one a formula made, each once.</summary>
    public static RowSet Of(BaseRows rows) => rows.Rows == null ? new RowSet(rows.Table, null, rows.Table.Rows, false) : Of(rows.Table, rows.Rows);

    /// <summary>Rows that come in any order, maybe twice; the one behind the last is that for keys without partner.</summary>
    public static RowSet Of(TableStore table, int[] rows)
    {
        // Mostly they are in order already.
        var rising = true;
        for (var i = 1; i < rows.Length && rising; i++)
            rising = rows[i] > rows[i - 1];
        if (rising)
        {
            var last = rows.Length > 0 && rows[^1] == table.Rows;
            return new RowSet(table, rows, last ? rows.Length - 1 : rows.Length, last);
        }
        var there = new bool[table.Rows + 1];
        foreach (var row in rows)
            there[row] = true;
        var (list, count) = (new int[table.Rows], 0);
        for (var row = 0; row < list.Length; row++)
        {
            if (there[row])
                list[count++] = row;
        }
        return new RowSet(table, list, count, there[table.Rows]);
    }

    /// <summary>Whether nothing of the table is left out.</summary>
    public bool IsEverything => List == null && (Blank || !Table.HasBlankRow);

    /// <summary>How many rows there are, that for keys without partner among them.</summary>
    public int Total => Count + (Blank ? 1 : 0);

    /// <summary>The row at a place; that for keys without partner stands last.</summary>
    public int this[int at] => at == Count ? Table.Rows : List == null ? at : List[at];

    public ReadOnlySpan<int> Rows => List.AsSpan(0, List == null ? 0 : Count);

    public bool Contains(int row)
    {
        if (row == Table.Rows)
            return Blank;
        if (List == null)
            return true;
        if (Count <= 8 && marks == null)
            return Rows.Contains(row);
        return Marks[row];
    }

    /// <summary>For each row of the table whether it is there.</summary>
    public bool[] Marks
    {
        get
        {
            if (marks != null)
                return marks;
            var all = new bool[Table.Rows];
            if (List == null)
                Array.Fill(all, true);
            else
            {
                foreach (var row in Rows)
                    all[row] = true;
            }
            return marks = all;
        }
    }

    /// <summary>The rows as an array of their number: the places of the table, that for keys without partner last.</summary>
    public int[] ToArray(bool blank)
    {
        var with = blank && Blank;
        var all = new int[Count + (with ? 1 : 0)];
        if (List == null)
        {
            for (var i = 0; i < Count; i++)
                all[i] = i;
        }
        else
            Rows.CopyTo(all);
        if (with)
            all[^1] = Table.Rows;
        return all;
    }
}

/// <summary>Some of a column's codes.</summary>
sealed class CodeSet
{
    public readonly ColumnStore Column;

    /// <summary>The codes, from the lowest on.</summary>
    public readonly int[] Codes;

    bool[]? marks;

    /// <param name="codes">In rising order, none twice.</param>
    public CodeSet(ColumnStore column, int[] codes) => (Column, Codes) = (column, codes);

    /// <summary>The set of codes that come in any order, maybe twice; those below zero are of values the column does not have.</summary>
    public static CodeSet Of(ColumnStore column, ReadOnlySpan<int> codes)
    {
        if (codes.Length == 1)
            return new CodeSet(column, codes[0] < 0 ? [] : [codes[0]]);
        var marks = new bool[column.Values.Length];
        var count = 0;
        foreach (var code in codes)
        {
            if (code >= 0 && !marks[code])
                (marks[code], count) = (true, count + 1);
        }
        return new CodeSet(column, Listed(marks, count)) { marks = marks };
    }

    /// <summary>The set of the codes that are marked.</summary>
    public static CodeSet Of(ColumnStore column, bool[] marks) => new(column, Listed(marks, marks.AsSpan().Count(true))) { marks = marks };

    static int[] Listed(bool[] marks, int count)
    {
        var list = new int[count];
        for (int code = 0, at = 0; at < count; code++)
        {
            if (marks[code])
                list[at++] = code;
        }
        return list;
    }

    public bool Contains(int code) => marks != null ? marks[code] : Codes.Length <= 8 ? Codes.AsSpan().Contains(code) : Marks[code];

    public bool[] Marks
    {
        get
        {
            if (marks != null)
                return marks;
            var all = new bool[Column.Values.Length];
            foreach (var code in Codes)
                all[code] = true;
            return marks = all;
        }
    }

    /// <summary>What is in both sets.</summary>
    public CodeSet And(CodeSet other)
    {
        var (few, many) = Codes.Length <= other.Codes.Length ? (this, other) : (other, this);
        return new CodeSet(Column, Array.FindAll(few.Codes, many.Contains));
    }

    /// <summary>How many rows of the table have one of the codes.</summary>
    public long RowCount
    {
        get
        {
            if (Codes.Length == Column.Values.Length)
                return Column.Codes.Length;
            var starts = Column.Starts;
            var count = 0L;
            foreach (var code in Codes)
                count += starts[code + 1] - starts[code];
            return count;
        }
    }
}

/// <summary>Finds rows of codes among others: gives each different one a number.</summary>
sealed class TupleIndex
{
    readonly long[] widths;
    readonly Dictionary<long, int>?[] wide;
    readonly int[]?[] dense;

    /// <summary>How many different rows there are.</summary>
    public int Count { get; private set; }

    /// <summary>For each row that was given its number.</summary>
    public readonly int[] Ids;

    /// <param name="columns">For each column the code of each row; below zero is a code no other row has.</param>
    /// <param name="widths">For each column how many codes there are.</param>
    public TupleIndex(int[][] columns, int[] widths, int rows)
    {
        this.widths = [.. widths.Select(w => (long)Math.Max(w, 1))];
        (wide, dense) = (new Dictionary<long, int>?[columns.Length], new int[]?[columns.Length]);
        Ids = new int[rows];
        Count = columns.Length == 0 && rows == 0 ? 0 : 1;
        for (var i = 0; i < columns.Length; i++)
        {
            var (codes, width) = (columns[i], this.widths[i]);
            var count = 0;
            if (width * Count <= Math.Max(4096, 8L * rows))
            {
                var places = dense[i] = new int[(int)(width * Count)];
                for (var row = 0; row < rows; row++)
                {
                    if (Ids[row] < 0 || codes[row] < 0)
                    {
                        Ids[row] = -1;
                        continue;
                    }
                    ref var place = ref places[Ids[row] * width + codes[row]];
                    if (place == 0)
                        place = ++count;
                    Ids[row] = place - 1;
                }
            }
            else
            {
                var places = wide[i] = new Dictionary<long, int>(rows);
                for (var row = 0; row < rows; row++)
                {
                    if (Ids[row] < 0 || codes[row] < 0)
                    {
                        Ids[row] = -1;
                        continue;
                    }
                    ref var place = ref System.Runtime.InteropServices.CollectionsMarshal.GetValueRefOrAddDefault(places, Ids[row] * width + codes[row], out _);
                    if (place == 0)
                        place = ++count;
                    Ids[row] = place - 1;
                }
            }
            Count = count;
        }
    }

    /// <summary>The number a row has so far, by one more column; -1 where none is so.</summary>
    /// <param name="before">What the columns before gave; 0 for the first.</param>
    public int Next(int column, int before, int code)
    {
        if ((before | code) < 0)
            return -1;
        var key = before * widths[column] + code;
        return dense[column] is { } places ? places[key] - 1 : wide[column]!.TryGetValue(key, out var place) ? place - 1 : -1;
    }
}
