namespace FreeSlate.Xlsx.Model.Dax;

/// <summary>A table of the model as calculation reads it.</summary>
sealed class TableStore
{
    public readonly ModelStore Model;
    public readonly int Index;
    public readonly string Name;
    public readonly int Rows;

    /// <summary>The table of the model; null for one a query defines.</summary>
    public readonly ModelTable? Table;

    public ColumnStore[] Columns = [];

    /// <summary>The relationships in which the table is the one with many rows for one of the other.</summary>
    public readonly List<Relation> Ups = [];

    /// <summary>Those in which its rows are the ones others belong to.</summary>
    public readonly List<Relation> Downs = [];

    public TableStore(ModelStore model, int index, string name, int rows, ModelTable? table) =>
        (Model, Index, Name, Rows, Table) = (model, index, name, rows, table);

    /// <summary>
    /// Whether a row of blanks stands behind the last: one for all rows of other tables whose key is not here, or is missing. A relationship that is
    /// not active counts as well.
    /// </summary>
    public bool HasBlankRow => hasBlankRow ??= Downs.Exists(r => r.HasOrphans);

    bool? hasBlankRow;

    public ColumnStore? this[string name] => Array.Find(Columns, c => DataModel.Same(c.Name, name));

    /// <summary>A column without two rows of one value; null where there is none.</summary>
    public ColumnStore? Key => (key ??= new Known<ColumnStore>(Downs.Select(r => r.To).FirstOrDefault() ?? Own.FirstOrDefault(c => c.IsKey))).Value;

    Known<ColumnStore>? key;

    /// <summary>Something that was worked out, also where it is nothing.</summary>
    sealed record Known<T>(T? Value) where T : class;

    /// <summary>
    /// The columns with data of their own. What formulas add tells no two rows apart that these do not, and may still stand there from before the
    /// rows changed. In a table that a query defines all count.
    /// </summary>
    IEnumerable<ColumnStore> Own => Table == null ? Columns : Columns.Where(c => c.Model is { Formula: null });

    /// <summary>
    /// For each row the first that is the same in every column, where no column tells the rows apart: what a filter sees as one row. Null where every
    /// row is one of its own.
    /// </summary>
    public int[]? Twins
    {
        get
        {
            if (twins != null)
                return twins.Value;
            int[]? first = null;
            if (Key == null && Rows > 1)
            {
                first = Tuples.Firsts([.. Own.Select(c => c.Codes)], Rows, out var distinct);
                if (distinct == Rows)
                    first = null;
            }
            twins = new Known<int[]>(first);
            return first;
        }
    }

    Known<int[]>? twins;

    public override string ToString() => Name;
}

/// <summary>A relationship as calculation reads it.</summary>
sealed class Relation(int index, ColumnStore from, ColumnStore to, bool active)
{
    public readonly int Index = index;
    public readonly ColumnStore From = from;
    public readonly ColumnStore To = to;
    public readonly bool Active = active;

    int[]? partners, keys;
    bool? orphans;

    /// <summary>For each code of the column with many rows the row it belongs to: the one behind the last, where there is none.</summary>
    public int[] Partners
    {
        get
        {
            if (partners != null)
                return partners;
            var found = new int[From.Values.Length];
            found[0] = To.Table.Rows;
            for (var code = 1; code < found.Length; code++)
            {
                var other = To.Find(From.Values[code]);
                found[code] = other > 0 && To.CountOf(other) > 0 ? To.RowsOf(other)[0] : To.Table.Rows;
            }
            return partners = found;
        }
    }

    /// <summary>For each row of the other table the code its key has in the column with many rows; -1 where no row has it.</summary>
    public int[] Keys
    {
        get
        {
            if (keys != null)
                return keys;
            var found = new int[To.Table.Rows];
            Array.Fill(found, -1);
            var to = Partners;
            for (var code = 1; code < to.Length; code++)
            {
                if (to[code] < found.Length)
                    found[to[code]] = code;
            }
            return keys = found;
        }
    }

    /// <summary>Whether a row has a key that the other table does not know, or none.</summary>
    public bool HasOrphans
    {
        get
        {
            if (orphans == null)
            {
                var (to, rows) = (Partners, To.Table.Rows);
                orphans = false;
                foreach (var code in From.Codes)
                {
                    if (to[code] == rows)
                    {
                        orphans = true;
                        break;
                    }
                }
            }
            return orphans.Value;
        }
    }

    public override string ToString() => $"{From} -> {To}";
}
