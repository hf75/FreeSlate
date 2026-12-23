namespace FreeSlate.Xlsx.Model.Dax;

/// <summary>A column of a table a formula makes, as it is known before the table is there.</summary>
/// <param name="Table">What stands before the brackets of its name; null for a column a formula adds.</param>
/// <param name="Source">The column of the model its values come from, unchanged: where they become filters, it is the one that is filtered.</param>
/// <param name="Part">Which of the tables taken whole it belongs to; -1 for none.</param>
sealed record ColumnInfo(string? Table, string Name, DaxType Type, ColumnStore? Source = null, int Part = -1, string Format = "")
{
    /// <summary>The name as results show it: Sales[Amount] or [Total].</summary>
    public string FullName => (Table ?? "") + "[" + Name + "]";

    public static ColumnInfo Of(ColumnStore column, int part = -1) => new(column.Table.Name, column.Name, column.Type, column, part, column.Model?.Format ?? "");
}

/// <summary>What is known of a table before it is calculated: its columns and the tables of the model whose rows it takes whole.</summary>
sealed class Schema(ColumnInfo[] columns, params TableStore[] parts)
{
    public readonly ColumnInfo[] Columns = columns;
    public readonly TableStore[] Parts = parts;

    /// <summary>The columns of a table of the model.</summary>
    public static Schema Of(TableStore table) => new([.. table.Columns.Select(c => ColumnInfo.Of(c, 0))], table);

    /// <summary>The columns of the first and then those of the second.</summary>
    public static Schema Of(Schema first, Schema second) =>
        new([.. first.Columns, .. second.Columns.Select(c => c.Part < 0 ? c : c with { Part = c.Part + first.Parts.Length })], [.. first.Parts, .. second.Parts]);

    /// <summary>The place of a column that comes from one of the model; -1 where there is none.</summary>
    public int Find(ColumnStore source) => Array.FindIndex(Columns, c => ReferenceEquals(c.Source, source));
}

/// <summary>A table a formula has made.</summary>
sealed class TableValue(int count, Vector[] columns, BaseRows[] parts)
{
    public readonly int Count = count;
    public readonly Vector[] Columns = columns;
    public readonly BaseRows[] Parts = parts;

    Shadow? shadow;

    /// <summary>
    /// For the groups of a SUMMARIZE the columns their rows filter: what is calculated for a group sees nothing there of rows at hand further out
    /// (<see cref="Transition"/>).
    /// </summary>
    public ColumnSet? Covered;

    /// <summary>What all rows together filter, for ALLSELECTED.</summary>
    public Shadow Shadow(Schema schema) => shadow ??= new Shadow(() => TableArgument.Of(schema, this));

    /// <summary>All or some rows of a table of the model.</summary>
    /// <param name="rows">Where they stand; null for all but the one for keys without partner.</param>
    /// <param name="filters">What the formula sees that reads them.</param>
    public static TableValue Of(TableStore table, int[]? rows, FilterContext filters)
    {
        var part = new BaseRows(filters.Expand(table), rows);
        return new TableValue(part.Count, [.. table.Columns.Select(c => new BaseVector(c, part))], [part]);
    }

    /// <summary>The rows at some places, in that order.</summary>
    public TableValue Take(int[] places)
    {
        var parts = Array.ConvertAll(Parts, p => p.Take(places));
        var columns = new Vector[Columns.Length];
        for (var i = 0; i < columns.Length; i++)
        {
            var at = Columns[i] is BaseVector vector ? Array.IndexOf(Parts, vector.Part) : -1;
            columns[i] = at >= 0 ? new BaseVector(((BaseVector)Columns[i]).Source!, parts[at]) : Columns[i].Take(places);
        }
        return new TableValue(places.Length, columns, parts);
    }

    /// <summary>The columns of this and then those of another table with as many rows.</summary>
    public TableValue With(TableValue other) => new(Count, [.. Columns, .. other.Columns], [.. Parts, .. other.Parts]);

    public TableValue With(Vector column) => new(Count, [.. Columns, column], Parts);

    /// <summary>For each row a number that rows with the same values share, and how many different ones there are.</summary>
    public int Groups(Collation collation, out int[] groups)
    {
        // The rows of a table taken whole are told apart by their place, unless there are twins.
        var codes = new List<int[]>();
        foreach (var part in Parts)
            codes.Add(part.Identities());
        foreach (var column in Columns)
        {
            if (column is BaseVector vector && Array.IndexOf(Parts, vector.Part) >= 0)
                continue;
            codes.Add(column.Codes(Count, collation));
        }
        return Tuples.Groups([.. codes], Count, out groups);
    }
}

/// <summary>
/// Rows of a table of the model that stand in a table a formula made. They belong to the rows of other tables by the relationships there were when they
/// were read, whatever a formula says of relationships later (measured: VAR s = Sales RETURN CALCULATE(SUMX(s, RELATED(Dates[MonthNo])),
/// USERELATIONSHIP(Sales[ShipDate], Dates[Date])) adds the months of the orders).
/// </summary>
sealed class BaseRows(Expansion expansion, int[]? rows)
{
    public readonly TableStore Table = expansion.Table;

    /// <summary>The table with all tables its rows belong to.</summary>
    public readonly Expansion Expansion = expansion;

    /// <summary>For each row which one of the table it is; null where they are all of it in their order.</summary>
    public readonly int[]? Rows = rows;

    public int Count => Rows?.Length ?? Table.Rows;

    public int this[int row] => Rows == null ? row : Rows[row];

    public BaseRows Take(int[] places) => new(Expansion, Rows == null ? places : Array.ConvertAll(places, p => Rows[p]));

    /// <summary>For each row the first of the table that is the same in every column.</summary>
    public int[] Identities()
    {
        var twins = Table.Twins;
        var all = new int[Count];
        for (var i = 0; i < all.Length; i++)
        {
            var row = this[i];
            all[i] = twins == null || row >= twins.Length ? row : twins[row];
        }
        return all;
    }
}

/// <summary>The values of a column of a table a formula made.</summary>
abstract class Vector
{
    public abstract ModelValue this[int row] { get; }

    /// <summary>The values of some rows, or of as many as there is room for from the first on.</summary>
    public virtual void Read(int[]? rows, Span<ModelValue> into)
    {
        for (var i = 0; i < into.Length; i++)
            into[i] = this[rows == null ? i : rows[i]];
    }

    /// <summary>The column of the model whose codes it has; null where it has values of its own.</summary>
    public virtual ColumnStore? Source => null;

    /// <summary>The code of a row in <see cref="Source"/>.</summary>
    public virtual int Code(int row) => throw new InvalidOperationException();

    public abstract Vector Take(int[] places);

    /// <summary>For each row a number that is the same for the same values.</summary>
    public virtual int[] Codes(int count, Collation collation)
    {
        var codes = new int[count];
        if (Source != null)
        {
            for (var i = 0; i < count; i++)
                codes[i] = Code(i);
            return codes;
        }
        var known = new Dictionary<ModelValue, int>(collation);
        for (var i = 0; i < count; i++)
        {
            var value = this[i];
            if (!known.TryGetValue(value, out var code))
                known[value] = code = known.Count;
            codes[i] = code;
        }
        return codes;
    }
}

/// <summary>Values of its own.</summary>
sealed class ValueVector(ModelValue[] values) : Vector
{
    /// <summary>
    /// The values of a column that a formula makes: texts that differ only in their case are written as the first of them (measured:
    /// CONCATENATEX({"a", "A"}, [Value]) is "aa").
    /// </summary>
    public static ValueVector Of(ModelValue[] values, Collation collation) => Of(values, [0, values.Length], collation);

    /// <summary>The same for several tables one after the other.</summary>
    /// <param name="starts">Where the values of each start, and at last where they end.</param>
    public static ValueVector Of(ModelValue[] values, int[] starts, Collation collation)
    {
        Dictionary<string, ModelValue>? known = null;
        for (var table = 0; table < starts.Length - 1; table++)
        {
            known?.Clear();
            for (var i = starts[table]; i < starts[table + 1] && starts[table + 1] - starts[table] > 1; i++)
            {
                if (values[i].Kind == ModelValue.TextKind && !(known ??= new(collation)).TryAdd(values[i].Text, values[i]))
                    values[i] = known[values[i].Text];
            }
        }
        return new ValueVector(values);
    }

    public override ModelValue this[int row] => values[row];
    public override Vector Take(int[] places) => new ValueVector(Array.ConvertAll(places, p => values[p]));

    public override void Read(int[]? rows, Span<ModelValue> into)
    {
        if (rows == null)
        {
            values.AsSpan(0, into.Length).CopyTo(into);
            return;
        }
        for (var i = 0; i < into.Length; i++)
            into[i] = values[rows[i]];
    }
}

/// <summary>One value in every row.</summary>
sealed class ConstantVector(ModelValue value) : Vector
{
    public override ModelValue this[int row] => value;
    public override Vector Take(int[] places) => this;
    public override int[] Codes(int count, Collation collation) => new int[count];
}

/// <summary>Values of a column of the model, by their codes.</summary>
sealed class CodeVector(ColumnStore column, int[] codes) : Vector
{
    public override ColumnStore Source => column;
    public override ModelValue this[int row] => column.Values[codes[row]];
    public override int Code(int row) => codes[row];
    public override Vector Take(int[] places) => new CodeVector(column, Array.ConvertAll(places, p => codes[p]));

    public override void Read(int[]? rows, Span<ModelValue> into)
    {
        var values = column.Values;
        for (var i = 0; i < into.Length; i++)
            into[i] = values[codes[rows == null ? i : rows[i]]];
    }
    public override int[] Codes(int count, Collation collation) => codes;
}

/// <summary>What rows of a table of the model have in a column.</summary>
sealed class BaseVector(ColumnStore column, BaseRows rows) : Vector
{
    public BaseRows Part => rows;
    public override ColumnStore Source => column;
    public override ModelValue this[int row] => column.Value(rows[row]);
    public override int Code(int row) => column.Code(rows[row]);
    public override Vector Take(int[] places) => new BaseVector(column, rows.Take(places));

    public override void Read(int[]? some, Span<ModelValue> into)
    {
        var (values, codes, own) = (column.Values, column.Codes, rows.Rows);
        for (var i = 0; i < into.Length; i++)
        {
            var row = some == null ? i : some[i];
            if (own != null)
                row = own[row];
            // The row for keys without partner stands behind the last.
            into[i] = values[(uint)row < (uint)codes.Length ? codes[row] : 0];
        }
    }
}
