namespace FreeSlate.Xlsx.Model.Dax;

/// <summary>A table of the model: the rows left to see, without the one for keys without partner.</summary>
sealed class ModelTableNode : TableNode
{
    public readonly TableStore Table;
    readonly bool blank;

    public bool CountsBlank => blank;

    /// <param name="blank">Whether the row for keys without partner counts, as in VALUES(Products).</param>
    public ModelTableNode(TableStore table, bool blank = false) : base(Schema.Of(table)) => (Table, this.blank, Reads) = (table, blank, Bit(table.Index));

    public override TableValue Evaluate(Frame frame, FilterContext filters)
    {
        var rows = filters.Visible(Table);
        return TableValue.Of(Table, rows.List == null && !(blank && rows.Blank) ? null : rows.ToArray(blank), filters);
    }

    public override ColumnSet Chosen(Frame frame, FilterContext filters) => new ColumnSet().AddAll(filters.Filters.SelectMany(f => f.Reasons));

    public override Grouping? RowsFor(Block block, bool sets = false) => blank ? null : block.GroupingOf(Table, sets);

    public override BlockTable All(Block block)
    {
        if (blank || !block.Varies(this) || block.GroupingOf(Table) is not { } grouping)
            return base.All(block);
        // One table for each group, and an empty one for elements without rows.
        var (starts, places) = Tuples.Sorted(grouping.GroupOf, grouping.Count);
        return new BlockTable(TableValue.Of(Table, Array.ConvertAll(places, p => grouping.Rows[p]), block.Filters), [.. starts, places.Length], Array.ConvertAll(grouping.Groups, g => g < 0 ? grouping.Count : g));
    }

    public override Origin? From(Origins all) => all.At(Table);
}

/// <summary>One value from a table of one column: the only one there is, a blank where there is none.</summary>
sealed class OnlyValueNode : ScalarNode
{
    readonly TableNode table;

    public OnlyValueNode(TableNode table) : base(table.Schema.Columns[0].Type) => (this.table, Format) = (Uses(table), table.Schema.Columns[0].Format);

    public override ModelValue Evaluate(Frame frame, FilterContext filters)
    {
        var rows = table.Evaluate(frame, filters);
        return rows.Count switch
        {
            0 => default,
            1 => rows.Columns[0][0],
            _ => throw Placed(new DaxException(DaxError.Value, "A table of several rows stands where one value is expected.")),
        };
    }

    public override Origin? From(Origins all) => all.Of(table) is { } rows ? rows with { IsWithin = false } : null;
}

/// <summary>A table written out: { (1, "a"), (2, "b") }.</summary>
sealed class WrittenNode : TableNode
{
    readonly ScalarNode[][] rows;

    public WrittenNode(Schema schema, ScalarNode[][] rows) : base(schema)
    {
        this.rows = rows;
        foreach (var row in rows)
        {
            foreach (var value in row)
                Uses(value);
        }
    }

    public override TableValue Evaluate(Frame frame, FilterContext filters)
    {
        if (rows.Length == 0)
            throw Placed(new DaxException(DaxError.Value, "A table written out needs at least one row."));
        var columns = new Vector[Schema.Columns.Length];
        for (var c = 0; c < columns.Length; c++)
        {
            var values = new ModelValue[rows.Length];
            for (var r = 0; r < values.Length; r++)
                values[r] = rows[r][c].Evaluate(frame, filters);
            columns[c] = ValueVector.Of(values, frame.Run.Collation);
        }
        return new TableValue(rows.Length, columns, []);
    }

    public override Origin? From(Origins all) => Origins.Open([.. rows.SelectMany(r => r).Select(all.Of)]);
}

/// <summary>A table whose rows are known when the formula is read: DATATABLE.</summary>
sealed class KnownTableNode(Schema schema, TableValue table) : TableNode(schema)
{
    public override TableValue Evaluate(Frame frame, FilterContext filters) => table;
}

/// <summary>FILTER: the rows of a table for which a condition holds.</summary>
sealed class FilterNode : TableNode
{
    readonly TableNode table;
    readonly int place;
    readonly ScalarNode condition;
    readonly ColumnSet? asked;

    /// <param name="asked">The columns of the row the condition reads (<see cref="Binder.Reading"/>).</param>
    public FilterNode(TableNode table, int place, ScalarNode condition, ColumnSet? asked) : base(table.Schema)
    {
        (this.table, this.place, this.condition, this.asked, Keeps) = (Uses(table), place, Uses(condition), asked, table.Keeps);
        this.WithoutRow(place, table);
    }

    public override ColumnSet? Chosen(Frame frame, FilterContext filters) => asked == null ? null : table.Chosen(frame, filters)?.And(asked);

    public override TableValue Evaluate(Frame frame, FilterContext filters)
    {
        var rows = table.Evaluate(frame, filters);
        var kept = Kept(frame, filters, rows);
        return kept.Length == rows.Count ? rows : rows.Take(kept);
    }

    int[] Kept(Frame frame, FilterContext filters, TableValue rows)
    {
        try
        {
            return RowBlock.Meeting(condition, frame, filters, place, rows);
        }
        catch (DaxException e)
        {
            throw Placed(e);
        }
    }

    public override BlockTable All(Block block)
    {
        if (!block.Varies(this) || condition.Changes)
            return base.All(block);
        var all = table.All(block);
        if (condition.Selects && all.Count > 1)
            return base.All(block);
        try
        {
            return block.Varies(condition) ? Meeting(condition, block, place, all, Schema.Parts.Length > 0) : all.Take(Kept(block.Frame, block.Filters, all.Table));
        }
        catch (DaxException e)
        {
            throw Placed(e);
        }
    }

    /// <summary>The rows for which a condition holds of the tables of all elements.</summary>
    /// <param name="ofModel">Whether they are rows of a table of the model.</param>
    public static BlockTable Meeting(ScalarNode condition, Block block, int place, BlockTable all, bool ofModel)
    {
        var some = all.Fewer(block, condition, out all, out var of);
        var (kept, starts) = (new List<int>(), new int[some.Count + 1]);
        foreach (var (_, _, elements, rows) in all.Pieces())
        {
            block.Frame.Run.Step();
            foreach (var at in RowBlock.Meeting(condition, some.Over(place, all.Table, elements, rows), ofModel))
            {
                kept.Add(rows[at]);
                starts[elements[at] + 1]++;
            }
            block.Fits(kept.Count);
        }
        for (var i = 0; i < some.Count; i++)
            starts[i + 1] += starts[i];
        return new BlockTable(all.Table.Take([.. kept]), starts, of ?? [.. Enumerable.Range(0, block.Count)]);
    }

    /// <summary>For cells that differ by their filters: the condition is looked at once for each row, where it does not depend on them.</summary>
    public override Grouping? RowsFor(Block block, bool sets = false)
    {
        if (block.Varies(condition) || condition.Changes || condition.Selects || table.RowsFor(block, sets) is not { } all)
            return null;
        var rows = TableValue.Of(all.Rows.Table, all.Rows.ToArray(false), block.Filters);
        try
        {
            return all.Take(Kept(block.Frame, block.Filters, rows));
        }
        catch (DaxException e) when (e.IsOfOne)
        {
            return null;
        }
    }

    public override Origin? From(Origins all)
    {
        var rows = all.Of(table);
        var met = all.Over(place, rows, condition);
        // Nothing is left of an empty table, and nothing where the condition holds for no row.
        var none = met is { Without: { } holds } && !Conversion.Logical(holds, all.Run).Logical ? met with { Without = default(ModelValue) } : null;
        return (all.Least(rows, none) ?? Origins.Open(rows, met)) is { } origin ? origin with { IsWithin = rows is { IsWithin: true } } : null;
    }
}

/// <summary>Which rows of a column's table give the values of VALUES, DISTINCT and their kin.</summary>
enum Reach
{
    /// <summary>Those left to see, the one for keys without partner among them: VALUES.</summary>
    Seen,

    /// <summary>Those left to see without that one: DISTINCT.</summary>
    SeenWithoutBlank,

    /// <summary>All, whatever is filtered: ALL.</summary>
    All,

    /// <summary>All without the row for keys without partner: ALLNOBLANKROW.</summary>
    AllWithoutBlank,
}

/// <summary>The different values of a column.</summary>
sealed class ValuesNode : TableNode
{
    public readonly ColumnStore Column;
    readonly Reach reach;

    public ValuesNode(ColumnStore column, Reach reach) : base(new Schema([ColumnInfo.Of(column)])) =>
        (Column, this.reach, Reads) = (column, reach, reach is Reach.Seen or Reach.SeenWithoutBlank ? Bit(column.Table.Index) : 0);

    public override TableValue Evaluate(Frame frame, FilterContext filters)
    {
        var codes = reach switch
        {
            Reach.Seen => Codes(Column, filters.Visible(Column.Table), true),
            Reach.SeenWithoutBlank => Codes(Column, filters.Visible(Column.Table), false),
            _ => Codes(Column, RowSet.Everything(Column.Table), reach == Reach.All),
        };
        return new TableValue(codes.Length, [new CodeVector(Column, codes)], []);
    }

    public override BlockTable All(Block block)
    {
        if (!block.Varies(this) || block.GroupingOf(Column.Table) is not { } grouping || grouping.Rows.Blank && reach == Reach.Seen)
            return base.All(block);
        // One pass over the rows tells which values go with which group.
        var (rows, width) = (grouping.Rows, Column.Values.Length);
        long[] pairs;
        if ((long)width * grouping.Count <= Math.Max(1 << 20, 16L * rows.Count))
        {
            var there = new bool[width * grouping.Count];
            var count = 0;
            for (var i = 0; i < rows.Count; i++)
            {
                if (grouping.GroupOf[i] is >= 0 and var group && !there[group * width + Column.Codes[rows[i]]])
                    (there[group * width + Column.Codes[rows[i]]], count) = (true, count + 1);
            }
            pairs = new long[count];
            for (int place = 0, at = 0; at < count; place++)
            {
                if (there[place])
                    pairs[at++] = place;
            }
        }
        else
        {
            var known = new HashSet<long>();
            for (var i = 0; i < rows.Count; i++)
            {
                if (grouping.GroupOf[i] is >= 0 and var group)
                    known.Add((long)group * width + Column.Codes[rows[i]]);
            }
            pairs = [.. known];
            Array.Sort(pairs);
        }
        var (codes, starts) = (new int[pairs.Length], new int[grouping.Count + 2]);
        for (var i = 0; i < codes.Length; i++)
        {
            codes[i] = (int)(pairs[i] % width);
            starts[pairs[i] / width + 1]++;
        }
        for (var group = 0; group <= grouping.Count; group++)
            starts[group + 1] += starts[group];
        return new BlockTable(new TableValue(codes.Length, [new CodeVector(Column, codes)], []), starts, Array.ConvertAll(grouping.Groups, g => g < 0 ? grouping.Count : g));
    }

    public override Origin? From(Origins all) => all.At(Column.Table);

    /// <summary>The codes some rows have in a column, each once, in the order of their first rows in the table.</summary>
    /// <param name="blank">Whether the row for keys without partner counts.</param>
    public static int[] Codes(ColumnStore column, RowSet rows, bool blank)
    {
        var with = blank && rows.Blank;
        if (rows.Total == 1)
            return with ? [0] : rows.Count == 1 ? [column.Codes[rows[0]]] : [];
        var there = new bool[column.Values.Length];
        var count = 0;
        if (rows.List == null)
        {
            var starts = column.Starts;
            for (var code = 0; code < there.Length; code++)
            {
                if (starts[code + 1] > starts[code])
                    (there[code], count) = (true, count + 1);
            }
        }
        else
        {
            var codes = column.Codes;
            foreach (var row in rows.Rows)
            {
                ref var mark = ref there[codes[row]];
                if (!mark)
                    (mark, count) = (true, count + 1);
            }
        }
        if (with && !there[0])
            (there[0], count) = (true, count + 1);
        var list = new int[count];
        var at = 0;
        // The blank stands last, where only the row for keys without partner has it.
        var last = with && column.CountOf(0) == 0;
        for (var code = last ? 1 : 0; code < there.Length; code++)
        {
            if (there[code])
                list[at++] = code;
        }
        if (last)
            list[at] = 0;
        return list;
    }
}

/// <summary>ALL and ALLNOBLANKROW of several columns, or of a table.</summary>
sealed class AllNode(Schema schema, ColumnStore[] columns, TableStore? table, bool blank) : TableNode(schema)
{
    public override ColumnSet Chosen(Frame frame, FilterContext filters) => new();

    public override TableValue Evaluate(Frame frame, FilterContext filters)
    {
        if (table == null)
            return Of(columns, frame.Run, blank);
        return TableValue.Of(table, blank && table.HasBlankRow ? RowSet.Everything(table).ToArray(true) : null, filters);
    }

    /// <summary>The rows of values some columns of one table have together, each once.</summary>
    public static TableValue Of(ColumnStore[] columns, Run run, bool blank = true)
    {
        var table = columns[0].Table;
        if (columns.Length == 1)
        {
            var codes = ValuesNode.Codes(columns[0], RowSet.Everything(table), blank);
            return new TableValue(codes.Length, [new CodeVector(columns[0], codes)], []);
        }
        return Distinct(columns, RowSet.Everything(table), blank);
    }

    /// <summary>The rows of values some rows of the table have, each once.</summary>
    public static TableValue Distinct(ColumnStore[] columns, RowSet rows, bool blank)
    {
        var places = rows.ToArray(blank);
        var codes = Array.ConvertAll(columns, c => Array.ConvertAll(places, c.Code));
        var count = Tuples.Groups(codes, places.Length, out var groups);
        var (firsts, at) = (new int[count], 0);
        for (var row = 0; row < groups.Length; row++)
        {
            if (groups[row] == at)
                firsts[at++] = row;
        }
        return new TableValue(count, [.. columns.Select((c, i) => new CodeVector(c, Array.ConvertAll(firsts, f => codes[i][f])))], []);
    }
}

/// <summary>DISTINCT of a table: each row once.</summary>
sealed class DistinctNode : TableNode
{
    readonly TableNode table;

    public DistinctNode(TableNode table) : base(table.Schema) => this.table = Uses(table);

    public override ColumnSet? Chosen(Frame frame, FilterContext filters) => table.Chosen(frame, filters);

    public override TableValue Evaluate(Frame frame, FilterContext filters) => Of(table.Evaluate(frame, filters), frame.Run.Collation);

    public static TableValue Of(TableValue rows, Collation collation)
    {
        var count = rows.Groups(collation, out var groups);
        if (count == rows.Count)
            return rows;
        var (firsts, at) = (new int[count], 0);
        for (var row = 0; row < groups.Length; row++)
        {
            if (groups[row] == at)
                firsts[at++] = row;
        }
        return rows.Take(firsts);
    }

    public override Origin? From(Origins all) => all.Of(table);
}

/// <summary>ADDCOLUMNS and SELECTCOLUMNS: for each row of a table values of formulas, with the table's own columns before them or without.</summary>
sealed class AddColumnsNode : TableNode
{
    readonly TableNode table;
    readonly int place;
    readonly ScalarNode[] values;
    readonly PartsNode formulas;
    readonly bool only;
    readonly ColumnSet? asked;

    /// <param name="only">Whether the table's own columns are left out: SELECTCOLUMNS.</param>
    /// <param name="asked">The columns of the row the formulas read (<see cref="Binder.Reading"/>).</param>
    public AddColumnsNode(Schema schema, TableNode table, int place, ScalarNode[] values, bool only, ColumnSet? asked = null) : base(schema)
    {
        (this.table, this.place, this.values, this.only, this.asked) = (Uses(table), place, values, only, asked);
        formulas = Uses(new PartsNode(values));
        this.WithoutRow(place, table);
    }

    public override TableValue Evaluate(Frame frame, FilterContext filters)
    {
        var rows = table.Evaluate(frame, filters);
        var block = RowBlock.Over(frame, filters, place, rows);
        var added = new Vector[values.Length];
        for (var i = 0; i < added.Length; i++)
        {
            // A column taken over keeps what it is: its values filter the column of the model they come from.
            added[i] = values[i] is ColumnNode own && own.Place == place ? Loose(rows.Columns[own.Column]) : ValueVector.Of(values[i].Values(block), frame.Run.Collation);
        }
        return Of(rows, added);

        // As a column of its own it is no part of the rows of its table any more.
        Vector Loose(Vector vector)
        {
            if (vector is not BaseVector { Source: { } source })
                return vector;
            var codes = new int[rows.Count];
            for (var row = 0; row < codes.Length; row++)
                codes[row] = vector.Code(row);
            return new CodeVector(source, codes);
        }
    }

    TableValue Of(TableValue rows, Vector[] added) =>
        only ? new TableValue(rows.Count, added, []) : new TableValue(rows.Count, [.. rows.Columns, .. added], rows.Parts);

    public override ColumnSet? Chosen(Frame frame, FilterContext filters) => asked == null ? null : table.Chosen(frame, filters)?.And(asked);

    public override BlockTable All(Block block)
    {
        if (!block.Varies(this) || formulas.Changes || Array.Exists(values, v => v is ColumnNode own && own.Place == place))
            return base.All(block);
        var all = table.All(block);
        if (formulas.Selects && all.Count > 1)
            return base.All(block);
        // Rows that several elements have are calculated for each of them that is another to the formulas.
        var some = all.Fewer(block, formulas, out var own, out var of);
        some.Fits(own.Of.Sum(table => (long)own.RowsOf(table)));
        var parts = own.Pieces().ToList();
        var rows = parts.Count == 1 ? parts[0].Rows : [.. parts.SelectMany(p => p.Rows)];
        var starts = new int[some.Count + 1];
        for (var i = 0; i < some.Count; i++)
            starts[i + 1] = starts[i] + own.RowsOf(own.Of[i]);
        var added = Array.ConvertAll(values, value =>
        {
            var given = parts.ConvertAll(p => value.Values(some.Over(place, own.Table, p.Elements, p.Rows)));
            return (Vector)ValueVector.Of(given.Count == 1 ? given[0] : [.. given.SelectMany(v => v)], starts, block.Frame.Run.Collation);
        });
        return new BlockTable(Of(own.Table.Take(rows), added), starts, of ?? [.. Enumerable.Range(0, block.Count)]);
    }

    public override Origin? From(Origins all)
    {
        var rows = all.Of(table);
        return rows is not { IsBlank: false } ? rows : Origins.Open([rows, .. values.Select(v => all.Over(place, rows, v))]) is { } origin ? origin with { IsWithin = rows.IsWithin } : null;
    }
}

/// <summary>ROW: one row of values.</summary>
sealed class RowNode : TableNode
{
    readonly ScalarNode[] values;

    public RowNode(Schema schema, ScalarNode[] values) : base(schema)
    {
        this.values = values;
        foreach (var value in values)
            Uses(value);
    }

    public override TableValue Evaluate(Frame frame, FilterContext filters) =>
        new(1, Array.ConvertAll(values, v => (Vector)new ValueVector([v.Evaluate(frame, filters)])), []);

    public override Origin? From(Origins all) => Origins.Open(Array.ConvertAll(values, all.Of));
}

/// <summary>CROSSJOIN: every row of the first table with every row of the next.</summary>
sealed class CrossJoinNode : TableNode
{
    readonly TableNode[] tables;

    public CrossJoinNode(Schema schema, TableNode[] tables) : base(schema)
    {
        this.tables = tables;
        foreach (var table in tables)
            Uses(table);
    }

    public override TableValue Evaluate(Frame frame, FilterContext filters)
    {
        var made = tables[0].Evaluate(frame, filters);
        for (var i = 1; i < tables.Length; i++)
            made = Of(made, tables[i].Evaluate(frame, filters), frame.Run);
        return made;
    }

    public static TableValue Of(TableValue left, TableValue right, Run run)
    {
        var count = run.Fits((long)left.Count * right.Count);
        var (first, second) = (new int[count], new int[count]);
        for (int l = 0, at = 0; l < left.Count; l++)
        {
            for (var r = 0; r < right.Count; r++, at++)
                (first[at], second[at]) = (l, r);
        }
        return left.Take(first).With(right.Take(second));
    }

    public override Origin? From(Origins all)
    {
        var parts = Array.ConvertAll(tables, all.Of);
        return (all.Least(parts) ?? Origins.Open(parts)) is { } origin ? origin with { IsWithin = Array.TrueForAll(parts, p => p is { IsWithin: true }) } : null;
    }
}

/// <summary>GENERATE and GENERATEALL: every row of a table with the rows of another that is made for it.</summary>
sealed class GenerateNode : TableNode
{
    readonly TableNode table, other;
    readonly int place;
    readonly bool all;

    /// <param name="all">Whether a row without any of the other table stays, with blanks: GENERATEALL.</param>
    public GenerateNode(Schema schema, TableNode table, int place, TableNode other, bool all) : base(schema)
    {
        (this.table, this.place, this.other, this.all) = (Uses(table), place, Uses(other), all);
        this.WithoutRow(place, table);
    }

    public override TableValue Evaluate(Frame frame, FilterContext filters)
    {
        var rows = table.Evaluate(frame, filters);
        var block = RowBlock.Over(frame, filters, place, rows);
        if (!block.Varies(other))
        {
            var same = other.Evaluate(frame, filters);
            if (same.Count > 0 || !all)
                return CrossJoinNode.Of(rows, same, frame.Run);
        }
        var (first, made) = (new List<int>(), new List<TableValue>());
        for (var row = 0; row < rows.Count; row++)
        {
            block.MoveTo(row);
            var found = other.Evaluate(frame, filters);
            frame.Run.Step();
            frame.Run.Fits((long)first.Count + found.Count);
            if (found.Count == 0 && all)
            {
                found = Blank(other.Schema);
            }
            for (var i = 0; i < found.Count; i++)
                first.Add(row);
            if (found.Count > 0)
                made.Add(found);
        }
        return rows.Take([.. first]).With(Joined(other.Schema, made, frame.Run.Collation));
    }

    public override Origin? From(Origins all)
    {
        var rows = all.Of(table);
        var made = all.Over(place, rows, other);
        return (all.Least(rows, this.all ? null : made) ?? Origins.Open(rows, made)) is { } origin ? origin with { IsWithin = rows is { IsWithin: true } && made is { IsWithin: true } } : null;
    }

    /// <summary>A row of blanks.</summary>
    public static TableValue Blank(Schema schema)
    {
        var parts = Array.ConvertAll(schema.Parts, p => new BaseRows(p.Model.Expand(p), [p.Rows]));
        return new TableValue(1, Array.ConvertAll(schema.Columns, c => c.Part >= 0 ? (Vector)new BaseVector(c.Source!, parts[c.Part]) : new ConstantVector(default)), parts);
    }

    /// <summary>The rows of several tables of the same columns, one after the other.</summary>
    /// <param name="apart">Whether they stay tables of their own, whose texts have nothing to do with one another's.</param>
    public static TableValue Joined(Schema schema, List<TableValue> tables, Collation collation, bool apart = false)
    {
        if (tables.Count == 1)
            return tables[0];
        var count = tables.Sum(t => t.Count);
        var parts = new BaseRows[schema.Parts.Length];
        for (var p = 0; p < parts.Length; p++)
        {
            var (rows, at) = (new int[count], 0);
            foreach (var table in tables)
            {
                for (var row = 0; row < table.Count; row++)
                    rows[at++] = table.Parts[p][row];
            }
            parts[p] = new BaseRows((tables.Find(t => t.Count > 0) ?? tables[0]).Parts[p].Expansion, rows);
        }
        var columns = new Vector[schema.Columns.Length];
        for (var c = 0; c < columns.Length; c++)
        {
            var info = schema.Columns[c];
            if (info.Part >= 0)
            {
                columns[c] = new BaseVector(info.Source!, parts[info.Part]);
                continue;
            }
            var at = 0;
            if (info.Source is { } source && tables.TrueForAll(t => ReferenceEquals(t.Columns[c].Source, source)))
            {
                var codes = new int[count];
                foreach (var table in tables)
                {
                    for (var row = 0; row < table.Count; row++)
                        codes[at++] = table.Columns[c].Code(row);
                }
                columns[c] = new CodeVector(source, codes);
                continue;
            }
            var values = new ModelValue[count];
            foreach (var table in tables)
            {
                for (var row = 0; row < table.Count; row++)
                    values[at++] = table.Columns[c][row];
            }
            columns[c] = apart ? new ValueVector(values) : ValueVector.Of(values, collation);
        }
        return new TableValue(count, columns, parts);
    }
}

/// <summary>UNION: the rows of all tables, those that are the same as often as they come.</summary>
sealed class UnionNode : TableNode
{
    readonly TableNode[] tables;

    public UnionNode(Schema schema, TableNode[] tables) : base(schema)
    {
        this.tables = tables;
        foreach (var table in tables)
            Uses(table);
    }

    public override TableValue Evaluate(Frame frame, FilterContext filters)
    {
        var made = new List<TableValue>(tables.Length);
        var count = 0L;
        for (var i = 0; i < tables.Length; i++)
        {
            var table = tables[i].Evaluate(frame, filters);
            frame.Run.Fits(count += table.Count);
            // Of a type of its own a column's values become the common one's.
            made.Add(new TableValue(table.Count, [.. table.Columns.Select((c, k) => To(c, tables[i].Schema.Columns[k].Type, Schema.Columns[k].Type, table.Count, frame.Run))], []));
        }
        return GenerateNode.Joined(Schema, made, frame.Run.Collation);
    }

    static Vector To(Vector vector, DaxType type, DaxType common, int count, Run run)
    {
        if (type == common || common == DaxType.Variant || type == DaxType.Blank)
            return vector;
        var values = new ModelValue[count];
        for (var row = 0; row < count; row++)
            values[row] = Conversion.To(vector[row], common, run);
        return new ValueVector(values);
    }

    public override Origin? From(Origins all)
    {
        var parts = Array.ConvertAll(tables, all.Of);
        return Origins.Open(parts) is not { } origin ? null : Array.TrueForAll(parts, p => p!.IsBlank) ? origin with { Without = default(ModelValue), IsWithin = Array.TrueForAll(parts, p => p!.IsWithin) } : origin;
    }
}

/// <summary>INTERSECT and EXCEPT: the rows of a table that another has too, or has not.</summary>
sealed class MeetNode : TableNode
{
    readonly TableNode table, other;
    readonly bool both;

    public MeetNode(TableNode table, TableNode other, bool both) : base(table.Schema) => (this.table, this.other, this.both) = (Uses(table), Uses(other), both);

    public override TableValue Evaluate(Frame frame, FilterContext filters)
    {
        var (rows, others) = (table.Evaluate(frame, filters), other.Evaluate(frame, filters));
        var known = new HashSet<ModelValue[]>(new RowComparer(frame.Run.Collation));
        for (var row = 0; row < others.Count; row++)
            known.Add(Array.ConvertAll(others.Columns, c => Comparison.Plain(c[row])));
        var kept = new List<int>();
        for (var row = 0; row < rows.Count; row++)
        {
            if (known.Contains(Array.ConvertAll(rows.Columns, c => Comparison.Plain(c[row]))) == both)
                kept.Add(row);
        }
        return kept.Count == rows.Count ? rows : rows.Take([.. kept]);
    }

    public override Origin? From(Origins all)
    {
        var (rows, others) = (all.Of(table), all.Of(other));
        return (all.Least(rows, both ? others : null) ?? Origins.Open(rows, others)) is { } origin ? origin with { IsWithin = rows is { IsWithin: true } } : null;
    }
}

static class RowNodes
{
    /// <summary>Of what a part depends on takes the row it goes over itself.</summary>
    public static void WithoutRow(this Node node, int place, Node outside)
    {
        // The last bit stands for many.
        if (place < 63)
            node.Rows &= ~Node.Bit(place) | outside.Rows;
    }
}
