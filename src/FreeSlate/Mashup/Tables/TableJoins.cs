namespace FreeSlate.Mashup;

/// <summary>Two tables joined, tables put into the rows they belong to, and what lies in cells opened out, as Excel's answers show it (questions/m/tables-together.txt).</summary>
static class TableJoins
{
    public static void Add(LibraryBuilder to)
    {
        to.Function("Table.Join",
            "(table1 as table, key1 as any, table2 as table, key2 as any, optional joinKind as nullable number, optional joinAlgorithm as nullable number, optional keyEqualityComparers as nullable list) as table", Join);
        to.Function("Table.NestedJoin",
            "(table1 as table, key1 as any, table2 as any, key2 as any, newColumnName as text, optional joinKind as nullable number, optional keyEqualityComparers as nullable list) as table",
            c => Nested(c, Kind(c, 5), c.Has(6)));
        to.Function("Table.AddJoinColumn", "(table1 as table, key1 as any, table2 as any, key2 as any, newColumnName as text) as table", c => Nested(c, JoinKind.LeftOuter, false));
        to.Function("Table.ExpandTableColumn", "(table as table, column as text, columnNames as list, optional newColumnNames as nullable list) as table", Tables);
        to.Function("Table.ExpandRecordColumn", "(table as table, column as text, fieldNames as list, optional newColumnNames as nullable list) as table", Records);
        to.Function("Table.ExpandListColumn", "(table as table, column as text) as table", Lists);
        to.Function("Table.AggregateTableColumn", "(table as table, column as text, aggregations as list) as table", Aggregated);
    }

    // --- Joining --------------------------------------------------------------------------------------------------

    static JoinKind Kind(Call call, int parameter) => call.Has(parameter) && Call.Whole(call[parameter]) is var kind
        ? kind is >= 0 and <= 7 ? (JoinKind)kind : throw MException.Expression("The number stands for nothing here: JoinKind.Inner and its like do.", call[parameter])
        : parameter == 5 ? JoinKind.LeftOuter : JoinKind.Inner;

    /// <summary>The columns two tables are compared by: as many of the one as of the other.</summary>
    static (int[] Left, int[] Right) Keys(MTable left, MValue one, MTable right, MValue other)
    {
        var (ones, others) = (TableTools.Names(one), TableTools.Names(other));
        if (ones.Count != others.Count)
            throw MException.Expression("The keys of both tables need as many columns.", MList.OfTexts(others));
        return (TableTools.Places(left, ones), TableTools.Places(right, others));
    }

    /// <summary>Comparers of keys are there for sources that know them: those of tables here refuse them all (measured, Value.Equals among them).</summary>
    static MException Comparers(MList comparers)
    {
        foreach (var comparer in comparers.Values)
        {
            if (comparer is not (MFunction or MNull))
                return MException.NotOfType(comparer, MType.Function);
        }
        return MException.Expression("Joins with comparers of their keys are not there.");
    }

    static MValue Join(Call call)
    {
        var (left, right) = (call.Table(0), call.Table(2));
        var kind = Kind(call, 4);
        var (leftKeys, rightKeys) = Keys(left, call[1], right, call[3]);
        var algorithm = call.Has(5) ? Algorithm(call[5], kind) : JoinAlgorithm.Dynamic;
        if (call.Has(6))
            throw Comparers(call.List(6));

        // A key both call the same is one column of an inner join; no other name may be there twice.
        var merged = new HashSet<int>();
        for (var i = 0; i < rightKeys.Length; i++)
        {
            if (kind == JoinKind.Inner && left.Columns[leftKeys[i]] == right.Columns[rightKeys[i]])
                merged.Add(rightKeys[i]);
        }
        var cells = new List<(bool IsLeft, int Place)>(Enumerable.Range(0, left.Columns.Count).Select(i => (true, i)));
        var (names, fields) = (left.Columns.ToList(), new List<MField>());
        var (leftIsOuter, rightIsOuter) = (kind is JoinKind.RightOuter or JoinKind.FullOuter or JoinKind.RightAnti or JoinKind.RightSemi,
            kind is JoinKind.LeftOuter or JoinKind.FullOuter or JoinKind.LeftAnti or JoinKind.LeftSemi);
        foreach (var field in left.Layout.Row.Fields)
            fields.Add(leftIsOuter ? field with { Type = field.Type.Nullable } : field);
        for (var i = 0; i < right.Columns.Count; i++)
        {
            if (merged.Contains(i))
                continue;
            if (left.Columns.Contains(right.Columns[i]))
                throw MException.Expression("Both tables have a column of the same name.", right.Layout);
            var field = right.Layout.Row.Fields[i];
            cells.Add((false, i));
            names.Add(right.Columns[i]);
            fields.Add(rightIsOuter ? field with { Type = field.Type.Nullable } : field);
        }
        var keys = kind == JoinKind.Inner ? Joined(left.Layout, leftKeys, right.Layout, rightKeys) : [];
        // How a database keeps the one is so for the whole where all its rows may be there and no others (measured for each kind).
        var layout = MTableType.Of(MRecordType.Exactly(MKeys.Unique([.. names]), [.. fields], false), keys).WithPartitionKey(
            kind is JoinKind.Inner or JoinKind.LeftOuter or JoinKind.LeftAnti or JoinKind.LeftSemi && left.Layout.PartitionKey is { } key ? key
            : kind is JoinKind.Inner or JoinKind.RightOuter or JoinKind.RightAnti or JoinKind.RightSemi ? right.Layout.PartitionKey : null);
        return JoinedTable.Of(layout, new JoinSide(left, leftKeys), new JoinSide(right, rightKeys), kind, algorithm, cells, call.Engine.Cancellation);
    }

    /// <summary>Some ways do not go with some kinds (measured for each of them).</summary>
    static JoinAlgorithm Algorithm(MValue value, JoinKind kind) => Call.Whole(value) is >= 0 and <= 6 and var number && (JoinAlgorithm)number switch
    {
        JoinAlgorithm.LeftIndex => kind is JoinKind.Inner or JoinKind.LeftOuter,
        JoinAlgorithm.RightIndex => kind is JoinKind.Inner or JoinKind.RightOuter,
        JoinAlgorithm.SortMerge or JoinAlgorithm.LeftHash or JoinAlgorithm.RightHash => kind <= JoinKind.FullOuter,
        _ => true,
    } ? (JoinAlgorithm)number : throw MException.Expression("The number stands for no way to do such a join.", value);

    /// <summary>
    /// The keys of an inner join. Where the rows of one side have at most one partner those of that side are keys of the
    /// whole; where neither side does, one of each together is.
    /// </summary>
    static List<MTableKey> Joined(MTableType left, int[] leftKeys, MTableType right, int[] rightKeys)
    {
        // A key column both sides call the same goes by the name on the left, which is the same.
        var (onLeft, onRight) = (Holds(left, leftKeys), Holds(right, rightKeys));
        var keys = new List<MTableKey>();
        if (onLeft)
            keys.AddRange(right.Keys);
        if (onRight)
            keys.AddRange(left.Keys);
        if (!onLeft && !onRight)
        {
            keys.AddRange(from one in left.Keys
                          from other in right.Keys
                          select new MTableKey([.. one.Columns.Union(other.Columns)], one.IsPrimary && other.IsPrimary));
        }
        var primary = keys.FindIndex(k => k.IsPrimary);
        return [.. keys.Select((k, i) => new MTableKey(k.Columns, i == primary))];

        static bool Holds(MTableType layout, int[] places) => layout.Keys.Any(k => k.Columns.All(c => places.Contains(layout.Columns.IndexOf(c))));
    }

    static MValue Nested(Call call, JoinKind kind, bool compares)
    {
        var left = call.Table(0);
        // A function without parameters gives the table, too.
        var right = (call[2] is MFunction given ? given.Invoke() : call[2]) is MTable table ? table : throw MException.NotOfType(call[2] is MFunction ? MNull.Value : call[2], MType.Table);
        var (leftKeys, rightKeys) = Keys(left, call[1], right, call[3]);
        var name = call.Text(4);
        if (left.Columns.Contains(name))
            throw MException.Expression($"The table has a column \"{name}\" already.");
        var cancel = call.Engine.Cancellation;
        if (compares)
        {
            var error = Comparers(call.List(6));
            return MTable.Stream(Layout(left), () => left.Rows.Select(_ => MRecord.Failed(Layout(left).Columns, error)));
        }
        return kind == JoinKind.LeftOuter && SortedTable.Under(left, n => n, Made) is { } sorted ? sorted : Made(left);

        // Of which kinds the keys of the left table stay is measured for each. The type of the new column says nothing of those of the other.
        MTableType Layout(MTable left) => (kind is JoinKind.Inner or JoinKind.LeftOuter or JoinKind.LeftSemi ? left.Layout.WithoutPartitionValues
            : left.Layout.WithoutKeys().WithPartitionKey(kind == JoinKind.LeftAnti ? left.Layout.PartitionKey : null)).And(name, right.Layout.WithoutKeys());

        MTable Made(MTable left) => new NestedTable(Layout(left), new JoinSide(left, leftKeys), new JoinSide(right, rightKeys), kind, cancel);
    }

    // --- Opening --------------------------------------------------------------------------------------------------

    static MValue Tables(Call call)
    {
        var table = call.Table(0);
        var place = TableTools.Place(table, call.Text(1));
        var fields = TableTools.NamesOnce(call[2]);
        var names = call.Has(3) ? TableTools.Names(call[3]) : fields;
        if (names.Count != fields.Count)
            throw MException.Expression("As many new names are needed as columns are opened.");
        Free(table, place, names);
        var row = (table.Layout.Row.Fields[place].Type.NonNullable as MTableType)?.Row;
        MField[] types = [.. fields.Select(f => new MField(row == null ? MType.Any : row.Names.IndexOf(f) is var at && at >= 0 ? row.Fields[at].Type.Nullable : MType.Null))];
        return OpenedTable.Of(table, place, new Opening([.. fields], [.. names], types));
    }

    /// <summary>New names must be free, but for that of the column they take the place of.</summary>
    static void Free(MTable table, int place, List<string> names)
    {
        var seen = new HashSet<string>(table.Columns.Where((_, i) => i != place), StringComparer.Ordinal);
        foreach (var name in names)
        {
            if (!seen.Add(name))
                throw MException.Twice(name);
        }
    }

    /// <summary>Fields of records as columns. A row stays one row; what is no record is an error in the new cells.</summary>
    static MValue Records(Call call)
    {
        var table = call.Table(0);
        var place = TableTools.Place(table, call.Text(1));
        var fields = TableTools.NamesOnce(call[2]);
        var names = call.Has(3) ? TableTools.Names(call[3]) : fields;
        if (names.Count != fields.Count)
            throw MException.Expression("As many new names are needed as fields are taken.", call[3]);
        Free(table, place, names);
        var (types, isNullable) = (table.Layout.Row.Fields[place].Type.NonNullable as MRecordType, table.Layout.Row.Fields[place].Type.IsNullable);
        // Where there may be no record, there may be no value of it (measured).
        var layout = Placed(table.Layout, place, names, fields.Select(f => types != null && types.Names.IndexOf(f) is var at && at >= 0 ? isNullable ? types.Fields[at].Type.Nullable : types.Fields[at].Type : MType.Any));
        var width = fields.Count;
        MKeys? seen = null;
        var places = new int[width];
        return TableTools.RowByRow(table, layout, row =>
        {
            var cells = Around(row, place, width);
            var cell = row[place];
            for (var i = 0; i < width; i++)
            {
                var field = i;
                cells[place + i] = cell is MRecord known ? Of(known, field) : MDelayed.Of(() => cell.Value switch
                {
                    MNull => MNull.Value,
                    MRecord record => Of(record, field).Value,
                    var other => throw MException.NotOfType(other, MType.Record),
                });
            }
            return cells;
        });

        MReference Of(MRecord record, int field)
        {
            if (!ReferenceEquals(record.Names, seen))
            {
                seen = record.Names;
                for (var i = 0; i < width; i++)
                    places[i] = seen.IndexOf(fields[i]);
            }
            return places[field] < 0 ? MNull.Value : record[places[field]];
        }
    }

    /// <summary>The columns of a table with others in the place of one. Keys stay where that column is not among them.</summary>
    static MTableType Placed(MTableType layout, int place, IReadOnlyList<string> names, IEnumerable<MType> types)
    {
        var (old, fields) = (layout.Columns, layout.Row.Fields);
        return layout.Remade(MKeys.Unique([.. old.Take(place), .. names, .. old.Skip(place + 1)]), [.. fields.Take(place), .. types.Select(t => new MField(t)), .. fields.Skip(place + 1)],
            n => n == old[place] ? null : n);
    }

    /// <summary>The cells of a row with room for others in the place of one.</summary>
    static MReference[] Around(MRecord row, int place, int width)
    {
        var cells = new MReference[row.Count + width - 1];
        row.Fields[..place].CopyTo(cells);
        row.Fields[(place + 1)..].CopyTo(cells.AsSpan(place + width));
        return cells;
    }

    /// <summary>A row for each item of the lists in a column, one with null where there is none; of a table its rows are the items.</summary>
    static MValue Lists(Call call)
    {
        var table = call.Table(0);
        var place = TableTools.Place(table, call.Text(1));
        MField[] fields = [.. table.Layout.Row.Fields];
        fields[place] = new MField(fields[place].Type.NonNullable switch
        {
            MListType list => list.Item.Nullable,
            MTableType { Row: var row } layout when !ReferenceEquals(layout, MTableType.Unknown) => row.Nullable,
            _ => MType.Any,
        });
        var opened = MTableType.Of(MRecordType.Exactly(table.Columns, fields, false));
        return MTable.Stream(opened, Rows);

        IEnumerable<MRecord> Rows()
        {
            foreach (var row in table.Rows)
            {
                var items = row.TakenOut[place].Value switch
                {
                    MNull => [],
                    MList list => list.Items,
                    MTable inner => inner.Rows.Select(r => r.TakenOut),
                    var other => throw MException.NotOfType(other, MType.Table),
                };
                var some = false;
                foreach (var item in items)
                {
                    some = true;
                    yield return With(row, item);
                }
                if (!some)
                    yield return With(row, MNull.Value);
            }
        }

        MRecord With(MRecord row, MReference item)
        {
            var cells = row.Fields.ToArray();
            cells[place] = item;
            return new MRecord(opened.Columns, cells);
        }
    }

    /// <summary>Tables in a column summed up: {column in them, function of the list of its values, new name}. A table without rows counts as one with a row of nulls, as it would after opening it (measured).</summary>
    static MValue Aggregated(Call call)
    {
        var table = call.Table(0);
        var place = TableTools.Place(table, call.Text(1));
        var asked = new List<(string Column, MFunction Function)>();
        var names = new List<string>();
        foreach (var item in call.List(2).Values)
        {
            var parts = item as MList ?? throw MException.NotOfType(item, MType.List);
            if (parts.ToArray() is not [var column, var function, var name])
                throw MException.Expression("A summary is a list of a column's name, a function and the new name.", parts);
            asked.Add((TableTools.Name(column.Value), function.Value as MFunction ?? throw MException.NotOfType(function.Value, MType.Function)));
            names.Add(TableTools.Name(name.Value));
        }
        Free(table, place, names);
        // Where the table has keys the other columns together are one of the summary (measured).
        var layout = Placed(table.Layout, place, names, asked.Select(a => a.Function.Signature.Result));
        if (table.Layout.Keys.Count > 0)
            layout = layout.WithKeys([new MTableKey([.. table.Columns.Where((_, i) => i != place)], true)]);
        return TableTools.RowByRow(table, layout, row =>
        {
            var cells = Around(row, place, asked.Count);
            var cell = row[place];
            for (var i = 0; i < asked.Count; i++)
            {
                var (column, function) = asked[i];
                cells[place + i] = MDelayed.Of(() => function.Invoke(Column(cell.Value, column)));
            }
            return cells;
        });

        static MList Column(MValue value, string name)
        {
            if (value is MNull)
                return MList.Of(MNull.Value);
            var inner = value as MTable ?? throw MException.NotOfType(value, MType.Table);
            var place = inner.Columns.IndexOf(name);
            var cells = inner.Rows.Select(r => place < 0 ? MNull.Value : r.TakenOut[place]).ToArray();
            return cells.Length == 0 ? MList.Of(MNull.Value) : MList.Of(cells);
        }
    }
}
