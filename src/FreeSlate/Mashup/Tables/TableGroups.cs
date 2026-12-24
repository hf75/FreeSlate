namespace FreeSlate.Mashup;

/// <summary>Rows brought together: groups of them, tables one behind the other, parts of a table and the keys that tell its rows apart.</summary>
static class TableGroups
{
    public static void Add(LibraryBuilder to)
    {
        to.Function("Table.Combine", "(tables as list, optional columns as any) as table", Combined);
        to.Function("Table.Group", "(table as table, key as any, aggregatedColumns as list, optional groupKind as nullable number, optional comparer as nullable function) as table", Grouped);
        Parts(to);
        Keys(to);
    }

    // --- One behind the other -------------------------------------------------------------------------------------

    /// <summary>The tables are looked at at once, for their columns; their rows when they are needed. One table alone stays what it is, with its keys.</summary>
    static MTable Combined(Call call)
    {
        MTable[] tables = [.. Ahead.Values(call.List(0)).Select(t => t as MTable ?? throw MException.NotOfType(t, MType.Table))];
        if (call.Has(1))
            return AppendedTable.Of(TableTools.Layout(call[1], () => 0), tables);
        return tables switch
        {
            [] => MTable.Of(MTableType.OfAny(MKeys.Empty), []),
            [var only] => only,
            _ => AppendedTable.Of(Joined(tables), tables),
        };
    }

    /// <summary>The columns of some tables together: those of the first, then what others add.</summary>
    internal static MTableType Joined(MTable[] tables)
    {
        var joined = tables.Skip(1).Aggregate(tables[0].Layout.WithoutKeys(), (layout, t) => MOperators.Joined(layout, t.Layout));
        var key = tables[0].Layout.PartitionKey is { } first && Array.TrueForAll(tables, t => t.Layout.PartitionKey is { } other && MOperators.Equal(first, other)) ? first : null;
        return Values(tables) is var values && values == null && key == null ? joined : joined.WithPartitionKey(key, values);
    }

    /// <summary>The values of the parts of all tables, one behind the other, twice where two have the same, null for a table that has none (measured); null where none has any.</summary>
    static MTable? Values(MTable[] tables)
    {
        if (!Array.Exists(tables, t => t.Layout.PartitionValues != null))
            return null;
        MTable[] values = [.. tables.Select(t => t.Layout.PartitionValues ?? MTable.Of(MTableType.OfAny(MKeys.Empty), [new MRecord(MKeys.Empty)]))];
        var layout = values.Skip(1).Aggregate(values[0].Layout, (layout, t) => MOperators.Joined(layout, t.Layout));
        return AppendedTable.Of(layout, values);
    }

    // --- Groups ---------------------------------------------------------------------------------------------------

    /// <summary>A column that says something of the rows of a group.</summary>
    internal readonly record struct Aggregate(string Name, MFunction Function, MType Type)
    {
        /// <summary>Of a list of three items the last is the type; one of any other length has the type of what the function gives (measured).</summary>
        public static Aggregate Of(MValue value)
        {
            var parts = (value as MList ?? throw MException.NotOfType(value, MType.List)).ToArray();
            if (parts.Length < 2)
                throw MException.Expression("A column of a group is given by its name, a function and its type.", value);
            var function = parts[1].Value as MFunction ?? throw MException.NotOfType(parts[1].Value, MType.Function);
            return new Aggregate(TableTools.Name(parts[0].Value), function,
                parts.Length == 3 ? parts[2].Value as MType ?? throw MException.NotOfType(parts[2].Value, MType.TypeType) : function.Signature.Result);
        }

        /// <summary>A list of them, or one alone.</summary>
        public static Aggregate[] Several(MList list)
        {
            var parts = list.ToArray();
            return parts.Length > 0 && parts[0].Value is MText ? [Of(list)] : Array.ConvertAll(parts, p => Of(p.Value));
        }
    }

    static MTable Grouped(Call call)
    {
        var table = call.Table(0);
        var names = TableTools.NamesOnce(call[1]);
        var places = TableTools.Places(table, names);
        var aggregates = Aggregate.Several(call.List(2));
        var columns = MKeys.Of([.. names, .. aggregates.Select(a => a.Name)]);
        MField[] fields = [.. places.Select(p => table.Layout.Row.Fields[p]), .. aggregates.Select(a => new MField(a.Type))];
        var isLocal = call.Has(3) && call.Number(3) switch
        {
            0 => true,
            1 => false,
            _ => throw MException.Expression("There is no such kind of groups.", call[3]),
        };
        var layout = MTableType.Of(MRecordType.Exactly(columns, fields, false), isLocal ? [] : [new MTableKey(names, true)]);
        var comparer = call[4] as MFunction;
        var cancel = call.Engine.Cancellation;
        // A comparer of a formula gets the value where the key was given as a text; where it was a list the row, or a record of
        // the values for rows that follow one another.
        var keys = MKeys.Unique([.. names]);
        Func<MRecord, MValue> given = call[1] is MText ? row => row[places[0]].Value : !isLocal ? row => row : row => new MRecord(keys, [.. places.Select(p => row[p])]);
        IEnumerable<(MRecord First, IReadOnlyList<MRecord> Rows)> groups = comparer != null && !ComparerEquality.IsOfLibrary(comparer)
            ? isLocal ? Runs(table, Compared(comparer, given)) : Ordered(table, comparer, given, cancel)
            : isLocal ? Runs(table, Alike(new RowKey.Maker(Array.ConvertAll<int, Func<MRecord, MValue>>(places, p => row => row[p].Value), Equalities(comparer, places.Length))))
            : Alike(table, new RowKey.Maker(Array.ConvertAll<int, Func<MRecord, MValue>>(places, p => row => row[p].Value), Equalities(comparer, places.Length)), cancel);
        return MTable.Stream(layout, () => groups.Select(group =>
        {
            var cells = new MReference[columns.Count];
            for (var i = 0; i < places.Length; i++)
                cells[i] = group.First[places[i]];
            var rows = MTable.Of(table.Layout, group.Rows);
            for (var i = 0; i < aggregates.Length; i++)
            {
                var function = aggregates[i].Function;
                cells[places.Length + i] = MDelayed.Of(() => function.Invoke(rows));
            }
            return new MRecord(columns, cells);
        }));
    }

    static IEqualityComparer<MValue>?[]? Equalities(MFunction? comparer, int count)
    {
        if (comparer == null)
            return null;
        var equalities = new IEqualityComparer<MValue>?[count];
        Array.Fill(equalities, new ComparerEquality(comparer));
        return equalities;
    }

    /// <summary>
    /// The rows with the same key, in the order in which the first of each came. Whatever they were to be sorted by before is
    /// left undone: a group has its rows as they were before the sorting (measured: sorted by b downwards and grouped by a,
    /// the lists of b go upwards as in the source).
    /// </summary>
    static IEnumerable<(MRecord First, IReadOnlyList<MRecord> Rows)> Alike(MTable table, RowKey.Maker maker, CancellationToken cancel)
    {
        var groups = new Dictionary<RowKey, List<MRecord>>(maker);
        var order = new List<List<MRecord>>();
        var seen = 0;
        foreach (var row in Source(table))
        {
            if ((++seen & 0xFFF) == 0)
                cancel.ThrowIfCancellationRequested();
            var key = maker.Of(row);
            if (!groups.TryGetValue(key, out var rows))
            {
                groups.Add(key, rows = []);
                order.Add(rows);
            }
            rows.Add(row);
        }
        foreach (var rows in order)
            yield return (rows[0], rows);
    }

    static IEnumerable<MRecord> Source(MTable table) => ((table as MadeTable)?.Unsorted ?? table).Rows.Select(row => row.TakenOut);

    /// <summary>
    /// With a comparer of its own Excel sorts the rows by it, and neighbours it calls equal are a group: so the groups come in
    /// the order of the keys, and the rows of one as the sorting leaves equal ones (measured with 21 and 41 rows).
    /// </summary>
    static IEnumerable<(MRecord First, IReadOnlyList<MRecord> Rows)> Ordered(MTable table, MFunction comparer, Func<MRecord, MValue> key, CancellationToken cancel)
    {
        (MValue Key, MRecord Row)[] rows = [.. Source(table).Select(row => (key(row), row))];
        int Compare(MValue a, MValue b) => Call.Whole(comparer.Invoke(a, b));
        Ordering.Sort(rows, (a, b) => Compare(a.Key, b.Key), cancel);
        for (var from = 0; from < rows.Length;)
        {
            var to = from + 1;
            while (to < rows.Length && Compare(rows[to - 1].Key, rows[to].Key) == 0)
                to++;
            yield return (rows[from].Row, Array.ConvertAll(rows[from..to], r => r.Row));
            from = to;
        }
    }

    /// <summary>Rows that follow one another as long as they belong to the first of them.</summary>
    static IEnumerable<(MRecord First, IReadOnlyList<MRecord> Rows)> Runs(MTable table, Func<MRecord, Func<MRecord, bool>> belongs)
    {
        List<MRecord>? rows = null;
        Func<MRecord, bool>? isNext = null;
        foreach (var next in table.Rows)
        {
            var row = next.TakenOut;
            if (rows != null && isNext!(row))
            {
                rows.Add(row);
                continue;
            }
            if (rows != null)
                yield return (rows[0], rows);
            (rows, isNext) = ([row], belongs(row));
        }
        if (rows != null)
            yield return (rows[0], rows);
    }

    static Func<MRecord, Func<MRecord, bool>> Alike(RowKey.Maker maker) => first =>
    {
        var key = maker.Of(first);
        return row => maker.Equals(key, maker.Of(row));
    };

    static Func<MRecord, Func<MRecord, bool>> Compared(MFunction comparer, Func<MRecord, MValue> given) => first =>
    {
        var key = given(first);
        return row => Call.Whole(comparer.Invoke(key, given(row))) == 0;
    };

    // --- Parts ----------------------------------------------------------------------------------------------------

    static void Parts(LibraryBuilder to)
    {
        to.Function("Table.Partition", "(table as table, column as text, groups as number, hash as function) as list", c =>
        {
            var (table, name, count, hash) = (c.Table(0), c.Text(1), c.Number(2), c.Callback(3));
            // Each table goes through all rows and takes those whose number leaves its own when divided by theirs; a rest keeps its sign, so that some rows are in none.
            return MList.Stream(() => Range(count).Select(i => (MReference)MDelayed.Of(() => MTable.Of(table.Layout, [.. table.Rows.Where(row => Belongs(row.TakenOut, i))]))));

            static IEnumerable<long> Range(double count)
            {
                for (long i = 0; i < count; i++)
                    yield return i;
            }

            bool Belongs(MRecord row, long i)
            {
                var place = row.Names.IndexOf(name);
                if (place < 0)
                    throw MException.NoField(row, name);
                return hash.Invoke(row[place].Value) switch
                {
                    MNull => false,
                    MNumber number => number.Double % count == i,
                    var other => throw MException.NotOfType(other, MType.Number.Nullable),
                };
            }
        });

        to.Function("Table.PartitionKey", "(table as table) as nullable list", c => c.Table(0).Layout.PartitionKey ?? MNull.Value);

        to.Function("Table.ReplacePartitionKey", "(table as table, partitionKey as nullable list) as table", c =>
        {
            var table = c.Table(0);
            if (!c.Has(1))
                return (MTable)table.WithType(MTableType.Of(table.Layout.Row, table.Layout.Keys));
            var names = RecordLibrary.Names(c[1]);
            TableTools.Places(table, names);
            return (MTable)table.WithType(table.Layout.WithPartitionKey(names.Count == 0 ? null : MList.OfTexts(names)));
        });

        to.Function("Table.FromPartitions", "(partitionColumn as text, partitions as list, optional partitionColumnType as nullable type) as table", c =>
        {
            var name = c.Text(0);
            var type = c.Has(2) ? c.Type(2) : MType.Any;
            (MValue Value, MTable Table)[] parts = [.. c.List(1).Values.Select(p => p is MList list && list.ToArray() is [var value, { Value: MTable table }] ? (value.Value, table)
                : throw MException.Expression("A part of a table is given by a value and the rows that have it.", p))];
            if (parts.Length == 0)
                return MTable.Of(MTableType.OfAny(MKeys.Empty), []);
            var tables = Array.ConvertAll(parts, p =>
            {
                int[] origins = [.. Enumerable.Range(0, p.Table.Columns.Count), -1];
                return new MappedTable(p.Table, p.Table.Layout.WithoutKeys().And(name, type), row => [.. row.Fields, p.Value], origins, [], Passing.All, true);
            });
            for (var i = 1; i < parts.Length; i++)
            {
                if (Array.Exists(parts[..i], p => MOperators.Equal(p.Value, parts[i].Value)))
                    throw MException.Expression("Two parts have the same value.", MList.Of(parts[i].Value, parts[i].Table));
            }
            var values = MTable.Of(MTableType.Of(MRecordType.Of(MKeys.Of([name]), [type])), [.. parts.Select(p => new MRecord(MKeys.Of([name]), p.Value))]);
            // Parts of parts are told apart by the values of both, where a table that is not made of any has null (measured).
            if (Values(Array.ConvertAll(parts, p => p.Table)) is { } within && !within.Columns.Contains(name))
            {
                var columns = within.Columns.And(name);
                values = MTable.Of(MTableType.Of(MRecordType.Exactly(columns, [.. within.Layout.Row.Fields, new MField(type)], false)),
                    [.. parts.SelectMany(p => Of(p.Table).Rows.Select(r => new MRecord(columns, [.. within.Columns.Select(n => r.Names.IndexOf(n) is var at && at >= 0 ? r[at] : MNull.Value), p.Value])))]);
            }
            return new AppendedTable(Joined(tables).WithPartitionKey(MList.OfTexts([name]), values), [AppendedTable.Of(Joined(tables), tables)]);
        });

        to.Function("Table.PartitionValues", "(table as table) as table",
            c => Of(c.Table(0)));

        static MTable Of(MTable table) => table.Layout.PartitionValues ?? MTable.Of(MTableType.OfAny(MKeys.Empty), [new MRecord(MKeys.Empty)]);
    }

    // --- Keys -----------------------------------------------------------------------------------------------------

    static readonly MKeys KeyNames = MKeys.Of(["Columns", "Primary"]);

    static void Keys(LibraryBuilder to)
    {
        to.Function("Table.AddKey", "(table as table, columns as {text}, isPrimary as logical) as table", c =>
        {
            var table = c.Table(0);
            var names = RecordLibrary.Names(c[1]);
            if (c.Logical(2) && table.Layout.Keys.Any(k => k.IsPrimary))
                throw MException.Expression("The table has a primary key already.", table.Layout);
            TableTools.Places(table, names);
            return (MTable)table.WithType(table.Layout.WithKeys([.. table.Layout.Keys, new MTableKey(names, c.Logical(2))]).WithPartitionKey(table.Layout.PartitionKey));
        });

        to.Function("Table.Keys", "(table as table) as list",
            c => MList.Of([.. c.Table(0).Layout.Keys.Select(k => new MRecord(KeyNames, MList.OfTexts(k.Columns), MLogical.Of(k.IsPrimary)))]));

        to.Function("Table.ReplaceKeys", "(table as table, keys as list) as table", c =>
        {
            var table = c.Table(0);
            var keys = new List<MTableKey>();
            foreach (var value in c.List(1).Values)
            {
                var key = value as MRecord ?? throw MException.NotOfType(value, MType.Record);
                if (key.Find("Columns") is not { } columns || key.Find("Primary") is not { } primary)
                    throw MException.Expression("A key is given by its columns and whether it is the primary one.", key);
                var names = RecordLibrary.Names(columns);
                TableTools.Places(table, names);
                keys.Add(new MTableKey(names, primary is MLogical isPrimary ? isPrimary.IsTrue : throw MException.NotOfType(primary, MType.Logical)));
            }
            if (keys.Count(k => k.IsPrimary) > 1)
                throw MException.Expression("A table has one primary key.", c[1]);
            return (MTable)table.WithType(table.Layout.WithKeys(keys).WithoutPartitionValues);
        });
    }
}
