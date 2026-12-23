using System.Globalization;

namespace FreeSlate.Mashup;

/// <summary>Tables in another shape: rows that become headers and headers that become rows, columns made of values and values made of columns.</summary>
static class TableShapes
{
    public static void Add(LibraryBuilder to)
    {
        to.Function("Table.PromoteHeaders", "(table as table, optional options as nullable record) as table", Promoted);

        to.Function("Table.DemoteHeaders", "(table as table) as table", c =>
        {
            var table = c.Table(0);
            var layout = MTableType.OfAny(TableTools.Numbered(table.Columns.Count));
            return MTable.Stream(layout, () => table.Rows.Select(row => row.Under(layout.Columns)).Prepend(new MRecord(layout.Columns, [.. table.Columns.Select(MText.Of)]))).WithMetadata(Guessed);
        });

        to.Function("Table.Transpose", "(table as table, optional columns as any) as table", c =>
        {
            // The rows say how many columns there are, so they are read at once.
            MRecord[] rows = [.. c.Table(0).Rows.Select(row => row.TakenOut)];
            var layout = TableTools.Layout(c[1], () => rows.Length);
            if (layout.Columns.Count != rows.Length)
                throw MException.Expression($"The table has {rows.Length} rows; there have to be as many columns.", c[1]);
            // Without rows there is nothing to make rows of, whatever the columns are called (measured).
            return rows.Length == 0 ? MTable.Of(layout, []) : MTable.Of(layout, [.. Enumerable.Range(0, c.Table(0).Columns.Count).Select(i => new MRecord(layout.Columns, Array.ConvertAll(rows, r => r[i])))]);
        });

        to.Function("Table.Pivot", "(table as table, pivotValues as {text}, attributeColumn as text, valueColumn as text, optional aggregationFunction as nullable function) as table", Pivoted);
        to.Function("Table.Unpivot", "(table as table, pivotColumns as {text}, attributeColumn as text, valueColumn as text) as table", c =>
        {
            var places = TableTools.Places(c.Table(0), TableTools.Names(c[1])).ToHashSet();
            return Unpivoted(c, places.Contains);
        });
        to.Function("Table.UnpivotOtherColumns", "(table as table, pivotColumns as {text}, attributeColumn as text, valueColumn as text) as table", c =>
        {
            var places = TableTools.Places(c.Table(0), TableTools.Names(c[1])).ToHashSet();
            return Unpivoted(c, p => !places.Contains(p));
        });
    }

    /// <summary>What Excel notes with a table whose headers were made: its types were not looked for yet.</summary>
    static readonly MRecord Guessed = new(("ShouldInferTableType", MNull.Value));

    // --- Headers --------------------------------------------------------------------------------------------------

    /// <summary>
    /// The first row gives the names. Texts are names as they are, numbers in the way of no region, and with the option all
    /// that has one text in the way of the region; what is no name leaves Column1, Column2 by its place. A name that is there
    /// already gets a number, counted on over the whole table (measured: a, a, a_1 become a, a_1, a_1_2).
    /// </summary>
    static MValue Promoted(Call call)
    {
        var table = call.Table(0);
        var options = call[1] as MRecord ?? MRecord.Empty;
        var all = options.Option("PromoteAllScalars") switch
        {
            null => false,
            MLogical wanted => wanted.IsTrue,
            var other => throw MException.NotOfType(other, MType.Logical),
        };
        var culture = options.Option("Culture") is MText region && MCulture.Find(region.Text) is { } named ? named : call.Engine.Culture;
        if (table.Rows.FirstOrDefault() is not { } first)
            return table;
        var names = new string[table.Columns.Count];
        var taken = new HashSet<string>(StringComparer.Ordinal);
        var number = 0;
        for (var i = 0; i < names.Length; i++)
        {
            var name = Name(first.TakenOut[i].Value) ?? "Column" + (i + 1).ToString(CultureInfo.InvariantCulture);
            for (names[i] = name; !taken.Add(names[i]);)
                names[i] = name + "_" + (++number).ToString(CultureInfo.InvariantCulture);
        }
        var columns = MKeys.Unique(names);
        var layout = table.Layout.Remade(columns, [.. table.Layout.Row.Fields], old => names[table.Columns.IndexOf(old)]);
        return TableTools.Renamed(TableRows.Skipped(table, 1), layout).WithMetadata(Guessed);

        string? Name(MValue value) => value switch
        {
            MText text => text.Text,
            MNumber or MLogical or MDate or MTime or MDateTime or MDateTimeZone or MDuration or MBinary when all => (TextLibrary.From(value, culture) as MText)?.Text,
            MNumber => (TextLibrary.From(value, MCulture.Invariant) as MText)?.Text,
            _ => null,
        };
    }

    // --- Values that become columns ---------------------------------------------------------------------------------

    /// <summary>Functions that give one of the values of a list, or something of their kind: a column of them has the type of these (measured one by one).</summary>
    static readonly HashSet<string> Selecting = ["List.Sum", "List.Max", "List.Min", "List.Average", "List.Median", "List.First", "List.Last", "List.Single", "List.SingleOrDefault", "List.Mode"];

    /// <summary>
    /// A column for each of some values of one column, filled from another, and a row for each combination of what stands in
    /// the others. Excel sorts the rows by these and takes neighbours together, which shows in the order of the rows, in that
    /// of the values a function gets, and with keys that have no order (all measured).
    /// </summary>
    static MTable Pivoted(Call call)
    {
        var table = call.Table(0);
        string[] wanted = [.. call.List(1).Values.Select(TableTools.Name)];
        var (attribute, value) = (TableTools.Place(table, call.Text(2)), TableTools.Place(table, call.Text(3)));
        int[] keys = [.. Enumerable.Range(0, table.Columns.Count).Where(i => i != attribute && i != value)];
        var function = call[4] as MFunction;
        var type = table.Layout.Row.Fields[value].Type;
        type = function == null || function is LibraryFunction { Name: var name } && Selecting.Contains(name) ? type.Nullable : function.Signature.Result;
        var columns = MKeys.Of([.. keys.Select(k => table.Columns[k]), .. wanted]);
        var layout = MTableType.Of(MRecordType.Exactly(columns, [.. keys.Select(k => table.Layout.Row.Fields[k]), .. wanted.Select(_ => new MField(type))], false),
            [.. table.Layout.Keys.Where(k => !k.Columns.Contains(table.Columns[value])).Select(k => k with { Columns = [.. k.Columns.Where(c => c != table.Columns[attribute])] })]);
        var places = new Dictionary<string, int>(StringComparer.Ordinal);
        for (var i = 0; i < wanted.Length; i++)
            places.Add(wanted[i], i);
        var cancel = call.Engine.Cancellation;
        return MTable.Stream(layout, Rows);

        IEnumerable<MRecord> Rows()
        {
            var rows = new List<(MValue[] Key, int Place, MReference Value)>();
            // Where nothing tells rows apart a sorting before goes for nothing, as it does before groups (measured).
            foreach (var next in (keys.Length == 0 ? (table as MadeTable)?.Unsorted ?? table : table).Rows)
            {
                var row = next.TakenOut;
                rows.Add((Array.ConvertAll(keys, k => row[k].Value), row[attribute].Value is MText text && places.TryGetValue(text.Text, out var place) ? place : -1, row[value]));
            }
            var sorted = rows.ToArray();
            if (keys.Length > 0)
                Ordering.Sort(sorted, (a, b) => Compare(a.Key, b.Key), cancel);
            for (var from = 0; from < sorted.Length;)
            {
                var values = new List<MReference>?[wanted.Length];
                var to = from;
                // What stands side by side is a row if it is the same: two that are no number (#nan) are not (measured).
                for (; to < sorted.Length && (to == from || Same(sorted[to - 1].Key, sorted[to].Key)); to++)
                {
                    if (sorted[to].Place >= 0)
                        (values[sorted[to].Place] ??= []).Add(sorted[to].Value);
                }
                var cells = new MReference[columns.Count];
                sorted[from].Key.CopyTo(cells, 0);
                for (var i = 0; i < values.Length; i++)
                    cells[keys.Length + i] = Cell(values[i] ?? []);
                yield return new MRecord(columns, cells);
                from = to;
            }
        }

        MReference Cell(List<MReference> values)
        {
            if (function != null)
                return MDelayed.Of(() => function.Invoke(MList.Of([.. values])));
            return values.Count switch
            {
                0 => MNull.Value,
                1 => values[0],
                _ => MDelayed.Of(() => throw MException.Expression("There are several values for the cell and no function that makes one of them.", MList.Of([.. values]))),
            };
        }

        static bool Same(MValue[] a, MValue[] b)
        {
            for (var i = 0; i < a.Length; i++)
            {
                if (!MOperators.Equal(a[i], b[i]))
                    return false;
            }
            return true;
        }

        static int Compare(MValue[] a, MValue[] b)
        {
            for (var i = 0; i < a.Length; i++)
            {
                if (Order.Compare(a[i], b[i]) is var order && order != 0)
                    return order;
            }
            return 0;
        }
    }

    // --- Columns that become values ---------------------------------------------------------------------------------

    /// <summary>A row for each cell of some columns that is not null: what stands in the other columns, the name of the column and the value.</summary>
    static MTable Unpivoted(Call call, Func<int, bool> isWanted)
    {
        var table = call.Table(0);
        var (attribute, value) = (call.Text(2), call.Text(3));
        int[] all = [.. Enumerable.Range(0, table.Columns.Count)];
        int[] wanted = [.. all.Where(isWanted)], others = [.. all.Where(i => !isWanted(i))];
        if (wanted.Length == 0)
            throw MException.Expression("There is no column to take values from.", MList.Empty);
        // The new names must be new beside all columns, also beside those that go (measured).
        if (table.Columns.Contains(attribute))
            throw MException.Twice(attribute);
        if (table.Columns.Contains(value) || value == attribute)
            throw MException.Twice(value);
        var type = wanted.Select(i => table.Layout.Row.Fields[i].Type.NonNullable).Aggregate(MType.Union);
        var columns = MKeys.Unique([.. others.Select(i => table.Columns[i]), attribute, value]);
        var layout = MTableType.Of(MRecordType.Exactly(columns, [.. others.Select(i => table.Layout.Row.Fields[i]), new MField(MType.Text), new MField(type)], false),
            [.. table.Layout.Keys.Where(k => !wanted.Any(i => k.Columns.Contains(table.Columns[i]))).Select(k => k with { Columns = [.. k.Columns, attribute] })]);
        MText[] names = Array.ConvertAll(wanted, i => MText.Of(table.Columns[i]));
        return MTable.Stream(layout, Rows);

        IEnumerable<MRecord> Rows()
        {
            foreach (var next in table.Rows)
            {
                var row = next.TakenOut;
                for (var i = 0; i < wanted.Length; i++)
                {
                    var cell = row[wanted[i]];
                    if (TableTools.TryRead(cell, out var found) && found.IsNull)
                        continue;
                    var cells = new MReference[columns.Count];
                    for (var j = 0; j < others.Length; j++)
                        cells[j] = row[others[j]];
                    (cells[^2], cells[^1]) = (names[i], cell);
                    yield return new MRecord(columns, cells);
                }
            }
        }
    }
}
