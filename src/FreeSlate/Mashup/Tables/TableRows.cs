namespace FreeSlate.Mashup;

/// <summary>
/// The rows of tables: which are kept, in how many pieces, which are put in and replaced, which are alike, as Excel's
/// answers show it (questions/m/tables-rows.txt).
/// </summary>
static class TableRows
{
    public static void Add(LibraryBuilder to)
    {
        Single(to);
        Parts(to);
        Places(to);
        Conditions(to);
        Likes(to);
        to.Function("Table.Buffer", "(table as table, optional options as nullable [optional BufferMode = nullable number]) as table", Buffer);
        // What comes behind it is not done before what stands ahead of it.
        to.Function("Table.StopFolding", "(table as table) as table", c => c.Table(0) is var table && table.Layout.PartitionValues == null ? new Slice(table, 0, long.MaxValue) : MTable.Stream(table.Layout, () => table.Rows));
    }

    // --- Rows alone, and how many there are -----------------------------------------------------------------------

    static void Single(LibraryBuilder to)
    {
        to.Function("Table.RowCount", "(table as table) as number", c => MNumber.Of(c.Table(0).Count));
        // A number only where it takes no reading (measured: behind Table.SelectRows there is none).
        to.Function("Table.ApproximateRowCount", "(table as table) as number",
            c => c.Table(0).TryCount(out var count) ? MNumber.Of(count) : throw new MException("DataSource.Error", "How many rows there are is known only by reading them.", MText.Empty));
        // One that is to be sorted is asked for its first row, not for its count (measured by the errors of a sorting that fails).
        to.Function("Table.IsEmpty", "(table as table) as logical",
            c => MLogical.Of(c.Table(0) is var table && table is not SortedTable && table.TryCount(out var count) ? count == 0 : First(table) == null));
        to.Function("Table.First", "(table as table, optional default as any) as any", c => First(c.Table(0))?.TakenOut ?? c[1]);
        to.Function("Table.FirstValue", "(table as table, optional default as any) as any",
            c => c.Table(0).Columns.Count > 0 && First(c.Table(0)) is { } row ? row[0].Value : c[1]);
        to.Function("Table.Last", "(table as table, optional default as any) as any", c =>
        {
            var table = c.Table(0);
            var last = table.TryCount(out var count) && count is > 0 and <= int.MaxValue ? table.At((int)count - 1) : table.Rows.LastOrDefault();
            return last?.TakenOut ?? c[1];
        });
        to.Function("Table.SingleRow", "(table as table) as record",
            c => Head(c.Table(0), 2).Rows.ToArray() is [var only] ? only.TakenOut : throw MException.Expression("The table has not one row but none or several.", Records(c.Table(0))));
    }

    static MRecord? First(MTable table) => Head(table, 1).Rows.FirstOrDefault();

    /// <summary>The rows as a list of records, as errors show them that a row is not there.</summary>
    static MList Records(MTable table) => MList.Stream(() => table.Rows).Typed(table.Layout.Row);

    // --- From here to there ---------------------------------------------------------------------------------------

    static void Parts(LibraryBuilder to)
    {
        to.Function("Table.FirstN", "(table as table, countOrCondition as any) as table", c => FirstOf(c.Table(0), c[1]));
        LibraryCode skip = c =>
        {
            var table = c.Table(0);
            if (c[1] is MFunction condition)
                return MTable.Stream(table.Layout, () => table.Rows.SkipWhile(row => Meets(condition, row)));
            return (c.Has(1) ? Whole(c[1]) : 1) is var count && count >= 0 ? Skipped(table, count) : throw Negative(table);
        };
        to.Function("Table.Skip", "(table as table, optional countOrCondition as any) as table", skip);
        to.Function("Table.RemoveFirstN", "(table as table, optional countOrCondition as any) as table", c => skip(c));
        to.Function("Table.LastN", "(table as table, countOrCondition as any) as table", c =>
        {
            var table = c.Table(0);
            if (c[1] is MFunction condition)
                return MTable.Stream(table.Layout, () => Ended(table, condition, true));
            if (!c.Has(1))
                throw MException.Expression("A number of rows or a condition is asked for.", Records(table));
            var count = Whole(c[1]);
            return count >= 0 ? MTable.Stream(table.Layout, () => table.Rows.TakeLast((int)Math.Min(count, int.MaxValue))) : throw MException.Expression("The number must not be negative.", c[1]);
        });
        to.Function("Table.RemoveLastN", "(table as table, optional countOrCondition as any) as table", c =>
        {
            var table = c.Table(0);
            if (c[1] is MFunction condition)
                return MTable.Stream(table.Layout, () => Ended(table, condition, false));
            var count = c.Has(1) ? Whole(c[1]) : 1;
            return count >= 0 ? MTable.Stream(table.Layout, () => table.Rows.SkipLast((int)Math.Min(count, int.MaxValue))) : throw Negative(Reversed(table));
        });
        to.Function("Table.Range", "(table as table, offset as number, optional count as nullable number) as table", c =>
        {
            var (table, offset) = (c.Table(0), Whole(c[1]));
            if (offset < 0)
                throw Negative(table);
            var count = c.Has(2) ? Whole(c[2]) : long.MaxValue;
            if (count < 0)
                throw Negative(Skipped(table, offset));
            return !c.Has(2) ? Skipped(table, offset) : Head(offset == 0 ? table : Skipped(table, offset), count);
        });
        to.Function("Table.ReverseRows", "(table as table) as table", c => Reversed(c.Table(0)));
        to.Function("Table.AlternateRows", "(table as table, offset as number, skip as number, take as number) as table", c =>
        {
            var table = c.Table(0);
            var (offset, skipped, taken) = (Count(c, 1), Count(c, 2), Count(c, 3));
            return MTable.Stream(table.Layout, Rows);

            // Those before the offset stay (measured: from 2 on, one out, none in, leaves two of five).
            IEnumerable<MRecord> Rows()
            {
                long at = -offset;
                foreach (var row in table.Rows)
                {
                    if (at < 0 || at % Math.Max(skipped + taken, 1) >= skipped && taken > 0)
                        yield return row;
                    at++;
                }
            }
        });
        to.Function("Table.Split", "(table as table, pageSize as Int32.Type) as list", c =>
        {
            var table = c.Table(0);
            var size = Call.Whole(c[1]);
            if (size <= 0)
                throw MException.Expression("A page has at least one row.", c[1]);
            // The first page is what the first rows are, which may be others than those that come first of all (measured).
            return MList.Stream(() => table.Rows.Chunk(size).Select((page, i) => i == 0 && table is MadeTable ? Head(table, size) : MTable.Of(table.Layout, page)));
        });
        to.Function("Table.SplitAt", "(table as table, count as Int64.Type) as list", c =>
            Math.Max(Whole(c[1]), 0) is var count ? MList.Of(new Slice(c.Table(0), 0, count), new Slice(c.Table(0), count, long.MaxValue)) : MNull.Value);
        to.Function("Table.Repeat", "(table as table, count as number) as table", c =>
        {
            var table = c.Table(0);
            var count = Whole(c[1]);
            if (count < 0)
                throw MException.Expression("The number must not be negative.", c[1]);
            if (count == 0)
                return MTable.Of(MTableType.OfAny(MKeys.Empty), []);
            var layout = table.Layout.WithoutKeys();
            // Many are not written down one by one.
            return count <= 10_000 ? new AppendedTable(layout, [.. Enumerable.Repeat(table, (int)count)]) : MTable.Stream(layout, () => Again(table, count, c.Engine.Cancellation));

            static IEnumerable<MRecord> Again(MTable table, long count, CancellationToken cancel)
            {
                for (; count > 0; count--)
                {
                    cancel.ThrowIfCancellationRequested();
                    foreach (var row in table.Rows)
                        yield return row;
                }
            }
        });
    }

    /// <summary>The first rows of a table: so many, or as long as they meet a condition.</summary>
    internal static MTable FirstOf(MTable table, MValue countOrCondition) => countOrCondition is MFunction condition ? MTable.Stream(table.Layout, () => table.Rows.TakeWhile(row => Meets(condition, row)))
        : Whole(countOrCondition) is var count && count >= 0 ? Head(table, count) : throw Negative(table);

    /// <summary>What a condition says of a row that says something of each: null is an error here (measured with Table.FirstN, Skip and LastN).</summary>
    internal static bool Meets(MFunction condition, MRecord row) => Truth.Of(condition.Invoke(row.TakenOut));

    /// <summary>A whole number of 64 bits.</summary>
    static long Whole(MValue value) => (value as MNumber ?? throw MException.NotOfType(value, MType.Number)).TryWhole(out var whole) ? whole : throw MException.Expression("The number is no whole one.", value);

    static MException Negative(MTable table) => MException.Expression("The number must not be negative.", table);

    /// <summary>The first rows of a table; where it is to be sorted they are found without sorting the others.</summary>
    internal static MTable Head(MTable table, long count) => (table as MadeTable)?.First(count) ?? new Slice(table, 0, count);

    /// <summary>A table without its first rows.</summary>
    internal static MTable Skipped(MTable table, long count) => (table as MadeTable)?.Skip(count) ?? new Slice(table, count, long.MaxValue);

    /// <summary>A part of the rows of a table, as it gives them.</summary>
    internal sealed class Slice(MTable source, long offset, long most) : MTable(source.Layout)
    {
        public override IEnumerable<MRecord> Rows
        {
            get
            {
                if (offset > int.MaxValue)
                    return [];
                var rows = offset == 0 ? source.Rows : source.Rows.Skip((int)offset);
                return most > int.MaxValue ? rows : rows.Take((int)most);
            }
        }

        public override bool TryCount(out long count)
        {
            var known = source.TryCount(out count);
            count = Math.Min(Math.Max(count - offset, 0), most);
            return known;
        }

        public override MRecord? At(int index) => index >= 0 && index < most && offset + index <= int.MaxValue ? source.At((int)(offset + index)) : null;
    }

    static MTable Reversed(MTable table) => MTable.Stream(table.Layout, () => Enumerable.Reverse(table.Rows.ToArray()));

    /// <summary>The rows at the end that meet a condition, asked from the last on, or those before them.</summary>
    static ArraySegment<MRecord> Ended(MTable table, MFunction condition, bool isEnd)
    {
        var rows = table.Rows.ToArray();
        var at = rows.Length;
        while (at > 0 && Meets(condition, rows[at - 1]))
            at--;
        return isEnd ? new(rows, at, rows.Length - at) : new(rows, 0, at);
    }

    /// <summary>A number of rows, not negative.</summary>
    static long Count(Call call, int parameter, long other = 0) => !call.Has(parameter) ? other
        : Whole(call[parameter]) is var count && count >= 0 ? count : throw MException.Expression("The number must not be negative.", call[parameter]);

    // --- At a place -----------------------------------------------------------------------------------------------

    static void Places(LibraryBuilder to)
    {
        to.Function("Table.InsertRows", "(table as table, offset as number, rows as list) as table", c => Replaced(c.Table(0), Count(c, 1), 0, c.List(2)));
        to.Function("Table.ReplaceRows", "(table as table, offset as number, count as number, rows as list) as table", c => Replaced(c.Table(0), Count(c, 1), Count(c, 2), c.List(3)));
        to.Function("Table.RemoveRows", "(table as table, offset as number, optional count as nullable number) as table", c => Replaced(c.Table(0), Count(c, 1), Count(c, 2, 1), MList.Empty));
    }

    /// <summary>Other rows, given as records, in the place of some. All those that go have to be there, and the place too.</summary>
    static MTable Replaced(MTable table, long offset, long count, MList others)
    {
        var layout = table.Layout.WithoutKeys();
        return MTable.Stream(layout, Rows);

        IEnumerable<MRecord> Rows()
        {
            long at = 0;
            foreach (var row in table.Rows)
            {
                if (at == offset)
                {
                    foreach (var other in others.Items)
                        yield return Fitted(other);
                }
                if (at < offset || at >= offset + count)
                    yield return row;
                at++;
            }
            if (at == offset && count == 0)
            {
                foreach (var other in others.Items)
                    yield return Fitted(other);
            }
            else if (at < offset + count || at <= offset)
            {
                throw MException.Expression("The table has fewer rows.", Records(table));
            }
        }

        MRecord Fitted(MReference item)
        {
            try
            {
                return TableTools.Fitted(item.Value, layout.Columns);
            }
            catch (MException error) when (!error.EndsRun)
            {
                return MRecord.Failed(layout.Columns, error);
            }
        }
    }

    // --- By what they hold ----------------------------------------------------------------------------------------

    static void Conditions(LibraryBuilder to)
    {
        to.Function("Table.SelectRows", "(table as table, condition as function) as table", c => Selected(c.Table(0), c.Callback(1)));
        to.Function("Table.MatchesAnyRows", "(table as table, condition as function) as logical", c =>
        {
            var condition = c.Callback(1);
            return MLogical.Of(c.Table(0).Rows.Any(row => ListLibrary.Holds(condition, row.TakenOut)));
        });
        to.Function("Table.MatchesAllRows", "(table as table, condition as function) as logical", c =>
        {
            // All do where none does not: what says nothing (null) says no other either (measured).
            var condition = c.Callback(1);
            return MLogical.Of(!c.Table(0).Rows.Any(row => MOperators.Not(condition.Invoke(row.TakenOut)) is MLogical { IsTrue: true }));
        });
        to.Function("Table.FindText", "(table as table, text as text) as table", c =>
        {
            var (table, text) = (c.Table(0), c.Text(1));
            return MTable.Stream(table.Layout, () => table.Rows.Where(row => ListLibrary.Finds(row.TakenOut, text)));
        });
        to.Function("Table.SelectRowsWithErrors", "(table as table, optional columns as nullable list) as table", c => WithErrors(c, true));
        to.Function("Table.RemoveRowsWithErrors", "(table as table, optional columns as nullable list) as table", c => WithErrors(c, false));
    }

    /// <summary>
    /// The rows that meet a condition; what says nothing (null) is not met. One that is always the same does not look at the
    /// rows. Others are done as far below the steps that made the table as can be, and where only a part of one can, that
    /// part alone: conditions one after the other until one has to stay. Where some went, Excel looks at the others once
    /// more, now from the last to the first, but for the two that stand first (all measured, with two to seven of them).
    /// </summary>
    internal static MTable Selected(MTable table, MFunction condition)
    {
        if (condition.Constant is MLogical or MNull && TableColumns.Called(condition))
            return condition.Constant is MLogical { IsTrue: true } ? (MTable)table.Bare.WithType(table.Layout) : MTable.Of(table.Layout, []);
        var whole = RowCondition.Of(table, condition);
        if ((table as MadeTable)?.Choose(whole) is { } all)
            return all;
        if (whole.Places == null || condition.Conjuncts is not { Count: > 1 } parts)
            return new FilteredTable(table, whole);
        var chosen = table;
        while (true)
        {
            var left = new List<MFunction>();
            foreach (var part in parts)
            {
                if (left.Count == 0 && (chosen as MadeTable)?.Choose(RowCondition.Of(table, part)) is { } lower)
                    chosen = lower;
                else
                    left.Add(part);
            }
            if (left.Count == 0)
                return chosen;
            // What was asked before is asked once more, in its place: the others may rely on it.
            if (left.Count == parts.Count || left.Count < 3)
                return new FilteredTable(chosen, whole);
            parts = [.. left.Skip(2).Reverse(), left[0], left[1]];
        }
    }

    /// <summary>Only what the cells themselves are counts, not what lies in them.</summary>
    static MTable WithErrors(Call call, bool wanted)
    {
        var table = call.Table(0);
        int[] places = call.Has(1) ? TableTools.Places(table, TableTools.Names(call[1])) : [.. Enumerable.Range(0, table.Columns.Count)];
        return MTable.Stream(table.Layout, () => table.Rows.Where(row => Array.Exists(places, i => !TableTools.TryRead(row[i], out _)) == wanted));
    }

    // --- Alike ----------------------------------------------------------------------------------------------------

    static void Likes(LibraryBuilder to)
    {
        // A table that is to be sorted is sorted after that: what stays is the first of the rows as they were (measured:
        // sorted by b downwards, one row for each a, are those with the least b).
        to.Function("Table.Distinct", "(table as table, optional equationCriteria as any) as table", c => DistinctRows.Of(c.Table(0), c[1], c.Engine.Cancellation).Of(c.Table(0)));
        to.Function("Table.IsDistinct", "(table as table, optional comparisonCriteria as any) as logical", c =>
        {
            var equation = Equals(c, 1);
            var seen = new HashSet<MValue>(equation.Equality);
            return MLogical.Of(c.Table(0).Rows.All(row => seen.Add(equation.Key(row.TakenOut))));
        });
        to.Function("Table.Contains", "(table as table, row as record, optional equationCriteria as any) as logical", c => MLogical.Of(Contains(c.Table(0), c.Record(1), c)));
        to.Function("Table.ContainsAll", "(table as table, rows as list, optional equationCriteria as any) as logical",
            c => MLogical.Of(c.List(1).Values.All(row => Contains(c.Table(0), row as MRecord ?? throw MException.NotOfType(row, MType.Record), c))));
        to.Function("Table.ContainsAny", "(table as table, rows as list, optional equationCriteria as any) as logical",
            c => MLogical.Of(c.List(1).Values.Any(row => Contains(c.Table(0), row as MRecord ?? throw MException.NotOfType(row, MType.Record), c))));
        to.Function("Table.PositionOf", "(table as table, row as record, optional occurrence as any, optional equationCriteria as any) as any", c =>
        {
            if (c.Has(2) && c[2] is not MNumber)
                throw MException.NotOfType(c[2], MType.Number.Nullable);
            var equation = Equals(c, 3);
            var wanted = equation.Key(c[1]);
            return ListLibrary.Places(Taken(c.Table(0)), row => equation.Equality.Equals(equation.Key(row), wanted), TextLibrary.OccurrenceOf(c, 2));
        });
        to.Function("Table.PositionOfAny", "(table as table, rows as list, optional occurrence as nullable number, optional equationCriteria as any) as any", c =>
        {
            var equation = Equals(c, 3);
            var wanted = new HashSet<MValue>(c.List(1).Values.Select(equation.Key), equation.Equality);
            return ListLibrary.Places(Taken(c.Table(0)), row => wanted.Contains(equation.Key(row)), TextLibrary.OccurrenceOf(c, 2));
        });
        to.Function("Table.RemoveMatchingRows", "(table as table, rows as list, optional equationCriteria as any) as table", c =>
        {
            var (table, equation) = (c.Table(0), Equals(c, 2));
            var unwanted = new HashSet<MValue>(c.List(1).Values.Select(equation.Key), equation.Equality);
            return MTable.Stream(table.Layout, () => table.Rows.Where(row => !unwanted.Contains(equation.Key(row.TakenOut))));
        });
        to.Function("Table.ReplaceMatchingRows", "(table as table, replacements as list, optional equationCriteria as any) as table", c =>
        {
            var (table, equation, given) = (c.Table(0), Equals(c, 2), c.List(1));
            var others = new Dictionary<MValue, MRecord>(equation.Equality);
            foreach (var replacement in given.Items.FirstOrDefault()?.Value switch { null => [], MList => given.Values, _ => [given] })
            {
                if ((replacement as MList)?.ToArray() is not [var old, var other])
                    throw MException.Expression("A replacement is a list of the row that is there and the other one.", given);
                others.TryAdd(equation.Key(old.Value), TableTools.Fitted(other.Value, table.Columns));
            }
            return MTable.Stream(table.Layout, () => table.Rows.Select(row => others.TryGetValue(equation.Key(row.TakenOut), out var other) ? other : row));
        });
    }

    static IEnumerable<MValue> Taken(MTable table) => table.Rows.Select(row => row.TakenOut);

    /// <summary>Without a criterion only the fields count that the record has (measured: [a = 1] is in the table, [a = 1, c = 5] is not).</summary>
    static bool Contains(MTable table, MRecord wanted, Call call)
    {
        if (call.Has(2))
        {
            var equation = Equals(call, 2);
            var key = equation.Key(wanted);
            return Taken(table).Any(row => equation.Equality.Equals(equation.Key(row), key));
        }
        int[] places = [.. wanted.Names.Select(table.Columns.IndexOf)];
        return !places.Contains(-1) && table.Rows.Any(row =>
        {
            for (var i = 0; i < places.Length; i++)
            {
                if (!MOperators.Equal(row[places[i]].Value, wanted[i].Value))
                    return false;
            }
            return true;
        });
    }

    /// <summary>What says which rows are alike: as for lists, but names of columns stand for functions that give what is in them.</summary>
    static Equation Equals(Call call, int parameter) => Equation.Of(call[parameter] switch
    {
        MText name => Field(name.Text),
        MList names when names.Values.All(n => n is MText) => Fields([.. TableTools.Names(names)]),
        MList list => Named(list),
        _ => call[parameter],
    });

    static readonly MFunctionType One = LibraryBuilder.Signature("(_ as any) as any");

    static MFunction Field(string name) => MFunction.Of(One, row => MOperators.Field(row[0], name, false));

    static MFunction Fields(string[] names)
    {
        var keys = MKeys.Unique(names);
        return MFunction.Of(One, row => MOperators.Fields(row[0], keys, false));
    }

    static MList Named(MList list) => MList.Of([.. list.Values.Select(part => part switch
    {
        MText name => Field(name.Text),
        MList inner => Named(inner),
        _ => part,
    })]);

    // --- Kept -----------------------------------------------------------------------------------------------------

    /// <summary>
    /// Reads the table once and keeps what is in it. What lies in the cells is not read on: a list or a table in one of them
    /// is what it was. Delayed, it is read when the first row is asked for.
    /// </summary>
    static MValue Buffer(Call call)
    {
        var table = call.Table(0);
        var mode = TableTools.Options(call, 1, "BufferMode").Option("BufferMode") is { } given ? Call.Whole(given) : 1;
        if (mode is < 1 or > 2)
            throw MException.Expression("The number stands for nothing here: BufferMode.Eager and BufferMode.Delayed do.", MNumber.Of(mode));
        var kept = new Kept(table, call.Engine.Cancellation);
        return mode == 1 ? kept.Read() : kept;
    }

    internal sealed class Kept(MTable source, CancellationToken cancel) : MTable(source.Layout.PartitionValues == null ? source.Layout : source.Layout.WithPartitionKey(source.Layout.PartitionKey))
    {
        readonly MRecord[]?[] rows = new MRecord[]?[1];

        MRecord[] All
        {
            get
            {
                if (rows[0] is { } known)
                    return known;
                var all = new List<MRecord>();
                foreach (var row in source.Rows)
                {
                    cancel.ThrowIfCancellationRequested();
                    foreach (var cell in row.Fields)
                        TableTools.TryRead(cell, out _);
                    all.Add(row);
                }
                return rows[0] = [.. all];
            }
        }

        public MTable Read() => Of(Layout, All);

        public override IEnumerable<MRecord> Rows => All;

        public override long Count => All.Length;

        public override bool TryCount(out long count)
        {
            count = rows[0]?.Length ?? 0;
            return rows[0] != null || source.TryCount(out count);
        }

        public override MRecord? At(int index) => (uint)index < (uint)All.Length ? All[index] : null;
    }
}
