namespace FreeSlate.Mashup;

/// <summary>Which rows of a table are alike, of which only the first stays (<c>Table.Distinct</c>): those with the same in some columns, or those that comparers take for the same.</summary>
sealed class DistinctRows
{
    readonly RowKey.Maker? comparers;
    readonly CancellationToken cancel;

    DistinctRows(IReadOnlyList<string>? names, RowKey.Maker? comparers, CancellationToken cancel) => (Names, this.comparers, this.cancel) = (names, comparers, cancel);

    /// <summary>The columns that have to be the same; null where comparers say what is.</summary>
    public IReadOnlyList<string>? Names { get; }

    /// <summary>What an <c>equationCriteria</c> says: names of columns, or lists of a name or a function and a comparer of the library, others are refused (measured).</summary>
    public static DistinctRows Of(MTable table, MValue criteria, CancellationToken cancel)
    {
        var columns = table.Columns;
        IReadOnlyList<string>? names = criteria switch
        {
            MNull => [.. columns],
            MText name => [name.Text],
            MList list when list.Values.All(n => n is MText) => [.. TableTools.Names(list).Distinct(StringComparer.Ordinal)],
            _ => null,
        };
        if (names != null)
            return names.All(columns.Contains) ? new DistinctRows(names, null, cancel) : throw Wrong();
        if (criteria is MFunction whole && IsOwn(whole))
            return new DistinctRows(null, new RowKey.Maker([row => row.TakenOut], [new ComparerEquality(whole)]), cancel);

        var pairs = criteria is not MList given ? throw Wrong() : given.ToArray() is [var first, _] && first.Value is not MList ? [given] : given.Values.ToArray();
        var (keys, equalities) = (new Func<MRecord, MValue>[pairs.Length], new IEqualityComparer<MValue>?[pairs.Length]);
        for (var i = 0; i < pairs.Length; i++)
        {
            if ((pairs[i] as MList)?.ToArray() is not [var of, var by] || by.Value is not MFunction comparer || !IsOwn(comparer))
                throw Wrong();
            equalities[i] = new ComparerEquality(comparer);
            keys[i] = of.Value switch
            {
                MText name when columns.IndexOf(name.Text) is var place && place >= 0 => row => row[place].Value,
                MFunction function => row => function.Invoke(row.TakenOut),
                _ => throw Wrong(),
            };
        }
        return new DistinctRows(null, new RowKey.Maker(keys, equalities), cancel);

        MException Wrong() => MException.Expression("Rows are told apart by names of columns, or by lists of a name or a function and a comparer of the library.", criteria);

        static bool IsOwn(MFunction function) => function is CultureComparer or LibraryFunction { Name: "Comparer.Ordinal" or "Comparer.OrdinalIgnoreCase" };
    }

    /// <summary>The same by other columns.</summary>
    public DistinctRows With(IReadOnlyList<string> names) => new(names, null, cancel);

    /// <summary>The columns by which rows were told apart become the primary key of the table where it had none; comparers bring none (measured).</summary>
    public MTableType Layout(MTableType layout) =>
        Names is not { Count: > 0 } names || layout.Keys.Any(k => k.IsPrimary) ? layout : layout.WithKeys([.. layout.Keys, new MTableKey(names, true)]);

    /// <summary>The first of each sort of rows, chosen as far below as can be.</summary>
    public MTable Of(MTable table) => (table as MadeTable)?.Distinguish(this) ?? Here(table);

    /// <summary>The same of the rows as the table gives them.</summary>
    public MTable Here(MTable table)
    {
        var maker = Names == null ? comparers! : new RowKey.Maker([.. Names.Select(table.Columns.IndexOf)]);
        return MTable.Stream(Layout(table.Layout), Rows);

        IEnumerable<MRecord> Rows()
        {
            var seen = new HashSet<RowKey>(maker);
            foreach (var row in table.Rows)
            {
                cancel.ThrowIfCancellationRequested();
                if (seen.Add(maker.Of(row)))
                    yield return row;
            }
        }
    }
}
