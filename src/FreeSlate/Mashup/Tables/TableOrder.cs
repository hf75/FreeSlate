namespace FreeSlate.Mashup;

/// <summary>Tables sorted, their greatest and least rows, and ranks, as Excel's answers show it (questions/m/tables-rows.txt, tables-order.txt, tables-columns.txt).</summary>
static class TableOrder
{
    public static void Add(LibraryBuilder to)
    {
        to.Function("Table.Sort", "(table as table, comparisonCriteria as any) as table", c => TableViews.Sorted(c.Table(0), c[1], false, c.Engine.Cancellation));
        // The greatest are the first of the table sorted the other way around, and found like these.
        to.Function("Table.Max", "(table as table, comparisonCriteria as any, optional default as any) as any", c => Extreme(c, true));
        to.Function("Table.Min", "(table as table, comparisonCriteria as any, optional default as any) as any", c => Extreme(c, false));
        to.Function("Table.MaxN", "(table as table, comparisonCriteria as any, countOrCondition as any) as table", c => Extremes(c, true));
        to.Function("Table.MinN", "(table as table, comparisonCriteria as any, countOrCondition as any) as table", c => Extremes(c, false));
        to.Function("Table.AddRankColumn", "(table as table, newColumnName as text, comparisonCriteria as any, optional options as nullable [optional RankKind = nullable number]) as table", Rank);
    }

    static MValue Extreme(Call call, bool greatest) =>
        TableRows.Head(TableViews.Sorted(call.Table(0), call[1], greatest, call.Engine.Cancellation), 1).Rows.FirstOrDefault()?.TakenOut ?? call[2];

    static MValue Extremes(Call call, bool greatest) => TableRows.FirstOf(TableViews.Sorted(call.Table(0), call[1], greatest, call.Engine.Cancellation), call[2]);

    /// <summary>
    /// The rows sorted, with a column that says which place each has. Equal rows share theirs and leave the next ones out
    /// (RankKind.Competition), leave none out (Dense) or have one each (Ordinal). Here only columns can be sorted by.
    /// </summary>
    static MValue Rank(Call call)
    {
        var table = call.Table(0);
        var name = call.Text(1);
        var layout = table.Layout.And(name, MType.Named["Int64.Type"].Nullable);
        var kind = TableTools.Options(call, 3, "RankKind").Option("RankKind") is { } given ? Call.Whole(given) : 0;
        if (kind is < 0 or > 2)
            throw MException.Expression("The number stands for nothing here: RankKind.Competition, RankKind.Dense and RankKind.Ordinal do.", MNumber.Of(kind));
        if (call[2] is MList { Items: var items } && !items.Any() || !IsOfNames(call[2]) || SortedTable.Read(table, call[2]) is not { } rules)
            throw MException.Expression("Ranks go by the name of a column or a list of names, each of which may be a list of itself and a direction.", Shown(call[2]));
        var sorted = SortedTable.Of(table, rules, call.Engine.Cancellation);
        return MTable.Stream(layout, Ranked);

        IEnumerable<MRecord> Ranked()
        {
            var keys = SortedTable.Keys(table, rules);
            MValue[]? before = null;
            var (rank, at) = (0, 0);
            foreach (var row in sorted.Rows)
            {
                at++;
                var own = Array.ConvertAll(keys, k => k(row));
                if (before == null || kind == 2 || SortedTable.Compared(rules, before, own) != 0)
                    rank = kind == 1 ? rank + 1 : at;
                before = own;
                yield return new MRecord(layout.Columns, [.. row.TakenOut.Fields, MNumber.Of(rank)]);
            }
        }

        static bool IsOfNames(MValue criteria) => criteria is MText || criteria is MList list && list.Values.All(p => p is MNumber || IsOfNames(p));

        // Errors show the criteria as pairs of a column and a direction, whatever way they were written (measured).
        static MValue Shown(MValue criteria)
        {
            if (criteria is not MList list)
                return criteria is MText ? MList.Of(MList.Of(criteria, MNumber.Zero)) : criteria;
            var parts = list.ToArray();
            if (parts is [var what, var direction] && what.Value is not MList && direction.Value is MNumber)
                return MList.Of(list);
            return MList.Of([.. parts.Select(p => p.Value is MList ? p : MList.Of(p, MNumber.Zero))]);
        }
    }
}
