namespace FreeSlate.Mashup;

/// <summary>
/// A table that is to be sorted. Excel does not sort when it is told to but keeps in mind by what, and what is done next
/// decides how much is sorted: rows are chosen before, the first few are found without sorting the others, and what does
/// not care for the order (<c>Table.Group</c>) never sees it. In which order equal rows come out tells which it was, so
/// this is measured (questions/m/tables-order.txt), and it is what makes the first ten of a million rows fast.
/// </summary>
sealed class SortedTable : MadeTable
{
    /// <summary>One thing the order goes by: a column, or what a function makes of a row.</summary>
    internal readonly record struct Rule(string? Column, MFunction? Function, bool Descends)
    {
        public bool Same(Rule other) => Column == other.Column && Descends == other.Descends && Equals(Function?.Identity, other.Function?.Identity);
    }

    /// <summary>The rows once they are sorted, or what went wrong; shared by all copies of the table.</summary>
    sealed class Result
    {
        MRecord[]? rows;
        MException? error;

        public MRecord[] Of(Func<MRecord[]> made)
        {
            if (error != null)
                throw error;
            try
            {
                return rows ??= made();
            }
            catch (MException wrong) when (!wrong.EndsRun)
            {
                error = wrong;
                throw;
            }
        }
    }

    readonly MTable source;
    readonly Rule[] rules;
    readonly MFunction? comparer;
    readonly bool descends;
    readonly CancellationToken cancel;
    readonly Result result = new();

    SortedTable(MTable source, Rule[] rules, MFunction? comparer, bool descends, CancellationToken cancel)
        : base(source.Layout) => (this.source, this.rules, this.comparer, this.descends, this.cancel) = (source, rules, comparer, descends, cancel);

    /// <summary>A table sorted by criteria: names of columns, functions of a row, lists of these with a direction, or a function that compares two rows.</summary>
    /// <param name="turned">Whether every direction is turned around, as for the greatest rows.</param>
    public static MTable Of(MTable table, MValue criteria, bool turned, CancellationToken cancel)
    {
        // Only what cannot do with one argument compares two rows (measured).
        if (criteria is MFunction { Signature.Required: >= 2 } comparer)
            return new SortedTable(table, [], comparer, turned, cancel);
        if (criteria is MList { Items: var items } && !items.Any())
            throw MException.Expression("At least one column is needed to sort by.", table);
        var rules = Read(table, criteria) ?? throw MException.Expression(
            "Tables are sorted by the name of a column, a function, or a list of these, each of which may be a list of itself and Order.Ascending or Order.Descending.", criteria);
        return Of(table, turned ? Array.ConvertAll(rules, r => r with { Descends = !r.Descends }) : rules, cancel);
    }

    /// <summary>The same with the criteria read. Sorted once more by the same a table stays what it is (measured).</summary>
    internal static MTable Of(MTable table, Rule[] rules, CancellationToken cancel) =>
        table is SortedTable { comparer: null } before && before.rules.Length == rules.Length && Enumerable.Range(0, rules.Length).All(i => rules[i].Same(before.rules[i]))
            ? table : new SortedTable(table, rules, null, false, cancel);

    /// <summary>The criteria read; null where they are none.</summary>
    internal static Rule[]? Read(MTable table, MValue criteria)
    {
        if (criteria is not MList list)
            return One(criteria, MNumber.Zero) is { } single ? [single] : null;
        var parts = list.Values.ToArray();
        if (parts is [MText or MFunction, MNumber] && One(parts[0], parts[1]) is { } pair)
            return [pair];
        var rules = new Rule[parts.Length];
        for (var i = 0; i < parts.Length; i++)
        {
            if ((parts[i] is MList inner ? inner.ToArray() is [var what, var direction] ? One(what.Value, direction.Value) : null : One(parts[i], MNumber.Zero)) is not { } rule)
                return null;
            rules[i] = rule;
        }
        return rules;

        // A function that gives a field of the row is that column (measured by what is done before the sorting).
        Rule? One(MValue what, MValue direction) => direction is not MNumber { Double: 0 or 1 } order ? null : what switch
        {
            MText name when table.Columns.Contains(name.Text) => new Rule(name.Text, null, order.Double == 1),
            MFunction { Field: { } name } when table.Columns.Contains(name) => new Rule(name, null, order.Double == 1),
            MFunction function => new Rule(null, function, order.Double == 1),
            _ => null,
        };
    }

    public override int[]? SortedBy => comparer != null ? [] : [.. rules.Select(r => r.Column == null ? -1 : Columns.IndexOf(r.Column)).Where(p => p >= 0)];

    // --- What is done before sorting ------------------------------------------------------------------------------

    /// <summary>What leaves the rows what they are and only chooses among them.</summary>
    SortedTable Over(MTable other) => new(other, rules, comparer, descends, cancel);

    /// <summary>The rows in the order they had before the table was sorted.</summary>
    public override MTable Unsorted => source is MadeTable made ? made.Unsorted : source;

    public override MTable Choose(RowCondition condition) => Over(Chosen(source, condition));

    public override MTable Distinguish(DistinctRows alike) => Over(alike.Of(source));

    /// <summary>
    /// Where the column holds what a nested join put there, the join itself is made of the rows as they were and sorted then;
    /// a sorting by functions is lost on the way (both measured). Other tables are opened row by row in the order of the sorting.
    /// </summary>
    public override MTable? Open(int column, Opening opening) => (source as MadeTable)?.Open(column, opening) is { } opened ? Again(opened, column) : null;

    /// <summary>A table made of the rows as they were, sorted by the same columns; as it is where functions say the order. Null where that would be something else.</summary>
    MTable? Again(MTable table, int column)
    {
        if (comparer != null || Array.Exists(rules, r => r.Column == Columns[column]))
            return null;
        return Array.TrueForAll(rules, r => r.Column != null) ? new SortedTable(table, rules, null, false, cancel) : table;
    }

    /// <summary>A join made of the table to be sorted: of the rows as they were, with the order behind it. Null where the table is not to be sorted, or by comparing its rows.</summary>
    public static MTable? Behind(MTable table, Func<MTable, MTable?> joined)
    {
        if (table is not SortedTable { comparer: null } sorted || joined(sorted.source) is not { } made)
            return null;
        return Array.TrueForAll(sorted.rules, r => r.Column != null) ? new SortedTable(made, sorted.rules, null, false, sorted.cancel) : made;
    }

    /// <summary>The first rows, found in a heap of so many: the others are never sorted. Equal ones come out of it otherwise than sorted (measured).</summary>
    public override MTable First(long count) => Lost ?? new Least(this, count);

    /// <summary>
    /// A function that does nothing but give a column that is not there makes the sorting fail as soon as some of the rows
    /// are asked for, be it only for their number; the errors of others come with the rows (measured with each [zz]).
    /// </summary>
    MTable? Lost => Array.Exists(rules, r => r.Function?.Field != null) ? Stream(Layout, () => All) : null;

    public override MTable? Skip(long count) => Lost;

    /// <summary>What changes other columns than those the table is sorted by is done before; null where the table is not to be sorted, or by functions of the row.</summary>
    /// <param name="table">The table.</param>
    /// <param name="stays">What became of a column; null for one that is gone.</param>
    /// <param name="made">What is done.</param>
    public static MTable? Under(MTable table, Func<string, string?> stays, Func<MTable, MTable> made)
    {
        if (table is not SortedTable { comparer: null } sorted)
            return null;
        var rules = new Rule[sorted.rules.Length];
        for (var i = 0; i < rules.Length; i++)
        {
            if (sorted.rules[i].Column is not { } column || stays(column) is not { } now)
                return null;
            rules[i] = sorted.rules[i] with { Column = now };
        }
        return new SortedTable(made(sorted.source), rules, null, false, sorted.cancel);
    }

    // --- The rows -------------------------------------------------------------------------------------------------

    MRecord[] All => result.Of(() =>
    {
        var rows = source.Rows.ToArray();
        // The keys are worked out before, which is fast. Where one is an error it counts whether and when it is asked for:
        // that of a second column only where the first is the same, that of a row alone never (measured).
        try
        {
            return Sorted(rows);
        }
        catch (MException error) when (!error.EndsRun && comparer == null)
        {
            Ordering.Sort(rows, Asked(), cancel);
            return rows;
        }
    });

    public override IEnumerable<MRecord> Rows => All;

    protected override IEnumerable<MRecord> Read() => All;

    // How many rows there are is known without sorting them, even where that cannot be done (measured).
    public override bool TryCount(out long count) => source.TryCount(out count);

    public override long Count => source.Count;

    public override MRecord? At(int index) => (uint)index < (uint)All.Length ? All[index] : null;

    MRecord[] Sorted(MRecord[] rows)
    {
        if (comparer != null)
        {
            Ordering.Sort(rows, Compared, cancel);
            return rows;
        }
        var keys = Keys(this, rules);
        if (keys is [var only])
        {
            var keyed = Array.ConvertAll(rows, r => (Key: only(r), Row: r));
            if (Array.TrueForAll(keyed, k => k.Key is MNumber))
            {
                var numbers = Array.ConvertAll(keyed, k => (Key: ((MNumber)k.Key).Double, k.Row));
                Ordering.Sort(numbers, rules[0].Descends ? (a, b) => -a.Key.CompareTo(b.Key) : (a, b) => a.Key.CompareTo(b.Key), cancel);
                return Array.ConvertAll(numbers, k => k.Row);
            }
            Ordering.Sort(keyed, rules[0].Descends ? (a, b) => -Order.Compare(a.Key, b.Key) : (a, b) => Order.Compare(a.Key, b.Key), cancel);
            return Array.ConvertAll(keyed, k => k.Row);
        }
        var many = Array.ConvertAll(rows, r => (Keys: Array.ConvertAll(keys, k => k(r)), Row: r));
        Ordering.Sort(many, (a, b) => Compared(rules, a.Keys, b.Keys), cancel);
        return Array.ConvertAll(many, k => k.Row);
    }

    /// <summary>Compares two rows whose keys are worked out when they are needed.</summary>
    Comparison<MRecord> Asked()
    {
        if (comparer != null)
            return Compared;
        var keys = Keys(this, rules);
        return (a, b) =>
        {
            for (var i = 0; i < keys.Length; i++)
            {
                var left = keys[i](a);
                if (Order.Compare(left, keys[i](b)) is var order && order != 0)
                    return rules[i].Descends ? -order : order;
            }
            return 0;
        };
    }

    int Compared(MRecord a, MRecord b)
    {
        var order = comparer!.Invoke(a.TakenOut, b.TakenOut);
        var sign = order is MNumber ? Math.Sign(Call.Whole(order)) : throw MException.NotOfType(order, MType.Number);
        return descends ? -sign : sign;
    }

    internal static int Compared(Rule[] rules, MValue[] a, MValue[] b)
    {
        for (var i = 0; i < rules.Length; i++)
        {
            if (Order.Compare(a[i], b[i]) is var order && order != 0)
                return rules[i].Descends ? -order : order;
        }
        return 0;
    }

    /// <summary>What is compared of a row.</summary>
    internal static Func<MRecord, MValue>[] Keys(MTable table, Rule[] rules) => Array.ConvertAll<Rule, Func<MRecord, MValue>>(rules, rule =>
    {
        if (rule.Function is { } function)
            return row => function.Invoke(row.TakenOut);
        var place = table.Columns.IndexOf(rule.Column!);
        return row => row[place].Value;
    });

    /// <summary>The first rows of a table that is to be sorted. Fewer of them are found in a smaller heap (measured).</summary>
    sealed class Least(SortedTable sorted, long most) : MadeTable(sorted.Layout)
    {
        readonly Result result = new();

        public override int[]? SortedBy => sorted.SortedBy;

        public override MTable First(long count) => new Least(sorted, Math.Min(most, count));

        protected override IEnumerable<MRecord> Read() => All;

        public override IEnumerable<MRecord> Rows => All;

        public override bool TryCount(out long count)
        {
            var known = sorted.TryCount(out count);
            count = Math.Min(count, most);
            return known;
        }

        public override long Count => Math.Min(sorted.Count, most);

        public override MRecord? At(int index) => (uint)index < (uint)All.Length ? All[index] : null;

        MRecord[] All => result.Of(() =>
        {
            var count = (int)Math.Min(most, int.MaxValue);
            if (count == 0)
                return [];
            var rows = sorted.source.Rows;
            if (sorted.comparer != null)
                return Ordering.First(rows, count, sorted.Compared, sorted.cancel);
            try
            {
                var keys = Keys(sorted, sorted.rules);
                var first = Ordering.First(rows.Select(r => (Keys: Array.ConvertAll(keys, k => k(r)), Row: r)), count, (a, b) => Compared(sorted.rules, a.Keys, b.Keys), sorted.cancel);
                return Array.ConvertAll(first, k => k.Row);
            }
            catch (MException error) when (!error.EndsRun)
            {
                return Ordering.First(rows, count, sorted.Asked(), sorted.cancel);
            }
        });
    }
}
