namespace FreeSlate.Xlsx.Model.Dax;

/// <summary>
/// What a formula sees of the model while it is calculated: filters on columns and tables, and what is said about relationships. It never changes;
/// a formula that sets filters gets one of its own.
/// </summary>
sealed class FilterContext
{
    public readonly ModelStore Store;
    public readonly ContextFilter[] Filters;
    public readonly Switches? Switches;
    readonly RowSet?[] visible;

    Dictionary<Body, ModelValue>? measures;

    /// <summary>The value of a measure, where it was asked before under these filters.</summary>
    public bool Known(Body measure, out ModelValue value)
    {
        value = default;
        return measures != null && measures.TryGetValue(measure, out value);
    }

    public void Keep(Body measure, ModelValue value) => (measures ??= [])[measure] = value;

    public FilterContext(ModelStore store, ContextFilter[] filters, Switches? switches)
    {
        (Store, Filters, Switches) = (store, filters, switches);
        visible = new RowSet?[store.Tables.Length];
    }

    public Expansion Expand(TableStore table) => Switches == null ? Store.Expand(table) : Switches.Expand(table);

    /// <summary>With filters that take the place of those on the same columns, but not of one another's.</summary>
    /// <param name="removed">Further columns whose filters are taken away.</param>
    /// <param name="kept">Filters that join those there are.</param>
    public FilterContext With(IReadOnlyList<ContextFilter> added, ColumnSet? removed = null, IReadOnlyList<ContextFilter>? kept = null)
    {
        var without = removed;
        if (added.Count > 0)
        {
            without = removed == null ? new ColumnSet() : new ColumnSet().And(removed);
            foreach (var filter in added)
            {
                foreach (var column in filter.Columns)
                    without.Add(column);
            }
        }
        var filters = new List<ContextFilter>(Filters.Length + added.Count + (kept?.Count ?? 0));
        if (without == null)
            filters.AddRange(Filters);
        else
        {
            Shadow.Changes? shadows = null;
            foreach (var filter in Filters)
            {
                if (filter.Without(without) is { } left)
                    filters.Add(left.Shadow == null ? left : left.Under((shadows ??= new Shadow.Changes(without)).Of(left.Shadow)));
            }
        }
        filters.AddRange(added);
        if (kept != null)
            filters.AddRange(kept);
        return new FilterContext(Store, [.. filters], Switches);
    }

    public FilterContext With(Switches? switches) => ReferenceEquals(switches, Switches) ? this : new FilterContext(Store, Filters, switches);

    /// <summary>The rows of a table that are left to see.</summary>
    public RowSet Visible(TableStore table) => visible[table.Index] ??= See(table, null);

    /// <param name="without">Relationships that filter both ways and are being followed already.</param>
    RowSet See(TableStore table, HashSet<Relation>? without)
    {
        if (Filters.Length == 0)
            return RowSet.Everything(table);
        var expansion = Expand(table);
        var conditions = new List<Condition>();
        foreach (var filter in Filters)
            filter.Restrict(expansion, this, conditions);
        var others = Array.Exists(Filters, IsRule) ? new FilterContext(Store, Array.FindAll(Filters, f => !IsRule(f)), Switches) : this;
        foreach (var relation in expansion.Taken)
        {
            if (!ReferenceEquals(relation.From.Table, table))
                break;
            if (without?.Contains(relation) ?? false)
                continue;
            var ones = without == null ? others.Visible(relation.To.Table) : others.See(relation.To.Table, without);
            if (!ones.IsEverything)
                conditions.Add(Belonging(relation, ones));
        }
        if (Switches != null)
        {
            foreach (var relation in Switches.Both)
            {
                if (!ReferenceEquals(relation.To.Table, table) || (without?.Contains(relation) ?? false))
                    continue;
                HashSet<Relation> followed = [.. without ?? [], relation];
                if (IsFiltered(relation.From.Table, followed))
                    conditions.Add(new RowsCondition(Partners(relation, See(relation.From.Table, followed))));
            }
        }
        return Meet(table, conditions);

        bool IsRule(ContextFilter filter) => filter is GroupFilter group && group.Rules(expansion, this);
    }

    /// <summary>
    /// Whether a filter reaches a table: also one that lets everything through leaves of the other table only what has rows here (measured: with
    /// CROSSFILTER(Sales[ProductKey], Products[ProductKey], BOTH) there are 12 products, and with VALUES(Sales[Note]) besides 10, those that were sold).
    /// </summary>
    /// <param name="without">Relationships that are not followed.</param>
    bool IsFiltered(TableStore table, HashSet<Relation> without)
    {
        var tables = new List<TableStore> { table };
        for (var i = 0; i < tables.Count; i++)
        {
            foreach (var relation in Expand(tables[i]).Taken)
            {
                if (ReferenceEquals(relation.From.Table, tables[i]) && !without.Contains(relation) && !tables.Contains(relation.To.Table))
                    tables.Add(relation.To.Table);
            }
            foreach (var relation in Switches!.Both)
            {
                if (ReferenceEquals(relation.To.Table, tables[i]) && !without.Contains(relation) && !tables.Contains(relation.From.Table))
                    tables.Add(relation.From.Table);
            }
        }
        return Array.Exists(Filters, f => f.Columns.Any(c => tables.Contains(c.Table)));
    }

    /// <summary>The rows of a table that meet all conditions.</summary>
    static RowSet Meet(TableStore table, List<Condition> conditions)
    {
        if (conditions.Count == 0)
            return RowSet.Everything(table);
        var first = 0;
        if (conditions.Count > 1)
        {
            var least = long.MaxValue;
            for (var i = 0; i < conditions.Count; i++)
            {
                var estimate = conditions[i].Estimate;
                if (estimate < least)
                    (least, first) = (estimate, i);
            }
        }
        var rows = conditions[first].Rows(out var count);
        for (var i = 0; i < conditions.Count && count > 0; i++)
        {
            if (i != first)
                conditions[i].Sieve(rows, ref count);
        }
        return new RowSet(table, rows, count, table.HasBlankRow && conditions.TrueForAll(c => c.Blank));
    }

    /// <summary>The rows with many for one that belong to some of the other table's.</summary>
    static CodeCondition Belonging(Relation relation, RowSet ones)
    {
        var column = relation.From;
        if (ones.List != null && !ones.Blank)
        {
            var keys = relation.Keys;
            var rows = ones.Rows;
            if (rows.Length == 1)
                return new CodeCondition(CodeSet.Of(column, [keys[rows[0]]]), false);
            var codes = new int[rows.Length];
            for (var i = 0; i < codes.Length; i++)
                codes[i] = keys[rows[i]];
            return new CodeCondition(CodeSet.Of(column, codes), false);
        }
        var partners = relation.Partners;
        var marks = new bool[partners.Length];
        var (there, last) = (ones.List == null ? null : ones.Marks, ones.Table.Rows);
        for (var code = 0; code < marks.Length; code++)
            marks[code] = partners[code] == last ? ones.Blank : there == null || there[partners[code]];
        return new CodeCondition(CodeSet.Of(column, marks), ones.Blank);
    }

    /// <summary>The rows some rows with many for one belong to.</summary>
    static RowSet Partners(Relation relation, RowSet many)
    {
        var (partners, table) = (relation.Partners, relation.To.Table);
        var there = new bool[table.Rows + 1];
        for (var i = 0; i < many.Count; i++)
            there[partners[relation.From.Codes[many[i]]]] = true;
        var (rows, count) = (new int[table.Rows], 0);
        for (var row = 0; row < rows.Length; row++)
        {
            if (there[row])
                rows[count++] = row;
        }
        return new RowSet(table, rows, count, there[table.Rows]);
    }
}
