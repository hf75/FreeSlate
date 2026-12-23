namespace FreeSlate.Xlsx.Model.Dax;

/// <summary>
/// What an argument of CALCULATE filters for the elements of a block, where it is another thing for some: for each month all days up to its last. Each
/// is a set of values, of rows of values or of rows of a table. What counts for a set is mostly put together of what counts for each of its members, so
/// that one pass over the rows of a table is enough for all sets (<see cref="Grouping"/>).
/// </summary>
sealed class FilterSets
{
    /// <summary>The columns of which the sets have values; none where they have rows of a table.</summary>
    readonly ColumnStore[] columns;

    /// <summary>For each column the codes, one set's after the other's; below zero for a value the column does not have.</summary>
    readonly int[][] codes;

    /// <summary>The rows, one set's after the other's; null where they have values.</summary>
    readonly BaseRows? rows;

    readonly ColumnSet? removed;

    /// <summary>For rows by what they were chosen (<see cref="TableNode.Chosen"/>), where somebody asks.</summary>
    readonly ColumnSet?[]? chosen;

    readonly ContextFilter?[] made;

    /// <summary>Where the members of each set start, and at last where they end.</summary>
    public readonly int[] Starts;

    public int Count => Starts.Length - 1;

    public FilterSets(ColumnStore[] columns, int[][] codes, int[] starts) => (this.columns, this.codes, Starts, made) = (columns, codes, starts, new ContextFilter?[starts.Length - 1]);

    public FilterSets(BaseRows rows, int[] starts, ColumnSet?[]? chosen, ColumnSet? removed = null) =>
        (columns, codes, this.rows, Starts, this.chosen, this.removed, made) = ([], [], rows, starts, chosen, removed, new ContextFilter?[starts.Length - 1]);

    /// <summary>The columns the sets say something of.</summary>
    public IEnumerable<ColumnStore> Columns => rows == null ? columns : new RowsFilter(RowSet.Everything(rows.Table), rows.Expansion, removed).Columns;

    /// <summary>Whether the rows of a table that are left to see depend on which set it is.</summary>
    public bool Touches(Expansion table) => rows == null ? Array.Exists(columns, c => table.Reaches(c.Table)) : Array.Exists(rows.Expansion.Tables, table.Reaches);

    /// <summary>The filter that a set is.</summary>
    public ContextFilter FilterOf(int set)
    {
        if (made[set] is { } known)
            return known;
        var (start, end) = (Starts[set], Starts[set + 1]);
        if (rows == null)
            return made[set] = TuplesFilter.Of(columns, Array.ConvertAll(codes, c => c[start..end]), end - start);
        var own = rows.Rows == null ? [.. Enumerable.Range(start, end - start)] : rows.Rows[start..end];
        return made[set] = new RowsFilter(RowSet.Of(rows.Table, own), rows.Expansion, removed) { Chosen = chosen?[set] };
    }

    /// <summary>What is left of the sets without some columns; null where nothing is.</summary>
    public FilterSets? Without(ColumnSet gone)
    {
        if (rows != null)
        {
            var filter = new RowsFilter(RowSet.Everything(rows.Table), rows.Expansion, removed);
            var left = filter.Without(gone);
            return left == null ? null : ReferenceEquals(left, filter) ? this : new FilterSets(rows, Starts, chosen, removed == null ? gone : removed.And(gone));
        }
        int[] kept = [.. Enumerable.Range(0, columns.Length).Where(i => !gone.Contains(columns[i]))];
        return kept.Length == 0 ? null : kept.Length == columns.Length ? this
            : new FilterSets(Array.ConvertAll(kept, i => columns[i]), Array.ConvertAll(kept, i => codes[i]), Starts);
    }

    /// <summary>The members of all sets with numbers, and what reads for the rows of a table which one each belongs to; null where that cannot be told.</summary>
    public (TupleIndex Members, CodeReader[] Readers)? For(Expansion table, FilterContext filters)
    {
        if (rows == null)
        {
            // What concerns other tables says nothing of these rows.
            var own = Enumerable.Range(0, columns.Length).Where(i => table.Reaches(columns[i].Table)).ToArray();
            return (new TupleIndex(Array.ConvertAll(own, i => codes[i]), Array.ConvertAll(own, i => columns[i].Values.Length), Starts[^1]),
                Array.ConvertAll(own, i => new CodeReader(table, columns[i])));
        }
        if (removed != null)
            return null;
        var ways = Grouping.Together(table, rows.Expansion, rows.Rows ?? [.. Enumerable.Range(0, rows.Table.Rows)], filters).ToArray();
        return (new TupleIndex(Array.ConvertAll(ways, w => w.Codes), Array.ConvertAll(ways, w => w.Width), Starts[^1]), Array.ConvertAll(ways, w => w.Reader));
    }
}

/// <summary>What several groups of rows give together, from what each of them does.</summary>
delegate ModelValue Union(ReadOnlySpan<int> groups);

/// <summary>
/// For each different pair of a set and of what else is filtered the groups of rows that count: one for each member that has any. The total of all days
/// up to one is that of the days.
/// </summary>
/// <param name="starts">Where the members of each set start, and at last where they end.</param>
/// <param name="members">For each member its number among the different ones; below zero for one that no row has.</param>
/// <param name="width">How many different ones there are.</param>
/// <param name="pairs">For each pair its set, and a number for what else is filtered.</param>
/// <param name="few">For each number and each member one more than the number of the group; zero for none.</param>
/// <param name="many">The same where there are too many, without those that have no group.</param>
sealed class Unions(int[] starts, int[] members, int width, (int Set, int Other)[] pairs, int[]? few, Dictionary<long, int>? many)
{
    // Which pair a member was last met in: one that a set has twice counts once.
    readonly int[] met = new int[width];
    readonly int[] found = new int[width];

    public int Count => pairs.Length;

    /// <summary>What each of them comes to.</summary>
    public ModelValue[] Of(Union union)
    {
        var results = new ModelValue[pairs.Length];
        for (var pair = 0; pair < results.Length; pair++)
        {
            var (set, other) = pairs[pair];
            var (from, count) = ((long)other * width, 0);
            for (var i = starts[set]; i < starts[set + 1] && other >= 0; i++)
            {
                var member = members[i];
                if (member < 0 || met[member] == pair + 1)
                    continue;
                met[member] = pair + 1;
                var group = few != null ? few[from + member] : many!.GetValueOrDefault(from + member);
                if (group > 0)
                    found[count++] = group - 1;
            }
            results[pair] = union(found.AsSpan(0, count));
        }
        Array.Clear(met);
        return results;
    }
}
