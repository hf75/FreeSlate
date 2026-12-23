namespace FreeSlate.Xlsx.Model.Dax;

/// <summary>
/// Tables among the filters of a SUMMARIZECOLUMNS that count as one, joined by all they have in common (measured,
/// tests/corpus/xlsx/questions/dax/38, 41 and 42):
/// - Rows of a table go together with everything that says something of the tables they belong to: sales of more than five pieces with the years 2022
///   and 2023. For a color ALL(Products) leaves of them the quantities and years that stand together in one of its sales. With no row in common, as
///   sales and returns of the same product on the same day, there is no cell for any of their columns.
/// - Values go together with others of the same table, and of them only what stands together in one of its rows: red and blue with the prices 12.5, 15
///   and 20 are red for 12.5 and blue for 20, so that ALL(Products[Color]) leaves these two prices.
/// - Values of different tables stay apart, also where the rows of one belong to the other: colors and categories.
/// A single table is a cluster of its own.
/// </summary>
sealed class Cluster
{
    /// <summary>Rows of a table of the model.</summary>
    /// <param name="Chosen">The columns by which they were chosen (<see cref="TableNode.Chosen"/>).</param>
    readonly record struct Part(BaseRows Rows, ColumnSet? Chosen)
    {
        public Expansion Expansion => Rows.Expansion;
        public bool Reaches(ColumnStore column) => Rows.Expansion.Reaches(column.Table);
    }

    /// <summary>A column of the model by itself.</summary>
    /// <param name="Codes">For each row the code; below zero for a value the column does not have.</param>
    /// <param name="IsApart">Whether it stands in one table with rows that belong to its table, and has nothing to do with them.</param>
    readonly record struct Value(ColumnStore Column, int[] Codes, bool IsApart)
    {
        /// <summary>Whether no filter names it: it is there for the cells.</summary>
        public bool IsAdded { get; init; }
    }

    /// <summary>The columns of each of the tables that has only values; null for one with rows.</summary>
    readonly List<(ColumnStore[]? Columns, ContextParts Made)> tables;

    readonly Part[] parts;
    readonly Value[] values;
    readonly int count;

    Cluster(List<(ColumnStore[]?, ContextParts)> tables, Part[] parts, Value[] values, int count) =>
        (this.tables, this.parts, this.values, this.count) = (tables, parts, values, count);

    /// <param name="made">What the table filters by itself.</param>
    public static Cluster Of(Schema schema, TableValue rows, ColumnSet? chosen, ContextParts made)
    {
        Part[] parts = Array.ConvertAll(rows.Parts, p => new Part(p, rows.Parts.Length == 1 ? chosen : null));
        var values = new List<Value>();
        for (var i = 0; i < schema.Columns.Length; i++)
        {
            if (schema.Columns[i] is { Part: < 0, Source: { } source } && !values.Exists(v => ReferenceEquals(v.Column, source)))
                values.Add(new Value(source, CodesOf(rows.Columns[i], source, rows.Count), Array.Exists(parts, p => p.Reaches(source))));
        }
        return new Cluster([(parts.Length > 0 ? null : [.. values.Select(v => v.Column)], made)], parts, [.. values], rows.Count);
    }

    /// <summary>Joins the tables that count as one.</summary>
    public static List<Cluster> Joined(IEnumerable<Cluster> tables, Run run)
    {
        var clusters = new List<Cluster>();
        foreach (var table in tables)
        {
            var joined = table;
            for (var i = clusters.Count - 1; i >= 0; i--)
            {
                if (!clusters[i].Meets(table))
                    continue;
                joined = clusters[i].With(joined, run);
                clusters.RemoveAt(i);
            }
            clusters.Add(joined);
        }
        return clusters;
    }

    /// <summary>What it filters, where it is a table by itself; null for several.</summary>
    public ContextParts? Only => tables.Count == 1 ? tables[0].Made : null;

    /// <summary>The columns whose filters go.</summary>
    public IEnumerable<ColumnSet> Overridden => tables.Select(t => t.Made.Overridden);

    /// <summary>Whether it says something of a column.</summary>
    public bool Names(ColumnStore column) => Array.Exists(values, v => ReferenceEquals(v.Column, column)) || Array.Exists(parts, p => p.Reaches(column));

    bool Meets(Cluster other)
    {
        return Array.Exists(values, v => Array.Exists(other.values, o => ReferenceEquals(o.Column.Table, v.Column.Table)))
            || Knows(this, other) || Knows(other, this)
            || Array.Exists(parts, p => Array.Exists(other.parts, q => Array.Exists(q.Expansion.Tables, p.Expansion.Reaches)));

        static bool Knows(Cluster one, Cluster other) => Array.Exists(one.parts, p => Array.Exists(other.values, v => p.Reaches(v.Column)));
    }

    /// <summary>The rows of both that go together.</summary>
    Cluster With(Cluster other, Run run)
    {
        foreach (var table in values.Select(v => v.Column.Table).Distinct())
        {
            ColumnStore[] mine = ColumnsOf(table), theirs = other.ColumnsOf(table);
            if (mine.All(theirs.Contains) || theirs.All(mine.Contains) || Array.Exists(parts, p => p.Reaches(mine[0])) || Array.Exists(other.parts, p => p.Reaches(mine[0])))
                continue;
            // Which of the values stand together the rows of their table tell.
            ColumnStore[] all = [.. mine.Union(theirs)];
            var there = AllNode.Distinct(all, RowSet.Everything(table), true);
            return With(new Cluster([], [], [.. all.Select((c, i) => new Value(c, CodesOf(there.Columns[i], c, there.Count), false))], there.Count), run).With(other, run);
        }
        var keys = new List<(int[], int[], int)>();
        foreach (var (column, codes, _) in values)
        {
            if (Array.Find(other.values, o => ReferenceEquals(o.Column, column)) is { Codes: { } same })
                keys.Add((codes, same, column.Values.Length));
            else if (Array.Find(other.parts, p => p.Reaches(column)) is { Rows: { } rows })
                keys.Add((codes, Read(rows, new CodeReader(rows.Expansion, column)), column.Values.Length));
        }
        foreach (var (column, codes, _) in other.values)
        {
            if (!Array.Exists(values, v => ReferenceEquals(v.Column, column)) && Array.Find(parts, p => p.Reaches(column)) is { Rows: { } rows })
                keys.Add((Read(rows, new CodeReader(rows.Expansion, column)), codes, column.Values.Length));
        }
        foreach (var (one, _) in parts)
        {
            foreach (var (two, _) in other.parts)
            {
                // Of tables that belong to one another the nearest says all, where the same relationships lead on from it.
                var both = Array.FindAll(one.Expansion.Tables, two.Expansion.Reaches);
                foreach (var table in both)
                {
                    if (!Array.Exists(both, t => t != table && one.Expansion.IsSameWay(two.Expansion, t, table)))
                        keys.Add((Read(one, new CodeReader(one.Expansion, table)), Read(two, new CodeReader(two.Expansion, table)), table.Rows + 1));
                }
            }
        }
        var (first, second) = Tuples.Joined(keys, count, other.count, run);
        var rowsOf = parts.Select(p => p with { Rows = p.Rows.Take(first) }).ToList();
        foreach (var part in other.parts)
        {
            var at = rowsOf.FindIndex(p => p.Expansion.SameAs(part.Expansion));
            if (at < 0)
                rowsOf.Add(part with { Rows = part.Rows.Take(second) });
            else
                rowsOf[at] = rowsOf[at] with { Chosen = part.Chosen == null ? null : rowsOf[at].Chosen?.And(part.Chosen) };
        }
        return new Cluster([.. tables, .. other.tables], [.. rowsOf],
            [.. values.Select(v => v with { Codes = Taken(v.Codes, first) }),
             .. other.values.Where(o => !Array.Exists(values, v => ReferenceEquals(v.Column, o.Column))).Select(o => o with { Codes = Taken(o.Codes, second) })], first.Length);

        static int[] Taken(int[] codes, int[] rows) => Array.ConvertAll(rows, row => codes[row]);
    }

    ColumnStore[] ColumnsOf(TableStore table) => [.. values.Select(v => v.Column).Where(c => ReferenceEquals(c.Table, table))];

    /// <summary>The tables of columns that count by themselves, not by rows that belong to them.</summary>
    IEnumerable<TableStore> Loose => values.Where(v => v.IsApart || !Array.Exists(parts, p => p.Reaches(v.Column))).Select(v => v.Column.Table).Distinct();

    /// <summary>How many tables there are of which it has values and the cells columns.</summary>
    public int Shares(IEnumerable<ColumnStore> cells) => Loose.Count(t => cells.Any(c => ReferenceEquals(c.Table, t)));

    /// <summary>
    /// The cluster with the columns of the cells it does not name itself, of tables it has values of: what stands together with these in a row of the
    /// table (measured, tests/corpus/xlsx/questions/dax/56: with the months 6 and 12 of red and 12 of blue there are for colors and quarters red in Q2,
    /// red in Q4 and blue in Q4; in the first ALL(Dates[Quarter]) leaves month 6).
    /// </summary>
    /// <param name="rows">The rows of a table that are left to see.</param>
    public Cluster With(IEnumerable<ColumnStore> cells, Func<TableStore, RowSet> rows, Run run)
    {
        var joined = this;
        foreach (var table in Loose)
        {
            ColumnStore[] more = [.. cells.Where(c => ReferenceEquals(c.Table, table) && !Names(c)).Distinct()];
            if (more.Length == 0)
                continue;
            ColumnStore[] all = [.. ColumnsOf(table), .. more];
            var there = AllNode.Distinct(all, rows(table), true);
            joined = joined.With(new Cluster([], [], [.. all.Select((c, i) => new Value(c, CodesOf(there.Columns[i], c, there.Count), false) { IsAdded = Array.IndexOf(more, c) >= 0 })], there.Count), run);
        }
        return joined;
    }

    static int[] Read(BaseRows rows, CodeReader reader)
    {
        var codes = new int[rows.Count];
        for (var row = 0; row < codes.Length; row++)
            codes[row] = reader[rows[row]];
        return codes;
    }

    /// <summary>
    /// The cluster without tables that say no more of a cell than what its columns are; null where nothing is left (measured: for SUMMARIZECOLUMNS(
    /// Products[Color], TREATAS({"Red", "Blue"}, Products[Color]), TREATAS({12.5, 15, 20}, Products[Price]), …) ALL(Products[Color]) leaves red the
    /// prices 12.5 and 20, which red and blue have; with the year in the first table only that of red).
    /// </summary>
    /// <param name="cells">The columns of the cells.</param>
    /// <param name="gone">What these tables filter.</param>
    public Cluster? Without(ColumnStore[] cells, out List<ContextParts> gone)
    {
        var left = tables.FindAll(t => t.Columns == null || !Array.TrueForAll(t.Columns, c => Array.IndexOf(cells, c) >= 0));
        gone = [.. tables.Except(left).Select(t => t.Made)];
        return left.Count == tables.Count ? this : left.Count == 0 ? null
            : new Cluster(left, parts, Array.FindAll(values, v => Array.Exists(parts, p => p.Reaches(v.Column)) || left.Exists(t => t.Columns?.Contains(v.Column) ?? false)), count);
    }

    /// <summary>The rows in groups by some columns; without columns all of them are one.</summary>
    public List<GroupSet> Groups(ColumnStore[] columns)
    {
        (ColumnStore? Source, int[] Codes)[] by = Array.ConvertAll(columns, c => ((ColumnStore?)c, Codes(c)));
        if (columns.Length == 0)
            return Groups(by, new int[count], 1);
        var groups = Tuples.Groups([.. by.Select(b => Tuples.Risen(b.Codes))], count, out var groupOf);
        return Groups(by, groupOf, groups);
    }

    int[] Codes(ColumnStore column)
    {
        if (Array.Find(values, v => ReferenceEquals(v.Column, column)) is { Codes: { } codes })
            return codes;
        var rows = Array.Find(parts, p => p.Reaches(column)).Rows;
        return Read(rows, new CodeReader(rows.Expansion, column));
    }

    /// <summary>The same, where the groups are made already: what is grouped by which, the group of each row and how many there are.</summary>
    public List<GroupSet> Groups((ColumnStore? Source, int[] Codes)[] by, int[] groupOf, int number)
    {
        var sets = new List<GroupSet>();
        foreach (var part in parts)
        {
            sets.Add(new RowGroups(part.Rows, by, groupOf, number, new Choice(part.Chosen, [.. values.Where(v => !v.IsApart && part.Reaches(v.Column)).Select(v => v.Column)],
                [.. parts.Select(p => p.Rows.Table).Where(t => t != part.Rows.Table && part.Expansion.Reaches(t))], tables.Count > 1)));
        }
        // Values that belong to rows of one of the tables are in what these say.
        if (Array.Exists(values, v => v.IsApart || !Array.Exists(parts, p => p.Reaches(v.Column))))
            sets.Add(new ValueGroups(Array.ConvertAll(values, v => v.Column), Array.ConvertAll(values, v => v.Codes), [.. values.Where(v => v.IsAdded).Select(v => v.Column)], by, groupOf, number));
        return sets;
    }

    /// <summary>For each row the code in a column of the model; below zero for a value the column does not have.</summary>
    static int[] CodesOf(Vector vector, ColumnStore source, int count)
    {
        var codes = new int[count];
        var same = ReferenceEquals(vector.Source, source);
        for (var row = 0; row < count; row++)
            codes[row] = same ? vector.Code(row) : source.Find(vector[row]);
        return codes;
    }
}
