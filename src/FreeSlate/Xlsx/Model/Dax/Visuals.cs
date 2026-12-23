namespace FreeSlate.Xlsx.Model.Dax;

/// <summary>An axis of a visual.</summary>
/// <param name="Levels">Its levels from the outermost to the innermost, for each the columns it adds to those above it.</param>
/// <param name="Order">By what it is sorted.</param>
/// <param name="Depths">For each cell how many of the levels it has; it is a total of the others.</param>
sealed record VisualAxis(string Name, ColumnStore[][] Levels, OrderSyntax[] Order, int[] Depths);

/// <summary>
/// The table of a visual as its calculations see it: every row is a cell, told from the others by the columns on the axes and by those that say of
/// which levels it is a total. All of this is written from the documentation; the engine in Excel knows no visuals. What that leaves open is decided so:
/// over several axes at once, ROWS COLUMNS, the levels of the one named last stand above those of the others; an axis the visual does not have is left out,
/// and where no other is named there is nothing to go along; a level without a cell is blank.
/// </summary>
sealed class Visual
{
    public readonly TableStore Table;
    public readonly VisualAxis[] Axes;

    /// <summary>The columns of all axes with the level they are of.</summary>
    public readonly (VisualAxis Axis, int Level, ColumnStore Column)[] Columns;

    /// <summary>For each of those columns and each cell one more than the code of its value; 0 where the cell is a total of the level.</summary>
    public readonly int[][] Codes;

    /// <summary>
    /// The cells with all their columns. Only those of the axes, and what tells the totals, are columns of the model there, and filter: a cell is the
    /// same one whatever has been calculated for it.
    /// </summary>
    public readonly KnownTableNode Cells;

    /// <summary>The cells with nothing but the columns that filter.</summary>
    public readonly KnownTableNode Places;

    /// <summary>For each cell the number of its levels, which are those of all axes together.</summary>
    readonly int[] levelOf;
    readonly int[][] levels;

    readonly Dictionary<(int From, int To), (int[] GroupOf, int[] Starts, int[] Cells)> related = [];

    TupleIndex? index;
    int[] starts = [], cells = [];

    /// <param name="program">That of a model with nothing but the table.</param>
    /// <exception cref="DaxException">The shape names columns the table does not have, or one twice.</exception>
    public Visual(Program program, ShapeSyntax shape)
    {
        Table = program.Store.Tables[0];
        var count = Table.Rows;
        var (columns, places) = (new List<(VisualAxis, int, ColumnStore)>(), new List<ColumnStore>());
        var binder = new Binder(program, Table);
        Axes = [.. shape.Axes.Where(a => a.Groups.Count > 0).Select(Axis)];
        Columns = [.. columns];
        if (Columns.Length == 0)
            throw Binder.Wrong("An axis needs a GROUP with columns of the table.", shape);
        Codes = Array.ConvertAll(Columns, c => c.Column.Codes.Select((code, cell) => c.Axis.Depths[cell] > c.Level ? code + 1 : 0).ToArray());
        Cells = Known([.. Table.Columns]);
        Places = Known([.. places]);
        levels = new int[Tuples.Groups([.. Axes.Select(a => a.Depths)], count, out levelOf)][];
        for (var cell = 0; cell < count; cell++)
            levels[levelOf[cell]] ??= Array.ConvertAll(Axes, a => a.Depths[cell]);
        // Whether the axes can be sorted so shows here; it is done where something is calculated along them.
        foreach (var key in Axes.SelectMany(a => a.Order))
            binder.Over(Cells, out _, () => binder.Scalar(key.Key));

        KnownTableNode Known(ColumnStore[] all) => new(new Schema([.. all.Select(c => places.Contains(c) ? ColumnInfo.Of(c) : new ColumnInfo(Table.Name, c.Name, c.Type, Format: c.Format))]),
            new TableValue(count, [.. all.Select(c => new CodeVector(c, c.Codes))], []));

        VisualAxis Axis(AxisSyntax axis)
        {
            if (shape.Axes.Find(a => a.Name == axis.Name) != axis)
                throw Binder.Wrong($"The visual has two axes {axis.Name}.", shape);
            var (own, depths, open) = (new ColumnStore[axis.Groups.Count][], new int[count], new bool[count]);
            Array.Fill(open, true);
            var made = new VisualAxis(axis.Name, own, axis.Order, depths);
            for (var level = 0; level < own.Length; level++)
            {
                own[level] = [.. axis.Groups[level].Columns.Select(Column)];
                foreach (var column in own[level])
                {
                    if (columns.Exists(c => c.Item3 == column))
                        throw Binder.Wrong($"The column {column} stands on the axes twice.", shape);
                    columns.Add((made, level, column));
                    places.Add(column);
                }
                var total = axis.Groups[level].Total is { } name ? Column(name) : null;
                if (total != null && total.Type != DaxType.Logical)
                    throw Binder.Wrong($"The column {total} says nothing of totals: its values are not true and false.", axis.Groups[level].Total!);
                if (total != null && !places.Contains(total))
                    places.Add(total);
                // A total of a level is one of all below it as well.
                for (var cell = 0; cell < count; cell++)
                {
                    open[cell] &= total == null || !total.Value(cell).Logical;
                    depths[cell] += open[cell] ? 1 : 0;
                }
            }
            return made;
        }

        ColumnStore Column(NameSyntax name) => (name.Table == null || DataModel.Same(name.Table, Table.Name) ? Table[name.Column!] : null) is { } column ? binder.Means(name, column, column)
            : throw new DaxException(DaxError.Name, $"The table of the visual has no column {name}.", name.Start, name.Length);
    }

    /// <summary>The place of a column among those of the axes; below zero where it is none of them.</summary>
    public int Find(ColumnStore column) => Array.FindIndex(Columns, c => ReferenceEquals(c.Column, column));

    /// <summary>The axes that words name, the outermost first: along ROWS COLUMNS all rows of a column come before the next column. Without a word it is the first axis of the visual.</summary>
    public VisualAxis[] Named(string? words)
    {
        if (words == null)
            return [Axes[0]];
        var named = new List<VisualAxis>();
        foreach (var word in words.Split(' ').Reverse())
        {
            if (Array.Find(Axes, a => a.Name == word) is { } axis && !named.Contains(axis))
                named.Add(axis);
        }
        return [.. named];
    }

    /// <summary>By what the cells along some axes are sorted: as the shape says, and then by the columns of the axes.</summary>
    public static IEnumerable<(Syntax Key, bool Descending)> Order(VisualAxis[] along) => along.SelectMany(a =>
        a.Order.Select(o => (o.Key, o.Descending)).Concat(a.Levels.SelectMany(l => l).Select(c => ((Syntax)new NameSyntax(0, 0, null, c.Name, false), false))));

    /// <summary>
    /// For each cell the number of its part, for what goes along some axes: cells of the same levels, at one place of all other axes, and on these as far
    /// as the reset says.
    /// </summary>
    /// <param name="reset">Above zero the number of a column, counted from the outermost: it and all above it part the cells. Below zero how many levels
    /// above that of the cell the columns stand at least that do so.</param>
    public int[] Parts(VisualAxis[] along, int reset)
    {
        var codes = Axes.Select(a => a.Depths).ToList();
        for (var c = 0; c < Columns.Length; c++)
        {
            if (Array.IndexOf(along, Columns[c].Axis) < 0)
                codes.Add(Codes[c]);
        }
        var parting = along.SelectMany(a => Enumerable.Range(0, Columns.Length).Where(c => Columns[c].Axis == a)).ToArray();
        if (reset > 0)
            codes.AddRange(parting.Take(reset).Select(c => Codes[c]));
        else if (reset < 0)
        {
            var all = along.SelectMany(a => Enumerable.Range(0, a.Levels.Length).Select(level => (a, level))).ToList();
            var above = Math.Clamp(-(long)reset, 1, Math.Max(all.Count - 1, 1));
            var last = Enumerable.Range(0, levelOf.Length).Select(cell => all.FindLastIndex(l => l.a.Depths[cell] > l.level)).ToArray();
            foreach (var c in parting)
            {
                var level = all.IndexOf((Columns[c].Axis, Columns[c].Level));
                codes.Add([.. Codes[c].Select((code, cell) => level <= last[cell] - above ? code : 0)]);
            }
        }
        Tuples.Groups([.. codes], levelOf.Length, out var parts);
        return parts;
    }

    /// <summary>The levels a cell has, for each axis how many.</summary>
    public int[] Depths(int cell) => levels[levelOf[cell]];

    /// <summary>The cells with other levels that belong to one: above it the totals it is in, below it those it is the total of.</summary>
    public ReadOnlySpan<int> Related(int cell, int[] depths)
    {
        var (from, to) = (levelOf[cell], Array.FindIndex(levels, l => l.AsSpan().SequenceEqual(depths)));
        if (to < 0)
            return [];
        if (!related.TryGetValue((from, to), out var known))
        {
            // They have the same values in all columns that both have.
            var common = Enumerable.Range(0, Columns.Length).Where(c => Array.IndexOf(Axes, Columns[c].Axis) is var a && Columns[c].Level < Math.Min(levels[from][a], depths[a]));
            var count = Tuples.Groups([.. common.Select(c => Codes[c])], levelOf.Length, out var groupOf);
            var (starts, cells) = Tuples.Sorted([.. groupOf.Select((group, other) => levelOf[other] == to ? group : -1)], count);
            related[(from, to)] = known = (groupOf, starts, cells);
        }
        var own = known.GroupOf[cell];
        return known.Cells.AsSpan(known.Starts[own]..known.Starts[own + 1]);
    }

    /// <summary>The cells at a place of the axes.</summary>
    /// <param name="codes">For each column of the axes one more than its code, 0 for a total.</param>
    public ReadOnlySpan<int> At(int[] codes)
    {
        if (index == null)
        {
            index = new TupleIndex(Codes, Array.ConvertAll(Columns, c => c.Column.Values.Length + 1), levelOf.Length);
            (starts, cells) = Tuples.Sorted(index.Ids, index.Count);
        }
        var id = 0;
        for (var c = 0; c < codes.Length; c++)
            id = index.Next(c, id, codes[c]);
        return id < 0 ? [] : cells.AsSpan(starts[id]..starts[id + 1]);
    }

    /// <summary>
    /// The table with a row for every place of the axes, where the shape asks for it: of what stands on each of them everything with everything. Rows that
    /// were not there have nothing in the columns beside the axes, and are marked in one more.
    /// </summary>
    public static MadeTable Densified(MadeTable table, ShapeSyntax shape, Run run)
    {
        if (shape.Densify is not { } name)
            return table;
        if (Array.Exists(table.Columns, c => DataModel.Same(c.Name, name)))
            throw Binder.Wrong($"The table has a column {name} already.", shape);
        // For each axis the first row that has each of its places.
        var axes = shape.Axes.ConvertAll(a => a.Groups.SelectMany(g => g.Columns.Append(g.Total)).OfType<NameSyntax>().Select(n => Array.FindIndex(table.Columns, c => DataModel.Same(c.Name, n.Column!))).Where(c => c >= 0).ToArray());
        var (first, placeOf, all) = (new List<int[]>(), new List<int[]>(), 1L);
        foreach (var axis in axes)
        {
            var own = new int[Tuples.Groups([.. axis.Select(c => table.Columns[c].Data.CodeArray)], table.Rows, out var places)];
            for (var row = table.Rows - 1; row >= 0; row--)
                own[places[row]] = row;
            first.Add(own);
            placeOf.Add(places);
            all = run.Fits(all * own.Length);
        }
        run.Fits(all + table.Rows);
        var there = new HashSet<long>();
        for (var row = 0; row < table.Rows; row++)
            there.Add(Number(a => placeOf[a][row]));
        var added = new List<int[]>();
        for (var number = 0L; number < all; number++)
        {
            if (there.Contains(number))
                continue;
            // The place on each axis, the last one fastest.
            var (rows, rest) = (new int[axes.Count], number);
            for (var a = axes.Count - 1; a >= 0; a--)
                (rows[a], rest) = (first[a][rest % first[a].Length], rest / first[a].Length);
            added.Add(rows);
        }
        var columns = table.Columns.Select((column, c) =>
        {
            var axis = axes.FindIndex(a => a.Contains(c));
            return column with { Data = ModelData.From(column.Data.Type, [.. column.Data.CodeArray, .. added.Select(rows => axis < 0 ? 0 : column.Data.CodeArray[rows[axis]])], column.Data.DistinctArray) };
        });
        var marks = Enumerable.Range(0, table.Rows + added.Count).Select(row => ModelValue.Of(row >= table.Rows));
        return new MadeTable(table.Name, table.Rows + added.Count, [.. columns, new MadeColumn(name, ModelData.From(ModelType.TrueFalse, marks), "")]);

        long Number(Func<int, int> place)
        {
            var number = 0L;
            for (var a = 0; a < axes.Count; a++)
                number = number * first[a].Length + place(a);
            return number;
        }
    }
}
