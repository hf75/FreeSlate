namespace FreeSlate.Mashup;

/// <summary>
/// A table that knows what it was made of, so that the next step can be done to that before. Excel puts steps into another
/// order as a database does, and it shows: in the order rows come out of a join, in which of equal rows come first out of a
/// sorting, in what a group sees of it. What goes before what is measured (questions/m/tables-steps.txt, tables-order.txt).
/// </summary>
abstract class MadeTable(MTableType layout) : MTable(layout)
{
    /// <summary>The rows worked out since one was asked for by its place, as <see cref="MList"/> keeps items; shared by all copies of the table.</summary>
    readonly MList?[] kept = new MList?[1];

    /// <summary>Works the rows out, anew each time.</summary>
    protected abstract IEnumerable<MRecord> Read();

    public override IEnumerable<MRecord> Rows => kept[0] is { } known ? known.Items.Cast<MRecord>() : Read();

    public override bool TryCount(out long count)
    {
        count = 0;
        return kept[0]?.TryCount(out count) ?? false;
    }

    public override MRecord? At(int index) => (kept[0] ??= MList.Stream(Read)).At(index) as MRecord;

    /// <summary>The columns by which the rows are still to be sorted, by their places; null where they are not.</summary>
    public virtual int[]? SortedBy => null;

    // What the next step makes of the table where it is done before the one that made it; null where Excel does it behind.

    /// <summary>The rows that meet a condition.</summary>
    public virtual MTable? Choose(RowCondition condition) => null;

    /// <summary>The first rows.</summary>
    public virtual MTable? First(long count) => null;

    /// <summary>The table without its first rows.</summary>
    public virtual MTable? Skip(long count) => null;

    /// <summary>The first of each sort of rows.</summary>
    public virtual MTable? Distinguish(DistinctRows alike) => null;

    /// <summary>The columns of the tables in a column in its place.</summary>
    public virtual MTable? Open(int column, Opening opening) => null;

    /// <summary>The rows before they were sorted, for whoever makes nothing of the order.</summary>
    public virtual MTable Unsorted => this;

    /// <summary>With another type it is a step of its own: a group behind it sees the sorting before it (measured with Table.AddKey and Value.ReplaceType).</summary>
    internal override MValue Marked(MMarks? marks) =>
        marks?.Type is MTableType layout ? new TypedTable(this, layout).Marked(MMarks.Of(null, marks.Metadata)) : base.Marked(marks);

    /// <summary>The rows of a table that meet a condition, chosen as far below as can be.</summary>
    public static MTable Chosen(MTable table, RowCondition condition) => (table as MadeTable)?.Choose(condition) ?? new FilteredTable(table, condition);
}

/// <summary>A condition on the rows of a table.</summary>
/// <param name="Holds">Whether a row meets it.</param>
/// <param name="Places">The columns it looks at; null where it may look at all there is.</param>
/// <param name="Function">What a formula wrote for it, for a view that is asked; null where that looks at other columns than there are.</param>
sealed record RowCondition(Func<MRecord, bool> Holds, int[]? Places, MFunction? Function = null)
{
    public static RowCondition Of(MTable table, MFunction condition)
    {
        int[]? places = condition.Reads is { IsWhole: false } reading ? [.. reading.Fields.Select(table.Columns.IndexOf)] : null;
        return new RowCondition(row => ListLibrary.Holds(condition, row.TakenOut), places == null || places.Contains(-1) ? null : places, condition);
    }

    /// <summary>The condition for the rows a table is made of; null where it looks at something that is not among these as it is.</summary>
    /// <param name="columns">The columns of the table.</param>
    /// <param name="below">Those of what it is made of.</param>
    /// <param name="origins">For each column of the table which of these it is; -1 for others.</param>
    public RowCondition? Below(MKeys columns, MKeys below, int[] origins)
    {
        if (Places == null)
            return null;
        int[] places = [.. Places.Select(p => origins[p])];
        if (places.Contains(-1))
            return null;
        // It asks for them by name.
        if (Enumerable.Range(0, places.Length).All(i => below[places[i]] == columns[Places[i]]))
            return this with { Places = places };
        return new RowCondition(row =>
        {
            row = row.TakenOut;
            var cells = new MReference[columns.Count];
            Array.Fill(cells, MNull.Value);
            for (var i = 0; i < places.Length; i++)
                cells[Places[i]] = row[places[i]];
            return Holds(new MRecord(columns, cells));
        }, places);
    }
}

/// <summary>Which columns of the tables in a column take its place (<c>Table.ExpandTableColumn</c>).</summary>
/// <param name="Fields">Their names in these tables; one that has none of a name gives nulls.</param>
/// <param name="Names">The names they get.</param>
/// <param name="Types">Their types.</param>
sealed record Opening(string[] Fields, string[] Names, MField[] Types)
{
    /// <summary>The columns of a table with these in the place of one of them, and no keys.</summary>
    public MTableType Layout(MTableType layout, int column) => MTableType.Of(MRecordType.Exactly(
        MKeys.Unique([.. layout.Columns.Take(column), .. Names, .. layout.Columns.Skip(column + 1)]),
        [.. layout.Row.Fields.Take(column), .. Types, .. layout.Row.Fields.Skip(column + 1)], false));

    /// <summary>The columns of a table with these behind them, and no keys.</summary>
    public MTableType Behind(MTableType layout) =>
        MTableType.Of(MRecordType.Exactly(MKeys.Unique([.. layout.Columns, .. Names]), [.. layout.Row.Fields, .. Types], false));

    /// <summary>The place a column has afterwards that was at another one than the one opened.</summary>
    public int Moved(int place, int column) => place < column ? place : place + Names.Length - 1;

    /// <summary>The same with names none of which a table has, for one that lies below where they were chosen.</summary>
    public Opening Within(MKeys columns)
    {
        if (!Names.Any(columns.Contains))
            return this;
        var names = new string[Names.Length];
        var number = 0;
        for (var i = 0; i < names.Length; i++)
        {
            do
                names[i] = "\u0001" + (number++).ToString(System.Globalization.CultureInfo.InvariantCulture);
            while (columns.Contains(names[i]));
        }
        return this with { Names = names };
    }
}

/// <summary>A table with another type: other names and types of its columns, other keys.</summary>
sealed class TypedTable(MTable source, MTableType layout) : MadeTable(layout)
{
    public override int[]? SortedBy => (source as MadeTable)?.SortedBy;

    protected override IEnumerable<MRecord> Read() => source.Rows.Select(row => row.Under(Columns));

    public override IEnumerable<MRecord> Rows => Read();

    public override bool TryCount(out long count) => source.TryCount(out count);

    public override long Count => source.Count;

    public override MRecord? At(int index) => source.At(index)?.Under(Columns);

    MTable? Over(MTable? other) => other == null ? null : new TypedTable(other, Layout);

    public override MTable? Choose(RowCondition condition)
    {
        if (source is not MadeTable below)
            return null;
        var known = Columns.Same(source.Columns) ? condition : condition.Below(Columns, source.Columns, [.. Enumerable.Range(0, Columns.Count)]);
        return known == null ? null : Over(below.Choose(known));
    }

    public override MTable? First(long count) => Over((source as MadeTable)?.First(count));

    public override MTable? Skip(long count) => Over((source as MadeTable)?.Skip(count));

    // The keys it was given stay, and those the step gives it come with it.
    public override MTable? Distinguish(DistinctRows alike) =>
        source is MadeTable below && Columns.Same(source.Columns) && below.Distinguish(alike) is { } made ? new TypedTable(made, alike.Layout(Layout)) : null;
}

/// <summary>The rows of a table that meet a condition. Another one does not go before one that had to stay (measured).</summary>
sealed class FilteredTable(MTable source, RowCondition condition) : MadeTable(source.Layout)
{
    protected override IEnumerable<MRecord> Read() => source.Rows.Where(condition.Holds);
}

/// <summary>What goes through a table with a row for each row of another one.</summary>
[Flags]
enum Passing
{
    Nothing = 0,

    /// <summary>The first rows and all but the first.</summary>
    Parts = 1,

    /// <summary>Conditions on columns it hands on.</summary>
    Conditions = 2,

    /// <summary>The opening of a column of tables it hands on, where nothing else is made of that, and the choice of rows that are not alike.</summary>
    Openings = 4,

    All = Parts | Conditions | Openings,
}

/// <summary>A table with a row for each row of another; a row that is an error stays one.</summary>
/// <param name="source">The other table.</param>
/// <param name="layout">The columns.</param>
/// <param name="cells">Makes the cells of a row.</param>
/// <param name="origins">For each column which one of the other table it hands on as it is; -1 for those it makes.</param>
/// <param name="reads">The columns of the other table those are made of; null where nobody knows.</param>
/// <param name="passes">Which steps are done to the other table before.</param>
/// <param name="raises">Whether going through the rows raises the error of one that is an error, instead of handing it on (measured with Table.TransformColumns).</param>
sealed class MappedTable(MTable source, MTableType layout, Func<MRecord, MReference[]> cells, int[] origins, int[]? reads, Passing passes, bool raises = false) : MadeTable(layout)
{
    /// <summary>A column that was changed is still there, one that was left out is not.</summary>
    public override int[]? SortedBy => passes.HasFlag(Passing.Parts) && (source as MadeTable)?.SortedBy is { } order
        ? Array.ConvertAll(order, p => Array.IndexOf(origins, p) is var at && at >= 0 ? at : Columns.IndexOf(source.Columns[p])) : null;

    protected override IEnumerable<MRecord> Read() => source.Rows.Select(Made);

    public override IEnumerable<MRecord> Rows => Read();

    public override bool TryCount(out long count)
    {
        // Counting goes through the rows where one of them may raise an error.
        count = 0;
        return !raises && source.TryCount(out count);
    }

    public override long Count => source.Count;

    public override MRecord? At(int index) => source.At(index) is { } row ? Made(row) : null;

    MRecord Made(MRecord row) => row.Error is not { } error ? new MRecord(Columns, cells(row)) : raises ? row.TakenOut : MRecord.Failed(Columns, error);

    /// <summary>A column that only got another name is read below: a source gives it without the others (measured with a text whose rows have too many cells).</summary>
    public override MList Column(int column) =>
        origins[column] is var place && place >= 0 && reads is [] ? source.Column(place).Typed(Layout.Row.Fields[column].Type) : base.Column(column);

    /// <summary>The same made of the rows of another table with the same columns.</summary>
    MappedTable? Over(MTable? other) => other == null ? null : new MappedTable(other, Layout, cells, origins, reads, passes, raises);

    public override MTable? First(long count) => passes.HasFlag(Passing.Parts) ? Over((source as MadeTable)?.First(count)) : null;

    public override MTable? Skip(long count) => passes.HasFlag(Passing.Parts) ? Over((source as MadeTable)?.Skip(count)) : null;

    public override MTable? Choose(RowCondition condition) =>
        passes.HasFlag(Passing.Conditions) && source is MadeTable below && condition.Below(Columns, source.Columns, origins) is { } known ? Over(below.Choose(known)) : null;

    // Not below a sorting: there it is the first of the sorted rows that stays (measured).
    public override MTable? Distinguish(DistinctRows alike)
    {
        if (!passes.HasFlag(Passing.Openings) || reads == null || source is not MadeTable below || below is SortedTable || alike.Names is not { } names)
            return null;
        int[] places = [.. names.Select(n => origins[Columns.IndexOf(n)])];
        if (places.Contains(-1) || below.Distinguish(alike.With([.. places.Select(p => source.Columns[p])])) is not { } made)
            return null;
        return new MappedTable(made, alike.Layout(Layout), cells, origins, reads, passes, raises);
    }

    public override MTable? Open(int column, Opening opening)
    {
        var place = origins[column];
        if (!passes.HasFlag(Passing.Openings) || place < 0 || reads == null || reads.Contains(place) || source is not MadeTable below)
            return null;
        // Where the column is there twice only one of them is opened, beside the other.
        var isCopied = origins.Count(o => o == place) > 1;
        if ((isCopied ? (below as NestedTable)?.OpenBeside(place, opening.Within(source.Columns)) : below.Open(place, opening.Within(source.Columns))) is not { } opened)
            return null;
        var (old, width) = (source.Columns, opening.Names.Length);
        var at = isCopied ? old.Count : place;
        var others = new List<int>();
        for (var i = 0; i < origins.Length; i++)
        {
            if (i == column)
                others.AddRange(Enumerable.Range(at, width));
            else
                others.Add(origins[i] < 0 ? -1 : isCopied ? origins[i] : opening.Moved(origins[i], place));
        }
        return new MappedTable(opened, opening.Layout(Layout, column), row =>
        {
            // The row as it was, with nothing in the column nobody looks at.
            var before = new MReference[old.Count];
            row.Fields[..at].CopyTo(before);
            if (!isCopied)
            {
                before[place] = MNull.Value;
                row.Fields[(place + width)..].CopyTo(before.AsSpan(place + 1));
            }
            var made = cells(new MRecord(old, before));
            var all = new MReference[made.Length + width - 1];
            made.AsSpan(..column).CopyTo(all);
            row.Fields.Slice(at, width).CopyTo(all.AsSpan(column));
            made.AsSpan(column + 1).CopyTo(all.AsSpan(column + width));
            return all;
        }, [.. others], isCopied ? reads : [.. reads.Select(r => opening.Moved(r, place))], passes, raises);
    }
}

/// <summary>Tables one behind the other.</summary>
/// <param name="layout">The columns.</param>
/// <param name="parts">The tables. All of them have these columns in this order.</param>
sealed class AppendedTable(MTableType layout, MTable[] parts) : MadeTable(layout)
{
    /// <summary>Tables whose columns may be others: those one lacks are null in its rows, and a row that is an error is one of the whole then (measured).</summary>
    public static AppendedTable Of(MTableType layout, params MTable[] tables) =>
        new(layout, Array.ConvertAll(tables, t => t.Columns.Same(layout.Columns) ? t : TableTools.Chosen(t, layout, [.. layout.Columns.Select(t.Columns.IndexOf)], true)));

    MTable[]? flat;

    /// <summary>The tables of which none is made of several itself, however long a row of &amp; may have been.</summary>
    MTable[] Parts
    {
        get
        {
            if (flat != null)
                return flat;
            var (open, found) = (new Stack<MTable>(parts.Reverse()), new List<MTable>());
            while (open.TryPop(out var next))
            {
                if (next is not AppendedTable several)
                {
                    found.Add(next);
                    continue;
                }
                var more = several.flat ?? several.Below;
                for (var i = more.Length - 1; i >= 0; i--)
                    open.Push(more[i]);
            }
            return flat = [.. found];
        }
    }

    MTable[] Below => parts;

    protected override IEnumerable<MRecord> Read()
    {
        using var tables = ((IEnumerable<MTable>)Parts).GetEnumerator();
        while (tables.MoveNext())
        {
            var part = tables.Current;
            using var rows = part.Rows.GetEnumerator();
            while (true)
            {
                try
                {
                    if (!rows.MoveNext())
                        break;
                }
                catch (MashupMissing)
                {
                    Ahead.Look(tables, Ahead.Touch);
                    throw;
                }
                var row = rows.Current;
                yield return ReferenceEquals(row.Names, Columns) ? row : row.Under(Columns);
            }
        }
    }

    public override bool TryCount(out long count)
    {
        count = 0;
        foreach (var part in Parts)
        {
            if (!part.TryCount(out var more))
                return base.TryCount(out count);
            count += more;
        }
        return true;
    }

    public override long Count => Parts.Sum(p => p.Count);

    AppendedTable Each(Func<MTable, MTable> step) => new(Layout, Array.ConvertAll(Parts, p => step(p)));

    public override MTable Choose(RowCondition condition) => Each(p => Chosen(p, condition));

    public override MTable First(long count) => new TableRows.Slice(Each(p => TableRows.Head(p, count)), 0, count);

    public override MTable Distinguish(DistinctRows alike) => alike.Here(Each(alike.Of));

    public override MTable Open(int column, Opening opening)
    {
        var opened = Array.ConvertAll(Parts, p => OpenedTable.Of(p, column, opening));
        return new AppendedTable(opening.Layout(Layout, column), opened);
    }
}

/// <summary>A table whose tables in one column were opened, row by row: each row comes as often as its table has rows, once with nulls where it has none.</summary>
sealed class OpenedTable(MTable source, int column, Opening opening) : MadeTable(opening.Layout(source.Layout, column))
{
    /// <summary>Opens a column: before the steps that made the table where that can be.</summary>
    public static MTable Of(MTable table, int column, Opening opening) => (table as MadeTable)?.Open(column, opening) ?? new OpenedTable(table, column, opening);

    protected override IEnumerable<MRecord> Read()
    {
        var width = opening.Names.Length;
        MKeys? seen = null;
        var places = new int[width];
        using var rows = source.Rows.GetEnumerator();
        while (rows.MoveNext())
        {
            var row = rows.Current.TakenOut;
            var some = false;
            foreach (var inner in Ahead.Within(() => Within(row[column].Value), rows, column))
            {
                some = true;
                if (!ReferenceEquals(inner.Names, seen))
                {
                    seen = inner.Names;
                    for (var i = 0; i < width; i++)
                        places[i] = seen.IndexOf(opening.Fields[i]);
                }
                yield return Row(row, inner);
            }
            if (!some)
                yield return Row(row, null);
        }

        MRecord Row(MRecord row, MRecord? inner)
        {
            var cells = new MReference[Columns.Count];
            row.Fields[..column].CopyTo(cells);
            for (var i = 0; i < width; i++)
                cells[column + i] = inner == null || places[i] < 0 ? MNull.Value : inner[places[i]];
            row.Fields[(column + 1)..].CopyTo(cells.AsSpan(column + width));
            return new MRecord(Columns, cells);
        }
    }

    /// <summary>What may lie in such a column: tables, lists of records, null. An item of a list that is no record makes a row with errors in the new cells (measured).</summary>
    IEnumerable<MRecord> Within(MValue value) => value switch
    {
        MNull => [],
        MTable table => table.Rows.Select(r => r.TakenOut),
        MList list => list.Values.Select(v => v as MRecord ?? MRecord.Failed(failing ??= MKeys.Unique(opening.Fields.Distinct().ToArray()), MException.NotOfType(v, MType.Record))),
        _ => throw MException.NotOfType(value, MType.Table),
    };

    MKeys? failing;
}
