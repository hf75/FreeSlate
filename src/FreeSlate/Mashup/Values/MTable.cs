namespace FreeSlate.Mashup;

/// <summary>
/// A table: rows under columns that have names and types.
/// </summary>
/// <remarks>
/// The form all functions of tables work with:
/// <list type="bullet">
/// <item>A table is a stream of rows. <see cref="Rows"/> begins anew each time and works the rows out as somebody goes
/// through them, so a million rows need no more memory than one, as long as nothing has to see them all at once. What has
/// to (sorting, grouping) reads them into an array and gives a table made by <see cref="Of(MTableType, IReadOnlyList{MRecord})"/>.</item>
/// <item>A row is a record. All rows of a table share the names of its columns (the same <see cref="MKeys"/>), so a field is
/// found by its place: look for the column once with <see cref="Columns"/> and read <c>row[place]</c>.</item>
/// <item>A cell is a reference (<see cref="MReference"/>): <c>row[place]</c> does not evaluate it, <c>.Value</c> does and
/// throws where the cell holds an error. A function that only moves cells hands the references on and so keeps errors
/// where they are. A cell that is worked out from others is an <see cref="MDelayed"/>, so the work is done only for
/// those somebody reads, and once.</item>
/// <item>A row itself may be an error: then going through the rows throws there.</item>
/// <item>The type (<see cref="Layout"/>) says what the columns are meant to hold and which are keys. Nothing looks whether
/// the cells do.</item>
/// <item>Whatever gives rows without an end, or reads them from outside, looks now and then whether the run was cancelled
/// (<see cref="MashupEngine.Cancellation"/>).</item>
/// </list>
/// A source that knows better than to go through all rows (a count, a column, a row at a place) says so by overriding
/// the members that ask for it.
/// </remarks>
public abstract class MTable : MValue
{
    MMarks? marks;

    protected MTable(MTableType layout)
    {
        ArgumentNullException.ThrowIfNull(layout);
        Layout = layout;
    }

    /// <summary>A table of rows that are there; each has the names of the columns.</summary>
    public static MTable Of(MTableType layout, IReadOnlyList<MRecord> rows)
    {
        ArgumentNullException.ThrowIfNull(rows);
        return new Fixed(layout, rows);
    }

    /// <summary>A table whose rows are worked out as somebody goes through them.</summary>
    /// <param name="layout">The columns.</param>
    /// <param name="rows">Begins anew each time it is called; gives records with the names of the columns.</param>
    public static MTable Stream(MTableType layout, Func<IEnumerable<MRecord>> rows)
    {
        ArgumentNullException.ThrowIfNull(rows);
        return new Streamed(layout, rows);
    }

    /// <summary>The columns with their types, and the keys.</summary>
    public MTableType Layout { get; private set; }

    /// <summary>The names of the columns.</summary>
    public MKeys Columns => Layout.Columns;

    /// <summary>Goes through the rows from the first on.</summary>
    public abstract IEnumerable<MRecord> Rows { get; }

    /// <summary>Whether the number of rows is known without going through them.</summary>
    public virtual bool TryCount(out long count)
    {
        count = 0;
        return false;
    }

    /// <summary>The number of rows; a stream is gone through for it.</summary>
    public virtual long Count
    {
        get
        {
            if (TryCount(out var count))
                return count;
            foreach (var _ in Rows)
                count++;
            return count;
        }
    }

    /// <summary>The row at a place; null where the table ends before it.</summary>
    public virtual MRecord? At(int index) => index < 0 ? null : Rows.Skip(index).FirstOrDefault();

    /// <summary>The cells of a column from the first row on.</summary>
    public virtual MList Column(int column)
    {
        var rows = this;
        return MList.Stream(() => rows.Rows.Select(row => row[column])).Typed(Layout.Row.Fields[column].Type);
    }

    /// <summary>What a row is marked with: the types of its cells.</summary>
    internal MMarks? RowMarks => Layout.RowMarks;

    public override MKind Kind => MKind.Table;

    protected override MType PlainType => Layout;

    internal override MMarks? Marks => marks;

    internal override MValue Marked(MMarks? marks)
    {
        var other = (MTable)MemberwiseClone();
        // The type of a table is its layout; another one brings the names of its columns along.
        if (marks?.Type is MTableType layout)
        {
            other.Layout = layout;
            marks = MMarks.Of(null, marks.Metadata);
        }
        other.marks = marks;
        return other;
    }

    sealed class Fixed(MTableType layout, IReadOnlyList<MRecord> rows) : MTable(layout)
    {
        public override IEnumerable<MRecord> Rows => rows;

        public override bool TryCount(out long count)
        {
            count = rows.Count;
            return true;
        }

        public override MRecord? At(int index) => (uint)index < (uint)rows.Count ? rows[index] : null;
    }

    sealed class Streamed(MTableType layout, Func<IEnumerable<MRecord>> rows) : MTable(layout)
    {
        public override IEnumerable<MRecord> Rows => rows();
    }
}
