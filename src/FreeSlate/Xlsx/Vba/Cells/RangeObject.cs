using FreeSlate.Vba;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Vba;

/// <summary>What a range counts and For Each goes over: its cells, its rows (Range.Rows) or its columns.</summary>
enum RangeKind : byte
{
    Cells, Rows, Columns,
}

/// <summary>
/// Cells of a sheet, in one rectangle or several (areas): what macros work with most. Two ranges of the same cells are two objects to a macro, as in Excel
/// (Range("A1") Is Range("A1") is False). A range goes where its cells go when others are put in, taken out or moved; once its cells are gone every member of
/// it raises error 424 (measured). What Undo puts back it does not follow.
/// </summary>
sealed partial class RangeObject : BookPart
{
    public static readonly VbaType Described = VbaType.Of<RangeObject>("Range", t =>
    {
        DescribePlaces(t);
        DescribeValues(t);
        DescribeFormulas(t);
        DescribeFinding(t);
        DescribeEditing(t);
        DescribeFormats(t);
        DescribeData(t);
        DescribeAttached(t);
        DescribeNames(t);
        DescribeRest(t);
        t.Inherits(Shared);
    });

    public RangeObject(Worksheet sheet, RangeRef area, RangeKind kind = RangeKind.Cells) : base(sheet.Workbook)
    {
        (this.sheet, first, Kind) = (sheet, area, kind);
        (seen, sheets) = (Book.Trail, Book.SheetsVersion);
    }

    public RangeObject(Worksheet sheet, IReadOnlyList<RangeRef> areas, RangeKind kind = RangeKind.Cells) : this(sheet, areas[0], kind) =>
        all = areas.Count > 1 ? [.. areas] : null;

    Worksheet sheet;
    RangeRef first;

    /// <summary>All rectangles where there are several.</summary>
    RangeRef[]? all;

    /// <summary>The last of the edits that moved cells it knows of, and the state of the workbook's sheets it knows.</summary>
    EditTrail seen;
    int sheets;

    /// <summary>Its cells are gone.</summary>
    bool lost;

    /// <summary>The sheet its cells are on.</summary>
    public Worksheet Sheet
    {
        get
        {
            Follow();
            return sheet;
        }
    }

    /// <summary>The first rectangle: what most members work on.</summary>
    public RangeRef Area
    {
        get
        {
            Follow();
            return first;
        }
    }

    /// <summary>All rectangles, at least one.</summary>
    public IReadOnlyList<RangeRef> Areas
    {
        get
        {
            Follow();
            return all ?? [first];
        }
    }

    /// <summary>Whether it has more than one rectangle.</summary>
    public bool HasSeveral
    {
        get
        {
            Follow();
            return all != null;
        }
    }

    public RangeKind Kind { get; }

    public override VbaType Type => Described;

    public override VbaObject? Parent => Excel.ObjectOf(Sheet);

    /// <summary>Whether its cells are still there.</summary>
    public bool Exists
    {
        get
        {
            Move();
            return !lost;
        }
    }

    void Follow()
    {
        if (seen.Next == null && sheets == Book.SheetsVersion && !lost)
            return;
        Move();
        if (lost)
            throw new VbaException(424);
    }

    /// <summary>Goes where its cells went since it was looked at last.</summary>
    void Move()
    {
        for (; seen.Next is { } next; seen = next)
        {
            if (lost || next.Edit is not { } edit)
                continue;
            if (all == null)
                lost = edit.Map(ref sheet, ref first, first.IsSingleCell) == Fate.Lost;
            else
                Move(edit);
        }
        if (sheets == Book.SheetsVersion)
            return;
        sheets = Book.SheetsVersion;
        lost |= sheet.Index < 0;
    }

    void Move(CellEdit edit)
    {
        var left = new List<RangeRef>(all!.Length);
        Worksheet? there = null;
        foreach (var area in all)
        {
            var (at, moved) = (sheet, area);
            // Excel keeps areas on several sheets once a part was cut to another; here the first says which sheet it is.
            if (edit.Map(ref at, ref moved, area.IsSingleCell) != Fate.Lost && (there ??= at) == at)
                left.Add(moved);
        }
        lost = left.Count == 0;
        if (lost)
            return;
        (sheet, first, all) = (there!, left[0], left.Count > 1 ? [.. left] : null);
    }

    /// <summary>A range of the same sheet.</summary>
    RangeObject On(RangeRef area, RangeKind kind = RangeKind.Cells) => new(sheet, area, kind);

    /// <summary>A range of the same sheet; an error where it would reach beyond the sheet.</summary>
    /// <exception cref="VbaException">Error 1004.</exception>
    RangeObject Checked(long row, long column, long lastRow, long lastColumn, RangeKind kind = RangeKind.Cells) =>
        row >= 0 && column >= 0 && lastRow < Grid.Rows && lastColumn < Grid.Columns && lastRow >= row && lastColumn >= column
            ? new RangeObject(sheet, new RangeRef((int)row, (int)column, (int)lastRow, (int)lastColumn), kind) : throw ExcelErrors.Failed();
}
