using FreeSlate.Xlsx.Auditing;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx;

/// <summary>What an arrow of the auditing commands joins.</summary>
public enum TraceDirection
{
    /// <summary>Cells of the sheet with a formula of it that reads them.</summary>
    Cells,

    /// <summary>Cells of other sheets with a formula that reads them.</summary>
    FromOtherSheets,

    /// <summary>A cell with the formulas of other sheets that read it.</summary>
    ToOtherSheets,
}

/// <summary>An arrow between a formula and what it reads.</summary>
/// <param name="From">The cells that are read: one range, or all of other sheets that the formula names.</param>
/// <param name="To">The formula that reads them, or all formulas of other sheets that read the cell.</param>
/// <param name="Direction">Whether the arrow stays on the sheet; one that does not is drawn dashed, with the sign of a sheet at its end.</param>
/// <param name="IsError">Whether what is read held an error when the arrow was drawn: it is red then, blue otherwise.</param>
public sealed record TraceArrow(IReadOnlyList<SheetRange> From, IReadOnlyList<SheetRange> To, TraceDirection Direction, bool IsError);

// The arrows between formulas and the cells they read, and the circles around cells that break their rules (Excel's Formula Auditing). They lie on the sheet as long as the
// workbook is open and are no step to be undone. Excel's files do not keep them; those of OpenDocument do.
public sealed partial class Worksheet
{
    SheetMarks? marks;

    /// <summary>What lies on the sheet, null as long as nothing was asked for.</summary>
    internal SheetMarks? Marks => marks;

    /// <summary>What lies on the sheet, or will: for the reader of a file that keeps it, whether the sheet is protected or not.</summary>
    internal SheetMarks Marking()
    {
        if (!HasCells)
            throw new InvalidOperationException($"{Name} is no sheet of cells.");
        Load();
        return marks ??= new SheetMarks(this);
    }

    /// <summary>The arrows on the sheet, those drawn first at the front. Arrows into a formula that is changed go, and all go when rows, columns or cells of the sheet are put in, taken out or moved.</summary>
    public IReadOnlyList<TraceArrow> Arrows
    {
        get
        {
            if (marks == null)
                return [];
            SheetRange Here(RangeRef range) => new(this, range);
            return [.. marks.Arrows.Select(a => new TraceArrow(a.Direction == TraceDirection.FromOtherSheets ? marks.Abroad(a) : [Here(a.From)],
                a.Direction == TraceDirection.ToOtherSheets ? marks.Abroad(a) : [Here(new RangeRef(a.To))], a.Direction, a.IsError))];
        }
    }

    /// <summary>
    /// Draws arrows to a cell from the cells its formula reads; asked again, those from what these read, level by level (Trace Precedents). With <paramref name="remove"/> it takes the last level away.
    /// </summary>
    /// <returns>False where nothing more is to be shown or taken away.</returns>
    /// <exception cref="InvalidOperationException">The sheet is protected.</exception>
    public bool ShowPrecedents(int row, int column, bool remove = false) => Trace(row, column, true, remove);

    /// <summary>Draws arrows from what a cell's formula reads, level by level.</summary>
    public bool ShowPrecedents(string cell, bool remove = false) => CellRef.Parse(cell) is var place ? ShowPrecedents(place.Row, place.Column, remove) : false;

    /// <summary>Draws arrows from a cell to the formulas that read it; asked again, to those that read these, level by level (Trace Dependents). With <paramref name="remove"/> it takes the last level away.</summary>
    /// <returns>False where nothing more is to be shown or taken away.</returns>
    /// <exception cref="InvalidOperationException">The sheet is protected.</exception>
    public bool ShowDependents(int row, int column, bool remove = false) => Trace(row, column, false, remove);

    /// <summary>Draws arrows to the formulas that read a cell, level by level.</summary>
    public bool ShowDependents(string cell, bool remove = false) => CellRef.Parse(cell) is var place ? ShowDependents(place.Row, place.Column, remove) : false;

    bool Trace(int row, int column, bool precedents, bool remove)
    {
        Check(row, column);
        Traceable();
        return remove ? Marking().Hide(new CellRef(row, column), precedents) : Marking().Show(new CellRef(row, column), precedents);
    }

    /// <summary>
    /// Follows a cell's error back to where it begins, with red arrows, and draws arrows from what the formula there reads (Trace Error).
    /// </summary>
    /// <returns>The cell the error begins in; the cell itself where it holds none, or no arrow is new.</returns>
    /// <exception cref="InvalidOperationException">The sheet is protected.</exception>
    public CellRef ShowErrors(int row, int column)
    {
        Check(row, column);
        Traceable();
        return Marking().ShowErrors(new CellRef(row, column));
    }

    /// <summary>Follows a cell's error back to where it begins.</summary>
    public CellRef ShowErrors(string cell) => CellRef.Parse(cell) is var place ? ShowErrors(place.Row, place.Column) : default;

    /// <summary>
    /// Where an arrow of a cell leads, to select it (a double click on the arrow, Range.NavigateArrow): to what the cell reads or to what reads it. The arrows of a cell count from the one drawn last; the one
    /// to other sheets has a link for each of their ranges.
    /// </summary>
    /// <returns>Null where the cell has no such arrow.</returns>
    /// <exception cref="ArgumentOutOfRangeException">The number of the arrow is below 1, or the arrow has no such link.</exception>
    public SheetRange? NavigateArrow(CellRef cell, bool towardPrecedent, int arrow, int link = 1)
    {
        Check(cell.Row, cell.Column);
        ArgumentOutOfRangeException.ThrowIfLessThan(arrow, 1);
        if (marks?.At(cell, towardPrecedent) is not { } all || arrow > all.Count)
            return null;
        var one = all[arrow - 1];
        if (one.Direction != TraceDirection.Cells)
            return marks.Abroad(one) is var abroad && link >= 1 && link <= abroad.Count ? abroad[link - 1] : throw new ArgumentOutOfRangeException(nameof(link), link, "The arrow has no such link.");
        ArgumentOutOfRangeException.ThrowIfNotEqual(link, 1);
        return new SheetRange(this, towardPrecedent ? one.From : new RangeRef(one.To));
    }

    /// <summary>Takes all arrows away (Remove Arrows).</summary>
    /// <exception cref="InvalidOperationException">The sheet is protected.</exception>
    public void ClearArrows()
    {
        Traceable();
        marks?.ClearArrows();
    }

    /// <summary>
    /// Draws red circles around the cells whose values their data validation would not take, 255 at most (Circle Invalid Data). They stay where they are when values change; ask again for what is invalid then.
    /// </summary>
    public void CircleInvalid() => Marking().CircleInvalid();

    /// <summary>The cells circled, row by row, merged ones with all their cells.</summary>
    public IReadOnlyList<RangeRef> Circles => marks?.Circles ?? [];

    /// <summary>Takes the circles away (Clear Validation Circles).</summary>
    public void ClearCircles() => marks?.ClearCircles();

    /// <summary>Excel draws no arrows on a protected sheet and takes none away, whatever the protection leaves free (measured).</summary>
    void Traceable()
    {
        if (Refusals.Protection(this) != null)
            throw new InvalidOperationException(Refusals.Protected);
    }
}
