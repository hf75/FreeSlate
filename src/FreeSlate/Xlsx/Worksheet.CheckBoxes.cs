using System.Runtime.CompilerServices;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx;

// Check boxes in cells: a part of a cell's format that shows TRUE and FALSE as a box, and what the keys of Excel's window do to them.
public sealed partial class Worksheet
{
    /// <summary>The most cells that are made check boxes at a time: sixteen whole columns.</summary>
    const long MostCheckBoxes = 16L * Grid.Rows;

    /// <summary>
    /// Makes the cells of a range check boxes, as Excel's Insert, Checkbox does (Range.CellControl.SetCheckbox): a cell that is
    /// empty becomes FALSE, and FALSE and TRUE show as an empty box and a ticked one, also where a formula gives them; numbers,
    /// texts and errors stay and show as they are. The box is a part of the cell's format (<see cref="CellFormat.Control"/>):
    /// it is copied and filled with the formats, stays when contents are cleared or typed over, and goes with the formats.
    /// Of merged cells the first becomes FALSE. On a protected sheet whose cells may be formatted locked cells stay empty.
    /// </summary>
    /// <exception cref="InvalidOperationException">The sheet is protected, or the range has more cells than sixteen columns.</exception>
    public void AddCheckBoxes(RangeRef range)
    {
        Formattable("formatCells");
        if (Checked(range).Count > MostCheckBoxes)
            throw new InvalidOperationException("So many cells cannot be made check boxes at a time.");
        Restyle(range, index => Workbook.Styles.EnsureCheckBox(index, true));
        var guarded = Refusals.Protection(this) != null;
        PutLogical(BoxesIn([range]).Where(c => this[c.Row, c.Column].IsEmpty && !HasFormula(c.Row, c.Column) && !(guarded && Style(c.Row, c.Column).Protection.Locked)), false);
    }

    /// <summary>Makes the cells of one or more ranges ("B2:B9", "D:D", "A1,C1") check boxes.</summary>
    public void AddCheckBoxes(string ranges)
    {
        foreach (var range in Ranges(ranges))
            AddCheckBoxes(range);
    }

    /// <summary>Takes the check boxes of a range away and leaves the cells their values and the rest of their formats: TRUE and FALSE are words again.</summary>
    /// <exception cref="InvalidOperationException">The sheet is protected and its cells may not be formatted.</exception>
    public void RemoveCheckBoxes(RangeRef range)
    {
        Formattable("formatCells");
        if (Workbook.Styles.HasCheckBoxes)
            Restyle(range, index => Workbook.Styles.CellFormat(index).Control == CellControl.CheckBox ? Workbook.Styles.EnsureCheckBox(index, false) : index);
    }

    /// <summary>Takes the check boxes of one or more ranges away.</summary>
    public void RemoveCheckBoxes(string ranges)
    {
        foreach (var range in Ranges(ranges))
            RemoveCheckBoxes(range);
    }

    /// <summary>
    /// Ticks the check boxes of the cells selected or takes their ticks away, as the space bar does in Excel's window and a
    /// click on the box of a single cell: what the active cell shows decides, all boxes are ticked where its is not, and
    /// none where it is. Cells that are no check boxes stay as they are, and so do those with a formula, a number, a text or
    /// an error; hidden ones change, too (all measured).
    /// </summary>
    /// <returns>False where Excel begins to edit the active cell instead: it is no check box, or holds something else than TRUE and FALSE.</returns>
    /// <exception cref="InvalidOperationException">The sheet is protected and one of the cells selected locked.</exception>
    public bool Toggle(IReadOnlyList<RangeRef> selection, CellRef active)
    {
        ArgumentNullException.ThrowIfNull(selection);
        RangeEditor.Ready(this);
        Check(active.Row, active.Column);
        foreach (var range in selection)
            Checked(range);
        var first = MergedRange(active.Row, active.Column) is { } merged ? merged.First : active;
        if (!Workbook.Styles.HasCheckBoxes || CheckBoxAt(first.Row, first.Column) is not { } ticked)
            return false;
        foreach (var range in selection)
            RangeEditor.Locked(this, range);
        PutLogical(BoxesIn(selection).Where(c => CheckBoxAt(c.Row, c.Column) != null).ToList(), !ticked);
        return true;
    }

    /// <summary>Whether the check box of a cell is ticked; null for a cell without one, and for one whose content no click changes: a formula, a number, a text, an error.</summary>
    internal bool? CheckBoxAt(int row, int column) =>
        Workbook.Styles.CellFormat(FormatIndex(row, column)).Control != CellControl.CheckBox || HasFormula(row, column) ? null
        : this[row, column] is var value && value.IsLogical ? value.Logical : value.IsEmpty ? false : null;

    /// <summary>Ticks the check boxes of a range or takes their ticks away; the first cell decides (see <see cref="Toggle(IReadOnlyList{RangeRef}, CellRef)"/>).</summary>
    public bool Toggle(RangeRef range) => Toggle([range], range.First);

    /// <summary>Ticks the check boxes of a range ("B2", "B2:B9") or takes their ticks away; the first cell decides.</summary>
    public bool Toggle(string range) => Toggle(RangeRef.Parse(range));

    /// <summary>
    /// Does what the Delete key does in Excel's window: it clears the contents of the cells selected (<see cref="CellClear.Contents"/>),
    /// but check boxes become FALSE and stay, as long as one of the cells holds something else than FALSE; where all are
    /// FALSE or empty already, the check boxes themselves go, and the cells are empty (measured).
    /// </summary>
    /// <exception cref="InvalidOperationException">What <see cref="ClearCells(RangeRef, CellClear)"/> refuses.</exception>
    public void DeleteContents(IReadOnlyList<RangeRef> selection)
    {
        ArgumentNullException.ThrowIfNull(selection);
        RangeEditor.Ready(this);
        foreach (var range in selection)
        {
            RangeEditor.Locked(this, Checked(range));
            RangeEditor.Refuse(this, range, merges: true, contents: true);
        }
        var boxes = Workbook.Styles.HasCheckBoxes ? BoxesIn(selection).ToList() : [];
        var unticked = boxes.Count > 0 && !Held(selection).Any(c => this[c.Row, c.Column] is var value
            && (HasFormula(c.Row, c.Column) || !value.IsLogical || value.Logical || Style(c.Row, c.Column).Control != CellControl.CheckBox));
        foreach (var range in selection)
            ClearCells(range, CellClear.Contents);
        if (!unticked)
            PutLogical(boxes, false);
        else
        {
            // Cells the sheet does not have keep the box their row or column gives them (measured).
            foreach (var range in selection)
            {
                for (var r = range.Row; r <= Math.Min(range.LastRow, Cells.RowCount - 1); r++)
                {
                    if (Cells.Row(r) is not { Count: > 0 } || Cells.Edit(r) is not { } row)
                        continue;
                    for (var i = row.Find(range.Column) is var at && at < 0 ? ~at : at; i < row.Count && row.Cells[i].Column <= range.LastColumn; i++)
                    {
                        if (Workbook.Styles.CellFormat(row.Cells[i].Style).Control == CellControl.CheckBox)
                            row.Cells[i].Style = Workbook.Styles.EnsureCheckBox(row.Cells[i].Style, false);
                    }
                }
            }
            Edited();
        }
    }

    /// <summary>Does what the Delete key does to a range (see <see cref="DeleteContents(IReadOnlyList{RangeRef})"/>).</summary>
    public void DeleteContents(RangeRef range) => DeleteContents([range]);

    /// <inheritdoc cref="DeleteContents(RangeRef)"/>
    public void DeleteContents(string range) => DeleteContents(RangeRef.Parse(range));

    /// <summary>
    /// Whether a cell shows TRUE and FALSE as a check box: by its format, and in merged cells also by that of the last of them
    /// (measured with 15 merges formatted in part: where the last has no check box Excel shows nothing, the others do not count).
    /// </summary>
    internal bool IsCheckBox(int row, int column, RangeRef? merged)
    {
        bool Boxed(int r, int c) => Workbook.Styles.CellFormat(FormatIndex(r, c)).Control == CellControl.CheckBox;
        return Boxed(row, column) && (merged is not { } range || Boxed(range.LastRow, range.LastColumn));
    }

    /// <summary>The cells of ranges that are check boxes by their formats, of merged ones the first, each once.</summary>
    IEnumerable<CellRef> BoxesIn(IReadOnlyList<RangeRef> ranges)
    {
        var known = new Dictionary<int, bool>();
        bool Boxed(int index) => known.TryGetValue(index, out var box) ? box : known[index] = Workbook.Styles.CellFormat(index).Control == CellControl.CheckBox;
        for (var i = 0; i < ranges.Count; i++)
        {
            var range = ranges[i];
            var merges = MergedRanges.Where(range.Intersects).ToList();
            for (var r = range.Row; r <= range.LastRow; r++)
            {
                for (var c = range.Column; c <= range.LastColumn; c++)
                {
                    if (!Boxed(FormatIndex(r, c)) || merges.Exists(m => m.Contains(r, c) && (m.Row != r || m.Column != c)) || ranges.Take(i).Any(o => o.Contains(r, c)))
                        continue;
                    yield return new CellRef(r, c);
                }
            }
        }
    }

    /// <summary>The cells of ranges that hold something.</summary>
    IEnumerable<CellRef> Held(IReadOnlyList<RangeRef> ranges)
    {
        foreach (var range in ranges)
        {
            for (var r = range.Row; r <= Math.Min(range.LastRow, Cells.RowCount - 1); r++)
            {
                if (Cells.Row(r) is not { Count: > 0 } row)
                    continue;
                for (var i = row.Find(range.Column) is var at && at < 0 ? ~at : at; i < row.Count && row.Cells[i].Column <= range.LastColumn; i++)
                {
                    if (row.Cells[i].Kind != ValueKind.Empty || row.Cells[i].HasFormula)
                        yield return new CellRef(r, row.Cells[i].Column);
                }
            }
        }
    }

    /// <summary>Gives cells that hold no formula TRUE or FALSE.</summary>
    void PutLogical(IEnumerable<CellRef> cells, bool value)
    {
        var written = false;
        var tables = Workbook.Tables.Where(t => ReferenceEquals(t.Sheet, this)).ToList();
        foreach (var (row, column) in cells)
        {
            Formatted(row, column).SetValue(CellValue.From(value));
            if (tables.Exists(t => t.Range.Contains(row, column)))
                TableEditor.Written(this, row, column);
            written = true;
        }
        if (written)
            Edited();
    }
}
