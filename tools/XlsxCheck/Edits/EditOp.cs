using System.Globalization;
using FreeSlate.Xlsx;
using XlsxCheck.Excel;

namespace XlsxCheck.Edits;

/// <summary>
/// An edit of a workbook as Excel and the engine both apply it, written as one line of the answers: its kind and its
/// arguments, separated by tabs. Rows are counted from one and columns written by their letters, as Excel names them.
/// <code>
/// insert-rows    sheet  first  count        delete-rows    sheet  first  count
/// insert-columns sheet  first  count        delete-columns sheet  first  count
/// insert-cells   sheet  range  down|right   delete-cells   sheet  range  up|left
/// add-sheet      before|after|end  sheet    delete-sheet   sheet
/// rename-sheet   sheet  name                move-sheet     sheet  before|after  other
/// copy-sheet     sheet  before|after  other
/// copy-range     sheet  range  sheet  cell  move-range     sheet  range  sheet  cell
/// clear          sheet  range  contents|formats|all
/// fill           sheet  range  target range  default|copy|series|formats|values|…   (the kinds of OperationLine)
/// fill-lines     sheet  range  down|up|left|right
/// </code>
/// </summary>
public sealed record EditOp(string Kind, string[] Args)
{
    public static EditOp Parse(string line)
    {
        var parts = line.Split('\t');
        return new EditOp(parts[0], parts[1..].Select(Entries.Unescape).ToArray());
    }

    public override string ToString() => string.Join('\t', new[] { Kind }.Concat(Args.Select(Entries.Escape)));

    public string Sheet => Args[0];

    /// <summary>The first row or column and how many, counted from zero, of an edit of whole rows or columns.</summary>
    public (int First, int Count) Lines
    {
        get
        {
            var first = Kind.EndsWith("-rows", StringComparison.Ordinal)
                ? int.Parse(Args[1], CultureInfo.InvariantCulture) - 1
                : CellRef.ColumnIndex(Args[1]);
            return (first, int.Parse(Args[2], CultureInfo.InvariantCulture));
        }
    }

    public RangeRef Range => RangeRef.Parse(Args[1]);

    /// <summary>The cell a copied or moved range goes to: its sheet and first cell.</summary>
    public (string Sheet, CellRef Cell) Destination => (Args[2], RangeRef.Parse(Args[3]).First);

    /// <summary>
    /// The cell of the workbook before the edit that a cell after it was: where it was moved from, the same cell where
    /// the edit did not move it; null for a cell the edit made anew (inserted, copied onto, emptied by a move). Sheets
    /// are named as they are after the edit; a sheet the edit added has no cells of before.
    /// </summary>
    public (string Sheet, int Row, int Column)? Source(string sheet, int row, int column, IReadOnlyCollection<string> sheetsBefore)
    {
        var before = sheet;
        if (Kind == "rename-sheet" && string.Equals(sheet, Args[1], StringComparison.OrdinalIgnoreCase))
            before = Args[0];
        else if (!sheetsBefore.Contains(sheet, StringComparer.OrdinalIgnoreCase))
            return null;
        var same = string.Equals(before, Sheet, StringComparison.OrdinalIgnoreCase);
        switch (Kind)
        {
            case "insert-rows" when same:
                {
                    var (first, count) = Lines;
                    return row < first ? (before, row, column) : row < first + count ? null : (before, row - count, column);
                }
            case "delete-rows" when same:
                {
                    var (first, count) = Lines;
                    return row < first ? (before, row, column) : row + count < Grid.Rows ? (before, row + count, column) : null;
                }
            case "insert-columns" when same:
                {
                    var (first, count) = Lines;
                    return column < first ? (before, row, column) : column < first + count ? null : (before, row, column - count);
                }
            case "delete-columns" when same:
                {
                    var (first, count) = Lines;
                    return column < first ? (before, row, column) : column + count < Grid.Columns ? (before, row, column + count) : null;
                }
            case "insert-cells" when same:
                {
                    var range = Range;
                    if (Args[2] == "down")
                    {
                        if (column < range.Column || column > range.LastColumn || row < range.Row)
                            return (before, row, column);
                        return row < range.Row + range.Rows ? null : (before, row - range.Rows, column);
                    }
                    if (row < range.Row || row > range.LastRow || column < range.Column)
                        return (before, row, column);
                    return column < range.Column + range.Columns ? null : (before, row, column - range.Columns);
                }
            case "delete-cells" when same:
                {
                    var range = Range;
                    if (Args[2] == "up")
                    {
                        if (column < range.Column || column > range.LastColumn || row < range.Row)
                            return (before, row, column);
                        return row + range.Rows < Grid.Rows ? (before, row + range.Rows, column) : null;
                    }
                    if (row < range.Row || row > range.LastRow || column < range.Column)
                        return (before, row, column);
                    return column + range.Columns < Grid.Columns ? (before, row, column + range.Columns) : null;
                }
            case "copy-range":
                {
                    var (target, cell) = Destination;
                    var range = Range;
                    var placed = new RangeRef(cell.Row, cell.Column, cell.Row + range.Rows - 1, cell.Column + range.Columns - 1);
                    return string.Equals(sheet, target, StringComparison.OrdinalIgnoreCase) && placed.Contains(row, column) ? null : (before, row, column);
                }
            case "move-range":
                {
                    var (target, cell) = Destination;
                    var range = Range;
                    var placed = new RangeRef(cell.Row, cell.Column, cell.Row + range.Rows - 1, cell.Column + range.Columns - 1);
                    if (string.Equals(sheet, target, StringComparison.OrdinalIgnoreCase) && placed.Contains(row, column))
                        return (Sheet, range.Row + row - cell.Row, range.Column + column - cell.Column);
                    return same && range.Contains(row, column) ? null : (before, row, column);
                }
            default:
                return (before, row, column);
        }
    }

    /// <summary>
    /// Where a cell of before is after the edit: the cell it was moved to, itself where the edit did not move it; null
    /// for a cell the edit took away (deleted, written over, on a sheet that is gone).
    /// </summary>
    public (string Sheet, int Row, int Column)? Target(string sheet, int row, int column)
    {
        var same = string.Equals(sheet, Sheet, StringComparison.OrdinalIgnoreCase);
        switch (Kind)
        {
            case "rename-sheet" when same:
                return (Args[1], row, column);
            case "delete-sheet" when same:
                return null;
            case "insert-rows" when same:
                {
                    var (first, count) = Lines;
                    return row < first ? (sheet, row, column) : row + count < Grid.Rows ? (sheet, row + count, column) : null;
                }
            case "delete-rows" when same:
                {
                    var (first, count) = Lines;
                    return row < first ? (sheet, row, column) : row < first + count ? null : (sheet, row - count, column);
                }
            case "insert-columns" when same:
                {
                    var (first, count) = Lines;
                    return column < first ? (sheet, row, column) : column + count < Grid.Columns ? (sheet, row, column + count) : null;
                }
            case "delete-columns" when same:
                {
                    var (first, count) = Lines;
                    return column < first ? (sheet, row, column) : column < first + count ? null : (sheet, row, column - count);
                }
            case "insert-cells" when same:
                {
                    var range = Range;
                    if (Args[2] == "down")
                        return column < range.Column || column > range.LastColumn || row < range.Row ? (sheet, row, column)
                            : row + range.Rows < Grid.Rows ? (sheet, row + range.Rows, column) : null;
                    return row < range.Row || row > range.LastRow || column < range.Column ? (sheet, row, column)
                        : column + range.Columns < Grid.Columns ? (sheet, row, column + range.Columns) : null;
                }
            case "delete-cells" when same:
                {
                    var range = Range;
                    if (Args[2] == "up")
                        return column < range.Column || column > range.LastColumn || row < range.Row ? (sheet, row, column)
                            : row <= range.LastRow ? null : (sheet, row - range.Rows, column);
                    return row < range.Row || row > range.LastRow || column < range.Column ? (sheet, row, column)
                        : column <= range.LastColumn ? null : (sheet, row, column - range.Columns);
                }
            case "copy-range" or "move-range":
                {
                    var (target, cell) = Destination;
                    var range = Range;
                    if (Kind == "move-range" && same && range.Contains(row, column))
                        return (target, cell.Row + row - range.Row, cell.Column + column - range.Column);
                    var placed = new RangeRef(cell.Row, cell.Column, cell.Row + range.Rows - 1, cell.Column + range.Columns - 1);
                    return string.Equals(sheet, target, StringComparison.OrdinalIgnoreCase) && placed.Contains(row, column) ? null : (sheet, row, column);
                }
            default:
                return (sheet, row, column);
        }
    }

    /// <summary>The cells whose values the answers keep: what a range edit writes, empties or moves.</summary>
    public IEnumerable<(string Sheet, RangeRef Range)> Touched()
    {
        switch (Kind)
        {
            case "copy-range" or "move-range":
                {
                    var (target, cell) = Destination;
                    var range = Range;
                    // Copied onto a range that holds it more than once it is written as often.
                    var there = RangeRef.Parse(Args[3]);
                    yield return (target, new RangeRef(cell.Row, cell.Column, cell.Row + Math.Max(range.Rows, there.Rows) - 1, cell.Column + Math.Max(range.Columns, there.Columns) - 1));
                    if (Kind == "move-range")
                        yield return (Sheet, range);
                    break;
                }
            case "clear":
                yield return (Sheet, Range);
                break;
            case "op" when Sheet == EditCases.TablesSheet:
                yield return (Sheet, RangeRef.Parse("A1:K19"));
                break;
        }
    }
}
