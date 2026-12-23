using System.Globalization;
using System.Text;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Sorting;

/// <summary>
/// Sorts the rows (or columns) of a range as Excel's Sort does, measured against Excel 16
/// (tests/corpus/xlsx/questions/sort): see <see cref="Worksheet.Sort(RangeRef, IReadOnlyList{SortField}, SortHeader, bool, SortOrientation)"/>.
/// </summary>
static class Sorter
{
    /// <summary>Excel's words where a key lies outside the range sorted.</summary>
    internal const string OutsideKey = "The sort reference is not valid. Make sure that it's within the data you want to sort, and the first Sort By box isn't the same or blank.";

    /// <summary>Excel's words where the range holds merged cells of different sizes.</summary>
    internal const string MergedSizes = "To do this, all the merged cells need to be the same size.";

    /// <summary>The most keys a sort takes, as Excel's sort dialog.</summary>
    internal const int MostKeys = 64;

    /// <summary>A cell as it is taken from its line, with what belongs to it.</summary>
    struct Taken
    {
        /// <summary>The cell's row or column along its line: its column where rows are sorted, its row where columns are.</summary>
        public int Along;
        public Cell Cell;
        public ArrayFormula? Array;
        public CellExtra? Extra;
    }

    /// <summary>
    /// Sorts the data of a table as its own sort does (ListObject.Sort): the headers and the totals stay, and the sort
    /// is kept in the table's part, over the rows of data from the first not hidden to the last (measured: A3:F5 where a
    /// filter leaves rows 3 and 5).
    /// </summary>
    public static void Sort(Table table, IReadOnlyList<SortField> keys, bool matchCase) =>
        Sort(table.Sheet, table.Range with { LastRow = table.Range.LastRow - table.TotalsRows }, keys, table.HeaderRows > 0 ? SortHeader.Yes : SortHeader.No, matchCase, SortOrientation.Rows, table);

    /// <param name="table">The table whose data is sorted: its part keeps the sort.</param>
    /// <param name="kept">What takes the sort's markup where neither the sheet nor a table keeps it.</param>
    public static void Sort(Worksheet sheet, RangeRef range, IReadOnlyList<SortField> keys, SortHeader header, bool matchCase, SortOrientation orientation, Table? table = null, Action<System.Xml.Linq.XElement>? kept = null)
    {
        ArgumentNullException.ThrowIfNull(keys);
        if (!sheet.HasCells)
            throw new InvalidOperationException($"{sheet.Name} is no sheet of cells.");
        if (keys.Count == 0)
            throw new ArgumentException("A sort needs a key.", nameof(keys));
        if (keys.Count > MostKeys)
            throw new ArgumentException($"A sort takes {MostKeys} keys at most.", nameof(keys));
        if (!new CellRef(range.Row, range.Column).IsValid || !new CellRef(range.LastRow, range.LastColumn).IsValid)
            throw new ArgumentOutOfRangeException(nameof(range), range, "The range lies outside the sheet.");
        sheet.Load();
        var rows = orientation == SortOrientation.Rows;
        foreach (var key in keys)
        {
            ArgumentNullException.ThrowIfNull(key, nameof(keys));
            if (rows ? key.Index < range.Column || key.Index > range.LastColumn : key.Index < range.Row || key.Index > range.LastRow)
                throw new InvalidOperationException(OutsideKey);
            if (key.On == SortOn.Icon)
                IconMarkup.Named(key.IconSet, key.Icon);
        }

        // In a named view the rows of a filter are sorted for the view alone.
        if (rows && sheet.EnteredView != null && NamedViewPart.Sort(sheet, table, range, keys, matchCase))
        {
            Filtering.Done(sheet);
            return;
        }

        // A range is sorted as far as the sheet has cells: it ends at the last row and column that have any, merged
        // cells counted whole (measured: A1:B100 sorts A1:B4, A1:XFD4 A1:C4, A1:B1048576 A1:B10 where Z10 has a value
        // and A1:B6 where the cells are A3:B6 or where A5:A6 is merged with a value in A5; C3:D5 of a sheet with cells
        // in A1 and Z10 is sorted as given). A sheet without cells, or a range beyond them, is not sorted and keeps no
        // sort.
        if (Used(sheet) is not { } bounds)
            return;
        var area = range with { LastRow = Math.Min(range.LastRow, bounds.LastRow), LastColumn = Math.Min(range.LastColumn, bounds.LastColumn) };
        if (area.Row > area.LastRow || area.Column > area.LastColumn)
            return;
        // Headers stay where they are; columns sorted have none (measured: the option is not heeded there).
        var headed = rows && (header == SortHeader.Yes || header == SortHeader.Guess && Headed(sheet, area));
        var data = headed ? area with { Row = area.Row + 1 } : area;
        if (data.Row > data.LastRow)
            return;
        // Merged cells all of one size are sorted as blocks of their lines (measured: A1:B6 merged A1:A2, B1:B2, A3:A4
        // and so on moves its pairs of rows whole).
        var step = Refuse(sheet, data, rows);

        // The lines that move: those not hidden (measured: rows hidden by hand stay where they are, the others are
        // sorted among the places that are not hidden).
        var (first, last) = rows ? (data.Row, data.LastRow) : (data.Column, data.LastColumn);
        var lines = new List<int>();
        for (var line = first; line + step - 1 <= last; line += step)
        {
            if (!(rows ? sheet.RowHidden(line) : sheet.ColumnHidden(line)))
                lines.Add(line);
        }

        var book = sheet.Workbook;
        var ordered = keys.ToArray();
        var order = Order(sheet, lines, ordered, matchCase, rows);
        var moved = new Dictionary<int, int>();
        for (var i = 0; i < order.Length; i++)
        {
            if (order[i] == i)
                continue;
            for (var k = 0; k < step; k++)
                moved[lines[order[i]] + k] = lines[i] + k;
        }
        Checking.IgnoredErrors.Renewed(sheet, data);
        if (moved.Count > 0)
        {
            Move(sheet, moved, rows ? (data.Column, data.LastColumn) : (data.Row, data.LastRow), rows);
            new SortEdit(sheet, data, rows, moved).Apply();
        }
        if (kept != null)
            kept(SortMarkup.State(sheet, data, range, ordered, matchCase, rows, classic: false));
        else if (table == null)
            SortMarkup.Write(sheet, data, range, ordered, matchCase, rows, classic: header == SortHeader.Guess);
        else if (lines.Count > 0)
            SortMarkup.Write(table, data with { Row = lines[0], LastRow = lines[^1] + step - 1 }, ordered, matchCase);
        sheet.MarkupChanged();
        sheet.Touch();
        book.FormulasChanged = true;
        book.Touched();
    }

    /// <summary>The places in a list of rows or columns of the first, the second and so on in the order of keys.</summary>
    static int[] Order(Worksheet sheet, List<int> lines, SortField[] keys, bool matchCase, bool rows)
    {
        var (book, culture) = (sheet.Workbook, sheet.Workbook.Culture);
        var items = new SortOrder.Item[keys.Length][];
        for (var k = 0; k < keys.Length; k++)
        {
            var key = keys[k];
            var icon = key.On == SortOn.Icon ? IconMarkup.Named(key.IconSet, key.Icon) : null;
            var column = new SortOrder.Item[lines.Count];
            for (var i = 0; i < lines.Count; i++)
            {
                var (r, c) = rows ? (lines[i], key.Index) : (key.Index, lines[i]);
                column[i] = key.On switch
                {
                    SortOn.CellColor => SortOrder.Marked(FillColor(sheet, r, c) == key.Color),
                    SortOn.FontColor => SortOrder.Marked(FontColor(sheet, r, c) == key.Color),
                    SortOn.Icon => SortOrder.Marked(sheet.Conditions.IconAt(r, c) == icon),
                    _ when key.CustomOrder != null => SortOrder.Listed(sheet[r, c], key, book, culture),
                    _ => SortOrder.Of(sheet[r, c], key, book),
                };
            }
            items[k] = column;
        }
        var order = Enumerable.Range(0, lines.Count).ToArray();
        Array.Sort(order, new SortOrder(keys, items, culture, matchCase));
        return order;
    }

    /// <summary>Rows in the order of keys; no cell moves.</summary>
    internal static List<int> Ordered(Worksheet sheet, List<int> rows, List<SortField> keys, bool matchCase) =>
        [.. Order(sheet, rows, [.. keys], matchCase, true).Select(i => rows[i])];

    /// <summary>
    /// What Excel refuses to sort (measured): part of an array formula, also one the range holds whole that reaches
    /// across lines that move (B1:B2 with =A1:A2*2 in A1:B4) and what a dynamic array spills there; data tables; pivot
    /// tables; merged cells, unless every cell of the range lies in a merge of one size (the cells not merged count as
    /// merges of one cell: B1:C1 to B4:C4 in A1:C4 are refused, so is B1:C1 reaching out of A1:B4); locked cells of a
    /// protected sheet.
    /// </summary>
    /// <returns>The lines of a block sorted: those of the range's merged cells, one where it has none.</returns>
    internal static int Refuse(Worksheet sheet, RangeRef data, bool rows)
    {
        foreach (var array in sheet.Arrays.Values)
        {
            var spans = rows ? array.Range.Rows > 1 : array.Range.Columns > 1;
            if (!array.Range.IsSingleCell && array.Range.Intersects(data) && (spans || !data.Contains(array.Range)))
                throw new InvalidOperationException(Refusals.Array);
        }
        foreach (var table in sheet.DataTables.Values)
        {
            if (table.Range.Intersects(data))
                throw new InvalidOperationException(Refusals.DataTable);
        }
        if (Refusals.PivotTables(sheet).Any(data.Intersects))
            throw new InvalidOperationException(Refusals.Pivot);
        RangeRef? size = null;
        var merged = 0L;
        foreach (var merge in sheet.MergedRanges)
        {
            if (!merge.Intersects(data))
                continue;
            if (!data.Contains(merge) || size is { } other && (other.Rows != merge.Rows || other.Columns != merge.Columns))
                throw new InvalidOperationException(MergedSizes);
            size = merge;
            merged += merge.Count;
        }
        if (size != null && merged != data.Count)
            throw new InvalidOperationException(MergedSizes);
        if (Refusals.Protection(sheet) != null)
        {
            if (data.Count > 1 << 16)
                throw new InvalidOperationException(Refusals.Protected);
            for (var r = data.Row; r <= data.LastRow; r++)
            {
                for (var c = data.Column; c <= data.LastColumn; c++)
                {
                    if (sheet.Style(r, c).Protection.Locked)
                        throw new InvalidOperationException(Refusals.Protected);
                }
            }
        }
        return size is { } block ? rows ? block.Rows : block.Columns : 1;
    }

    /// <summary>The cells of a sheet as far as it has any, merged cells counted whole.</summary>
    internal static RangeRef? Used(Worksheet sheet)
    {
        var used = sheet.Cells.Bounds();
        foreach (var merge in sheet.MergedRanges)
            used = used is { } cells ? cells.Union(merge) : merge;
        return used;
    }

    /// <summary>
    /// Whether the first row of a range is a row of headers, as Excel's Range.Sort guesses it (measured,
    /// tests/corpus/xlsx/questions/sort/06-guess and 17-guess): it looks at the first two rows alone, column by column
    /// where both cells hold something, and takes the first row for headers where a column has a text over a number,
    /// a number over a text, a logical value over either and so on; where the two cells look different in any way
    /// (bold, italic, fill, border, font, its size, color or underline, alignment, number format, also bold below
    /// plain); or where the first holds a text in capitals over one that is not (NAME over Apple, Y over z; Name over
    /// apple and b over C are no headers). Texts over texts and numbers over numbers that look alike are data.
    /// </summary>
    internal static bool Headed(Worksheet sheet, RangeRef area)
    {
        if (area.Rows < 2)
            return false;
        var (top, next) = (area.Row, area.Row + 1);
        for (var c = area.Column; c <= area.LastColumn; c++)
        {
            var (first, second) = (sheet[top, c], sheet[next, c]);
            if (first.IsEmpty || second.IsEmpty)
                continue;
            if (first.Kind != second.Kind)
                return true;
            if (!Alike(sheet.Style(top, c), sheet.Style(next, c)))
                return true;
            if (first.IsText && Capitals(first.Text) && !Capitals(second.Text))
                return true;
        }
        return false;

        // A text in capitals: it has letters, none of them small.
        static bool Capitals(string text)
        {
            var letters = false;
            foreach (var ch in text)
            {
                if (char.IsLower(ch))
                    return false;
                letters |= char.IsUpper(ch);
            }
            return letters;
        }
    }

    /// <summary>Whether two cells look alike: the same number format, font, fill, border and alignment.</summary>
    static bool Alike(Styles.CellFormat a, Styles.CellFormat b)
    {
        if (ReferenceEquals(a, b))
            return true;
        if (a.NumberFormatCode != b.NumberFormatCode)
            return false;
        var (f, g) = (a.Font, b.Font);
        if (f.Name != g.Name || f.Size != g.Size || f.Bold != g.Bold || f.Italic != g.Italic || f.Strike != g.Strike || f.Underline != g.Underline
            || f.VerticalAlign != g.VerticalAlign || f.Color != g.Color || f.Outline != g.Outline || f.Shadow != g.Shadow)
            return false;
        var (i, j) = (a.Fill, b.Fill);
        if (i.Pattern != j.Pattern || i.Pattern != Styles.FillPattern.None && (i.Foreground != j.Foreground || i.Background != j.Background) || !ReferenceEquals(i.Gradient, j.Gradient) && (i.Gradient == null || j.Gradient == null))
            return false;
        var (k, l) = (a.Border, b.Border);
        if (k.Left != l.Left || k.Right != l.Right || k.Top != l.Top || k.Bottom != l.Bottom || k.Diagonal != l.Diagonal || k.DiagonalUp != l.DiagonalUp || k.DiagonalDown != l.DiagonalDown)
            return false;
        var (m, n) = (a.Alignment, b.Alignment);
        return m.Horizontal == n.Horizontal && m.Vertical == n.Vertical && m.WrapText == n.WrapText && m.ShrinkToFit == n.ShrinkToFit && m.Indent == n.Indent
            && m.TextRotation == n.TextRotation;
    }

    /// <summary>
    /// The red, green and blue of the fill a cell shows; null for a cell without one: what its conditional formats give it, a
    /// color scale among them, before its own (measured, tests/corpus/xlsx/questions/filter/13-shown and sort/19-shown). The
    /// fills of table styles do not count: a filter of a banded table by its band's color keeps nothing, one by no fill the bands.
    /// </summary>
    internal static uint? FillColor(Worksheet sheet, int row, int column)
    {
        var fill = sheet.Conditions.FillAt(row, column) ?? sheet.Style(row, column).Fill;
        if (fill.Pattern == Styles.FillPattern.None)
            return null;
        return fill.Foreground is { } color ? sheet.Workbook.Styles.Resolve(color) ?? 0xFFFFFF : 0xFFFFFF;
    }

    /// <summary>
    /// The red, green and blue of the font a cell shows, as its conditional formats give it or its own; null for the automatic
    /// color. The colors of number formats (<c>[Red]</c>) do not count (measured).
    /// </summary>
    /// <param name="automatic">Whether the Normal font's color counts as the automatic one, as a filter by the automatic color takes it.</param>
    internal static uint? FontColor(Worksheet sheet, int row, int column, bool automatic = false)
    {
        var color = sheet.Conditions.InkAt(row, column) ?? sheet.Style(row, column).Font.Color;
        if (color is not { } given)
            return null;
        var styles = sheet.Workbook.Styles;
        if (automatic && (styles.NamedFormats.Count > 0 ? styles.NamedFormats[0].Font : styles.CellFormats.Count > 0 ? styles.CellFormats[0].Font : null)?.Color == given)
            return null;
        return styles.Resolve(given);
    }

    /// <summary>
    /// Puts the lines in their order: the cells of each between its first and last place along, with their formats,
    /// formulas written for their new cells (<see cref="SortRelocation"/>), arrays and what else they have.
    /// </summary>
    internal static void Move(Worksheet sheet, Dictionary<int, int> moved, (int First, int Last) along, bool rows)
    {
        // The cells of each line that moves, taken out first: lines change places among themselves.
        var taken = new Dictionary<int, List<Taken>>();
        foreach (var from in moved.Keys)
            taken[from] = [];
        var cells = sheet.Cells;
        if (rows)
        {
            foreach (var from in moved.Keys)
                Take(sheet, from, along.First, along.Last, taken[from]);
        }
        else
        {
            for (var r = along.First; r <= Math.Min(along.Last, cells.RowCount - 1); r++)
            {
                if (cells.Row(r) is not { Count: > 0 } || cells.Edit(r) is not { } row)
                    continue;
                for (var index = row.Count - 1; index >= 0; index--)
                {
                    var c = row.Cells[index].Column;
                    if (!taken.TryGetValue(c, out var list))
                        continue;
                    list.Add(Take(sheet, r, c, row, index, r));
                }
                if (row.IsBlank)
                    cells.Drop(r);
            }
        }

        var relocation = new SortRelocation();
        var made = new Dictionary<(Formula, string), Formula>();
        foreach (var (from, to) in moved)
        {
            foreach (var item in taken[from])
            {
                var (r, c, newRow, newColumn) = rows ? (from, item.Along, to, item.Along) : (item.Along, from, item.Along, to);
                var cell = item.Cell;
                cell.Column = (ushort)newColumn;
                if (cell.Formula is { } formula)
                    cell.SetFormula(Moved(formula, r, c, newRow, newColumn, relocation, made, item.Array != null));
                cells.Ensure(newRow, newColumn) = cell;
                var key = Grid.Key(newRow, newColumn);
                if (item.Array != null)
                {
                    var range = item.Array.Range;
                    sheet.Arrays[key] = item.Array with { Range = new RangeRef(range.Row + newRow - r, range.Column + newColumn - c, range.LastRow + newRow - r, range.LastColumn + newColumn - c) };
                }
                if (item.Extra != null)
                    sheet.Extras[key] = item.Extra;
            }
        }
    }

    /// <summary>Takes the cells of a row between two columns out of it.</summary>
    static void Take(Worksheet sheet, int r, int first, int last, List<Taken> list)
    {
        var cells = sheet.Cells;
        if (cells.Row(r) is not { Count: > 0 } || cells.Edit(r) is not { } row)
            return;
        var start = row.Find(first);
        if (start < 0)
            start = ~start;
        var end = start;
        while (end < row.Count && row.Cells[end].Column <= last)
            end++;
        for (var index = end - 1; index >= start; index--)
            list.Add(Take(sheet, r, row.Cells[index].Column, row, index, row.Cells[index].Column));
        if (row.IsBlank)
            cells.Drop(r);
    }

    static Taken Take(Worksheet sheet, int r, int c, OwnRow row, int index, int along)
    {
        var cell = row.Cells[index];
        var key = Grid.Key(r, c);
        var item = new Taken { Along = along, Cell = cell };
        if ((cell.Flags & CellFlags.ArrayAnchor) != 0 && sheet.Arrays.Remove(key, out var array))
            item.Array = array;
        if ((cell.Flags & CellFlags.Extra) != 0 && sheet.Extras.Remove(key, out var extra))
            item.Extra = extra;
        row.RemoveAt(index);
        return item;
    }

    /// <summary>A formula moved with its cell; cells that held one formula hold one still where it reads alike from each of them.</summary>
    static Formula Moved(Formula formula, int r, int c, int newRow, int newColumn, SortRelocation relocation, Dictionary<(Formula, string), Formula> made, bool own)
    {
        if (FormulaText.Parts(formula) is not { } parts)
            return new Formula(FormulaText.At(formula, r, c), newRow, newColumn);
        var moved = relocation.At(parts, r, c, newRow, newColumn);
        var text = moved == null ? "" : FormulaWriter.Write(moved, 0, 0);
        if (!own && made.TryGetValue((formula, text), out var written))
            return written;
        written = new Formula(FormulaWriter.Write(moved ?? parts, newRow, newColumn), newRow, newColumn) { Parsed = moved ?? parts };
        if (!own)
            made[(formula, text)] = written;
        return written;
    }
}
