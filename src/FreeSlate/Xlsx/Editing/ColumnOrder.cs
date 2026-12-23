using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Editing;

/// <summary>
/// The columns of a table in another order, as Excel puts them when a query gives them so: from left to right the column that
/// belongs at a place is cut out and put in there, within the table's rows. References follow each of these moves (measured with
/// 63 ranges over six columns through two orders, and with names, formulas read alike): a range that begins with the column
/// cut reaches from its new place on, one that has it further right goes on without it, one it is put into has it from then on.
/// Formats, notes, links and rules go with the cells.
/// </summary>
/// <param name="table">The table's cells, headers and totals among them.</param>
/// <param name="moves">The moves one after the other: a column of the sheet and the place it is put at, which lies left of it.</param>
sealed class ColumnOrder(Worksheet sheet, RangeRef table, IReadOnlyList<(int From, int To)> moves) : CellEdit(sheet)
{
    readonly Dictionary<int, int> places = Places(table, moves);

    /// <summary>The moves that bring columns into an order, given by where each of them is now.</summary>
    /// <param name="order">For each place from left to right the column, counted from the first, that belongs there.</param>
    public static List<(int From, int To)> Moves(IReadOnlyList<int> order, int first)
    {
        var (now, moves) = (Enumerable.Range(0, order.Count).ToList(), new List<(int, int)>());
        for (var to = 0; to < order.Count; to++)
        {
            var from = now.IndexOf(order[to]);
            if (from == to)
                continue;
            moves.Add((first + from, first + to));
            now.RemoveAt(from);
            now.Insert(to, order[to]);
        }
        return moves;
    }

    /// <summary>Where each column that moves is in the end.</summary>
    static Dictionary<int, int> Places(RangeRef table, IReadOnlyList<(int From, int To)> moves)
    {
        var now = Enumerable.Range(table.Column, table.Columns).ToList();
        foreach (var (from, to) in moves)
        {
            var column = now[from - table.Column];
            now.RemoveAt(from - table.Column);
            now.Insert(to - table.Column, column);
        }
        var places = new Dictionary<int, int>();
        for (var i = 0; i < now.Count; i++)
        {
            if (now[i] != table.Column + i)
                places[now[i]] = table.Column + i;
        }
        return places;
    }

    public override Fate Map(ref Worksheet sheet, ref RangeRef area, bool single)
    {
        if (!ReferenceEquals(sheet, Sheet) || area.Row < table.Row || area.LastRow > table.LastRow)
            return Fate.Kept;
        var (first, last) = (area.Column, area.LastColumn);
        foreach (var (from, to) in moves)
        {
            if (first == from && last == from)
                (first, last) = (to, to);
            else if (first == from)
                first = to;
            else if (from > first && from <= last)
            {
                // The column goes to a place left of the range, which ends where it did, or to another within it.
                if (to <= first)
                    first++;
            }
            else if (from > last)
            {
                if (to <= first)
                    (first, last) = (first + 1, last + 1);
                else if (to <= last)
                    last++;
            }
        }
        if (first == area.Column && last == area.LastColumn)
            return Fate.Kept;
        area = area with { Column = first, LastColumn = last };
        return Fate.Moved;
    }

    public override bool Place(ref Worksheet sheet, ref int row, ref int column)
    {
        if (ReferenceEquals(sheet, Sheet) && row >= table.Row && row <= table.LastRow && places.TryGetValue(column, out var to))
            column = to;
        return true;
    }

    public override IEnumerable<RangeRef> Cuts(Worksheet sheet) =>
        ReferenceEquals(sheet, Sheet) ? places.Keys.Order().Select(c => table with { Column = c, LastColumn = c }) : [];

    /// <summary>Moves the cells and has everything follow that names them; the table's part is the caller's, by <see cref="Follow"/>.</summary>
    public void Apply()
    {
        if (places.Count == 0)
            return;
        var book = Sheet.Workbook;
        var rewriter = new ReferenceRewriter(book, this);
        foreach (var each in book.Sheets)
        {
            each.Load();
            if (each.HasCells && CellEditor.Formulas(each, this, rewriter))
                each.Touch();
        }
        Cells();
        CellEditor.Rekey(Sheet, this);
        CellEditor.Names(book, rewriter);
        foreach (var each in book.Sheets)
        {
            if (!each.HasCells || !SheetMarkup.Rewrite(each, this, rewriter))
                continue;
            each.MarkupChanged();
            each.Touch();
        }
        TableEdits.Formulas(book, rewriter);
        CommentEdits.Rewrite(this);
        ChartEdits.Rewrite(book, rewriter);
        PivotEdits.Rewrite(this);
        book.FormulasChanged = true;
        book.Touched();
    }

    void Cells()
    {
        var cells = Sheet.Cells;
        var taken = new List<Cell>();
        for (var r = table.Row; r <= Math.Min(table.LastRow, cells.RowCount - 1); r++)
        {
            if (cells.Row(r) is not { Count: > 0 } || cells.Edit(r) is not { } row)
                continue;
            taken.Clear();
            for (var i = row.Count - 1; i >= 0; i--)
            {
                if (!places.ContainsKey(row.Cells[i].Column))
                    continue;
                taken.Add(row.Cells[i]);
                row.RemoveAt(i);
            }
            foreach (var cell in taken)
            {
                var moved = cell;
                moved.Column = (ushort)places[cell.Column];
                row.Ensure(moved.Column) = moved;
            }
        }
    }

    /// <summary>The order in the table's part: its columns, the columns that filter, the conditions of its sort.</summary>
    public void Follow(XElement root)
    {
        var main = root.Name.Namespace;
        if (root.Element(main + "tableColumns") is not { } list)
            return;
        var columns = list.Elements(main + "tableColumn").ToList();
        var ordered = new XElement[columns.Count];
        for (var i = 0; i < columns.Count; i++)
            ordered[places.GetValueOrDefault(table.Column + i, table.Column + i) - table.Column] = columns[i];
        list.ReplaceNodes(ordered);
        foreach (var filter in root.Elements(main + "autoFilter"))
        {
            var filters = filter.Elements(main + "filterColumn").ToList();
            foreach (var one in filters)
            {
                if (int.TryParse((string?)one.Attribute("colId"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var id))
                    one.SetAttributeValue("colId", places.GetValueOrDefault(table.Column + id, table.Column + id) - table.Column);
            }
            filters.ForEach(f => f.Remove());
            filter.AddFirst(filters.OrderBy(f => (int?)f.Attribute("colId") ?? 0));
        }
        foreach (var condition in root.Descendants(main + "sortCondition").ToList())
        {
            if ((string?)condition.Attribute("ref") is not { } text || !RangeRef.TryParse(text, out var range))
                continue;
            var (named, area) = (Sheet, range);
            if (Map(ref named, ref area, range.IsSingleCell) == Fate.Moved)
                condition.SetAttributeValue("ref", area.ToMarkup());
        }
    }
}
