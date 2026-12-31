using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Sorting;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Editing;

/// <summary>
/// Tables changed as Excel's ListObject changes them, and by what is typed into and beside them (measured against
/// Excel 16, XlsxCheck edits own/tabs…). What stands in a table's part is changed there and read again; the formulas of
/// the workbook follow before that, while the table is still the one they name.
/// </summary>
static partial class TableEditor
{
    /// <summary>The functions of the totals row as files name them, by <see cref="TotalsFunction"/>.</summary>
    internal static readonly string[] FunctionWords = ["none", "sum", "average", "count", "countNums", "min", "max", "stdDev", "var", "custom"];

    /// <summary>The number each has in SUBTOTAL, that of the functions that leave out hidden rows.</summary>
    static readonly int[] subtotals = [0, 109, 101, 103, 102, 105, 104, 107, 110, 0];

    const string BadRange = "A table keeps its first row and some of its columns, and has a row for its data at least.";
    const string NoRow = "The table has no row of data to take out.";

    // ---------------------------------------------------------------- names

    public static void Rename(Table table, string name)
    {
        ArgumentNullException.ThrowIfNull(name);
        var book = Unprotected(table);
        var old = table.Name;
        if (name == old)
            return;
        if (!name.Equals(old, StringComparison.OrdinalIgnoreCase))
            TableMaker.CheckName(book, name);
        Follow(table, null, (node, _, _, _) => string.Equals(node.Table, old, StringComparison.OrdinalIgnoreCase) ? new TableRefNode(name, node.Specifier) { Space = node.Space } : null);
        Change(table, root =>
        {
            root.SetAttributeValue("name", name);
            root.SetAttributeValue("displayName", name);
        });
        var package = book.Package;
        foreach (var part in package.PartNames.Where(n => n.Contains("/pivotCache/pivotCacheDefinition", StringComparison.OrdinalIgnoreCase)).ToList())
        {
            var document = package.ReadXml(part);
            if (document.Root!.Descendants().FirstOrDefault(e => e.Name.LocalName == "worksheetSource") is not { } source
                || !string.Equals((string?)source.Attribute("name"), old, StringComparison.OrdinalIgnoreCase))
                continue;
            source.SetAttributeValue("name", name);
            package.Replace(part, PackageParts.Bytes(document));
        }
        Done(table.Sheet);
    }

    public static void RenameColumn(TableColumn column, string name)
    {
        ArgumentException.ThrowIfNullOrEmpty(name);
        if (name.Length > RangeTables.LongestName)
            throw new ArgumentException("A column's name has no more than 255 characters.", nameof(name));
        Unprotected(column.Table);
        Rename(column.Table, column.Index, name);
        Done(column.Table.Sheet);
    }

    /// <summary>
    /// Gives a column a name; one that has it already gets a number behind it (measured: Price typed over Qty makes the
    /// column Price of before Price2), or where that one stands before it, the column itself.
    /// </summary>
    static void Rename(Table table, int index, string name) => Rename(table, new Dictionary<int, string> { [index] = name });

    /// <summary>The same for several columns, by their places.</summary>
    static void Rename(Table table, Dictionary<int, string> given)
    {
        var columns = table.Columns;
        var names = new Dictionary<int, string>(given);
        // One that a column before it has already gets the number itself (measured).
        foreach (var (index, name) in given)
        {
            if (columns.Take(index).Where((_, i) => !given.ContainsKey(i)).Any(c => string.Equals(c.Name, name, StringComparison.OrdinalIgnoreCase)))
                names[index] = RangeTables.Unique(name, columns.Where((_, i) => i != index).Select(c => c.Name).ToHashSet(StringComparer.OrdinalIgnoreCase));
        }
        var taken = names.Values.ToHashSet(StringComparer.OrdinalIgnoreCase);
        for (var i = 0; i < columns.Count; i++)
        {
            if (!given.ContainsKey(i) && taken.Contains(columns[i].Name))
                names[i] = RangeTables.Unique(columns[i].Name, columns.Where((_, k) => k != i && !given.ContainsKey(k)).Select(c => c.Name).Concat(names.Values).ToHashSet(StringComparer.OrdinalIgnoreCase));
        }
        var renamed = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var (i, to) in names)
        {
            if (columns[i].Name != to)
                renamed[columns[i].Name] = to;
        }
        if (renamed.Count > 0)
        {
            var book = table.Sheet.Workbook;
            Follow(table, null, (node, sheet, row, column) =>
            {
                var mine = node.Table != null ? string.Equals(node.Table, table.Name, StringComparison.OrdinalIgnoreCase) : sheet != null && ReferenceEquals(book.Tables.At(sheet, row, column), table);
                return mine && RangeTables.Specifier(node.Specifier, renamed) is { } specifier ? new TableRefNode(node.Table, specifier) { Space = node.Space } : null;
            });
            Change(table, root =>
            {
                var elements = Columns(root);
                foreach (var (i, to) in names)
                    elements[i].SetAttributeValue("name", RangeTables.Markup(to));
            });
        }
        foreach (var (i, to) in names)
            Head(table, i, to);
    }

    /// <summary>Writes a column's name into its header cell where that shows something else.</summary>
    static void Head(Table table, int index, string name)
    {
        if (table.HeaderRows == 0)
            return;
        var (sheet, row, column) = (table.Sheet, table.Range.Row, table.Range.Column + index);
        if (sheet[row, column] is not { IsText: true } value || value.Text != name || sheet.HasFormula(row, column))
            sheet.PutValue(row, column, CellValue.From(name));
    }

    /// <summary>
    /// The name Excel gives a new column (measured): the next of the series its left neighbour's name begins (after Feb
    /// comes Mar, after Q3 Q4, after Year 2023 Year 2024), or where that is taken the neighbour's with a number (Jan2);
    /// else its word for columns with the smallest number free. A number at the front of a name begins no series here.
    /// </summary>
    internal static string NewName(Workbook book, string? left, HashSet<string> taken)
    {
        if (left != null && TextNumber.Read(left, book.Culture) is not { Front: true }
            && FillLine.Of([new FillLine.Item(FillLine.ItemKind.Text, Text: left)], FillKind.Automatic, book, alone: true).At(0, 1) is string next && next != left)
            return taken.Contains(next) ? RangeTables.Unique(left, taken) : next;
        return RangeTables.Unique(RangeTables.Word(book), taken, numbered: true);
    }

    // ---------------------------------------------------------------- the range

    public static void Resize(Table table, RangeRef range)
    {
        range = Worksheet.Checked(range);
        Unprotected(table);
        var (old, totals) = (table.Range, table.TotalsRows);
        if (range.Row != old.Row || range.LastColumn < old.Column || range.Column > old.LastColumn)
            throw new InvalidOperationException(BadRange);
        // A range that holds the row of totals has it as its last row; one that ends above it is that of the headers and the data.
        var last = totals > 0 && range.LastRow >= old.LastRow ? range.LastRow - 1 : range.LastRow;
        if (last < range.Row + table.HeaderRows)
            throw new InvalidOperationException(BadRange);
        var made = range with { LastRow = last + totals };
        if (made == old)
            return;
        if (made.LastRow >= Grid.Rows)
            throw new InvalidOperationException(Refusals.OffSheet);
        if (Taken(table, made) is { } reason)
            throw new InvalidOperationException(reason);
        var (sheet, kept, was) = (table.Sheet, made.Intersect(old)!.Value, old.LastRow);
        if (totals == 0)
            Take(table, made);
        else if (made.LastRow == was)
            Take(table, made);
        else if (made.LastRow > was)
        {
            // The totals go down to the new last row; where that holds something its cells give way.
            var place = kept with { Row = made.LastRow, LastRow = made.LastRow };
            if (!Free(sheet, place))
            {
                var room = new LineEdit(sheet, true, true, made.LastRow, 1, made.Column, made.LastColumn) { Plain = true };
                Refusals.Check(room);
                HideTotals(table);
                CellEditor.Apply(room);
            }
            else
                HideTotals(table);
            RangeEditor.Move(sheet, kept with { Row = was, LastRow = was }, sheet, new CellRef(made.LastRow, kept.Column), objects: false);
            var added = Take(table, made with { LastRow = last });
            TakeTotals(table, added);
        }
        else
        {
            // The rows left out go down one, the totals up above them, by way of a row nothing stands in.
            var aside = Math.Max(sheet.Cells.Bounds()?.LastRow ?? 0, was) + 1;
            if (aside >= Grid.Rows)
                throw new InvalidOperationException(Refusals.OffSheet);
            HideTotals(table);
            var added = Take(table, made with { LastRow = last }, marks: false);
            RangeEditor.Move(sheet, kept with { Row = was, LastRow = was }, sheet, new CellRef(aside, kept.Column), objects: false);
            RangeEditor.Move(sheet, kept with { Row = last + 1, LastRow = was - 1 }, sheet, new CellRef(last + 2, kept.Column), objects: false);
            RangeEditor.Move(sheet, kept with { Row = aside, LastRow = aside }, sheet, new CellRef(last + 1, kept.Column), objects: false);
            TakeTotals(table, added);
        }
        // Headers that were only made up go with their columns, others stay in their cells (measured: 38-xmlexport, "Sizes_Of_Tables").
        for (var c = old.Column; c <= old.LastColumn && table.HeaderRows > 0; c++)
        {
            if ((c < made.Column || c > made.LastColumn) && HeadText(sheet, old.Row, c) is var head && RangeTables.Word(table.Sheet.Workbook) is var word
                && head.Length > word.Length && head.StartsWith(word, StringComparison.Ordinal) && head.AsSpan(word.Length).IndexOfAnyExceptInRange('0', '9') < 0)
                sheet.PutValue(old.Row, c, CellValue.Empty);
        }
        Done(sheet);
    }

    /// <summary>The table's part without its row of totals, whose cells are ordinary ones then.</summary>
    static void HideTotals(Table table)
    {
        var range = table.Range;
        Change(table, root =>
        {
            root.SetAttributeValue("ref", (range with { LastRow = range.LastRow - 1 }).ToMarkup());
            root.SetAttributeValue("totalsRowCount", null);
        });
    }

    /// <summary>The row below the table as its row of totals; what the cells hold says what new columns have there.</summary>
    static void TakeTotals(Table table, IEnumerable<int> added)
    {
        var range = table.Range;
        Change(table, root =>
        {
            root.SetAttributeValue("ref", (range with { LastRow = range.LastRow + 1 }).ToMarkup());
            root.SetAttributeValue("totalsRowCount", 1);
            root.SetAttributeValue("totalsRowShown", null);
        });
        foreach (var index in added)
            ReadTotal(table, index);
    }

    /// <summary>
    /// Gives the table a range whose cells are there already: with the last row of data the ranges follow that end there
    /// (<see cref="RowStretch"/>), columns come and go, new rows are filled with the formulas of the calculated columns.
    /// </summary>
    /// <param name="marks">Whether formats by condition and validations follow the rows too, or stay with their cells.</param>
    /// <param name="singles">Whether those of a single cell do so as well.</param>
    /// <param name="conditioned">The last row formats by condition follow to, where that is not the last one of the data.</param>
    /// <returns>The places of the columns that are new.</returns>
    static List<int> Take(Table table, RangeRef made, bool marks = true, bool singles = false, int? conditioned = null)
    {
        var (sheet, book) = (table.Sheet, table.Sheet.Workbook);
        var (old, headers, totals) = (table.Range, table.HeaderRows, table.TotalsRows);
        var (first, last) = table.DataRows;
        var newLast = made.LastRow - totals;
        var kept = made.Intersect(old)!.Value;
        var before = table.Columns.Select(c => (c.Name, c.Formula, c.Dynamic)).ToList();
        var lost = Enumerable.Range(old.Column, old.Columns).Where(c => (c < made.Column || c > made.LastColumn) && c - old.Column < before.Count)
            .Select(c => before[c - old.Column].Name).ToHashSet(StringComparer.OrdinalIgnoreCase);
        if (newLast != last || lost.Count > 0)
        {
            // Ranges in the columns the table had; where it has fewer from now on, in those it keeps (measured).
            var (from, to) = made.Columns < old.Columns ? (kept.Column, kept.LastColumn) : (old.Column, old.LastColumn);
            var stretch = new RowStretch(sheet, from, to) { First = first, Header = old.Row, Last = last, NewFirst = first, NewLast = newLast, Marks = marks, Singles = singles, Conditioned = conditioned };
            Follow(table, stretch, lost.Count > 0 ? TableEdits.Lost(book, [], new Dictionary<Table, HashSet<string>> { [table] = lost }) : null);
        }
        RangeEditor.Unmerge(sheet, made.Intersects);

        // The names of the new columns: what their header cells hold, or the ones Excel gives.
        var taken = before.Select(c => c.Name).Where(n => !lost.Contains(n)).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var added = new List<(int Index, string Name)>();
        string? left = null;
        for (var c = made.Column; c <= made.LastColumn; c++)
        {
            if (c >= old.Column && c <= old.LastColumn)
            {
                left = c - old.Column < before.Count ? before[c - old.Column].Name : null;
                continue;
            }
            var head = headers > 0 ? HeadText(sheet, made.Row, c) : "";
            left = head.Length > 0 ? RangeTables.Unique(head, taken) : NewName(book, left, taken);
            taken.Add(left);
            added.Add((c - made.Column, left));
        }
        var filtered = false;
        Change(table, root =>
        {
            var main = root.Name.Namespace;
            root.SetAttributeValue("ref", made.ToMarkup());
            if (made.Rows - headers - totals > 1)
                root.SetAttributeValue("insertRow", null);
            var columns = Columns(root);
            var list = columns[0].Parent!;
            var id = columns.Max(e => int.TryParse((string?)e.Attribute("id"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var n) ? n : 0);
            for (var i = 0; i < columns.Count; i++)
            {
                if (old.Column + i < made.Column || old.Column + i > made.LastColumn)
                    columns[i].Remove();
            }
            foreach (var (index, name) in added)
            {
                var element = new XElement(main + "tableColumn", new XAttribute("id", ++id), XmlData.XmlBindings.UniqueName(root, id), new XAttribute("name", RangeTables.Markup(name)));
                if (index == 0)
                    list.AddFirst(element);
                else
                    list.Elements(main + "tableColumn").ElementAt(index - 1).AddAfterSelf(element);
            }
            list.SetAttributeValue("count", list.Elements(main + "tableColumn").Count());
            foreach (var filter in root.Elements(main + "autoFilter"))
            {
                filter.SetAttributeValue("ref", (made with { LastRow = newLast }).ToMarkup());
                foreach (var one in filter.Elements(main + "filterColumn").ToList())
                {
                    filtered = true;
                    var at = old.Column + (int.TryParse((string?)one.Attribute("colId"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var place) ? place : 0);
                    if (at < made.Column || at > made.LastColumn)
                        one.Remove();
                    else
                        one.SetAttributeValue("colId", at - made.Column);
                }
            }
            foreach (var sort in root.Elements(main + "sortState").Concat(root.Elements(main + "autoFilter").Elements(main + "sortState")).ToList())
                Sorted(sort, made with { Row = first, LastRow = newLast });
        });
        foreach (var (index, name) in added)
            Head(table, index, name);
        for (var i = 0; i < before.Count; i++)
        {
            var column = old.Column + i;
            if (before[i].Formula is { } formula && column >= made.Column && column <= made.LastColumn)
                Fill(sheet, new Formula(formula, first, column), before[i].Dynamic, last + 1, newLast, empty: true);
        }
        TableLooks.Rows(table, last + 1, newLast);
        // Rows a filter hid that are none of the table's any more are shown, and so is what a column's filter hid that is gone.
        if (filtered)
        {
            if (newLast < last)
                Filtering.Hide(sheet, old with { Row = newLast, LastRow = last }, []);
            if (lost.Count > 0)
                Filtering.Reapply(table);
        }
        return [.. added.Select(a => a.Index)];
    }

    /// <summary>What a sort names of the table's rows of data, as they are now; columns that are gone leave it.</summary>
    static void Sorted(XElement sort, RangeRef data)
    {
        foreach (var target in SortMarkup.Conditions(sort).Append(sort).ToList())
        {
            if ((string?)target.Attribute("ref") is not { } text || !RangeRef.TryParse(text, out var range))
                continue;
            if (target == sort)
                target.SetAttributeValue("ref", data.ToMarkup());
            else if (range.Column < data.Column || range.LastColumn > data.LastColumn)
                SortMarkup.Remove(target);
            else
                target.SetAttributeValue("ref", (range with { Row = data.Row, LastRow = data.LastRow }).ToMarkup());
        }
        if (!sort.HasElements)
            sort.Remove();
    }

    /// <summary>Gives cells of a column a formula as each of them reads it; only empty ones where that is asked for.</summary>
    internal static void Fill(Worksheet sheet, Formula formula, bool dynamic, int from, int to, bool empty)
    {
        for (var r = from; r <= to; r++)
        {
            if (empty && (!sheet[r, formula.Column].IsEmpty || sheet.HasFormula(r, formula.Column)))
                continue;
            // Each cell its own formula: Excel does not open a shared formula that names a table.
            var text = FormulaText.At(formula, r, formula.Column);
            if (dynamic)
                sheet.PutDynamicFormula(r, formula.Column, text);
            else
                sheet.PutFormula(r, formula.Column, text);
        }
    }

    /// <summary>Why a table cannot have a range: another table, a pivot table or an array formula lies in it.</summary>
    static string? Taken(Table table, RangeRef range)
    {
        var sheet = table.Sheet;
        if (sheet.Workbook.Tables.Any(t => t != table && ReferenceEquals(t.Sheet, sheet) && t.Range.Intersects(range)))
            return TableMaker.Overlap;
        if (sheet.Arrays.Values.Any(a => !a.Dynamic && !a.Range.IsSingleCell && a.Range.Intersects(range)))
            return TableMaker.ArrayInTable;
        return Refusals.PivotTables(sheet).Any(range.Intersects) ? Refusals.Pivot : null;
    }

    /// <summary>Whether cells hold nothing and belong to nothing, so that a table may have them.</summary>
    static bool Free(Worksheet sheet, RangeRef range)
    {
        if (!range.First.IsValid || !range.Last.IsValid || sheet.Workbook.Tables.Any(t => ReferenceEquals(t.Sheet, sheet) && t.Range.Intersects(range))
            || Refusals.PivotTables(sheet).Any(range.Intersects) || RangeEditor.Merges(sheet).Any(range.Intersects))
            return false;
        return Empty(sheet, range, null);
    }

    static bool Empty(Worksheet sheet, RangeRef range, RangeRef? but)
    {
        for (var r = range.Row; r <= range.LastRow; r++)
        {
            for (var c = range.Column; c <= range.LastColumn; c++)
            {
                if (but?.Contains(r, c) != true && (!sheet[r, c].IsEmpty || sheet.HasFormula(r, c)))
                    return false;
            }
        }
        return true;
    }

    /// <summary>
    /// Puts cells in for a table. Where Excel refuses that and the cells needed are empty, they are taken as they are
    /// (measured for the totals of a table with another partly below it).
    /// </summary>
    /// <returns>Whether cells were put in.</returns>
    static bool MakeRoom(LineEdit edit, RangeRef needed)
    {
        try
        {
            Refusals.Check(edit);
        }
        catch (InvalidOperationException) when (Free(edit.Sheet, needed))
        {
            return false;
        }
        CellEditor.Apply(edit);
        return true;
    }

    // ---------------------------------------------------------------- rows and columns

    public static int AddRow(Table table, int? before)
    {
        Unprotected(table);
        var (sheet, range) = (table.Sheet, table.Range);
        var (first, last) = table.DataRows;
        if (before is { } place && (place < 0 || place > (table.IsEmpty ? 0 : last - first + 1)))
            throw new ArgumentOutOfRangeException(nameof(before), before, $"The table has {(table.IsEmpty ? 0 : last - first + 1)} rows of data.");
        if (table.IsEmpty)
        {
            // The row that waits for the first data is that row.
            Change(table, root => root.SetAttributeValue("insertRow", null));
            foreach (var column in table.Columns)
            {
                if (column.Formula is { } formula)
                    Fill(sheet, new Formula(formula, first, range.Column + column.Index), column.Dynamic, first, first, empty: true);
            }
            Done(sheet);
            return first;
        }
        var at = first + (before ?? last - first + 1);
        if (at > first && at <= last)
        {
            CellEditor.Apply(new LineEdit(sheet, true, true, at, 1, range.Column, range.LastColumn) { Within = true });
            TableLooks.Rows(table, at, at);
            return at;
        }
        if (at == first)
        {
            // Ranges over all rows of data hold the new first one too; nothing else reaches over it.
            CellEditor.Apply(new LineEdit(sheet, true, true, at, 1, range.Column, range.LastColumn) { Plain = true });
            CellEditor.SharedFormats(sheet, at, new RangeRef(first + 1, range.Column, last + 1, range.LastColumn));
            if (table.HeaderRows == 0)
                TakeAbove(table, range with { LastRow = range.LastRow + 1 });
            Follow(table, new RowStretch(sheet, range.Column, range.LastColumn) { First = first + 1, Header = first + 1, Last = last + 1, NewFirst = first, NewLast = last + 1 }, null);
            TableLooks.Rows(table, at, at);
            Done(sheet);
            return at;
        }
        AddBelow(table, 1, true);
        return at;
    }

    /// <summary>Gives a table a number of rows more below those it has; the one that waits for the first data is the first of them.</summary>
    /// <param name="insert">Whether cells are put in for them, or those below are taken as they are.</param>
    internal static void AddRows(Table table, int count, bool insert)
    {
        if (count > 0 && table.IsEmpty)
        {
            AddRow(table, null);
            count--;
        }
        if (count > 0)
        {
            Unprotected(table);
            AddBelow(table, count, insert);
        }
    }

    static void AddBelow(Table table, int count, bool insert)
    {
        var (sheet, range) = (table.Sheet, table.Range);
        var (first, last) = table.DataRows;
        var at = last + 1;
        var edit = new LineEdit(sheet, true, true, at, count, range.Column, range.LastColumn);
        var line = range with { Row = at, LastRow = at + count - 1 };
        if (!insert || !MakeRoom(edit, line))
        {
            CellEditor.Formats(edit);
            SheetMarkup.Extend(sheet, line with { Row = last, LastRow = last }, line, true, SheetMarkup.Kinds.Conditions | SheetMarkup.Kinds.Validations);
        }
        if (table.TotalsRows == 0)
            Take(table, range with { LastRow = line.LastRow });
        else
            Follow(table, new RowStretch(sheet, range.Column, range.LastColumn) { First = first, Header = range.Row, Last = last, NewFirst = first, NewLast = line.LastRow }, null);
        TableLooks.Rows(table, at, line.LastRow);
        Done(sheet);
    }

    /// <summary>Takes a number of rows out of a table that has more than those.</summary>
    internal static void DeleteRows(Table table, int row, int count)
    {
        if (count <= 0)
            return;
        Unprotected(table);
        CellEditor.Apply(new LineEdit(table.Sheet, true, false, table.DataRows.First + row, count, table.Range.Column, table.Range.LastColumn));
    }

    /// <summary>Has the only row of a table wait for data, as in a new one.</summary>
    internal static void Wait(Table table) => Change(table, root => root.SetAttributeValue("insertRow", 1));

    /// <summary>Gives a table without totals fewer rows; the cells it leaves are cleared, and what is below stays where it is.</summary>
    internal static void Shrink(Table table, int rows)
    {
        Unprotected(table);
        var range = table.Range;
        var last = table.DataRows.First + rows - 1;
        Take(table, range with { LastRow = last });
        RangeEditor.Overwrite(table.Sheet, range with { Row = last + 1 }, CellClear.All);
        Done(table.Sheet);
    }

    /// <summary>A table without headers whose cells went down a row takes the row put in above them.</summary>
    static void TakeAbove(Table table, RangeRef range)
    {
        Change(table, root => root.SetAttributeValue("ref", range.ToMarkup()));
        foreach (var column in table.Columns)
        {
            if (column.Formula is { } formula)
                Fill(table.Sheet, new Formula(formula, range.Row, range.Column + column.Index), column.Dynamic, range.Row, range.Row, empty: true);
        }
    }

    public static void DeleteRow(Table table, int row)
    {
        Unprotected(table);
        var (sheet, range) = (table.Sheet, table.Range);
        var (first, last) = table.DataRows;
        if (table.IsEmpty)
            throw new InvalidOperationException(NoRow);
        if (row < 0 || row > last - first)
            throw new ArgumentOutOfRangeException(nameof(row), row, $"The table has {last - first + 1} rows of data.");
        if (last > first)
        {
            CellEditor.Apply(new LineEdit(sheet, true, false, first + row, 1, range.Column, range.LastColumn));
            return;
        }
        // The last row left waits for data again.
        RangeEditor.Overwrite(sheet, range with { Row = first, LastRow = first }, CellClear.Contents);
        Change(table, root => root.SetAttributeValue("insertRow", 1));
        Done(sheet);
    }

    /// <summary>The tables that lose all their rows of data to an edit and keep their header row.</summary>
    public static List<Table> Emptied(LineEdit edit) => edit is not { Rows: true, Insert: false } ? []
        : [.. edit.Sheet.Workbook.Tables.Where(t => ReferenceEquals(t.Sheet, edit.Sheet) && t.HeaderRows > 0 && edit.BandFirst <= t.Range.Column && edit.BandLast >= t.Range.LastColumn
            && t.DataRows.First >= edit.At && t.DataRows.Last <= edit.Last && t.Range.Row < edit.At)];

    /// <summary>
    /// Takes out rows with all the data of tables: one row less goes, and what stands in the one that stays goes instead. It waits for the tables' first data then (measured, with cells and
    /// with whole rows).
    /// </summary>
    public static void Empty(LineEdit edit, List<Table> tables)
    {
        var (sheet, band) = (edit.Sheet, new RangeRef(edit.At, edit.BandFirst, edit.At, edit.BandLast));
        if (edit.Count > 1)
            CellEditor.Apply(new LineEdit(sheet, true, false, edit.At + 1, edit.Count - 1, edit.BandFirst, edit.BandLast));
        else if (tables.Exists(t => t.IsEmpty))
            throw new InvalidOperationException(NoRow);
        else
            Refusals.Check(edit);
        RangeEditor.Overwrite(sheet, band, CellClear.Contents);
        foreach (var table in tables.Where(t => !t.IsEmpty))
            Change(table, root => root.SetAttributeValue("insertRow", 1));
        Done(sheet);
    }

    public static TableColumn AddColumn(Table table, int? before, string? name)
    {
        Unprotected(table);
        var (sheet, range, count) = (table.Sheet, table.Range, table.Columns.Count);
        var place = before ?? count;
        if (place < 0 || place > count)
            throw new ArgumentOutOfRangeException(nameof(before), before, $"The table has {count} columns.");
        var at = range.Column + place;
        if (at >= Grid.Columns)
            throw new InvalidOperationException(Refusals.OffSheet);
        var edit = new LineEdit(sheet, false, true, at, 1, range.Row, range.LastRow) { Plain = true };
        var line = range with { Column = at, LastColumn = at };
        if (place == count)
            MakeRoom(edit, line);
        else
            CellEditor.Apply(edit);
        if (place > 0)
            CellEditor.Formats(new LineEdit(sheet, false, true, at, 1, range.Row, range.LastRow));
        // Formats by condition and validations of the neighbour reach over the new column where they hold its last cell.
        var (from, holding) = place > 0 ? (at - 1, new CellRef(range.LastRow, at - 1)) : (at + 1, new CellRef(range.LastRow, at + 1));
        SheetMarkup.Extend(sheet, line with { Column = from, LastColumn = from }, line, false, SheetMarkup.Kinds.Conditions | SheetMarkup.Kinds.Validations, holding);
        if (place == 0 || place == count)
            Take(table, range with { LastColumn = range.LastColumn + 1 });
        TableLooks.Column(table, place);
        var made = table.Columns[place];
        if (!string.IsNullOrEmpty(name))
            Rename(table, place, RangeTables.Unique(name, table.Columns.Where(c => c != made).Select(c => c.Name).ToHashSet(StringComparer.OrdinalIgnoreCase)));
        Done(sheet);
        return made;
    }

    public static void DeleteColumn(TableColumn column)
    {
        var table = column.Table;
        Unprotected(table);
        var range = table.Range;
        CellEditor.Apply(new LineEdit(table.Sheet, false, false, range.Column + column.Index, 1, range.Row, range.LastRow));
    }

    // ---------------------------------------------------------------- headers

    public static void ShowHeaders(Table table, bool shown)
    {
        Unprotected(table);
        if (table.HeaderRows > 0 == shown)
            return;
        var (sheet, range) = (table.Sheet, table.Range);
        if (!shown)
        {
            var heads = range with { LastRow = range.Row };
            RangeEditor.Refuse(sheet, heads, merges: true, contents: true);
            if (Filtering.Range(table) != null)
                Filtering.Remove(table);
            Change(table, root =>
            {
                root.SetAttributeValue("ref", (range with { Row = range.Row + 1 }).ToMarkup());
                root.SetAttributeValue("headerRowCount", 0);
            });
            RangeEditor.Overwrite(sheet, heads, CellClear.All);
            Done(sheet);
            return;
        }
        // The headers take the row above where it is empty and no formula reads it (measured); else cells are put in.
        var above = range with { Row = range.Row - 1, LastRow = range.Row - 1 };
        var taken = Free(sheet, above) && !Enumerable.Range(range.Column, range.Columns).Any(c => sheet.Dependents(above.Row, c).Count > 0);
        var row = taken || !MakeRoom(new LineEdit(sheet, true, true, range.Row, 1, range.Column, range.LastColumn) { Plain = true }, above) ? range.Row - 1 : range.Row;
        var made = table.Range with { Row = row };
        Change(table, root =>
        {
            root.SetAttributeValue("ref", made.ToMarkup());
            root.SetAttributeValue("headerRowCount", null);
            if (root.Element(root.Name.Namespace + "autoFilter") == null)
                root.AddFirst(new XElement(root.Name.Namespace + "autoFilter", new XAttribute("ref", (made with { LastRow = made.LastRow - table.TotalsRows }).ToMarkup())));
        });
        for (var i = 0; i < table.Columns.Count; i++)
            Head(table, i, table.Columns[i].Name);
        TableLooks.Headers(table);
        Done(sheet);
    }

    // ---------------------------------------------------------------- totals

    /// <summary>The formula of a total as files write it; null for none and for one of the user's own.</summary>
    internal static string? Total(TableColumn column, TotalsFunction function) => function is TotalsFunction.None or TotalsFunction.Custom ? null
        : string.Create(CultureInfo.InvariantCulture, $"SUBTOTAL({subtotals[(int)function]},{column.Table.Name}[{RangeTables.Escape(column.Name)}])");

    public static void ShowTotals(Table table, bool shown)
    {
        Unprotected(table);
        if (table.TotalsRows > 0 == shown)
            return;
        var (sheet, range) = (table.Sheet, table.Range);
        if (!shown)
        {
            HideTotals(table);
            var line = range with { Row = range.LastRow };
            var edit = new LineEdit(sheet, true, false, range.LastRow, 1, range.Column, range.LastColumn);
            try
            {
                Refusals.Check(edit);
            }
            catch (InvalidOperationException)
            {
                // The cells below cannot go up: those of the totals are emptied.
                RangeEditor.Overwrite(sheet, line, CellClear.All);
                Done(sheet);
                return;
            }
            CellEditor.Apply(edit);
            Done(sheet);
            return;
        }
        if (range.LastRow + 1 >= Grid.Rows)
            throw new InvalidOperationException(Refusals.OffSheet);
        var below = range with { Row = range.LastRow + 1, LastRow = range.LastRow + 1 };
        MakeRoom(new LineEdit(sheet, true, true, below.Row, 1, range.Column, range.LastColumn) { Plain = true }, below);
        var fresh = false;
        Change(table, root =>
        {
            fresh = (string?)root.Attribute("totalsRowShown") is "0" or "false";
            root.SetAttributeValue("ref", (range with { LastRow = below.Row }).ToMarkup());
            root.SetAttributeValue("totalsRowCount", 1);
            root.SetAttributeValue("totalsRowShown", null);
        });
        if (fresh)
            FirstTotals(table);
        for (var i = 0; i < table.Columns.Count; i++)
            WriteTotal(table, i);
        TableLooks.Totals(table);
        Done(sheet);
    }

    /// <summary>
    /// What the row of totals says when a table shows it for the first time (measured): the last column's sum where all
    /// its cells that are filled hold numbers or formulas, else how many are filled; the word for totals in the first
    /// column of several. A column that was given something already keeps it.
    /// </summary>
    static void FirstTotals(Table table)
    {
        var (sheet, columns) = (table.Sheet, table.Columns);
        var (first, last) = table.DataRows;
        if (columns[^1] is { TotalsFunction: TotalsFunction.None, TotalsLabel: null })
        {
            var (numbers, others) = (false, false);
            for (var r = first; r <= last; r++)
            {
                var value = sheet[r, table.Range.LastColumn];
                if (sheet.HasFormula(r, table.Range.LastColumn) || value.IsNumber)
                    numbers = true;
                else
                    others |= !value.IsEmpty;
            }
            Change(table, root => Say(Columns(root)[^1], numbers && !others ? TotalsFunction.Sum : TotalsFunction.Count, null, null));
        }
        if (columns.Count > 1 && columns[0] is { TotalsFunction: TotalsFunction.None, TotalsLabel: null })
            Change(table, root => Say(Columns(root)[0], TotalsFunction.None, sheet.Workbook.Culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase) ? "Ergebnis" : "Total", null));
    }

    public static void SetTotal(TableColumn column, TotalsFunction function, string? label, string? formula)
    {
        var table = column.Table;
        Unprotected(table);
        if (formula != null)
        {
            formula = Read(table, formula, table.Range.LastRow, table.Range.Column + column.Index);
            function = Said(column, formula);
        }
        Change(table, root => Say(Columns(root)[column.Index], function, label, formula));
        if (table.TotalsRows > 0)
        {
            WriteTotal(table, column.Index);
            TableLooks.Total(table, column.Index);
        }
        Done(table.Sheet);
    }

    /// <summary>What a formula in a column's cell of totals is: the function whose formula it is, or one of the user's own.</summary>
    static TotalsFunction Said(TableColumn column, string formula)
    {
        for (var f = TotalsFunction.Sum; f < TotalsFunction.Custom; f++)
        {
            if (string.Equals(formula, Total(column, f), StringComparison.OrdinalIgnoreCase))
                return f;
        }
        return TotalsFunction.Custom;
    }

    /// <summary>Writes into a column of the part what the row of totals says of it.</summary>
    static void Say(XElement column, TotalsFunction function, string? label, string? formula)
    {
        var main = column.Name.Namespace;
        column.SetAttributeValue("totalsRowLabel", string.IsNullOrEmpty(label) ? null : RangeTables.Markup(label));
        column.SetAttributeValue("totalsRowFunction", function == TotalsFunction.None ? null : FunctionWords[(int)function]);
        column.Elements(main + "totalsRowFormula").Remove();
        if (function != TotalsFunction.Custom || formula == null)
            return;
        var element = new XElement(main + "totalsRowFormula", formula);
        if (column.Element(main + "calculatedColumnFormula") is { } calculated)
            calculated.AddAfterSelf(element);
        else
            column.AddFirst(element);
    }

    /// <summary>Writes into a column's cell of totals what the part says of it.</summary>
    static void WriteTotal(Table table, int index)
    {
        var (sheet, row, at, column) = (table.Sheet, table.Range.LastRow, table.Range.Column + index, table.Columns[index]);
        if (column.TotalsFormula is { } formula)
            sheet.PutFormula(row, at, formula);
        else
            sheet.PutValue(row, at, column.TotalsLabel is { } label ? CellValue.From(label) : CellValue.Empty);
    }

    /// <summary>
    /// Takes what a column's cell of totals holds into the table's part: a text or a number is its label, as text; a
    /// formula its function's or one of the user's own (measured: SUBTOTAL(109,Odd[Qty]) in Qty is its sum, with 9 in
    /// place of 109, or of another column, a formula of the user's).
    /// </summary>
    internal static void ReadTotal(Table table, int index)
    {
        var (sheet, row, at, column) = (table.Sheet, table.Range.LastRow, table.Range.Column + index, table.Columns[index]);
        if (sheet.Formula(row, at) is { } text)
        {
            var formula = text.StartsWith('=') ? text[1..] : text;
            Change(table, root => Say(Columns(root)[index], Said(column, formula), null, formula));
            return;
        }
        var value = sheet[row, at];
        var label = value.IsEmpty ? null : value.IsText ? value.Text : sheet.Text(row, at);
        if (label != null && !value.IsText)
            sheet.PutValue(row, at, CellValue.From(label));
        if (label != column.TotalsLabel || column.TotalsFunction != TotalsFunction.None)
            Change(table, root => Say(Columns(root)[index], TotalsFunction.None, label, null));
    }

    /// <summary>
    /// Takes the last row of a table a file says ends with totals for them: a text is a column's label, a formula its function's, whether it names the column or its cells,
    /// or one of the user's own. The cells stay as they are.
    /// </summary>
    internal static void TakeTotals(Table table)
    {
        Change(table, root =>
        {
            root.SetAttributeValue("totalsRowCount", 1);
            root.SetAttributeValue("totalsRowShown", null);
            var range = RangeRef.Parse((string)root.Attribute("ref")!);
            root.Element(root.Name.Namespace + "autoFilter")?.SetAttributeValue("ref", (range with { LastRow = range.LastRow - 1 }).ToMarkup());
        });
        var (sheet, row) = (table.Sheet, table.Range.LastRow);
        var (first, last) = table.DataRows;
        var said = table.Columns.Select((column, i) =>
        {
            var at = table.Range.Column + i;
            if (sheet.Formula(row, at) is not { } text)
                return (Function: TotalsFunction.None, Label: sheet[row, at] is { IsText: true } value ? value.Text : null, Formula: (string?)null);
            var formula = text.StartsWith('=') ? text[1..] : text;
            var (cells, asked) = (new RangeRef(first, at, last, at).ToMarkup(), formula.Replace("$", "", StringComparison.Ordinal));
            var function = Said(column, formula);
            for (var f = TotalsFunction.Sum; function == TotalsFunction.Custom && f < TotalsFunction.Custom; f++)
            {
                if (string.Equals(asked, string.Create(CultureInfo.InvariantCulture, $"SUBTOTAL({subtotals[(int)f]},{cells})"), StringComparison.OrdinalIgnoreCase))
                    function = f;
            }
            return (Function: function, Label: null, Formula: formula);
        }).ToList();
        Change(table, root =>
        {
            var columns = Columns(root);
            for (var i = 0; i < said.Count; i++)
                Say(columns[i], said[i].Function, said[i].Label, said[i].Formula);
        });
    }

    // ---------------------------------------------------------------- calculated columns

    public static void SetFormula(TableColumn column, string? formula)
    {
        var table = column.Table;
        Unprotected(table);
        var (first, last) = table.DataRows;
        var at = table.Range.Column + column.Index;
        if (formula != null)
            formula = Read(table, formula, first, at);
        Calculate(table, column.Index, formula, false);
        if (formula != null && !table.IsEmpty)
            Fill(table.Sheet, new Formula(formula, first, at), false, first, last, empty: false);
        Done(table.Sheet);
    }

    /// <summary>A formula given for one of a table's cells as files write it, without the equals sign.</summary>
    /// <exception cref="FormatException">The text is no formula.</exception>
    static string Read(Table table, string formula, int row, int column)
    {
        formula = formula.StartsWith('=') ? formula[1..] : formula;
        if (FormulaParser.TryParse(formula, row, column) == null)
            throw new FormatException($"'{formula}' is no formula.");
        return table.Sheet.Workbook.Completed(formula, table.Sheet, row, column, table);
    }

    /// <summary>Writes a column's formula into the table's part.</summary>
    static void Calculate(Table table, int index, string? formula, bool dynamic) => Change(table, root =>
    {
        var (column, main) = (Columns(root)[index], root.Name.Namespace);
        column.Elements(main + "calculatedColumnFormula").Remove();
        if (formula != null)
            column.AddFirst(new XElement(main + "calculatedColumnFormula", dynamic ? new XAttribute("array", 1) : null, formula));
    });

    // ---------------------------------------------------------------- the end of a table

    public static void ConvertToRange(Table table)
    {
        var book = Unprotected(table);
        var sheet = table.Sheet;
        if (Filtering.Range(table) != null)
            Filtering.Remove(table);
        OwnLooks(sheet, table.Range, alone: false);
        var name = table.Name;
        Model.ModelParts.Follow(book.Names, table);
        Follow(table, null, (node, holder, row, column) =>
        {
            var mine = node.Table != null ? string.Equals(node.Table, name, StringComparison.OrdinalIgnoreCase) : holder != null && ReferenceEquals(book.Tables.At(holder, row, column), table);
            if (!mine || StructuredReference.Parse(node.Table, node.Specifier) is not { } reference)
                return null;
            // The formula's own row stays its own: $B3. A name's is the row of the cell that uses it.
            var line = holder == null && reference.ThisRow ? table.DataRows.First : row;
            if (reference.Area(table, line, out var area) is { } error)
                return new ErrorNode(error, CellErrors.Text(error)) { Space = node.Space };
            var (one, two) = reference.ThisRow ? (0, 0) : (area.Row, area.LastRow);
            return new RefNode
            {
                Space = node.Space, Sheet = ReferenceRewriter.Prefix(sheet), Kind = area.IsSingleCell ? RefKind.Cell : RefKind.Area,
                Row1 = one, Row2 = two, RowAbsolute1 = !reference.ThisRow, RowAbsolute2 = !reference.ThisRow,
                Column1 = area.Column, Column2 = area.LastColumn, ColumnAbsolute1 = true, ColumnAbsolute2 = true,
            };
        });
        RangeTables.Remove(book, [table]);
        Done(sheet);
    }

    /// <summary>
    /// Gives cells of tables the looks they have from their table's style as formats of their own: those of a table made
    /// a range, where a line between two cells is the lower one's or the right one's (measured for rows), and those moved
    /// out of one, which stand alone and take all lines around them (measured too).
    /// </summary>
    internal static void OwnLooks(Worksheet sheet, RangeRef range, bool alone)
    {
        var tables = sheet.StyledTables;
        if (tables.IsEmpty)
            return;
        var styles = sheet.Workbook.Styles;
        var looks = new Dictionary<(int, CellFont, CellFill, Styles.CellBorder), int>();
        for (var r = range.Row; r <= range.LastRow; r++)
        {
            for (var c = range.Column; c <= range.LastColumn; c++)
            {
                var own = sheet.Style(r, c);
                var shown = tables.Apply(r, c, own);
                if (ReferenceEquals(own, shown))
                    continue;
                var border = shown.Border;
                if (!alone)
                {
                    if (r < range.LastRow && own.Border.Bottom.Style == BorderStyle.None && tables.Apply(r + 1, c, sheet.Style(r + 1, c)).Border.Top.Style != BorderStyle.None)
                        border = border with { Bottom = own.Border.Bottom };
                    if (c < range.LastColumn && own.Border.Right.Style == BorderStyle.None && tables.Apply(r, c + 1, sheet.Style(r, c + 1)).Border.Left.Style != BorderStyle.None)
                        border = border with { Right = own.Border.Right };
                }
                var index = sheet.StyleIndex(r, c);
                var key = (index, shown.Font, shown.Fill, border);
                if (!looks.TryGetValue(key, out var made))
                    looks[key] = made = styles.EnsureChanged(index, Difference(own, shown.Font, shown.Fill, border));
                if (made != index)
                    sheet.Formatted(r, c).Style = made;
            }
        }
    }

    /// <summary>What a cell's format has to change to be another in its font, fill and lines.</summary>
    static FormatChange Difference(CellFormat own, CellFont look, CellFill fill, Styles.CellBorder border)
    {
        var font = own.Font;
        return new FormatChange
        {
            FontName = font.Name != look.Name ? look.Name : null,
            FontSize = font.Size != look.Size ? look.Size : null,
            Bold = font.Bold != look.Bold ? look.Bold : null,
            Italic = font.Italic != look.Italic ? look.Italic : null,
            Strike = font.Strike != look.Strike ? look.Strike : null,
            Underline = font.Underline != look.Underline ? look.Underline : null,
            FontColor = font.Color != look.Color ? look.Color : null,
            Fill = own.Fill == fill ? null : fill.Pattern == FillPattern.Solid ? fill with { Background = fill.Foreground } : fill,
            Border = own.Border != border ? border : null,
        };
    }

    public static void Delete(Table table)
    {
        var book = Unprotected(table);
        var (sheet, range) = (table.Sheet, table.Range);
        RangeEditor.Refuse(sheet, range, merges: true, contents: true);
        if (Filtering.Range(table) != null)
            Filtering.Remove(table);
        Follow(table, null, TableEdits.Lost(book, [table], []));
        RangeTables.Remove(book, [table]);
        RangeEditor.Overwrite(sheet, range, CellClear.All);
        Done(sheet);
    }

    /// <summary>
    /// Takes the tables away all of whose cells are cleared of what they hold, header and totals among them, as the Delete key
    /// does, and a program that gives all of them values, formulas or nothing, also the table's own: what names them is #REF! (measured with
    /// ClearContents, Clear and arrays; a table that keeps its totals stays one, and copying and filling over it does not take it away).
    /// </summary>
    public static void Emptied(Worksheet sheet, RangeRef range)
    {
        var book = sheet.Workbook;
        var gone = book.Tables.Where(t => ReferenceEquals(t.Sheet, sheet) && range.Contains(t.Range)).ToHashSet();
        if (gone.Count == 0)
            return;
        foreach (var table in gone)
        {
            if (Filtering.Range(table) != null)
                Filtering.Remove(table);
        }
        Follow(gone.First(), null, TableEdits.Lost(book, gone, []));
        RangeTables.Remove(book, gone);
    }

    // ---------------------------------------------------------------- what is written and typed

    /// <summary>
    /// Keeps a table right whose cell was given a new content: a header cell names its column, a cell of totals says
    /// what stands there, data in the row that waited for it are the table's first.
    /// </summary>
    public static void Written(Worksheet sheet, int row, int column)
    {
        var book = sheet.Workbook;
        if (book.Tables.At(sheet, row, column) is not { } table)
            return;
        var (range, index) = (table.Range, column - table.Range.Column);
        if (index >= table.Columns.Count)
            return;
        if (table.HeaderRows > 0 && row == range.Row)
        {
            var text = HeadText(sheet, row, column);
            if (text.Length == 0)
                text = RangeTables.Unique(RangeTables.Word(book), table.Columns.Where((_, i) => i != index).Select(c => c.Name).ToHashSet(StringComparer.OrdinalIgnoreCase), numbered: true);
            else if (text.Length > RangeTables.LongestName)
                text = text[..RangeTables.LongestName];
            if (text == table.Columns[index].Name)
                Head(table, index, text);
            else
                Rename(table, index, text);
        }
        else if (table.TotalsRows > 0 && row == range.LastRow)
            ReadTotal(table, index);
        else if (table.IsEmpty && (!sheet[row, column].IsEmpty || sheet.HasFormula(row, column)))
        {
            Change(table, root => root.SetAttributeValue("insertRow", null));
            foreach (var calculated in table.Columns)
            {
                if (calculated.Formula is { } formula)
                    Fill(sheet, new Formula(formula, row, range.Column + calculated.Index), calculated.Dynamic, row, row, empty: true);
            }
        }
        else
            return;
        Done(sheet);
    }

    /// <summary>What a cell says as the name of a column: its text, a formula's result as one.</summary>
    static string HeadText(Worksheet sheet, int row, int column)
    {
        if (sheet.Formula(row, column) is { } formula)
        {
            var result = sheet.Workbook.Evaluate(formula, sheet, row, column);
            return result.IsEmpty ? "0" : RangeTables.Text(result, sheet.Workbook);
        }
        var value = sheet[row, column];
        return value.IsEmpty ? "" : value.IsText ? value.Text : sheet.Text(row, column);
    }

    /// <summary>
    /// Tables that cells were put onto by filling or pasting take those that reach beyond them: down where they lie in
    /// the table's columns and it has no totals, to the right (filled ones) where they lie in its rows.
    /// </summary>
    public static void Grow(Worksheet sheet, RangeRef placed, bool right)
    {
        if (sheet.Workbook.Tables.Count == 0)
            return;
        // Cells put right below or beside a table are taken as those are that somebody types there (measured for a copy below).
        if (Growth(sheet, placed) is var (below, taking) && !Empty(sheet, placed, null))
        {
            var totals = below.TotalsRows;
            var added = Take(below, taking);
            if (totals > 0)
                added.ForEach(index => ReadTotal(below, index));
            return;
        }
        foreach (var table in sheet.Workbook.Tables.Where(t => ReferenceEquals(t.Sheet, sheet) && t.Range.Intersects(placed)).ToList())
        {
            var range = table.Range;
            var made = placed.Column >= range.Column && placed.LastColumn <= range.LastColumn && placed.LastRow > range.LastRow && table.TotalsRows == 0 ? range with { LastRow = placed.LastRow }
                : right && placed.Row >= range.Row && placed.LastRow <= range.LastRow && placed.LastColumn > range.LastColumn ? range with { LastColumn = placed.LastColumn } : range;
            if (made == range || Taken(table, made) != null)
                continue;
            var added = Take(table, made);
            if (table.TotalsRows > 0)
                added.ForEach(index => ReadTotal(table, index));
        }
    }

    /// <summary>
    /// The table that takes cells something is put into right below or beside it, and the range it has then (measured):
    /// the rows below the last of a table without totals, the columns right of the last in the table's rows, where all
    /// other cells of these rows or columns within the table are empty.
    /// </summary>
    static (Table Table, RangeRef Range)? Growth(Worksheet sheet, RangeRef cells)
    {
        var book = sheet.Workbook;
        if (!book.ExtendTables || book.Tables.Count == 0 || Refusals.Protection(sheet) != null || book.Tables.At(sheet, cells.Row, cells.Column) != null)
            return null;
        foreach (var table in book.Tables)
        {
            if (!ReferenceEquals(table.Sheet, sheet))
                continue;
            var range = table.Range;
            RangeRef lines, made;
            if (cells.Row == range.LastRow + 1 && cells.Column >= range.Column && cells.LastColumn <= range.LastColumn && table.TotalsRows == 0)
                (lines, made) = (range with { Row = cells.Row, LastRow = cells.LastRow }, range with { LastRow = cells.LastRow });
            else if (cells.Column == range.LastColumn + 1 && cells.Row >= range.Row && cells.LastRow <= range.LastRow)
                (lines, made) = (range with { Column = cells.Column, LastColumn = cells.LastColumn }, range with { LastColumn = cells.LastColumn });
            else
                continue;
            if (Taken(table, made) == null && Empty(sheet, lines, cells))
                return (table, made);
        }
        return null;
    }

    /// <summary>
    /// Takes what a program puts into cells, with what Excel does to the tables around them (measured with macros): a table takes the rows below it or the columns beside it that the
    /// cells begin, a formula below the data too, which is no total here; one for a column whose other cells are empty or have the column's formula is the formula of them all.
    /// </summary>
    /// <param name="alone">Whether no other cells are given something with these: only then a table takes those beside it (measured).</param>
    public static void Give(Worksheet sheet, RangeRef cells, bool alone, Action take)
    {
        var book = sheet.Workbook;
        Emptied(sheet, cells);
        if (book.Tables.Count == 0)
        {
            take();
            return;
        }
        var growth = alone ? Growth(sheet, cells) : null;
        if (growth is var (beside, _) && cells.Column > beside.Range.LastColumn)
        {
            book.Taking = (sheet, cells.Row, cells.Column, beside);
            try
            {
                take();
            }
            finally
            {
                book.Taking = null;
            }
        }
        else
            take();
        if (growth is var (table, range) && !Empty(sheet, cells, null))
        {
            var totals = table.TotalsRows;
            var added = Take(table, range);
            if (totals > 0)
                added.ForEach(index => ReadTotal(table, index));
            Done(sheet);
        }
        if (!book.FillTableFormulas)
            return;
        foreach (var holder in book.Tables.Where(t => ReferenceEquals(t.Sheet, sheet) && t.Range.Intersects(cells)).ToList())
        {
            var (first, last) = holder.DataRows;
            var row = Math.Max(first, cells.Row);
            for (var c = Math.Max(cells.Column, holder.Range.Column); row <= Math.Min(last, cells.LastRow) && c <= Math.Min(cells.LastColumn, holder.Range.LastColumn); c++)
            {
                if (sheet.HasFormula(row, c))
                    FillColumn(holder, c - holder.Range.Column, row, cells);
            }
        }
    }

    /// <summary>
    /// Takes a text typed into a cell, with what Excel's AutoCorrect does to the tables around it: a table takes the row
    /// or the column the cell begins; a formula typed below the data is its total; one typed into a column whose other
    /// cells are empty or have the column's formula is the formula of them all.
    /// </summary>
    public static void Type(Worksheet sheet, int row, int column, string text, Action take)
    {
        var book = sheet.Workbook;
        var growth = text.Length == 0 ? null : Growth(sheet, new RangeRef(row, column, row, column));
        if (growth is var (beside, _) && column > beside.Range.LastColumn)
        {
            // A formula may name columns of the table by themselves ([@Qty]) as if it had the cell already.
            book.Taking = (sheet, row, column, beside);
            try
            {
                take();
            }
            finally
            {
                book.Taking = null;
            }
        }
        else
            take();
        var formula = sheet.HasFormula(row, column);
        if (growth is var (table, range))
        {
            if (range.LastRow > table.Range.LastRow && formula)
            {
                HideTotalsOfOthers(table);
                TakeTotals(table, [column - range.Column]);
                Done(sheet);
                return;
            }
            var totals = table.TotalsRows;
            var added = Take(table, range);
            if (totals > 0)
                added.ForEach(index => ReadTotal(table, index));
            Done(sheet);
        }
        if (formula && book.FillTableFormulas && book.Tables.At(sheet, row, column) is { } holder)
            FillColumn(holder, column - holder.Range.Column, row);
    }

    /// <summary>A row of totals that comes of a formula typed below the data says nothing but that formula.</summary>
    static void HideTotalsOfOthers(Table table) => Change(table, root =>
    {
        foreach (var column in Columns(root))
            Say(column, TotalsFunction.None, null, null);
    });

    /// <summary>
    /// Gives a formula typed into one cell of a column to all of its data, where the others are empty or have the
    /// column's own; not one that would name cells beyond the sheet's edge in one of them (measured: =A3*2 typed into
    /// the seventh row of a table that begins in the first stays that cell's).
    /// </summary>
    /// <param name="given">The cells a program gave the formula at once: those do not stand in its way.</param>
    static void FillColumn(Table table, int index, int row, RangeRef? given = null)
    {
        var (sheet, at) = (table.Sheet, table.Range.Column + index);
        var (first, last) = table.DataRows;
        var dynamic = sheet.IsDynamicArray(row, at);
        if (row < first || row > last || index >= table.Columns.Count || !dynamic && sheet.Filling(row, at) != null || sheet.Formula(row, at) is not { } typed)
            return;
        var own = table.Columns[index].Formula is { } known ? new Formula(known, first, at) : null;
        var formula = new Formula(typed.TrimStart('='), row, at);
        if (given != null && own != null && FormulaText.At(formula, first, at) == own.Text)
            return;
        for (var r = first; r <= last; r++)
        {
            if (r == row || sheet[r, at].IsEmpty && !sheet.HasFormula(r, at))
                continue;
            var there = sheet.Formula(r, at)?.TrimStart('=');
            if ((own == null || there != FormulaText.At(own, r, at)) && (given?.Contains(r, at) != true || there != FormulaText.At(formula, r, at)))
                return;
        }
        if (FormulaText.Parts(formula) is { } parts && new Checking.CheckedFormula(parts).References.Exists(r => Leaves(r.Cells.Row1, r.Cells.RowAbsolute1) || Leaves(r.Cells.Row2, r.Cells.RowAbsolute2)))
            return;
        Calculate(table, index, FormulaText.At(formula, first, at), dynamic);
        Fill(sheet, formula, dynamic, first, last, empty: false);
        Done(sheet);

        bool Leaves(int distance, bool stays) => !stays && (first + distance < 0 || last + distance >= Grid.Rows);
    }

    // ---------------------------------------------------------------- the part

    /// <summary>The table's workbook, all sheets loaded; refused where the table's sheet is protected.</summary>
    static Workbook Unprotected(Table table)
    {
        RangeEditor.Ready(table.Sheet);
        return Refusals.Protection(table.Sheet) == null ? table.Sheet.Workbook : throw new InvalidOperationException(Refusals.Protected);
    }

    internal static List<XElement> Columns(XElement root) =>
        [.. root.Element(root.Name.Namespace + "tableColumns")?.Elements(root.Name.Namespace + "tableColumn") ?? throw new InvalidOperationException("The table has no columns.")];

    /// <summary>Changes what the table's part says of nothing in the cells or formulas.</summary>
    internal static void Change(Table table, Action<XElement> change, bool alone)
    {
        Change(table, change);
        if (alone)
            Done(table.Sheet);
    }

    /// <summary>Changes the table's part; the table is what it says from then on.</summary>
    internal static void Change(Table table, Action<XElement> change)
    {
        var book = table.Sheet.Workbook;
        var document = book.Package.ReadXml(table.Part);
        change(document.Root!);
        book.Package.Replace(table.Part, PackageParts.Bytes(document));
        book.TablesChanged();
    }

    /// <summary>Carries a change of the table through all formulas: rows of data that end elsewhere, references into the table that read otherwise.</summary>
    static void Follow(Table table, RowStretch? stretch, Func<TableRefNode, Worksheet?, int, int, Node?>? tables)
    {
        var book = table.Sheet.Workbook;
        CellEdit edit = stretch ?? RowStretch.None(table.Sheet);
        CellEditor.Follow(book, new ReferenceRewriter(book, edit) { Tables = tables }, edit);
    }

    static void Done(Worksheet sheet)
    {
        NamedViewPart.Settle(sheet);
        sheet.MarkupChanged();
        sheet.Touch();
        sheet.Workbook.FormulasChanged = true;
        sheet.Workbook.Edited();
        sheet.Workbook.Revision++;
    }
}
