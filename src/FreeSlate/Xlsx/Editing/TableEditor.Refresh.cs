using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Queries;
using FreeSlate.Xlsx.Sorting;
using FreeSlate.Xlsx.Strings;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Editing;

// Tables filled from outside the workbook, whose rows are put in anew (measured with queries over #table refreshed in turn,
// XlsxCheck make 46). A refresh goes as Excel's does:
// - Columns are known again by their names in the source, whatever their headers say. The cells of one that is gone are taken
//   out of the table's rows, and what names them is #REF!. Whole columns of the sheet are put in behind the last one for new
//   ones, and then the columns are put into the source's order one after the other; the user's own keep their places.
// - Rows are put in before the last one or taken out before it, so that ranges over the data reach over all of it (see
//   RefreshStyle for the other ways). The formulas of the user's own columns go on.
// - Formats stay where they are, counted from the first row, whatever becomes of the rows; new rows take what all cells of
//   their column have in common, lines excepted, and types that are shown by a format of their own (dates and times) theirs.
// - Names of headers are the source's again, the sort and the filters are applied to the new rows.
// - Where columns are not to be known again by their names (QueryTable.KeepColumns), they are filled by their places: more of
//   them come behind the last one and look like it, fewer leave columns without contents that are the user's own from then
//   on. Formats stay where they are, but a column whose name is a new one is shown as its type is; new rows have none, and with
//   them the columns lose theirs.
static partial class TableEditor
{
    /// <summary>A column of a table that is refreshed.</summary>
    sealed class Filling
    {
        /// <summary>What the query table's part says of it; null for a column put in now.</summary>
        public QueryField? Field;

        /// <summary>The place of the source's column that fills it; -1 for none: it is the user's own, or gone.</summary>
        public int Source = -1;

        /// <summary>Whether it holds the numbers of the rows.</summary>
        public bool Numbers;

        /// <summary>Whether it is put in now, so that its cells hold nothing yet.</summary>
        public bool New => Field == null;

        /// <summary>Whether what fills it is new, so that it is shown as its type is.</summary>
        public bool Fresh;

        /// <summary>Whether a column of the source filled it and none does any more: it stays, empty, as one of the user's own.</summary>
        public bool Left;

        /// <summary>Whether its table is filled for the first time, with <see cref="Formats"/> that say what its cells get.</summary>
        public bool First;

        /// <summary>The formats its cells of data had, from the first, and the one new cells get.</summary>
        public int[] Formats = [];

        public int Look;

        /// <summary>What the table's part keeps as the format of its data.</summary>
        public FormatChange Kept = new();

        /// <summary>Whether the source is known to have given values of another type when it filled it last.</summary>
        public bool Changed;

        public bool Filled => Source >= 0 || Numbers;
    }

    /// <summary>The most characters a header has.</summary>
    const int MostName = 255;

    /// <summary>
    /// Puts the rows of a source into the table they belong to. The workbook is changed as far as it came where the edit is
    /// refused: the caller takes that back.
    /// </summary>
    /// <param name="before">The types the source's columns had when the table was filled last, by their names; none where nobody knows.</param>
    /// <param name="first">Whether the table was made for these rows and holds nothing yet: the cells below it are free.</param>
    /// <returns>Whether rows are missing because the sheet ends before them (measured: no error, in every style).</returns>
    internal static bool Refresh(QueryTable query, SourceCells source, IReadOnlyDictionary<string, SourceType> before, bool first = false)
    {
        var table = query.Table!;
        var book = Unprotected(table);
        var sheet = table.Sheet;
        source = source.Leading(Grid.Rows - table.DataRows.First - table.TotalsRows);
        var filtered = Filtering.Range(table) is { } filter && Filtering.Markup(table)!.Elements().Any(e => e.Name.LocalName == "filterColumn") ? filter : (RangeRef?)null;
        if (filtered is { } hidden)
            Filtering.Hide(sheet, hidden, []);

        var (moved, columns) = (0, table.Columns.Count);
        var filling = first ? MakeRoom(query, table, source) : Arrange(query, table, source.Columns, out moved);
        var (from, last) = table.DataRows;
        var (now, old) = (source.Rows.Count, first || table.IsEmpty ? 0 : last - from + 1);
        var (resized, plain) = (!first && (now != old || filling.Count < columns || filling.Exists(f => f.New)), !query.KeepColumns && now > old);
        var looks = Kept(table);
        for (var i = 0; i < filling.Count; i++)
        {
            var (one, column) = (filling[i], table.Range.Column + i);
            var like = !one.New ? one : !first && !query.KeepColumns && i > 0 ? filling[i - 1] : null;
            if (like == null)
                continue;
            one.Kept = one.New ? like.Kept : looks[i];
            if (!query.KeepFormats && one.Filled)
                continue;
            one.Formats = one.New ? like.Formats : [.. Enumerable.Range(from, last - from + 1).Select(r => sheet.FormatIndex(r, column))];
            one.Look = plain ? 0 : book.Styles.EnsureChanged(0, one.Kept);
        }
        Rows(table, now, first ? RefreshStyle.Overwrite : query.Style);
        Rename(table, Names(table, filling, source));
        for (var i = 0; table.HeaderRows > 0 && i < filling.Count; i++)
        {
            // Links of headers go as those of the data do (measured).
            if (filling[i].Filled)
                RangeEditor.RemoveLinks(sheet, new RangeRef(table.Range.Row, table.Range.Column + i, table.Range.Row, table.Range.Column + i));
        }
        Write(table, filling, source);
        // The formats are given by the places the rows have after the sort (measured: a red first row and a bold last one stay
        // the first and the last, whatever rows the sort puts there).
        SortAgain(table);
        Formats(query, table, filling, source, before, old, resized);
        Describe(query, table, filling, source, moved, plain);
        // Where formats are not kept, the columns keep their widths too as the table is filled for the first time and as long as
        // it stays as large as it was (measured).
        if (query.FitColumns && (query.KeepFormats || resized))
        {
            sheet.FitFilled(Fitted(table.Range));
            RowsByContent(sheet, table.Range.Row, table.Range.LastRow);
        }
        if (filtered != null)
            Filtering.Reapply(table);
        Done(sheet);
        return source.Cut;
    }

    /// <summary>The names the headers get by the places of their columns: the source's, and Excel's own for columns nothing fills any more.</summary>
    static Dictionary<int, string> Names(Table table, List<Filling> filling, SourceCells source)
    {
        var headings = Headings(source.Columns);
        var made = Enumerable.Range(0, filling.Count).Where(i => filling[i].Filled).ToDictionary(i => i, i => filling[i].Numbers ? RowNumbers : headings[filling[i].Source]);
        var taken = made.Values.Concat(table.Columns.Where((_, i) => !made.ContainsKey(i) && !filling[i].Left).Select(c => c.Name)).ToHashSet(StringComparer.OrdinalIgnoreCase);
        for (var i = 0; i < filling.Count; i++)
        {
            if (filling[i].Left)
                taken.Add(made[i] = RangeTables.Unique(RangeTables.Word(table.Sheet.Workbook), taken, numbered: true));
        }
        return made;
    }

    static bool Held(Worksheet sheet, int row, int column) => !sheet[row, column].IsEmpty || sheet.HasFormula(row, column);

    /// <summary>
    /// Makes the table a source is loaded into for the first time, of one column and a row that waits for data, as Excel does
    /// it (measured with ListObjects.Add among other cells). Where its header would stand on something, a whole column of the
    /// sheet is put in for it; where the cell below holds something, that goes down one row.
    /// </summary>
    internal static Table Placed(Worksheet sheet, CellRef at, string name)
    {
        if (Refusals.Protection(sheet) != null)
            throw new InvalidOperationException(Refusals.Protected);
        if (sheet.Workbook.Tables.Any(t => ReferenceEquals(t.Sheet, sheet) && t.Range.Contains(at.Row, at.Column)))
            throw new InvalidOperationException(TableMaker.Overlap);
        TableMaker.CheckName(sheet.Workbook, name);
        if (at.Row + 1 >= Grid.Rows)
            throw new InvalidOperationException(Refusals.OffSheet);
        if (Held(sheet, at.Row, at.Column))
            CellEditor.Apply(new LineEdit(sheet, false, true, at.Column, 1, 0, Grid.Rows - 1));
        else if (Held(sheet, at.Row + 1, at.Column))
            CellEditor.Apply(new LineEdit(sheet, true, true, at.Row + 1, 1, at.Column, at.Column));
        sheet.PutValue(at.Row, at.Column, CellValue.From(name));
        return TableMaker.Make(sheet, new RangeRef(at.Row, at.Column, at.Row, at.Column), name, headers: true);
    }

    /// <summary>
    /// Has a table that was made for a source's rows take the cells it needs (measured): cells are put in for its rows but one,
    /// in all the columns it takes, where the first column holds something in them; then whole columns of the sheet for the
    /// source's columns but one, where the others hold something, and one more for the numbers of the rows where the last still
    /// does. Cells that have nothing but formats are no reason to move them.
    /// </summary>
    static List<Filling> MakeRoom(QueryTable query, Table table, SourceCells source)
    {
        var (sheet, at) = (table.Sheet, table.Range.First);
        var filling = source.Columns.Select((_, i) => new Filling { Source = i }).ToList();
        if (query.RowNumbers)
            filling.Insert(0, new Filling { Numbers = true });
        var (first, rows, columns, given) = (at.Row + 1, Math.Max(source.Rows.Count, 1), filling.Count, source.Columns.Count);
        if (at.Column + columns > Grid.Columns)
            throw new InvalidOperationException(Refusals.OffSheet);
        var waiting = sheet.FormatIndex(first, at.Column);
        bool Holds(int row, int column, int count)
        {
            for (var r = row; r < Math.Min(first + rows, sheet.Cells.RowCount); r++)
            {
                for (var c = at.Column + column; c < at.Column + column + count; c++)
                {
                    if (Held(sheet, r, c))
                        return true;
                }
            }
            return false;
        }
        if (Holds(first, 0, 1))
            PutRowsIn(table, first, rows - 1, at.Column, at.Column + columns - 1);
        var put = 0;
        if (given > 1 && Holds(at.Row, 1, given - 1))
            PutIn(table, 0, put = given - 1, RefreshStyle.InsertCells);
        if (query.RowNumbers && Holds(at.Row, given, 1))
        {
            PutIn(table, 0, 1, RefreshStyle.InsertCells);
            put++;
        }
        if (table.Columns.Count < columns)
            Take(table, table.Range with { LastColumn = at.Column + columns - 1 });
        FirstLooks(query, table, filling, waiting, put, rows);
        return filling;
    }

    /// <summary>
    /// What the cells of a table look like that is filled for the first time (measured with cells formatted before): the format
    /// of the cell in which the table began goes over those the first row has in the other columns (yellow over none and over
    /// green; 0.00 beside bold is 0.00 and bold), and where that cell has none, each column has its own first one. All rows get
    /// it, but for the number's format where they are several; other columns than the first keep what cells further down have
    /// that it says nothing of. Lines stay where they are.
    /// </summary>
    /// <param name="waiting">The format of the cell that waited for data.</param>
    /// <param name="at">The place of its column among the table's.</param>
    static void FirstLooks(QueryTable query, Table table, List<Filling> filling, int waiting, int at, int rows)
    {
        var (sheet, styles, first) = (table.Sheet, table.Sheet.Workbook.Styles, table.Range.Row + 1);
        var look = Shared(styles, [waiting], 1, new FormatChange());
        for (var i = 0; i < filling.Count; i++)
        {
            var (one, column) = (filling[i], table.Range.Column + i);
            one.First = one.Fresh = true;
            if (!query.KeepFormats)
                continue;
            var top = i < at ? 0 : i == at ? waiting : sheet.FormatIndex(first, column);
            one.Kept = look.Parts != 0 ? look : Shared(styles, [top], 1, new FormatChange());
            if (rows > 1)
                one.Kept = one.Kept with { NumberFormat = null };
            var changed = new Dictionary<int, int>();
            int Below(int row)
            {
                var had = i <= at ? 0 : sheet.FormatIndex(row, column);
                return changed.TryGetValue(had, out var made) ? made : changed[had] = styles.EnsureChanged(had, one.Kept);
            }
            one.Formats = [look.Parts != 0 && i != at ? styles.EnsureChanged(top, look) : top, .. Enumerable.Range(first + 1, Math.Max(Math.Min(first + rows, sheet.Cells.RowCount) - first - 1, 0)).Select(Below)];
            one.Look = Below(Math.Min(first + rows, Grid.Rows) - 1);
        }
    }

    /// <summary>
    /// The cells the columns of refreshed data are made as wide as: those of the data and of the two rows below (measured: a
    /// long word directly below or with one empty row between counts, one row further down and above the data it does not).
    /// </summary>
    internal static RangeRef Fitted(RangeRef range) => range with { LastRow = Math.Min(range.LastRow + 2, Grid.Rows - 1) };

    /// <summary>Takes the heights a user gave away from rows, which are as high as what they hold again.</summary>
    internal static void RowsByContent(Worksheet sheet, int first, int last)
    {
        for (var r = first; r <= Math.Min(last, sheet.Cells.RowCount - 1); r++)
        {
            if (sheet.Cells.Row(r) is not { } line || (line.Flags & RowFlags.CustomHeight) == 0)
                continue;
            var row = sheet.Cells.Edit(r)!;
            row.Flags &= ~RowFlags.CustomHeight;
            row.Height = double.NaN;
        }
    }

    /// <summary>The name of the column that holds the numbers of the rows, in every language.</summary>
    const string RowNumbers = "_RowNum";

    /// <summary>
    /// The names the headers get: the source's own, one that differs from another by nothing but the case of its letters with
    /// a number behind it that no name of the source has (measured: a, A, a2 are a, A3, a2). A name without a letter is
    /// Column1, in English everywhere.
    /// </summary>
    static string[] Headings(IReadOnlyList<SourceColumn> columns)
    {
        var said = columns.Select((c, i) => c.Name.Length == 0 ? "Column" + (i + 1).ToString(CultureInfo.InvariantCulture) : c.Name.Length > MostName ? c.Name[..MostName] : c.Name).ToArray();
        var (taken, seen) = (said.ToHashSet(StringComparer.OrdinalIgnoreCase), new HashSet<string>(StringComparer.OrdinalIgnoreCase));
        for (var i = 0; i < said.Length; i++)
        {
            if (!seen.Add(said[i]))
                taken.Add(said[i] = RangeTables.Unique(said[i], taken));
        }
        return said;
    }

    // ---------------------------------------------------------------- columns

    /// <summary>Gives the table the columns of its source, and tells what fills each.</summary>
    /// <param name="moved">How many columns were cut out and put in elsewhere for it.</param>
    static List<Filling> Arrange(QueryTable query, Table table, IReadOnlyList<SourceColumn> source, out int moved)
    {
        var sheet = table.Sheet;
        moved = 0;
        var fields = QueryFields.Read(query);
        var filling = table.Columns.Select(c =>
        {
            // A file that names no columns fills them all by their names.
            var field = fields.List.Count == 0 ? new QueryField(0, c.Name, c.Id) : fields.Of(c) ?? new QueryField(0, null, c.Id);
            return new Filling { Field = field, Numbers = field.Numbers };
        }).ToList();
        Match(filling, source, query.KeepColumns);

        var fresh = Enumerable.Range(0, source.Count).Except(filling.Select(f => f.Source)).Select(s => new Filling { Source = s, Fresh = true }).ToList();
        bool Gone(Filling one) => query.KeepColumns && one.Field!.Bound && one.Source < 0 || one.Numbers && !query.RowNumbers;
        if (!query.KeepColumns)
        {
            var known = filling.Where(f => f.Field!.Bound).Select(f => f.Field!.Name).ToHashSet(StringComparer.OrdinalIgnoreCase);
            foreach (var one in filling.Concat(fresh))
            {
                one.Left = one.Field is { Bound: true } && one.Source < 0;
                one.Fresh = one.Source >= 0 && !known.Contains(Named(source[one.Source], one.Source));
            }
        }
        if (query.RowNumbers && !filling.Any(f => f.Numbers))
        {
            PutIn(table, 0, 1, query.Style);
            filling.Insert(0, new Filling { Numbers = true, Field = null, Fresh = true });
        }
        // Behind the last column that stays filled; where none does, where the last one was (measured: P, Q, R, Own that
        // become Z give Z, Own).
        var place = filling.FindLastIndex(f => f.Field is { Bound: true });
        if (filling.All(f => f.Field != null && Gone(f)))
        {
            Replace(table, fresh.Count, query.Style);
            return fresh;
        }
        var gone = filling.Count(f => f.Field != null && Gone(f));
        for (var i = filling.Count - 1; i >= 0; i--)
        {
            if (filling[i].Field == null || !Gone(filling[i]))
                continue;
            var range = table.Range;
            CellEditor.Apply(new LineEdit(sheet, false, false, range.Column + i, 1, range.Row, range.LastRow));
            filling.RemoveAt(i);
            if (i < place)
                place--;
        }
        if (fresh.Count > 0)
        {
            var at = filling.FindLastIndex(f => f.Source >= 0) is >= 0 and var end ? end + 1 : Math.Clamp(place, 0, filling.Count);
            // The cells beside the table have moved up by as many columns as are gone: as many new ones are whole columns, only
            // more of them are written over what lies there (measured: of E4 and F4 beside A, B, C, which becomes A, N, M, C,
            // F4 stays where it is and E4 is lost).
            var whole = Math.Min(gone, fresh.Count);
            if (whole > 0)
                PutIn(table, at, whole, RefreshStyle.InsertCells);
            if (whole < fresh.Count)
                PutIn(table, at + whole, fresh.Count - whole, query.Style);
            filling.InsertRange(at, fresh);
        }

        var sorted = new Queue<Filling>(filling.Where(f => f.Source >= 0).OrderBy(f => f.Source));
        var order = filling.Select(f => f.Source >= 0 ? sorted.Dequeue() : f).ToList();
        if (ColumnOrder.Moves([.. order.Select(f => filling.IndexOf(f))], table.Range.Column) is { Count: > 0 } moves)
        {
            var edit = new ColumnOrder(sheet, table.Range, moves);
            edit.Apply();
            Change(table, edit.Follow);
            moved = moves.Count;
        }
        return order;
    }

    /// <summary>Finds the source's columns among those of the table: by their names, first as they are written, then with letters in either case; or by their places.</summary>
    static void Match(List<Filling> filling, IReadOnlyList<SourceColumn> source, bool byName)
    {
        var open = filling.Where(f => f.Field!.Bound).ToList();
        if (!byName)
        {
            for (var i = 0; i < Math.Min(open.Count, source.Count); i++)
                open[i].Source = i;
            return;
        }
        var found = new bool[source.Count];
        foreach (var comparison in new[] { StringComparison.Ordinal, StringComparison.OrdinalIgnoreCase })
        {
            for (var i = 0; i < source.Count; i++)
            {
                if (found[i] || open.Find(f => f.Source < 0 && string.Equals(f.Field!.Name, source[i].Name, comparison)) is not { } one)
                    continue;
                one.Source = i;
                found[i] = true;
            }
        }
    }

    /// <summary>
    /// Puts columns into the table at a place among its columns: whole columns of the sheet, or, where what lies beside the
    /// table is written over, the cells right of it (measured: not where columns of the user's own follow, which would be lost).
    /// </summary>
    static void PutIn(Table table, int at, int count, RefreshStyle style)
    {
        var (sheet, range, columns) = (table.Sheet, table.Range, table.Columns.Count);
        if (range.LastColumn + count >= Grid.Columns)
            throw new InvalidOperationException(Refusals.OffSheet);
        if (style == RefreshStyle.Overwrite && at == columns)
        {
            var made = range with { LastColumn = range.LastColumn + count };
            if (Taken(table, made) is { } reason)
                throw new InvalidOperationException(reason);
            RangeEditor.Overwrite(sheet, made with { Column = range.LastColumn + 1 }, CellClear.Contents);
            Take(table, made);
        }
        else
        {
            CellEditor.Apply(new LineEdit(sheet, false, true, range.Column + at, count, 0, Grid.Rows - 1));
            if (at == 0)
                Take(table, table.Range with { Column = table.Range.Column - count });
            else if (at == columns)
                Take(table, table.Range with { LastColumn = table.Range.LastColumn + count });
        }
        // In the table's rows they have no formats, also none by condition, whatever their neighbour has; validations do
        // reach over them (measured: C4:C6 is C4:D6, while a rule for C4:C6 stays one for C4:C6 and one for C20:C22,
        // below the table, is one for C20:D22).
        var added = table.Range with { Column = table.Range.Column + at, LastColumn = table.Range.Column + at + count - 1 };
        for (var r = added.Row; r <= added.LastRow; r++)
        {
            for (var c = added.Column; c <= added.LastColumn; c++)
            {
                if (sheet.FormatIndex(r, c) != 0)
                    sheet.Formatted(r, c).Style = 0;
            }
        }
        Unconditioned(sheet, added);
    }

    /// <summary>Takes formats by condition off cells.</summary>
    static void Unconditioned(Worksheet sheet, RangeRef range)
    {
        var over = new Overwrite(sheet, range);
        SheetMarkup.Rewrite(sheet, over, new ReferenceRewriter(sheet.Workbook, over), SheetMarkup.Kinds.Conditions);
    }

    /// <summary>Whether cells hold nothing and belong to nothing.</summary>
    internal static bool IsFree(Worksheet sheet, RangeRef range) => Free(sheet, range);

    /// <summary>
    /// Gives a line of cells put in before another what that one looks like, also by condition, in place of what it took from
    /// the line above: where several lines are put in, the first looks as the one that was there, the others as the one above
    /// (measured in tables and in plain ranges, beside them too where whole rows are put in: red, green with two rows put in
    /// at the green one is red, green, red, green).
    /// </summary>
    internal static void LookLike(Worksheet sheet, RangeRef line, int like)
    {
        var columns = new SortedSet<int>();
        foreach (var r in new[] { line.Row, like })
        {
            if (sheet.Cells.Row(r) is not { } row)
                continue;
            for (var i = 0; i < row.Count; i++)
            {
                if (row.Cells[i].Column >= line.Column && row.Cells[i].Column <= line.LastColumn)
                    columns.Add(row.Cells[i].Column);
            }
        }
        var looks = columns.Select(c => (Column: c, Style: sheet.FormatIndex(like, c))).ToList();
        if (line.IsWholeRows)
        {
            var (from, to) = (sheet.Cells.Row(like), sheet.Cells.Row(line.Row));
            var (own, had) = (from != null && (from.Flags & RowFlags.CustomFormat) != 0, to != null && (to.Flags & RowFlags.CustomFormat) != 0);
            if (own || had)
            {
                var row = sheet.Cells.EnsureRow(line.Row);
                row.Style = own ? from!.Style : 0;
                row.Flags = own ? row.Flags | RowFlags.CustomFormat : row.Flags & ~RowFlags.CustomFormat;
            }
        }
        foreach (var (column, style) in looks)
        {
            if (sheet.FormatIndex(line.Row, column) != style)
                sheet.Formatted(line.Row, column).Style = style;
        }
        Conditioned(sheet, line, like);
    }

    /// <summary>Gives a row the formats by condition of another in place of its own.</summary>
    internal static void Conditioned(Worksheet sheet, RangeRef line, int like)
    {
        Unconditioned(sheet, line);
        SheetMarkup.Extend(sheet, line with { Row = like, LastRow = like }, line, true, SheetMarkup.Kinds.Conditions);
    }

    /// <summary>
    /// A table none of whose columns stays: whatever names it or its cells is #REF!, also the table as a whole (measured:
    /// SUM(Pull[]) is SUM(#REF!) once A, B, C are X, Y), and its new columns are put in at the place of the first. Where the
    /// cells beside are written over, whole columns come only in place of old ones (measured: three that become five are three
    /// whole columns and two written over).
    /// </summary>
    static void Replace(Table table, int count, RefreshStyle style)
    {
        var (sheet, book) = (table.Sheet, table.Sheet.Workbook);
        var old = table.Columns.Count;
        Follow(table, null, TableEdits.Lost(book, [table], []));
        var whole = style == RefreshStyle.Overwrite ? Math.Min(old, count) : count;
        PutIn(table, 0, whole, RefreshStyle.InsertCells);
        var range = table.Range;
        CellEditor.Apply(new LineEdit(sheet, false, false, range.Column + whole, old, range.Row, range.LastRow));
        if (count > whole)
            PutIn(table, whole, count - whole, style);
    }

    // ---------------------------------------------------------------- rows

    /// <summary>Gives the table a number of rows of data, with room made for them as the refresh style says.</summary>
    static void Rows(Table table, int count, RefreshStyle style)
    {
        var (sheet, range, totals) = (table.Sheet, table.Range, table.TotalsRows);
        var (first, last) = table.DataRows;
        // The row that waits for the first data is there already.
        var (empty, now, made) = (table.IsEmpty, last - first + 1, Math.Max(count, 1));
        // A range that ends with the sheet does so still once cells within it are taken out (measured), and nothing lies below
        // this table that could move up.
        if (made < now && range.LastRow == Grid.Rows - 1)
            style = RefreshStyle.Overwrite;
        if (made != now)
        {
            if (style == RefreshStyle.InsertCells)
            {
                if (made > now)
                    PutRowsIn(table, last, made - now, range.Column, range.LastColumn);
                else if (count == 0)
                {
                    // Here it is the first row that stays, for the rows to come (measured).
                    CellEditor.Apply(new LineEdit(sheet, true, false, first + 1, now - 1, range.Column, range.LastColumn));
                }
                else
                {
                    // The last row goes up with what hangs on its cells but its formats by condition: those stay where they
                    // are, counted from the first row, as the formats of the cells do (measured).
                    Conditioned(sheet, range with { Row = last, LastRow = last }, first + made - 1);
                    CellEditor.Apply(new LineEdit(sheet, true, false, first + made - 1, now - made, range.Column, range.LastColumn));
                }
            }
            else
            {
                // Empty rows below the table are taken first; whole rows of the sheet are put in before the last of those. What
                // looks by a condition on all of the data does not reach that last one, nor the row put in in its place
                // (measured: a rule for B4:B6 is one for B4:B7 and B9 where rows 7 and 8 are free and two are put in at 8,
                // while the validation of B4:B6 is that of B4:B10).
                var free = 0;
                while (style == RefreshStyle.InsertRows && totals == 0 && free < made - now && Free(sheet, range with { Row = last + free + 1, LastRow = last + free + 1 }))
                    free++;
                if (style == RefreshStyle.InsertRows && free < made - now)
                {
                    Reach(table, last + free, last + Math.Max(free - 1, 0));
                    PutRowsIn(table, last + free, made - now - free, 0, Grid.Columns - 1);
                }
                else
                    Reach(table, first + made - 1);
            }
        }
        if (count == 0 && !empty)
            RangeEditor.Overwrite(sheet, table.Range with { Row = first, LastRow = first }, CellClear.Contents);
        if (empty != (count == 0))
            Change(table, root => root.SetAttributeValue("insertRow", count == 0 ? "1" : null));
        if (!empty || count == 0)
            return;
        foreach (var column in table.Columns)
        {
            if (column.Formula is { } formula)
                Fill(sheet, new Formula(formula, first, range.Column + column.Index), column.Dynamic, first, table.DataRows.Last, empty: true);
        }
    }

    /// <summary>
    /// Puts rows in before the last one of the table's data. Before the only row they come after no other: ranges over all of
    /// the data hold them all the same (measured: SUM(B4:B4) is SUM(B4:B6) once one row is three, while =B4 is =B6), and its
    /// formats by condition and its validations are theirs (a rule for B4 is one for B4:B6).
    /// </summary>
    static void PutRowsIn(Table table, int at, int count, int bandFirst, int bandLast)
    {
        var (sheet, range) = (table.Sheet, table.Range);
        var (first, last) = table.DataRows;
        CellEditor.Apply(new LineEdit(sheet, true, true, at, count, bandFirst, bandLast) { Plain = at == first });
        if (at == first)
        {
            if (table.HeaderRows == 0)
                Change(table, root => root.SetAttributeValue("ref", (range with { LastRow = range.LastRow + count }).ToMarkup()));
            Follow(table, new RowStretch(sheet, range.Column, range.LastColumn) { First = first + count, Header = first + count, Last = last + count, NewFirst = first, NewLast = last + count, Marks = false }, null);
            SheetMarkup.Extend(sheet, range with { Row = first + count, LastRow = first + count }, range with { Row = first, LastRow = first + count - 1 }, true, SheetMarkup.Kinds.Conditions | SheetMarkup.Kinds.Validations);
            foreach (var column in table.Columns)
            {
                if (column.Formula is { } formula)
                    Fill(sheet, new Formula(formula, first, range.Column + column.Index), column.Dynamic, first, first + count - 1, empty: true);
            }
            return;
        }
        // The last row goes down with its cells and what hangs on them; where it was, its formats by condition stay too
        // (measured: one of C4:C5 alone is of C4:C5 and C7 once the rows 6 and 7 are put in before the last, row 6).
        LookLike(sheet, new RangeRef(at, bandFirst, at, bandLast), at + count);
    }

    /// <summary>
    /// Has the data end in another row while no cell moves: what lies below is written over, the cells of rows that are gone
    /// are emptied, the totals stand right below the data.
    /// </summary>
    /// <param name="conditioned">The row formats by condition on all of the data reach to, where that is another; validations go with the data, also those of a single row (measured).</param>
    static void Reach(Table table, int to, int? conditioned = null)
    {
        var (sheet, range, totals) = (table.Sheet, table.Range, table.TotalsRows);
        var last = table.DataRows.Last;
        if (to == last)
            return;
        var made = range with { LastRow = to + totals };
        if (Taken(table, made) is { } reason)
            throw new InvalidOperationException(reason);
        if (totals > 0)
        {
            HideTotals(table);
            RangeEditor.Overwrite(sheet, range with { Row = range.LastRow }, CellClear.Contents);
        }
        var over = to > last ? range with { Row = last + 1, LastRow = to + totals } : range with { Row = to + 1, LastRow = last };
        RangeEditor.Overwrite(sheet, over, CellClear.Contents);
        Take(table, range with { LastRow = to }, singles: true, conditioned: conditioned);
        if (totals == 0)
            return;
        Change(table, root =>
        {
            root.SetAttributeValue("ref", made.ToMarkup());
            root.SetAttributeValue("totalsRowCount", 1);
            root.SetAttributeValue("totalsRowShown", null);
        });
        for (var i = 0; i < table.Columns.Count; i++)
            WriteTotal(table, i);
    }

    // ---------------------------------------------------------------- cells

    /// <summary>Writes the source's values into the cells of the columns it fills; links that were there go.</summary>
    static void Write(Table table, List<Filling> filling, SourceCells source)
    {
        var (sheet, range, rows) = (table.Sheet, table.Range, source.Rows);
        var (first, last) = table.DataRows;
        for (var i = 0; i < filling.Count; i++)
        {
            if (filling[i].Filled || filling[i].Left)
                RangeEditor.Overwrite(sheet, new RangeRef(first, range.Column + i, last, range.Column + i), CellClear.Contents);
        }
        for (var r = 0; r < rows.Count; r++)
        {
            for (var i = 0; i < filling.Count; i++)
            {
                if (filling[i].Numbers)
                    sheet.PutValue(first + r, range.Column + i, CellValue.From(r));
                else if (filling[i].Source is >= 0 and var from && !rows[r][from].IsEmpty)
                    sheet.PutValue(first + r, range.Column + i, rows[r][from]);
            }
        }
    }

    /// <summary>
    /// What cells look like as a whole, as a change of the workbook's own format: every part of a format that enough of them
    /// share; the others stay as they were known. What is the workbook's own is only said where there was another (measured:
    /// a green column whose last three cells have no fill any more says "no fill"). Lines do not count (measured).
    /// </summary>
    static FormatChange Shared(Stylesheet styles, IEnumerable<int> cells, int enough, FormatChange known)
    {
        var (all, plain) = (cells.Select(styles.CellFormat).ToList(), styles.CellFormat(0));
        T? One<T>(Func<CellFormat, T> part, T? had) where T : class => all.GroupBy(part).FirstOrDefault(g => g.Count() >= enough) is not { } most ? had : had == null && Equals(most.Key, part(plain)) ? null : most.Key;
        T? Value<T>(Func<CellFormat, T> part, T? had) where T : struct => all.GroupBy(part).FirstOrDefault(g => g.Count() >= enough) is not { } most ? had : had == null && Equals(most.Key, part(plain)) ? null : most.Key;
        return new FormatChange
        {
            NumberFormat = One(f => f.NumberFormatCode, known.NumberFormat),
            FontName = One(f => f.Font.Name, known.FontName),
            FontSize = Value(f => f.Font.Size, known.FontSize),
            Bold = Value(f => f.Font.Bold, known.Bold),
            Italic = Value(f => f.Font.Italic, known.Italic),
            Strike = Value(f => f.Font.Strike, known.Strike),
            Underline = Value(f => f.Font.Underline, known.Underline),
            VerticalAlign = Value(f => f.Font.VerticalAlign, known.VerticalAlign),
            FontColor = Value(f => f.Font.Color ?? StyleColor.Automatic, known.FontColor),
            Fill = One(f => f.Fill, known.Fill),
            Horizontal = Value(f => f.Alignment.Horizontal, known.Horizontal),
            Vertical = Value(f => f.Alignment.Vertical, known.Vertical),
            WrapText = Value(f => f.Alignment.WrapText, known.WrapText),
            ShrinkToFit = Value(f => f.Alignment.ShrinkToFit, known.ShrinkToFit),
            Indent = Value(f => f.Alignment.Indent, known.Indent),
            TextRotation = Value(f => f.Alignment.TextRotation, known.TextRotation),
            Locked = Value(f => f.Protection.Locked, known.Locked),
            FormulaHidden = Value(f => f.Protection.Hidden, known.FormulaHidden),
        };
    }

    /// <summary>What a change says over what is said already.</summary>
    static FormatChange Over(FormatChange known, FormatChange change) => new()
    {
        NumberFormat = change.NumberFormat ?? known.NumberFormat,
        FontName = change.FontName ?? known.FontName,
        FontScheme = change.FontScheme ?? (change.FontName == null ? known.FontScheme : null),
        FontSize = change.FontSize ?? known.FontSize,
        Bold = change.Bold ?? known.Bold,
        Italic = change.Italic ?? known.Italic,
        Strike = change.Strike ?? known.Strike,
        Underline = change.Underline ?? known.Underline,
        VerticalAlign = change.VerticalAlign ?? known.VerticalAlign,
        FontColor = change.FontColor ?? known.FontColor,
        Fill = change.Fill ?? known.Fill,
        Horizontal = change.Horizontal ?? known.Horizontal,
        Vertical = change.Vertical ?? known.Vertical,
        WrapText = change.WrapText ?? known.WrapText,
        ShrinkToFit = change.ShrinkToFit ?? known.ShrinkToFit,
        Indent = change.Indent ?? known.Indent,
        TextRotation = change.TextRotation ?? known.TextRotation,
        ReadingOrder = change.ReadingOrder ?? known.ReadingOrder,
        JustifyLastLine = change.JustifyLastLine ?? known.JustifyLastLine,
        Locked = change.Locked ?? known.Locked,
        FormulaHidden = change.FormulaHidden ?? known.FormulaHidden,
    };

    /// <summary>
    /// The formats the data of a table's columns have as a whole, which the table's part keeps: what was given to all cells of
    /// a column at once, lines excepted, or what a refresh found in most of its last rows (<see cref="Describe"/>). Cells that were
    /// given theirs one by one leave no trace there until then, even where all of them have it (measured: rows a refresh adds
    /// to three cells made green one by one are plain, those it adds to three made green together are green).
    /// </summary>
    static List<FormatChange> Kept(Table table)
    {
        var styles = table.Sheet.Workbook.Styles;
        return Columns(table.Sheet.Workbook.Package.ReadXml(table.Part).Root!).ConvertAll(c =>
        {
            if (!int.TryParse((string?)c.Attribute("dataDxfId"), NumberStyles.None, CultureInfo.InvariantCulture, out var id) || id >= styles.DifferentialFormats.Count)
                return new FormatChange();
            var said = styles.DifferentialFormats[id];
            var change = Stylesheet.Changes(said) with { Border = null, NumberFormat = styles.Meant(said.NumberFormatCode) };
            // Excel says "no fill" with the ground of windows behind it, which is no color of a fill.
            if (said.Fill is { Gradient: null, Pattern: FillPattern.None, Background: var ground } && ground == StyleColor.FromPalette(65))
                change = change with { Fill = CellFill.None };
            return said.Alignment is not { } way ? change : change with
            {
                Horizontal = way.Horizontal, Vertical = way.Vertical, WrapText = way.WrapText, ShrinkToFit = way.ShrinkToFit, Indent = way.Indent, TextRotation = way.TextRotation,
            };
        });
    }

    /// <summary>
    /// Keeps a format all cells of data of a column are given at once: rows a refresh puts into a table that is filled from
    /// outside look so. What the change says goes over what the column's format says already, whatever single cells were given
    /// in between (measured: green for all, red for one, then bold for all is bold and green; bold for all and then not bold
    /// says "not bold").
    /// </summary>
    /// <param name="said">What the change says; null where all of their formats were replaced, by a style of cells for example.</param>
    internal static void Formatted(Worksheet sheet, RangeRef range, FormatChange? said)
    {
        foreach (var query in sheet.Workbook.QueryTableParts.All)
        {
            if (query.Table is not { } table || !ReferenceEquals(query.Sheet, sheet) || !table.Range.Intersects(range) || table.DataRows is var (first, last) && (range.Row > first || range.LastRow < last))
                continue;
            var (styles, kept) = (sheet.Workbook.Styles, Kept(table));
            Change(table, root =>
            {
                var columns = Columns(root);
                for (var i = Math.Max(0, range.Column - table.Range.Column); i < columns.Count && table.Range.Column + i <= range.LastColumn; i++)
                {
                    var column = table.Range.Column + i;
                    var cells = said != null ? [] : Enumerable.Range(first, last - first + 1).Select(r => sheet.FormatIndex(r, column)).Distinct().ToList();
                    Keep(columns[i], said != null ? Over(kept[i], said) : Shared(styles, cells, cells.Count, new FormatChange()), styles);
                }
            });
        }
    }

    static void Keep(XElement column, FormatChange look, Stylesheet styles) =>
        column.SetAttributeValue("dataDxfId", look.Parts == 0 ? null : styles.AddDifferentialFormat(Stylesheet.Differential(look, styles, named: true)));

    /// <summary>
    /// Gives the cells of data their formats: the old ones by their rows, new cells that of their column.
    /// <para>
    /// Where rows are added, what the column's format says goes to all of its cells (measured: five cells, red, red, blue,
    /// green, green, in a column that was made green at once, are all green once there are eight; the fill of one cell stays
    /// where the column's format says nothing of fills). A column that is new, or whose type is known to be another than at
    /// the last refresh, is shown as its type is, whatever the user gave it. Cells put into one whose type changed look as
    /// those put into a plain range do: the first as the last row, the others as the row above them (measured with every type
    /// changed into others, both ways), and where nothing is put in, by the column's format.
    /// </para>
    /// <para>
    /// Where formats are not kept, the cells of data lose them; as soon as there are other than as many rows or columns, they
    /// have what the column's format says (measured: a column made bold at once is bold again, one bold cell is not; dates are
    /// numbers, but dates again with a row more or less). Other than as many rows also have the format of old for tables from
    /// outside applied again, where it has formats to apply: bold names, and no style of the table's (measured).
    /// </para>
    /// </summary>
    /// <param name="old">How many rows of data there were.</param>
    /// <param name="resized">Whether there are other than as many rows or columns as before.</param>
    static void Formats(QueryTable query, Table table, List<Filling> filling, SourceCells source, IReadOnlyDictionary<string, SourceType> before, int old, bool resized)
    {
        var (sheet, styles, range) = (table.Sheet, table.Sheet.Workbook.Styles, table.Range);
        var (first, last) = table.DataRows;
        var more = source.Rows.Count > old;
        var applied = !query.KeepFormats && query.BoldHeaders && !filling.Exists(f => f.First) && source.Rows.Count != old;
        if (applied)
            Change(table, root => root.Elements().FirstOrDefault(e => e.Name.LocalName == "tableStyleInfo")?.SetAttributeValue("name", null));
        for (var i = 0; i < filling.Count; i++)
        {
            var (one, column) = (filling[i], range.Column + i);
            FormatChange? change = null;
            if (one.Source >= 0)
            {
                var type = source.Columns[one.Source].Type;
                var number = SourceCells.Format(type, sheet.Workbook.Culture);
                var known = before.TryGetValue(one.Field?.Name ?? "", out var was);
                // Columns known by their places have no types they could change (measured: dates that come where numbers were are
                // numbers, numbers where dates were are dates).
                one.Changed = !one.New && query.KeepColumns && known && was != type;
                if (one.First && query.KeepFormats)
                    change = number != null || type == SourceType.Text ? new FormatChange { NumberFormat = number ?? "General" } : null;
                else if (one.Fresh || one.Changed)
                    change = new FormatChange { NumberFormat = number ?? "General" };
                else if (number != null && one.Kept.NumberFormat == null && !known && query.KeepColumns)
                    one.Look = styles.EnsureChanged(one.Look, new FormatChange { NumberFormat = number });
            }
            if (one.Changed && more && one.Formats.Length > 0 && query.Style == RefreshStyle.InsertCells)
            {
                // The row above the last of a single one is that of the headers.
                var above = one.Formats.Length > 1 ? one.Formats[^2] : table.HeaderRows > 0 ? sheet.FormatIndex(range.Row, column) : one.Formats[0];
                one.Formats = [.. one.Formats, .. Enumerable.Repeat(above, Math.Max(last - first - one.Formats.Length, 0)), one.Formats[^1]];
            }
            else if (!one.Changed && !one.First && (query.KeepFormats ? more && query.KeepColumns : resized) && one.Kept.Parts != 0)
                change = change == null ? one.Kept : Over(change, one.Kept);
            if (applied && table.HeaderRows > 0 && one.Filled)
                sheet.Formatted(range.Row, column).Style = styles.EnsureChanged(0, new FormatChange { Bold = true });
            var changed = new Dictionary<int, int>();
            for (var r = first; r <= last; r++)
            {
                var style = r - first < one.Formats.Length ? one.Formats[r - first] : one.Look;
                if (change != null)
                {
                    if (!changed.TryGetValue(style, out var made))
                        changed[style] = made = styles.EnsureChanged(style, change);
                    style = made;
                }
                if (sheet.FormatIndex(r, column) != style)
                    sheet.Formatted(r, column).Style = style;
            }
        }
    }

    /// <summary>Sorts the rows as the table was sorted last. A sort whose columns are gone is none any more (measured).</summary>
    static void SortAgain(Table table)
    {
        var root = table.Sheet.Workbook.Package.ReadXml(table.Part).Root!;
        if (root.Elements().FirstOrDefault(e => e.Name.LocalName == "sortState") is not { } state)
            return;
        if (!state.HasElements)
        {
            Change(table, r => r.Elements().Where(e => e.Name.LocalName == "sortState").Remove());
            return;
        }
        var keys = new List<SortField>();
        foreach (var condition in state.Elements().Where(e => e.Name.LocalName == "sortCondition"))
        {
            if ((string?)condition.Attribute("ref") is not { } text || !RangeRef.TryParse(text, out var line) || line.Column < table.Range.Column || line.Column > table.Range.LastColumn)
                return;
            var on = (string?)condition.Attribute("sortBy") switch { "cellColor" => SortOn.CellColor, "fontColor" => SortOn.FontColor, "icon" => SortOn.Icon, _ => SortOn.Values };
            // The icons of formats by condition are no keys yet: the rows stay as the source gives them.
            if (on == SortOn.Icon)
                return;
            var looks = table.Sheet.Workbook.Styles.DifferentialFormats;
            var look = on != SortOn.Values && int.TryParse((string?)condition.Attribute("dxfId"), NumberStyles.None, CultureInfo.InvariantCulture, out var id) && id < looks.Count ? looks[id] : null;
            var color = on switch { SortOn.CellColor => look?.Fill?.Foreground ?? look?.Fill?.Background, SortOn.FontColor => look?.FontColor, _ => null };
            keys.Add(new SortField(line.Column, (string?)condition.Attribute("descending") is "1" or "true")
            {
                On = on,
                Color = color is { Kind: not ColorKind.Automatic } said ? table.Sheet.Workbook.Styles.Resolve(said) : null,
                CustomOrder = (string?)condition.Attribute("customList") is { Length: > 0 } list ? list.Split(',') : null,
            });
        }
        if (keys.Count > 0)
            Sorter.Sort(table, keys, (string?)state.Attribute("caseSensitive") is "1" or "true");
    }

    // ---------------------------------------------------------------- the parts

    /// <summary>Writes down what fills the table's columns, in its part and in the query table's, and names the cells.</summary>
    /// <param name="moved">How many columns were moved, which took numbers for it.</param>
    /// <param name="plain">Whether the columns lose the formats their data had as a whole.</param>
    static void Describe(QueryTable query, Table table, List<Filling> filling, SourceCells source, int moved, bool plain)
    {
        var (sheet, styles) = (table.Sheet, table.Sheet.Workbook.Styles);
        var (first, last) = table.DataRows;
        var fields = QueryFields.Read(query);
        // Columns not known again by their names are numbered anew each time (measured).
        var anew = !query.KeepColumns;
        var next = anew ? 1 : fields.List.Select(f => f.Id + 1).Append(fields.Next).Max();
        var made = new List<QueryField>();
        Change(table, root =>
        {
            root.SetAttributeValue("tableType", "queryTable");
            var columns = Columns(root);
            var highest = columns.Max(e => int.TryParse((string?)e.Attribute("id"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var n) ? n : 0);
            for (var i = 0; i < columns.Count; i++)
            {
                var (one, element) = (filling[i], columns[i]);
                if (anew)
                {
                    element.SetAttributeValue("id", ++highest);
                    element.Elements(element.Name.Namespace + "calculatedColumnFormula").Remove();
                }
                var id = (int)element.Attribute("id")!;
                var name = one.Source < 0 ? null : anew ? null : one.Field?.Name;
                var field = new QueryField(anew || one.Field is not { Id: > 0 } known ? next++ : known.Id, one.Source < 0 ? null : name ?? Named(source.Columns[one.Source], one.Source), id, one.Numbers);
                made.Add(field);
                element.SetAttributeValue("uniqueName", id);
                element.SetAttributeValue("queryTableFieldId", field.Id);
                var type = one.Source >= 0 ? source.Columns[one.Source].Type : (SourceType?)null;
                var number = type is { } told ? SourceCells.Format(told, sheet.Workbook.Culture) : null;
                if (anew && !one.First)
                {
                    if (plain)
                        element.SetAttributeValue("dataDxfId", null);
                    else if (one.New || one.Fresh)
                        Keep(element, one.Fresh ? one.Kept with { NumberFormat = number } : one.Kept, styles);
                    continue;
                }
                if (one.Changed && query.Style != RefreshStyle.InsertCells)
                {
                    Keep(element, one.Kept with { NumberFormat = number ?? "General" }, styles);
                    continue;
                }
                if (one.Changed)
                {
                    // All cells were given the format of the new type at once: the column's is theirs where they are alike in
                    // everything, else it stays what it was (measured with cells filled alike and in three colors).
                    var each = Enumerable.Range(first, last - first + 1).Select(r => sheet.FormatIndex(r, table.Range.Column + i)).Distinct().ToList();
                    if (each.Count == 1)
                    {
                        var all = Shared(styles, each, 1, one.Kept);
                        Keep(element, all.NumberFormat == null && type == SourceType.Text ? all with { NumberFormat = "General" } : all, styles);
                    }
                    continue;
                }
                // Cells that lost their formats say nothing of their column's (measured).
                if (!query.KeepFormats && !one.New && one.Filled)
                    continue;
                // What three of the last five rows share is the column's from then on; two rows alone say nothing (measured:
                // red, green, green, green, red is green, red, red, green, green, blue is none; the bold font of four cells is
                // kept once the fifth is given another).
                var formats = Enumerable.Range(Math.Max(first, last - 4), Math.Min(last - first + 1, 5)).Select(r => sheet.FormatIndex(r, table.Range.Column + i));
                var look = Shared(styles, formats, 3, one.New && type != null ? one.Kept with { NumberFormat = number ?? (one.First && type != SourceType.Text ? one.Kept.NumberFormat : null) } : one.Kept);
                Keep(element, type == SourceType.Text && look.NumberFormat == null ? look with { NumberFormat = "General" } : look, styles);
            }
        });
        // Each column cut out and put in elsewhere took a number that it did not keep (measured).
        var said = new QueryFields { List = made, Next = Math.Max(next, 1) + (anew ? 0 : moved) };
        said.Write(query);
        query.Change(root =>
        {
            root.SetAttributeValue("headers", table.HeaderRows > 0 ? null : "0");
            root.SetAttributeValue("intermediate", null);
            root.Element(root.Name.Namespace + "queryTableRefresh")!.SetAttributeValue("headersInLastRefresh", table.HeaderRows > 0 ? null : "0");
        });
        query.Cells(said.Filled(table), hidden: true);
    }

    /// <summary>The name by which a column of the source is known again.</summary>
    static string Named(SourceColumn column, int place) => column.Name.Length > 0 ? column.Name : "Column" + (place + 1).ToString(CultureInfo.InvariantCulture);
}
