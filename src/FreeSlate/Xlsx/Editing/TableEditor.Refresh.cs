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
        var filling = first ? [.. source.Columns.Select((_, i) => new Filling { Source = i })] : Arrange(query, table, source.Columns, out moved);
        var (from, last) = table.DataRows;
        var looks = Kept(table);
        for (var i = 0; i < filling.Count; i++)
        {
            var (one, column) = (filling[i], table.Range.Column + i);
            // A table made now takes the formats its first row of data had before and none from below it (measured).
            if (one.New && !first || !query.KeepFormats && one.Filled)
                continue;
            one.Formats = [.. Enumerable.Range(from, last - from + 1).Select(r => sheet.FormatIndex(r, column))];
            if (first)
                continue;
            one.Kept = looks[i];
            one.Look = book.Styles.EnsureChanged(0, looks[i]);
        }
        var (now, old) = (source.Rows.Count, table.IsEmpty ? 0 : last - from + 1);
        var resized = first || now != old || filling.Count < columns || filling.Exists(f => f.New);
        Rows(table, now, first ? RefreshStyle.Overwrite : query.Style);
        var headings = Headings(source.Columns);
        Rename(table, Enumerable.Range(0, filling.Count).Where(i => filling[i].Filled).ToDictionary(i => i, i => filling[i].Numbers ? RowNumbers : headings[filling[i].Source]));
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
        Formats(query, table, filling, source, before, now > old, resized);
        Describe(query, table, filling, source, moved);
        // Where formats are not kept and the table stays as large as it was, its columns keep their widths too (measured).
        if (query.FitColumns && (query.KeepFormats || resized))
        {
            var range = table.Range;
            for (var i = 0; i < filling.Count; i++)
            {
                if (!filling[i].Numbers)
                    sheet.AutoFitColumns(Fitted(range with { Column = range.Column + i, LastColumn = range.Column + i }));
            }
            RowsByContent(sheet, range.Row, range.LastRow);
        }
        if (filtered != null)
            Filtering.Reapply(table);
        Done(sheet);
        return source.Cut;
    }

    /// <summary>
    /// Makes the table a source is loaded into for the first time, with room for it (measured with ListObjects.Add among other
    /// cells). Where its first header would stand on something, whole columns of the sheet are put in for all of it. Else its
    /// rows come first: cells are put in for them, in the columns it takes, where the first of these holds something below the
    /// header, one row less where that is not the first row of data; then all but one of its columns, where the others hold
    /// something in its rows. Cells that have nothing but formats are no reason to move them.
    /// </summary>
    internal static Table Placed(Worksheet sheet, CellRef at, string name, SourceCells source)
    {
        if (Refusals.Protection(sheet) != null)
            throw new InvalidOperationException(Refusals.Protected);
        if (sheet.Workbook.Tables.Any(t => ReferenceEquals(t.Sheet, sheet) && t.Range.Contains(at.Row, at.Column)))
            throw new InvalidOperationException(TableMaker.Overlap);
        TableMaker.CheckName(sheet.Workbook, name);
        var columns = source.Columns.Count;
        if (at.Column + columns > Grid.Columns || at.Row + 1 >= Grid.Rows)
            throw new InvalidOperationException(Refusals.OffSheet);
        bool Held(int row, int column) => !sheet[row, column].IsEmpty || sheet.HasFormula(row, column);
        var (first, rows) = (at.Row + 1, Math.Clamp(source.Rows.Count, 1, Grid.Rows - at.Row - 1));
        if (Held(at.Row, at.Column))
            CellEditor.Apply(new LineEdit(sheet, false, true, at.Column, columns, 0, Grid.Rows - 1));
        else
        {
            var last = Math.Min(first + rows, sheet.Cells.RowCount) - 1;
            var room = Held(first, at.Column) ? rows : Enumerable.Range(first, Math.Max(last - first + 1, 0)).Any(r => Held(r, at.Column)) ? rows - 1 : 0;
            if (room > 0)
                CellEditor.Apply(new LineEdit(sheet, true, true, first, room, at.Column, at.Column + columns - 1));
            last = Math.Min(first + rows, sheet.Cells.RowCount) - 1;
            if (columns > 1 && Enumerable.Range(at.Row, Math.Max(last - at.Row + 1, 0)).Any(r => Enumerable.Range(at.Column + 1, columns - 1).Any(c => Held(r, c))))
                CellEditor.Apply(new LineEdit(sheet, false, true, at.Column, columns - 1, 0, Grid.Rows - 1));
        }
        var headings = Headings(source.Columns);
        for (var i = 0; i < columns; i++)
            sheet.PutValue(at.Row, at.Column + i, CellValue.From(headings[i]));
        return TableMaker.Make(sheet, new RangeRef(at.Row, at.Column, at.Row, at.Column + columns - 1), name, headers: true);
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

        var fresh = Enumerable.Range(0, source.Count).Except(filling.Select(f => f.Source)).Select(s => new Filling { Source = s }).ToList();
        bool Gone(Filling one) => one.Field!.Bound && one.Source < 0 || one.Numbers && !query.RowNumbers;
        if (query.RowNumbers && !filling.Any(f => f.Numbers))
        {
            PutIn(table, 0, 1, query.Style);
            filling.Insert(0, new Filling { Numbers = true, Field = null });
        }
        // Behind the last column that stays filled; where none does, at the place of the first (measured: P, Q, R, Own that
        // become Z give Z, Own).
        var place = filling.FindIndex(f => f.Field is { Bound: true });
        if (filling.All(f => f.Field != null && Gone(f)))
        {
            Replace(table, fresh.Count, query.Style);
            return fresh;
        }
        for (var i = filling.Count - 1; i >= 0; i--)
        {
            if (filling[i].Field == null || !Gone(filling[i]))
                continue;
            var range = table.Range;
            CellEditor.Apply(new LineEdit(sheet, false, false, range.Column + i, 1, range.Row, range.LastRow));
            filling.RemoveAt(i);
        }
        if (fresh.Count > 0)
        {
            var at = filling.FindLastIndex(f => f.Source >= 0) is >= 0 and var end ? end + 1 : Math.Clamp(place, 0, filling.Count);
            PutIn(table, at, fresh.Count, query.Style);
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
                // Empty rows below the table are taken first; whole rows of the sheet are put in before the last of those.
                var free = 0;
                if (style == RefreshStyle.InsertRows && made > now)
                {
                    while (totals == 0 && free < made - now && Free(sheet, range with { Row = last + free + 1, LastRow = last + free + 1 }))
                        free++;
                    if (free < made - now)
                        PutRowsIn(table, last + free, made - now - free, 0, Grid.Columns - 1);
                }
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
    /// Puts rows in before one of the table's data, or before a free one below it. Before the only row they come after no
    /// other: ranges over all of the data hold them all the same (measured: SUM(B4:B4) is SUM(B4:B6) once one row is three,
    /// while =B4 is =B6).
    /// </summary>
    static void PutRowsIn(Table table, int at, int count, int bandFirst, int bandLast)
    {
        var (sheet, range) = (table.Sheet, table.Range);
        var (first, last) = table.DataRows;
        CellEditor.Apply(new LineEdit(sheet, true, true, at, count, bandFirst, bandLast) { Plain = at == first });
        if (at > last)
            return;
        if (at == first)
        {
            if (table.HeaderRows == 0)
                Change(table, root => root.SetAttributeValue("ref", (range with { LastRow = range.LastRow + count }).ToMarkup()));
            Follow(table, new RowStretch(sheet, range.Column, range.LastColumn) { First = first + count, Header = first + count, Last = last + count, NewFirst = first, NewLast = last + count }, null);
            foreach (var column in table.Columns)
            {
                if (column.Formula is { } formula)
                    Fill(sheet, new Formula(formula, first, range.Column + column.Index), column.Dynamic, first, first + count - 1, empty: true);
            }
            return;
        }
        // The last row goes down with its cells and what hangs on them; where it was, its formats by condition stay too
        // (measured: one of C4:C5 alone is of C4:C5 and C7 once the rows 6 and 7 are put in before the last, row 6).
        Conditioned(sheet, range with { Row = at, LastRow = at }, at + count);
    }

    /// <summary>
    /// Has the data end in another row while no cell moves: what lies below is written over, the cells of rows that are gone
    /// are emptied, the totals stand right below the data.
    /// </summary>
    static void Reach(Table table, int to)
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
        Take(table, range with { LastRow = to });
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
            if (filling[i].Filled)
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

    /// <summary>What all cells have in common of their formats, as a change of the workbook's own format; lines do not count (measured).</summary>
    static FormatChange Common(Stylesheet styles, IReadOnlyCollection<int> formats)
    {
        var all = formats.Distinct().Select(styles.CellFormat).ToList();
        if (all.Count == 0)
            return new FormatChange();
        var (one, plain) = (all[0], styles.CellFormat(0));
        T? Alike<T>(Func<CellFormat, T> part) where T : class => all.TrueForAll(f => Equals(part(f), part(one))) && !Equals(part(one), part(plain)) ? part(one) : null;
        T? Same<T>(Func<CellFormat, T> part) where T : struct => all.TrueForAll(f => Equals(part(f), part(one))) && !Equals(part(one), part(plain)) ? part(one) : null;
        return new FormatChange
        {
            NumberFormat = Alike(f => f.NumberFormatCode),
            FontName = Alike(f => f.Font.Name),
            FontSize = Same(f => f.Font.Size),
            Bold = Same(f => f.Font.Bold),
            Italic = Same(f => f.Font.Italic),
            Strike = Same(f => f.Font.Strike),
            Underline = Same(f => f.Font.Underline),
            VerticalAlign = Same(f => f.Font.VerticalAlign),
            FontColor = all.TrueForAll(f => f.Font.Color == one.Font.Color) && one.Font.Color != plain.Font.Color ? one.Font.Color ?? StyleColor.Automatic : null,
            Fill = Alike(f => f.Fill),
            Horizontal = Same(f => f.Alignment.Horizontal),
            Vertical = Same(f => f.Alignment.Vertical),
            WrapText = Same(f => f.Alignment.WrapText),
            ShrinkToFit = Same(f => f.Alignment.ShrinkToFit),
            Indent = Same(f => f.Alignment.Indent),
            TextRotation = Same(f => f.Alignment.TextRotation),
            Locked = Same(f => f.Protection.Locked),
            FormulaHidden = Same(f => f.Protection.Hidden),
        };
    }

    /// <summary>
    /// The formats the data of a table's columns have as a whole, which the table's part keeps: what was given to all cells of
    /// a column at once, lines excepted, or what a refresh found in most of its last rows (<see cref="Most"/>). Cells that were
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
            var change = Stylesheet.Changes(said) with { Border = null };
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
    /// What the data of a column look like once it was refreshed: every part of a format that at least three of the last five
    /// rows share, as Excel goes on with the formats of a list; the others stay as they were known (measured with columns of 2
    /// to 9 rows: bold in rows 2 to 7 of 9 is the column's, in rows 1 to 6 it is not; two rows alone say nothing). What is the
    /// workbook's own format is only said where the column had another (measured: a green column whose last three cells have
    /// no fill any more says "no fill").
    /// </summary>
    static FormatChange Most(Stylesheet styles, IEnumerable<int> formats, FormatChange kept)
    {
        var (last, plain) = (formats.Select(styles.CellFormat).ToList(), styles.CellFormat(0));
        T? One<T>(Func<CellFormat, T> part, T? known) where T : class => last.Select(part).GroupBy(p => p).FirstOrDefault(g => g.Count() > 2) is not { } most ? known : known == null && Equals(most.Key, part(plain)) ? null : most.Key;
        T? Value<T>(Func<CellFormat, T> part, T? known) where T : struct => last.Select(part).GroupBy(p => p).FirstOrDefault(g => g.Count() > 2) is not { } most ? known : known == null && Equals(most.Key, part(plain)) ? null : most.Key;
        return new FormatChange
        {
            NumberFormat = One(f => f.NumberFormatCode, kept.NumberFormat),
            FontName = One(f => f.Font.Name, kept.FontName),
            FontSize = Value(f => f.Font.Size, kept.FontSize),
            Bold = Value(f => f.Font.Bold, kept.Bold),
            Italic = Value(f => f.Font.Italic, kept.Italic),
            Strike = Value(f => f.Font.Strike, kept.Strike),
            Underline = Value(f => f.Font.Underline, kept.Underline),
            VerticalAlign = Value(f => f.Font.VerticalAlign, kept.VerticalAlign),
            FontColor = last.Select(f => f.Font.Color).GroupBy(c => c).FirstOrDefault(g => g.Count() > 2) is not { } color ? kept.FontColor : kept.FontColor == null && color.Key == plain.Font.Color ? null : color.Key ?? StyleColor.Automatic,
            Fill = One(f => f.Fill, kept.Fill),
            Horizontal = Value(f => f.Alignment.Horizontal, kept.Horizontal),
            Vertical = Value(f => f.Alignment.Vertical, kept.Vertical),
            WrapText = Value(f => f.Alignment.WrapText, kept.WrapText),
            ShrinkToFit = Value(f => f.Alignment.ShrinkToFit, kept.ShrinkToFit),
            Indent = Value(f => f.Alignment.Indent, kept.Indent),
            TextRotation = Value(f => f.Alignment.TextRotation, kept.TextRotation),
            Locked = Value(f => f.Protection.Locked, kept.Locked),
            FormulaHidden = Value(f => f.Protection.Hidden, kept.FormulaHidden),
        };
    }

    /// <summary>
    /// Keeps what the data of a column have in common where all of them are given a format at once: rows a refresh puts into
    /// a table that is filled from outside look so.
    /// </summary>
    internal static void Formatted(Worksheet sheet, RangeRef range)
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
                    var look = Common(styles, [.. Enumerable.Range(first, last - first + 1).Select(r => sheet.FormatIndex(r, table.Range.Column + i)).Distinct()]);
                    Keep(columns[i], look.NumberFormat == null && kept[i].NumberFormat == "General" ? look with { NumberFormat = "General" } : look, styles);
                }
            });
        }
    }

    static void Keep(XElement column, FormatChange look, Stylesheet styles) =>
        column.SetAttributeValue("dataDxfId", look.Parts == 0 ? null : styles.AddDifferentialFormat(Stylesheet.Differential(look, styles, whole: false)));

    /// <summary>
    /// Gives the cells of data their formats: the old ones by their rows, new cells that of their column.
    /// <para>
    /// Where rows are added, what the column's format says goes to all of its cells (measured: five cells, red, red, blue,
    /// green, green, in a column that was made green at once, are all green once there are eight; the fill of one cell stays
    /// where the column's format says nothing of fills). A column that is new, or whose type is known to be another than at
    /// the last refresh, is shown as its type is, whatever the user gave it. Cells put into one whose type changed look as
    /// those put into a plain range do: the first as the last row, the others as the row above them (measured with every type
    /// changed into others, both ways).
    /// </para>
    /// <para>
    /// Where formats are not kept, the cells of data lose them. Other than as many rows or columns as before also have the
    /// format of old for tables from outside applied again, where it has formats to apply: bold names, and no style of the
    /// table's (measured).
    /// </para>
    /// </summary>
    static void Formats(QueryTable query, Table table, List<Filling> filling, SourceCells source, IReadOnlyDictionary<string, SourceType> before, bool more, bool resized)
    {
        var (sheet, styles, range) = (table.Sheet, table.Sheet.Workbook.Styles, table.Range);
        var (first, last) = table.DataRows;
        var applied = !query.KeepFormats && resized && query.BoldHeaders;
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
                one.Changed = !one.New && before.TryGetValue(one.Field?.Name ?? "", out var was) && was != type;
                if (one.New || one.Changed || !query.KeepFormats)
                    change = new FormatChange { NumberFormat = number ?? "General" };
                else if (number != null && one.Kept.NumberFormat == null)
                    one.Look = styles.EnsureChanged(one.Look, new FormatChange { NumberFormat = number });
            }
            if (one.Changed && more && one.Formats.Length > 0 && query.Style == RefreshStyle.InsertCells)
                one.Formats = [.. one.Formats, .. Enumerable.Repeat(one.Formats[^Math.Min(2, one.Formats.Length)], Math.Max(last - first - one.Formats.Length, 0)), one.Formats[^1]];
            else if (change == null && more && one.Kept.Parts != 0)
                change = one.Kept;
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
    static void Describe(QueryTable query, Table table, List<Filling> filling, SourceCells source, int moved)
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
                var field = new QueryField(anew || one.Field is not { Id: > 0 } known ? next++ : known.Id, one.Source < 0 ? null : one.Field?.Name ?? Named(source.Columns[one.Source], one.Source), id, one.Numbers);
                made.Add(field);
                element.SetAttributeValue("uniqueName", id);
                element.SetAttributeValue("queryTableFieldId", field.Id);
                if (anew)
                {
                    element.SetAttributeValue("dataDxfId", null);
                    continue;
                }
                var type = one.Source >= 0 ? source.Columns[one.Source].Type : (SourceType?)null;
                if (one.Changed)
                {
                    // All cells were given the format of the new type at once: the column's is theirs where they are alike in
                    // everything, else it stays what it was (measured with cells filled alike and in three colors).
                    var each = Enumerable.Range(first, last - first + 1).Select(r => sheet.FormatIndex(r, table.Range.Column + i)).Distinct().ToList();
                    if (each.Count == 1)
                    {
                        var all = Common(styles, each);
                        Keep(element, all.NumberFormat == null && (one.Kept.NumberFormat != null || type == SourceType.Text) ? all with { NumberFormat = "General" } : all, styles);
                    }
                    continue;
                }
                var formats = Enumerable.Range(Math.Max(first, last - 4), Math.Min(last - first + 1, 5)).Select(r => sheet.FormatIndex(r, table.Range.Column + i));
                var look = Most(styles, formats, one.New && type is { } told ? one.Kept with { NumberFormat = SourceCells.Format(told, sheet.Workbook.Culture) } : one.Kept);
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
