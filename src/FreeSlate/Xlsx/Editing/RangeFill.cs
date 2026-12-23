using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Queries;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Editing;

/// <summary>
/// Fills plain ranges from outside the workbook, as Excel had them before there were tables and has them still for text files
/// and pages (measured with QueryTables.Add over queries, text files and pages refreshed in turn, XlsxCheck make 46):
/// - The range is one of lines, the names of the columns being the first. Lines are put in before the last one or taken out
///   before it, in the columns of the range as it is now (see <see cref="RefreshStyle"/> for the other ways).
/// - Columns are counted: more of them are whole columns of the sheet put in behind the last, fewer leave their cells
///   empty. Where the columns are to be known again by their names it goes as in a table, but nothing changes places.
/// - Formats stay where they are, new lines take those of the line above; no type brings a format of its own. Nothing is
///   sorted or filtered again.
/// - The formulas right beside the range go on beside new rows where that is asked for.
/// </summary>
static class RangeFill
{
    /// <summary>A column of the range.</summary>
    /// <param name="Id">The number by which the part names it; 0 for a new one.</param>
    /// <param name="Name">The source's name of it; null for one of the user's own and for the numbers of the rows.</param>
    /// <param name="Source">The place of the source's column that fills it; -1 for none.</param>
    sealed record Line(int Id, string? Name, int Source, bool Numbers = false)
    {
        public bool Filled => Source >= 0 || Numbers;
    }

    /// <summary>Puts what a source gives into the range it belongs to, or at a cell where there is none yet.</summary>
    /// <param name="at">The cell a new range begins at; null for one that is filled again.</param>
    /// <returns>Whether rows are missing because the sheet ends before them.</returns>
    public static bool Refresh(QueryTable query, RangeSource source, CellRef? at = null)
    {
        var sheet = query.Sheet;
        RangeEditor.Ready(sheet);
        if (Refusals.Protection(sheet) != null)
            throw new InvalidOperationException(Refusals.Protected);
        var heads = source.Names != null && query.Headers ? 1 : 0;
        var numbers = source.Names != null && query.RowNumbers;
        RangeRef old;
        if (at is { } place)
            old = MakeRoom(sheet, place, heads + Math.Max(source.Rows, 1), source.Columns + (numbers ? 1 : 0));
        else
            old = query.Range ?? throw new InvalidOperationException($"The cells {query.Name} filled are not known any more: the name for them is gone.");

        var (fields, keep) = (QueryFields.Read(query), query.KeepColumns);
        // The formulas beside the range have fields too, which are asked for anew each time.
        var beside = fields.List.FindLastIndex(f => !f.Formulas || f.Filled) + 1;
        var own = fields.List[beside..].ConvertAll(f => f.Id);
        fields.List.RemoveRange(beside, own.Count);
        var byName = at == null && source.Names != null && keep && fields.List.Exists(f => f.Bound);
        var (columns, first) = byName ? ByName(query, source, old, fields, numbers) : ByPlace(query, source, old, numbers, at != null);
        var (left, right) = (columns.FindIndex(c => c.Filled), columns.FindLastIndex(c => c.Filled));
        var range = new RangeRef(old.Row, first + left, old.LastRow, first + right);

        var count = Math.Min(source.Rows, Grid.Rows - old.Row - heads);
        var formulas = query.FillFormulas ? Beside(sheet, range, heads) : [];
        range = Lines(query, range, heads + Math.Max(count, 1), at != null);
        Write(query, source, range, columns, first, heads, count, at != null || !fields.Headers);
        GoOn(sheet, range, formulas, heads, old.LastRow);
        Describe(query, source, columns, fields, byName, keep, own, formulas.Count);
        query.Cells(range, hidden: false);
        if (query.FitColumns)
        {
            source.Fit(sheet, range with { LastColumn = range.LastColumn + formulas.Count });
            if (source.FitsRows)
                TableEditor.RowsByContent(sheet, range.Row, range.LastRow);
        }
        source.Finish(sheet);
        RangeEditor.Done(sheet.Workbook, [sheet]);
        return count < source.Rows;
    }

    static bool Held(Worksheet sheet, int row, int column) => !sheet[row, column].IsEmpty || sheet.HasFormula(row, column);

    /// <summary>The cells a new range takes. Where any of them holds something, whole columns are put in for all of it, and no row moves (measured).</summary>
    static RangeRef MakeRoom(Worksheet sheet, CellRef at, int lines, int columns)
    {
        if (at.Column + columns > Grid.Columns)
            throw new InvalidOperationException(Refusals.OffSheet);
        var range = new RangeRef(at.Row, at.Column, (int)Math.Min(at.Row + (long)lines, Grid.Rows) - 1, at.Column + columns - 1);
        if (Tables(sheet, range))
            throw new InvalidOperationException(TableMaker.Overlap);
        for (var r = range.Row; r <= Math.Min(range.LastRow, sheet.Cells.RowCount - 1); r++)
        {
            for (var c = range.Column; c <= range.LastColumn; c++)
            {
                if (!Held(sheet, r, c))
                    continue;
                CellEditor.Apply(new LineEdit(sheet, false, true, at.Column, columns, 0, Grid.Rows - 1));
                return range;
            }
        }
        return range;
    }

    static bool Tables(Worksheet sheet, RangeRef range) => sheet.Workbook.Tables.Any(t => ReferenceEquals(t.Sheet, sheet) && t.Range.Intersects(range));

    // ---------------------------------------------------------------- columns

    /// <summary>
    /// The columns by their places: more than before are whole columns of the sheet behind the last one, which look like it;
    /// the cells of fewer are emptied and lose their formats. (Excel does so over as many lines as there are now, and takes with
    /// them what stands below the range where these are more: here only the range's own cells are emptied.)
    /// </summary>
    static (List<Line> Columns, int First) ByPlace(QueryTable query, RangeSource source, RangeRef old, bool numbers, bool first)
    {
        var (sheet, columns) = (query.Sheet, new List<Line>());
        if (numbers)
            columns.Add(new Line(0, null, -1, true));
        columns.AddRange(Enumerable.Range(0, source.Columns).Select(i => new Line(0, source.Names?[i].Name, i)));
        if (first)
            return (columns, old.Column);
        if (columns.Count > old.Columns)
            Widen(query, old, old.LastColumn + 1, columns.Count - old.Columns, end: true);
        else if (columns.Count < old.Columns)
            RangeEditor.Overwrite(sheet, old with { Column = old.Column + columns.Count }, CellClear.All, notes: false);
        return (columns, old.Column);
    }

    /// <summary>Puts whole columns in for the range, or takes the cells behind its end where what lies beside is written over.</summary>
    static void Widen(QueryTable query, RangeRef old, int at, int count, bool end)
    {
        var sheet = query.Sheet;
        if (at + count > Grid.Columns)
            throw new InvalidOperationException(Refusals.OffSheet);
        if (query.Style == RefreshStyle.Overwrite && end)
        {
            var beside = new RangeRef(old.Row, at, old.LastRow, at + count - 1);
            if (Tables(sheet, beside))
                throw new InvalidOperationException(TableMaker.Overlap);
            RangeEditor.Overwrite(sheet, beside, CellClear.Contents);
            return;
        }
        CellEditor.Apply(new LineEdit(sheet, false, true, at, count, 0, Grid.Rows - 1));
    }

    /// <summary>
    /// The columns by the names they have in the source: the cells of one that is gone are taken out of the range's lines, whole
    /// columns come behind the last that stays for new ones, without formats; the user's own stay where they are.
    /// </summary>
    static (List<Line> Columns, int First) ByName(QueryTable query, RangeSource source, RangeRef old, QueryFields fields, bool numbers)
    {
        var sheet = query.Sheet;
        var names = source.Names!;
        // The name of the cells reaches from the first column a refresh writes to the last; the user's own may lie beside it.
        var first = old.Column - fields.List.TakeWhile(f => !f.Filled).Count();
        var found = new bool[names.Count];
        var columns = fields.List.Select(f => new Line(f.Id, f.Name, -1, f.Numbers)).ToList();
        foreach (var comparison in new[] { StringComparison.Ordinal, StringComparison.OrdinalIgnoreCase })
        {
            for (var i = 0; i < names.Count; i++)
            {
                if (found[i] || columns.FindIndex(c => c.Name != null && c.Source < 0 && string.Equals(c.Name, names[i].Name, comparison)) is not (>= 0 and var at))
                    continue;
                (columns[at], found[i]) = (columns[at] with { Source = i }, true);
            }
        }
        // Where the last column was that a source filled: new ones come there where none of them stays (measured: A, Own, C, D
        // that become X, Y are Own, X, Y).
        var place = columns.FindLastIndex(c => c.Name != null);
        for (var i = columns.Count - 1; i >= 0; i--)
        {
            if (columns[i] is not ({ Name: not null, Source: < 0 } or { Numbers: true }) || columns[i].Numbers && numbers)
                continue;
            CellEditor.Apply(new LineEdit(sheet, false, false, first + i, 1, old.Row, old.LastRow));
            columns.RemoveAt(i);
            if (i < place)
                place--;
        }
        if (numbers && !columns.Exists(c => c.Numbers))
        {
            var at = Math.Max(columns.FindIndex(c => c.Source >= 0), 0);
            Widen(query, old, first + at, 1, end: false);
            columns.Insert(at, new Line(0, null, -1, true));
        }
        var fresh = Enumerable.Range(0, names.Count).Where(i => !found[i]).Select(i => new Line(0, names[i].Name, i)).ToList();
        if (fresh.Count > 0)
        {
            var at = columns.FindLastIndex(c => c.Source >= 0) is >= 0 and var end ? end + 1 : Math.Clamp(place, 0, columns.Count);
            Widen(query, old, first + at, fresh.Count, at == columns.Count);
            for (var r = old.Row; r <= old.LastRow; r++)
            {
                for (var c = first + at; c < first + at + fresh.Count; c++)
                {
                    if (sheet.FormatIndex(r, c) != 0)
                        sheet.Formatted(r, c).Style = 0;
                }
            }
            columns.InsertRange(at, fresh);
        }
        return (columns, first);
    }

    // ---------------------------------------------------------------- lines

    /// <summary>Gives the range a number of lines, with room made for them as the refresh style says.</summary>
    static RangeRef Lines(QueryTable query, RangeRef range, int count, bool first)
    {
        var (sheet, now, style) = (query.Sheet, range.Rows, query.Style);
        var made = range with { LastRow = range.Row + count - 1 };
        if (first || count == now)
            return made;
        if (count < now)
        {
            if (style != RefreshStyle.InsertCells)
            {
                RangeEditor.Overwrite(sheet, range with { Row = made.LastRow + 1 }, CellClear.Contents);
                return made;
            }
            // The last line goes up without its formats, which stay where they are, counted from the first line, as those by
            // condition do.
            var kept = Enumerable.Range(range.Column, range.Columns).Select(c => sheet.FormatIndex(made.LastRow, c)).ToArray();
            TableEditor.Conditioned(sheet, range with { Row = range.LastRow }, made.LastRow);
            CellEditor.Apply(new LineEdit(sheet, true, false, made.LastRow, now - count, range.Column, range.LastColumn));
            for (var i = 0; i < kept.Length; i++)
                Look(sheet, made.LastRow, range.Column + i, kept[i]);
            return made;
        }
        var (more, last) = (count - now, range.LastRow);
        var (bandFirst, bandLast) = (range.Column, range.LastColumn);
        if (style != RefreshStyle.InsertCells)
        {
            var free = 0;
            while (free < more && (style == RefreshStyle.Overwrite || TableEditor.IsFree(sheet, range with { Row = range.LastRow + free + 1, LastRow = range.LastRow + free + 1 })))
                free++;
            var over = range with { Row = range.LastRow + 1, LastRow = range.LastRow + free };
            if (free > 0)
            {
                if (Tables(sheet, over))
                    throw new InvalidOperationException(TableMaker.Overlap);
                RangeEditor.Overwrite(sheet, over, CellClear.Contents);
            }
            (more, last, bandFirst, bandLast) = (more - free, last + free, 0, Grid.Columns - 1);
        }
        if (more == 0)
            return made;
        CellEditor.Apply(new LineEdit(sheet, true, true, last, more, bandFirst, bandLast));
        // The first of the new lines has the place of the last one, and its formats (measured).
        TableEditor.LookLike(sheet, new RangeRef(last, bandFirst, last, bandLast), last + more);
        return made;
    }

    static void Look(Worksheet sheet, int row, int column, int style)
    {
        if (sheet.FormatIndex(row, column) != style)
            sheet.Formatted(row, column).Style = style;
    }

    // ---------------------------------------------------------------- cells

    /// <summary>Writes the names and the rows into the columns the source fills.</summary>
    /// <param name="first">The sheet's column of the first of the columns.</param>
    /// <param name="made">Whether the range had no names before: only then are they bold.</param>
    static void Write(QueryTable query, RangeSource source, RangeRef range, List<Line> columns, int first, int heads, int count, bool made)
    {
        var (sheet, styles) = (query.Sheet, query.Sheet.Workbook.Styles);
        var whole = !columns.Exists(c => !c.Filled) && !columns.Where((c, i) => c.Source >= 0 && c.Source != i - columns.TakeWhile(l => l.Source < 0).Count()).Any();
        var keep = query.KeepFormats && !source.Formatted;
        if (!keep)
            RangeEditor.Unmerge(sheet, range.Intersects);
        for (var i = 0; i < columns.Count; i++)
        {
            if (!columns[i].Filled)
                continue;
            var cells = range with { Column = first + i, LastColumn = first + i };
            RangeEditor.Overwrite(sheet, cells, keep ? CellClear.Contents : CellClear.All, notes: false);
            if (heads == 0)
                continue;
            if (columns[i].Name is { } name)
                sheet.PutValue(range.Row, first + i, CellValue.From(name));
            if (query.BoldHeaders && (!keep || made))
                Look(sheet, range.Row, first + i, styles.EnsureChanged(sheet.FormatIndex(range.Row, first + i), new FormatChange { Bold = true }));
        }
        var data = range.Row + heads;
        if (columns.FindIndex(c => c.Numbers) is >= 0 and var numbers)
        {
            for (var r = 0; r < count; r++)
                sheet.PutValue(data + r, first + numbers, CellValue.From(r));
        }
        if (whole)
        {
            source.Write(sheet, data, first + columns.FindIndex(c => c.Source >= 0), count);
            return;
        }
        for (var i = 0; i < columns.Count; i++)
        {
            if (columns[i].Source >= 0)
                source.WriteColumn(sheet, columns[i].Source, data, first + i, count);
        }
    }

    // ---------------------------------------------------------------- formulas beside the range

    /// <summary>The formulas in the first row of the columns right beside the range, up to the first column that has none.</summary>
    static List<string> Beside(Worksheet sheet, RangeRef range, int heads)
    {
        var formulas = new List<string>();
        while (range.LastColumn + 1 + formulas.Count < Grid.Columns && sheet.Formula(range.Row + heads, range.LastColumn + 1 + formulas.Count) is { } text)
            formulas.Add(text);
        return formulas;
    }

    /// <summary>
    /// Gives the formulas of the first row to all rows, and takes them and their formats away beside rows that are gone; no
    /// cell moves for it. Where the first row itself is gone, its formulas read as they did before (measured: =C4*2 beside a
    /// range of four rows that has one left).
    /// </summary>
    static void GoOn(Worksheet sheet, RangeRef range, List<string> formulas, int heads, int oldLast)
    {
        var first = range.Row + heads;
        for (var i = 0; i < formulas.Count; i++)
        {
            var c = range.LastColumn + 1 + i;
            if (first == range.LastRow && first < oldLast && sheet.Formula(first, c) != formulas[i])
                sheet.SetFormula(first, c, formulas[i]);
            if (sheet.Formula(first, c) is not { } text)
                continue;
            if (first < range.LastRow)
                RangeEditor.Overwrite(sheet, new RangeRef(first + 1, c, range.LastRow, c), CellClear.Contents);
            TableEditor.Fill(sheet, new Formula(text.TrimStart('='), first, c), sheet.IsDynamicArray(first, c), first + 1, range.LastRow, empty: false);
            for (var r = first + 1; r <= range.LastRow; r++)
                Look(sheet, r, c, sheet.FormatIndex(first, c));
            if (oldLast > range.LastRow)
                RangeEditor.Overwrite(sheet, new RangeRef(range.LastRow + 1, c, oldLast, c), CellClear.All, notes: false);
        }
    }

    // ---------------------------------------------------------------- the part

    /// <summary>Writes down what fills the columns. Those not known again by their names are numbered anew each time; a text file and a page have none.</summary>
    /// <param name="keep">Whether the columns are to be known again by their names from now on.</param>
    /// <param name="own">The numbers of the columns of formulas beside the range at the last refresh.</param>
    static void Describe(QueryTable query, RangeSource source, List<Line> columns, QueryFields fields, bool byName, bool keep, List<int> own, int formulas)
    {
        if (source.Names == null)
            return;
        var next = byName ? fields.List.Select(f => f.Id + 1).Append(fields.Next).Max() : 1;
        var made = columns.Select(c => new QueryField(byName && c.Id > 0 ? c.Id : next++, c.Name, 0, c.Numbers) { Formulas = !c.Filled }).ToList();
        for (var i = 0; i < formulas; i++)
            made.Add(new QueryField(byName && i < own.Count ? own[i] : next++, null, 0) { Formulas = true });
        new QueryFields { List = made, Next = next }.Write(query);
        query.Change(root =>
        {
            root.SetAttributeValue("headers", query.Headers ? null : "0");
            var refresh = root.Element(root.Name.Namespace + "queryTableRefresh")!;
            // Columns counted by their places are none the user took out any more (measured).
            if (!byName)
                System.Xml.Linq.Extensions.Remove(refresh.Elements(root.Name.Namespace + "queryTableDeletedFields"));
            refresh.SetAttributeValue("headersInLastRefresh", query.Headers ? null : "0");
            refresh.SetAttributeValue("preserveSortFilterLayout", keep ? null : "0");
        });
    }
}
