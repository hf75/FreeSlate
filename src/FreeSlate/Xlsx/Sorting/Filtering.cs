using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx.Sorting;

/// <summary>
/// A sheet's AutoFilter as Excel's Range.AutoFilter keeps it, measured against Excel 16
/// (tests/corpus/xlsx/questions/filter): see <see cref="Worksheet.AutoFilter(RangeRef, int, ColumnFilter?)"/>. The
/// filter lives in the sheet's markup (autoFilter) as Excel writes it, and is read from there to be applied again.
/// A table has a filter of its own, which lives in the table's part (tests/corpus/xlsx/questions/tables): it covers
/// the headers and the data without the totals, leaves the sheet unmarked and gives it no name; a range that begins
/// in a table filters the table.
/// </summary>
static class Filtering
{
    /// <summary>Excel's words where it refuses a filter.</summary>
    internal const string Failed = "AutoFilter method of Range class failed";

    /// <summary>Excel's words where it refuses to show all of a sheet that nothing filters.</summary>
    internal const string ShowAllFailed = "ShowAllData method of Worksheet class failed";

    /// <summary>Excel's words where it refuses to apply a filter again.</summary>
    internal const string ApplyFailed = "ApplyFilter method of AutoFilter class failed";

    /// <summary>Excel's words where it refuses to turn a filter off.</summary>
    internal const string RemoveFailed = "Unable to set the AutoFilterMode property of the Worksheet class";

    /// <summary>Excel's words where it refuses a filter on a protected sheet.</summary>
    internal const string ProtectedSheet = "You cannot use this command on a protected sheet. To use this command, you must first unprotect the sheet "
        + "(Review tab, Protect group, Unprotect Sheet button). You may be prompted for a password.";

    internal const string DatabaseName = "_xlnm._FilterDatabase";

    /// <summary>The range of a sheet's AutoFilter, headers and all; null where it has none.</summary>
    public static RangeRef? Range(Worksheet sheet) =>
        Read(sheet) is { } filter && (string?)filter.Element.Attribute("ref") is { } text && RangeRef.TryParse(text, out var range) ? range : null;

    /// <summary>Turns a sheet's AutoFilter on (one that is on stays as it is).</summary>
    public static void TurnOn(Worksheet sheet, RangeRef range)
    {
        Check(sheet, range);
        if (TableAt(sheet, range) is { } table)
        {
            TurnOn(table);
            return;
        }
        if (Read(sheet) != null)
            return;
        Unprotected(sheet);
        var area = Area(sheet, range);
        Write(sheet, new XElement(Main(sheet) + "autoFilter", new XAttribute("ref", area.ToMarkup())));
        Name(sheet, range.IsSingleCell || range.IsWholeColumns || range.IsWholeRows ? area : range);
        Done(sheet);
    }

    /// <summary>Filters a column of a sheet's AutoFilter (turning it on where it is off), or clears the column's filter.</summary>
    public static void Filter(Worksheet sheet, RangeRef range, int field, ColumnFilter? criteria)
    {
        Check(sheet, range);
        if (TableAt(sheet, range) is { } table)
        {
            Filter(table, field, criteria);
            return;
        }
        Unprotected(sheet);
        var existing = Read(sheet);
        // A sheet has one AutoFilter: a range elsewhere filters the one there is (measured: H1:I3 filtered by its
        // first column with A1:F21 filtered filters A1:F21 by its first column).
        var area = existing is { } known && RangeRef.TryParse((string?)known.Element.Attribute("ref"), out var held) ? held : Area(sheet, range);
        if (field < 1 || field > area.Columns)
            throw new InvalidOperationException(Failed);
        var element = existing?.Element ?? new XElement(Main(sheet) + "autoFilter", new XAttribute("ref", area.ToMarkup()));
        Set(element, field, criteria == null ? null : FilterColumns.Make(sheet, area, field - 1, criteria));
        var hidden = Apply(sheet, area, element);
        Hide(sheet, area, hidden);
        Write(sheet, element);
        if (existing == null)
            Name(sheet, range.IsSingleCell || range.IsWholeColumns || range.IsWholeRows ? area : range);
        else if (sheet.Workbook.Names.Find(DatabaseName, sheet) is not { Sheet: not null })
            Name(sheet, area);
        Done(sheet);
    }

    /// <summary>Puts a column's filter in a filter's markup, in the order of the columns, in place of the one it had.</summary>
    static void Set(XElement element, int field, XElement? column)
    {
        var old = FilterReading.Column(element, field);
        var marks = old?.Attributes().Where(a => a.Name.LocalName is "hiddenButton" or "showButton").Select(a => new XAttribute(a)).ToList() ?? [];
        old?.Remove();
        // A button that is hidden stays hidden, whatever the column keeps.
        if (column == null && marks.Count > 0)
            column = new XElement(element.Name.Namespace + "filterColumn", new XAttribute("colId", (field - 1).ToString(CultureInfo.InvariantCulture)));
        if (column == null)
            return;
        foreach (var mark in marks.Where(m => column.Attribute(m.Name) == null))
            column.Add(mark);
        Insert(element, column, field);
    }

    /// <summary>Puts the markup of a column in a filter's, in the order of the columns.</summary>
    static void Insert(XElement element, XElement column, int field)
    {
        var after = element.Elements().LastOrDefault(e => e.Name.LocalName == "filterColumn" && int.TryParse((string?)e.Attribute("colId"), out var id) && id < field - 1);
        if (after != null)
            after.AddAfterSelf(column);
        else
            element.AddFirst(column);
    }

    /// <summary>Whether a column of the filter keeps some rows alone: one whose button is hidden may keep them all.</summary>
    static bool Keeps(XElement element) => element.Elements().Any(e => e.Name.LocalName == "filterColumn" && e.HasElements);

    /// <summary>Lets every column keep all; buttons that are hidden stay so.</summary>
    static void Clear(XElement element)
    {
        foreach (var column in element.Elements().Where(e => e.Name.LocalName == "filterColumn").ToList())
        {
            column.RemoveNodes();
            if (!column.Attributes().Any(a => a.Name.LocalName is "hiddenButton" or "showButton"))
                column.Remove();
        }
    }

    /// <summary>Shows or hides the button of a column of a filter; false where the filter has no such column.</summary>
    static bool Button(XElement element, RangeRef area, int field, bool visible)
    {
        if (field < 1 || field > area.Columns)
            return false;
        var column = FilterReading.Column(element, field);
        if (column == null)
        {
            if (visible)
                return true;
            column = new XElement(element.Name.Namespace + "filterColumn", new XAttribute("colId", (field - 1).ToString(CultureInfo.InvariantCulture)));
            Insert(element, column, field);
        }
        column.SetAttributeValue("showButton", null);
        column.SetAttributeValue("hiddenButton", visible ? null : "1");
        if (visible && !column.HasElements)
            column.Remove();
        return true;
    }

    /// <summary>Whether a column of a filter shows its button; false without a filter.</summary>
    internal static bool HasButton(XElement? element, int field) =>
        element != null && (FilterReading.Column(element, field) is not { } column || !SheetSections.Flag(column, "hiddenButton", false) && SheetSections.Flag(column, "showButton", true));

    public static void Button(Worksheet sheet, int field, bool visible)
    {
        Unprotected(sheet);
        if (Read(sheet) is not { } filter || Range(sheet) is not { } area || !Button(filter.Element, area, field, visible))
            throw new InvalidOperationException(Failed);
        Write(sheet, filter.Element);
        Done(sheet);
    }

    public static void Button(Table table, int field, bool visible)
    {
        Unprotected(table.Sheet);
        var (document, filter) = Read(table);
        if (filter == null || !Button(filter, Area(table), field, visible))
            throw new InvalidOperationException(Failed);
        Write(table, document);
    }

    /// <summary>Sorts the data of the sheet's filter; the filter keeps the sort in its own markup.</summary>
    public static void Sort(Worksheet sheet, IReadOnlyList<SortField> keys, bool matchCase)
    {
        if (Range(sheet) is not { } area)
            throw new InvalidOperationException(Failed);
        Sorter.Sort(sheet, area, keys, SortHeader.Yes, matchCase, SortOrientation.Rows, kept: state =>
        {
            if (Read(sheet) is not { } filter)
                return;
            filter.Element.Elements().Where(e => e.Name.LocalName == "sortState").Remove();
            // The sort follows the columns, before what extends the filter.
            if (filter.Element.Elements().LastOrDefault(e => e.Name.LocalName == "filterColumn") is { } last)
                last.AddAfterSelf(state);
            else
                filter.Element.AddFirst(state);
            filter.Section.Markup = filter.Element.ToString(SaveOptions.DisableFormatting);
        });
    }

    /// <summary>
    /// Shows every row of the filter and takes its columns' filters away (Excel's ShowAllData), or the rows an advanced
    /// filter hid; of a sheet none of whose own filters hides rows the filter of the table the selected cell lies in
    /// (measured with A1 selected in a table). Refused where nothing filters (measured: a sheet without a filter, one
    /// whose filter filters no column, one whose advanced filter hid no row).
    /// </summary>
    public static void ShowAll(Worksheet sheet)
    {
        sheet.Load();
        if (!Filtered(sheet) && sheet.Viewed().Selected is var cell && TableAt(sheet, new RangeRef(cell.Row, cell.Column, cell.Row, cell.Column)) is { } table && Filtered(table))
        {
            ShowAll(table);
            return;
        }
        if (!Filtered(sheet) || Refusals.Protection(sheet) != null)
            throw new InvalidOperationException(ShowAllFailed);
        if (Read(sheet) is { } filter && Range(sheet) is { } area && Keeps(filter.Element))
        {
            Clear(filter.Element);
            Hide(sheet, area, []);
            Write(sheet, filter.Element);
        }
        else
        {
            // An advanced filter in place: the rows of its list, which the sheet's hidden name holds.
            if (Database(sheet) is { } list)
                Hide(sheet, list, []);
            FilterMode(sheet, false);
        }
        Done(sheet);
    }

    /// <summary>The range of the sheet's hidden name of its filter's list; null where it has none of its own cells.</summary>
    internal static RangeRef? Database(Worksheet sheet)
    {
        if (sheet.Workbook.Names.Find(DatabaseName, sheet) is not { Sheet: not null } name)
            return null;
        var text = name.Formula[1..];
        var bang = text.LastIndexOf('!');
        return RangeRef.TryParse(bang >= 0 ? text[(bang + 1)..] : text, out var range) ? range : null;
    }

    /// <summary>
    /// Applies the filter again to what the cells hold now (Excel's AutoFilter.ApplyFilter), naming its range where it
    /// had no name (measured); refused on a protected sheet unless its protection allows AutoFilter.
    /// </summary>
    public static void Reapply(Worksheet sheet)
    {
        if (Read(sheet) is not { } filter || Range(sheet) is not { } area)
            return;
        if (!Allowed(sheet))
            throw new InvalidOperationException(ApplyFailed);
        var hidden = Apply(sheet, area, filter.Element);
        Hide(sheet, area, hidden);
        Write(sheet, filter.Element);
        if (sheet.Workbook.Names.Find(DatabaseName, sheet) is not { Sheet: not null })
            Name(sheet, area);
        Done(sheet);
    }

    /// <summary>Whether the sheet is not protected, or its protection allows AutoFilter (autoFilter="0").</summary>
    static bool Allowed(Worksheet sheet) =>
        Refusals.Protection(sheet) is not { } protection || (string?)protection.Attribute("autoFilter") is "0" or "false";

    /// <summary>Turns the AutoFilter off: every row of it is shown; the name of its range stays (measured).</summary>
    public static void Remove(Worksheet sheet)
    {
        if (Read(sheet) is not { } filter)
            return;
        if (!Allowed(sheet))
            throw new InvalidOperationException(RemoveFailed);
        if (Range(sheet) is { } area)
            Hide(sheet, area, []);
        sheet.Sections.Remove(filter.Section);
        FilterMode(sheet, false);
        Done(sheet);
    }

    // ---------------------------------------------------------------- a table's filter

    /// <summary>The table a range begins in; null for one outside the sheet's tables.</summary>
    static Table? TableAt(Worksheet sheet, RangeRef range) => sheet.Workbook.Tables.At(sheet, range.Row, range.Column) is { Part: not null } table ? table : null;

    /// <summary>The table's part and the filter in it; null for a table whose filter is turned off.</summary>
    static (XDocument Document, XElement? Filter) Read(Table table)
    {
        table.Sheet.Load();
        var document = table.Sheet.Workbook.Package.ReadXml(table.Part!);
        var filter = document.Root!.Elements().FirstOrDefault(e => e.Name.LocalName == "autoFilter");
        if (filter != null && table.Sheet.EnteredView != null)
            NamedViewPart.Show(table.Sheet, table, filter);
        return (document, filter);
    }

    /// <summary>The markup of a table's filter, null where it is turned off.</summary>
    internal static XElement? Markup(Table table) => Read(table).Filter;

    /// <summary>The markup of a sheet's own filter, null where it has none.</summary>
    internal static XElement? Markup(Worksheet sheet) => Read(sheet)?.Element;

    /// <summary>The headers and the data a table's filter covers, the totals left out (measured: A1:F21 of A1:F22).</summary>
    static RangeRef Area(Table table) => table.Range with { LastRow = table.Range.LastRow - table.TotalsRows };

    /// <summary>The range of a table's filter; null where it is turned off.</summary>
    public static RangeRef? Range(Table table) =>
        Read(table).Filter is { } filter && RangeRef.TryParse((string?)filter.Attribute("ref"), out var range) ? range : null;

    /// <summary>
    /// Takes the sheet's own filter away for a table made over cells of it: the filter where it covers the table's range,
    /// null for one that covers other cells too, whose rows are shown.
    /// </summary>
    internal static XElement? Take(Worksheet sheet, RangeRef area)
    {
        if (Read(sheet) is not { } filter || Range(sheet) is not { } own || !own.Intersects(area))
            return null;
        var same = own == area;
        if (!same)
            Hide(sheet, own, []);
        sheet.Sections.Remove(filter.Section);
        FilterMode(sheet, false);
        return same ? new XElement(filter.Element) : null;
    }

    /// <summary>Whether a column of a table's filter filters.</summary>
    internal static bool Filtered(Table table) => Read(table).Filter is { } filter && Keeps(filter);

    public static void TurnOn(Table table)
    {
        Unprotected(table.Sheet);
        var (document, filter) = Read(table);
        if (filter != null)
            return;
        if (table.HeaderRows == 0)
            throw new InvalidOperationException(Failed);
        document.Root!.AddFirst(new XElement(document.Root.Name.Namespace + "autoFilter", new XAttribute("ref", Area(table).ToMarkup())));
        Write(table, document);
    }

    public static void Filter(Table table, int field, ColumnFilter? criteria)
    {
        Unprotected(table.Sheet);
        var (document, filter) = Read(table);
        if (field < 1 || field > table.Range.Columns || filter == null && table.HeaderRows == 0)
            throw new InvalidOperationException(Failed);
        var area = Area(table);
        if (filter == null)
        {
            filter = new XElement(document.Root!.Name.Namespace + "autoFilter", new XAttribute("ref", area.ToMarkup()));
            document.Root.AddFirst(filter);
        }
        Set(filter, field, criteria == null ? null : FilterColumns.Make(table.Sheet, area, field - 1, criteria, inTable: true));
        var hidden = Apply(table.Sheet, area, filter);
        Hide(table.Sheet, area, hidden);
        Write(table, document);
    }

    /// <summary>
    /// Filters a column of a table by markup made elsewhere, that of slicers, or clears its filter. Refused where the
    /// table's filter is turned off, and on a protected sheet unless its protection allows AutoFilter (measured).
    /// </summary>
    internal static void Filter(Table table, int field, XElement? column)
    {
        if (!Allowed(table.Sheet))
            throw new InvalidOperationException(ProtectedSheet);
        var (document, filter) = Read(table);
        if (filter == null)
            throw new InvalidOperationException(Failed);
        var area = Area(table);
        Set(filter, field, column);
        Hide(table.Sheet, area, Apply(table.Sheet, area, filter));
        Write(table, document);
    }

    public static void ShowAll(Table table)
    {
        if (!Allowed(table.Sheet))
            throw new InvalidOperationException(ShowAllFailed);
        var (document, filter) = Read(table);
        if (filter == null)
            return;
        Clear(filter);
        Hide(table.Sheet, Area(table), []);
        Write(table, document);
    }

    public static void Reapply(Table table)
    {
        if (!Allowed(table.Sheet))
            throw new InvalidOperationException(ApplyFailed);
        var (document, filter) = Read(table);
        if (filter == null)
            return;
        var area = Area(table);
        Hide(table.Sheet, area, Apply(table.Sheet, area, filter));
        Write(table, document);
    }

    public static void Remove(Table table)
    {
        Unprotected(table.Sheet);
        var (document, filter) = Read(table);
        if (filter == null)
            return;
        filter.Remove();
        Hide(table.Sheet, Area(table), []);
        Write(table, document);
    }

    static void Write(Table table, XDocument document)
    {
        if (table.Sheet.EnteredView != null && document.Root!.Elements().FirstOrDefault(e => e.Name.LocalName == "autoFilter") is { } filter)
            NamedViewPart.Keep(table.Sheet, table, filter);
        table.Sheet.Workbook.Package.Replace(table.Part!, FreeSlate.Xlsx.PackageParts.Bytes(document));
        Done(table.Sheet);
    }

    // ---------------------------------------------------------------- the range

    /// <summary>Refuses a filter set or changed on a protected sheet, whatever its protection allows (measured).</summary>
    static void Unprotected(Worksheet sheet)
    {
        if (Refusals.Protection(sheet) != null)
            throw new InvalidOperationException(ProtectedSheet);
    }

    /// <summary>
    /// The cells of a sheet that show the button of a filter, each with whether its column filters: the heads of its own
    /// filter's columns and of its tables', without those whose button is hidden. The ranges in which a column filters
    /// are put into <paramref name="filtered"/>.
    /// </summary>
    internal static Dictionary<long, bool> Buttons(Worksheet sheet, List<RangeRef>? filtered = null)
    {
        var buttons = new Dictionary<long, bool>();
        void Add(XElement? filter, RangeRef range)
        {
            for (var c = range.Column; c <= range.LastColumn; c++)
                buttons[Grid.Key(range.Row, c)] = false;
            var any = false;
            foreach (var column in filter?.Elements().Where(e => e.Name.LocalName == "filterColumn") ?? [])
            {
                if (SheetSections.Number(column, "colId") is not { } id)
                    continue;
                any |= column.HasElements;
                if (SheetSections.Flag(column, "hiddenButton", false) || !SheetSections.Flag(column, "showButton", true))
                    buttons.Remove(Grid.Key(range.Row, range.Column + (int)id));
                else if (column.HasElements)
                    buttons[Grid.Key(range.Row, range.Column + (int)id)] = true;
            }
            if (any)
                filtered?.Add(range);
        }
        if (Range(sheet) is { } own)
            Add(Read(sheet)?.Element, own);
        foreach (var table in sheet.Workbook.Tables)
        {
            if (table.Sheet == sheet && Range(table) is { } range)
                Add(Read(table).Filter, range);
        }
        foreach (var (key, filters) in sheet.StyledTables.Labels.Fields)
            buttons[key] = filters;
        return buttons;
    }

    internal static void Check(Worksheet sheet, RangeRef range)
    {
        if (!sheet.HasCells)
            throw new InvalidOperationException($"{sheet.Name} is no sheet of cells.");
        if (!new CellRef(range.Row, range.Column).IsValid || !new CellRef(range.LastRow, range.LastColumn).IsValid)
            throw new ArgumentOutOfRangeException(nameof(range), range, "The range lies outside the sheet.");
        sheet.Load();
    }

    /// <summary>
    /// The range a new AutoFilter takes: the range given, or for a cell or a row the block of cells around it (Excel's
    /// current region; measured: A1 and A1:F1 give A1:F21 where the cells fill A1:F21).
    /// </summary>
    static RangeRef Area(Worksheet sheet, RangeRef range)
    {
        // Of whole rows and columns what is used counts (measured: A:E gives A1:E7, the first row the list below it), and somewhere there has to be something.
        if (range.IsWholeColumns || range.IsWholeRows)
            range = sheet.Cells.Bounds() is { } used ? range with
            {
                Column = range.IsWholeRows ? Math.Max(range.Column, used.Column) : range.Column, LastColumn = range.IsWholeRows ? Math.Min(range.LastColumn, used.LastColumn) : range.LastColumn,
                LastRow = range.IsWholeColumns ? Math.Min(range.LastRow, used.LastRow) : range.LastRow,
            } : new RangeRef(range.First);
        if (range.Rows > 1)
            return Holds(sheet, range) ? range : throw new InvalidOperationException(Failed);
        var area = Region(sheet, range);
        if (area.Rows < 2)
            throw new InvalidOperationException(Failed);
        return area;
    }

    /// <summary>Whether a cell of a range holds anything.</summary>
    static bool Holds(Worksheet sheet, RangeRef range)
    {
        for (var r = range.Row; r <= Math.Min(range.LastRow, sheet.Cells.RowCount - 1); r++)
        {
            if (sheet.Cells.Row(r) is not { } line)
                continue;
            foreach (ref readonly var cell in line.Cells)
            {
                if (cell.Column >= range.Column && cell.Column <= range.LastColumn && cell.Kind != ValueKind.Empty)
                    return true;
            }
        }
        return false;
    }

    /// <summary>The cells around a range up to the first empty rows and columns all round (Excel's CurrentRegion).</summary>
    internal static RangeRef Region(Worksheet sheet, RangeRef range)
    {
        if (sheet.Cells.Bounds() is not { } bounds)
            return range;
        var area = range;
        for (var grown = true; grown;)
        {
            grown = false;
            while (area.Row > 0 && Any(sheet, area.Row - 1, area.Column - 1, area.LastColumn + 1))
                (area, grown) = (area with { Row = area.Row - 1 }, true);
            while (area.LastRow < bounds.LastRow && Any(sheet, area.LastRow + 1, area.Column - 1, area.LastColumn + 1))
                (area, grown) = (area with { LastRow = area.LastRow + 1 }, true);
            while (area.Column > 0 && AnyDown(sheet, area.Column - 1, area.Row - 1, area.LastRow + 1))
                (area, grown) = (area with { Column = area.Column - 1 }, true);
            while (area.LastColumn < bounds.LastColumn && AnyDown(sheet, area.LastColumn + 1, area.Row - 1, area.LastRow + 1))
                (area, grown) = (area with { LastColumn = area.LastColumn + 1 }, true);
        }
        return area;

        static bool Any(Worksheet sheet, int row, int first, int last)
        {
            if (sheet.Cells.Row(row) is not { Count: > 0 } line)
                return false;
            for (var i = 0; i < line.Count; i++)
            {
                var c = line.Cells[i].Column;
                if (c >= first && c <= last && line.Cells[i].Kind != ValueKind.Empty)
                    return true;
            }
            return false;
        }

        static bool AnyDown(Worksheet sheet, int column, int first, int last)
        {
            for (var r = Math.Max(0, first); r <= last; r++)
            {
                ref readonly var cell = ref sheet.Cells.Find(r, column);
                if (!System.Runtime.CompilerServices.Unsafe.IsNullRef(in cell) && cell.Kind != ValueKind.Empty)
                    return true;
            }
            return false;
        }
    }

    // ---------------------------------------------------------------- applying

    /// <summary>Applies all filters of a sheet to what its cells hold now, those of the named view it is shown in: protection asks nobody then.</summary>
    internal static void Refresh(Worksheet sheet)
    {
        if (Read(sheet) is { } own && Range(sheet) is { } range)
            Hide(sheet, range, Apply(sheet, range, own.Element));
        foreach (var table in sheet.Workbook.Tables.Where(t => ReferenceEquals(t.Sheet, sheet) && t.Part != null))
        {
            if (Read(table).Filter is { } filter && Range(table) is { } area)
                Hide(sheet, area, Apply(sheet, area, filter));
        }
        Done(sheet);
    }

    /// <summary>The rows of a filter's data the filter lets through.</summary>
    internal static List<int> Shown(Worksheet sheet, RangeRef area, XElement filter)
    {
        var hidden = Apply(sheet, area, filter);
        return [.. Enumerable.Range(area.Row + 1, Math.Max(0, Last(sheet, area) - area.Row)).Where(r => !hidden.Contains(r))];
    }

    /// <summary>
    /// The rows of the filter's data a filter hides: each row whose cell of a filtered column does not pass that
    /// column's filter. The filters that count from the data (the top, the average, periods from today) are counted
    /// anew and written back.
    /// </summary>
    static HashSet<int> Apply(Worksheet sheet, RangeRef area, XElement element)
    {
        var tests = new List<Func<int, bool>>();
        foreach (var column in element.Elements().Where(e => e.Name.LocalName == "filterColumn"))
        {
            if (!int.TryParse((string?)column.Attribute("colId"), NumberStyles.None, CultureInfo.InvariantCulture, out var id) || id >= area.Columns)
                continue;
            if (FilterColumns.Test(sheet, area, area.Column + id, column) is { } test)
                tests.Add(test);
        }
        var hidden = new HashSet<int>();
        if (tests.Count == 0)
            return hidden;
        var last = Last(sheet, area);
        for (var r = area.Row + 1; r <= last; r++)
        {
            foreach (var test in tests)
            {
                if (!test(r))
                {
                    hidden.Add(r);
                    break;
                }
            }
        }
        return hidden;
    }

    /// <summary>The last row of the filter's data that holds anything: the rows below are left as they are.</summary>
    internal static int Last(Worksheet sheet, RangeRef area) =>
        sheet.Cells.Bounds() is { } bounds ? Math.Min(area.LastRow, bounds.LastRow) : area.Row;

    /// <summary>Hides the rows of the filter's data that do not pass and shows the others, also those hidden by hand (measured).</summary>
    internal static void Hide(Worksheet sheet, RangeRef area, HashSet<int> hidden)
    {
        sheet.Hold();
        var cells = sheet.Cells;
        using var drawings = HeldDrawings.Of(sheet, area.Row + 1, null);
        var last = Last(sheet, area);
        for (var r = area.Row + 1; r <= last; r++)
        {
            if (hidden.Contains(r))
                cells.EnsureRow(r).Flags |= RowFlags.Hidden;
            else if (cells.Row(r) is { } row && (row.Flags & RowFlags.Hidden) != 0)
            {
                cells.Edit(r)!.Flags &= ~RowFlags.Hidden;
                if (row.Count == 0 && !row.HasProperties)
                    cells.Drop(r);
            }
        }
    }

    // ---------------------------------------------------------------- markup

    static XNamespace Main(Worksheet sheet) => XNamespace.Get(sheet.MainNamespace);

    /// <summary>The filter of the sheet; while it is shown in a named view with what the view filters.</summary>
    static (SheetSection Section, XElement Element)? Read(Worksheet sheet)
    {
        if (Own(sheet) is not { } own)
            return null;
        if (sheet.EnteredView != null)
            NamedViewPart.Show(sheet, null, own.Element);
        return own;
    }

    /// <summary>The filter of the sheet itself, whatever view it is shown in.</summary>
    internal static (SheetSection Section, XElement Element)? Own(Worksheet sheet)
    {
        sheet.Load();
        if (sheet.Sections.Find(s => s.Name == "autoFilter" && s.Markup != null) is not { } section || SheetMarkup.Parse(section.Markup!) is not { } element)
            return null;
        return (section, element);
    }

    /// <summary>Puts the filter's markup in place of the one the sheet has, and marks the sheet as filtered where a column filters.</summary>
    static void Write(Worksheet sheet, XElement element)
    {
        if (sheet.EnteredView != null)
            NamedViewPart.Keep(sheet, null, element);
        var markup = element.ToString(SaveOptions.DisableFormatting);
        if (sheet.Sections.Find(s => s.Name == "autoFilter" && s.Markup != null) is { } section)
            section.Markup = markup;
        else
            RangeEditor.Insert(sheet, "autoFilter", markup);
        FilterMode(sheet, Keeps(element));
    }

    /// <summary>
    /// Gives a sheet the filter a file has for it: what the columns let through, without a look at the rows, which are
    /// hidden already.
    /// </summary>
    internal static void Put(Worksheet sheet, RangeRef range, IEnumerable<XElement> columns)
    {
        Write(sheet, new XElement(Main(sheet) + "autoFilter", new XAttribute("ref", range.ToMarkup()), columns));
        Name(sheet, range);
        Done(sheet);
    }

    /// <summary>Gives a table the filter a file has for it, or none.</summary>
    internal static void Put(Table table, bool shown, IEnumerable<XElement> columns)
    {
        var (document, old) = Read(table);
        old?.Remove();
        if (shown)
            document.Root!.AddFirst(new XElement(document.Root.Name.Namespace + "autoFilter", new XAttribute("ref", Area(table).ToMarkup()), columns));
        Write(table, document);
    }

    /// <summary>Whether the sheet is marked as filtered (filterMode of sheetPr).</summary>
    internal static bool Filtered(Worksheet sheet) => sheet.EnteredView != null ? Read(sheet)?.Element.Elements().Any(e => e.Name.LocalName == "filterColumn" && e.HasElements) ?? false :
        sheet.Sections.Find(s => s.Name == "sheetPr" && s.Markup != null) is { } section && SheetMarkup.Parse(section.Markup!) is { } element
        && (string?)element.Attribute("filterMode") is "1" or "true";

    /// <summary>The sheet's mark of a filter that filters (filterMode of sheetPr), as Excel writes it while a column filters.</summary>
    internal static void FilterMode(Worksheet sheet, bool on)
    {
        var section = sheet.Sections.Find(s => s.Name == "sheetPr" && s.Markup != null);
        var element = section == null ? null : SheetMarkup.Parse(section.Markup!);
        if (element == null)
        {
            if (!on)
                return;
            element = new XElement(Main(sheet) + "sheetPr");
        }
        if (on == ((string?)element.Attribute("filterMode") is "1" or "true"))
            return;
        element.SetAttributeValue("filterMode", on ? "1" : null);
        if (!on && !element.HasAttributes && !element.HasElements)
        {
            if (section != null)
                sheet.Sections.Remove(section);
            return;
        }
        // filterMode follows the sheet's code name and the marks before it (CT_SheetPr's order of attributes).
        if (on)
        {
            var attributes = element.Attributes().ToList();
            var order = Worksheet.SheetPropertyAttributes;
            element.ReplaceAttributes(attributes.OrderBy(a => a.IsNamespaceDeclaration ? -1 : Array.IndexOf(order, a.Name.LocalName) is var at and >= 0 ? at : order.Length));
        }
        var markup = element.ToString(SaveOptions.DisableFormatting);
        if (section != null)
            section.Markup = markup;
        else
            RangeEditor.Insert(sheet, "sheetPr", markup);
    }

    /// <summary>
    /// The hidden name of the filter's range, the sheet's own, as Excel gives it with the filter (measured): the range as
    /// it was given, a cell's block for a cell (A1:F1 is named A1:F1 where the filter takes A1:F21; A1 is named A1:F21).
    /// </summary>
    static void Name(Worksheet sheet, RangeRef area) => Name(sheet, DatabaseName, area, hidden: true);

    /// <summary>Gives a sheet's own name to a range of it, as Excel names the ranges of its filters ("Sheet1!$A$1:$F$21").</summary>
    internal static void Name(Worksheet sheet, string name, RangeRef area, bool hidden)
    {
        var text = $"{Culture.EnUS.SheetName(sheet.Name)}!{Absolute(area)}";
        sheet.Workbook.Names.Set(name, text, sheet).Hidden = hidden;

        static string Absolute(RangeRef area)
        {
            var first = $"${CellRef.ColumnName(area.Column)}${(area.Row + 1).ToString(CultureInfo.InvariantCulture)}";
            return area.IsSingleCell ? first : $"{first}:${CellRef.ColumnName(area.LastColumn)}${(area.LastRow + 1).ToString(CultureInfo.InvariantCulture)}";
        }
    }

    internal static void Done(Worksheet sheet)
    {
        NamedViewPart.Settle(sheet);
        NamedViewPart.Arrange(sheet);
        sheet.Touch();
        Calc.Functions.FiltersChanged(sheet);
        sheet.Workbook.Filtered();
    }
}
