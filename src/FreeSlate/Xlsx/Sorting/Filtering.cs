using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx.Sorting;

/// <summary>
/// A sheet's AutoFilter as Excel's Range.AutoFilter keeps it, measured against Excel 16
/// (tests/corpus/xlsx/questions/filter): see <see cref="Worksheet.AutoFilter(RangeRef, int, ColumnFilter?)"/>. The
/// filter lives in the sheet's markup (autoFilter) as Excel writes it, and is read from there to be applied again.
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
        if (Read(sheet) != null)
            return;
        Unprotected(sheet);
        var area = Area(sheet, range);
        Write(sheet, new XElement(Main(sheet) + "autoFilter", new XAttribute("ref", area.ToMarkup())));
        Name(sheet, range.IsSingleCell ? area : range);
        Done(sheet);
    }

    /// <summary>Filters a column of a sheet's AutoFilter (turning it on where it is off), or clears the column's filter.</summary>
    public static void Filter(Worksheet sheet, RangeRef range, int field, ColumnFilter? criteria)
    {
        Check(sheet, range);
        Unprotected(sheet);
        var existing = Read(sheet);
        // A sheet has one AutoFilter: a range elsewhere filters the one there is (measured: H1:I3 filtered by its
        // first column with A1:F21 filtered filters A1:F21 by its first column).
        var area = existing is { } known && RangeRef.TryParse((string?)known.Element.Attribute("ref"), out var held) ? held : Area(sheet, range);
        if (field < 1 || field > area.Columns)
            throw new InvalidOperationException(Failed);
        var element = existing?.Element ?? new XElement(Main(sheet) + "autoFilter", new XAttribute("ref", area.ToMarkup()));
        var column = criteria == null ? null : FilterColumns.Make(sheet, area, field - 1, criteria);
        var colId = (field - 1).ToString(CultureInfo.InvariantCulture);
        element.Elements().Where(e => e.Name.LocalName == "filterColumn" && (string?)e.Attribute("colId") == colId).Remove();
        if (column != null)
        {
            var after = element.Elements().LastOrDefault(e => e.Name.LocalName == "filterColumn" && int.TryParse((string?)e.Attribute("colId"), out var id) && id < field - 1);
            if (after != null)
                after.AddAfterSelf(column);
            else
                element.AddFirst(column);
        }
        var hidden = Apply(sheet, area, element);
        Hide(sheet, area, hidden);
        Write(sheet, element);
        if (existing == null)
            Name(sheet, range.IsSingleCell ? area : range);
        else if (sheet.Workbook.Names.Find(DatabaseName, sheet) is not { Sheet: not null })
            Name(sheet, area);
        Done(sheet);
    }

    /// <summary>
    /// Shows every row of the filter and takes its columns' filters away (Excel's ShowAllData), or the rows an advanced
    /// filter hid; refused where nothing filters (measured: a sheet without a filter, one whose filter filters no
    /// column, one whose advanced filter hid no row).
    /// </summary>
    public static void ShowAll(Worksheet sheet)
    {
        sheet.Load();
        if (!Filtered(sheet) || Refusals.Protection(sheet) != null)
            throw new InvalidOperationException(ShowAllFailed);
        if (Read(sheet) is { } filter && Range(sheet) is { } area && filter.Element.Elements().Any(e => e.Name.LocalName == "filterColumn"))
        {
            filter.Element.Elements().Where(e => e.Name.LocalName == "filterColumn").Remove();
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
    static RangeRef? Database(Worksheet sheet)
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

    // ---------------------------------------------------------------- the range

    /// <summary>Refuses a filter set or changed on a protected sheet, whatever its protection allows (measured).</summary>
    static void Unprotected(Worksheet sheet)
    {
        if (Refusals.Protection(sheet) != null)
            throw new InvalidOperationException(ProtectedSheet);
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
        if (range.Rows > 1)
            return range;
        var area = Region(sheet, range);
        if (area.Rows < 2)
            throw new InvalidOperationException(Failed);
        return area;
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
                ref var cell = ref sheet.Cells.Find(r, column);
                if (!System.Runtime.CompilerServices.Unsafe.IsNullRef(ref cell) && cell.Kind != ValueKind.Empty)
                    return true;
            }
            return false;
        }
    }

    // ---------------------------------------------------------------- applying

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
        for (var r = area.Row + 1; r <= Last(sheet, area); r++)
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
        var cells = sheet.Cells;
        for (var r = area.Row + 1; r <= Last(sheet, area); r++)
        {
            if (hidden.Contains(r))
                cells.EnsureRow(r).Flags |= RowFlags.Hidden;
            else if (cells.Row(r) is { } row && (row.Flags & RowFlags.Hidden) != 0)
            {
                row.Flags &= ~RowFlags.Hidden;
                if (row.Count == 0 && !row.HasProperties)
                    cells.Drop(r);
            }
        }
    }

    // ---------------------------------------------------------------- markup

    static XNamespace Main(Worksheet sheet) => XNamespace.Get(sheet.MainNamespace);

    static (SheetSection Section, XElement Element)? Read(Worksheet sheet)
    {
        sheet.Load();
        if (sheet.Sections.Find(s => s.Name == "autoFilter" && s.Markup != null) is not { } section || SheetMarkup.Parse(section.Markup!) is not { } element)
            return null;
        return (section, element);
    }

    /// <summary>Puts the filter's markup in place of the one the sheet has, and marks the sheet as filtered where a column filters.</summary>
    static void Write(Worksheet sheet, XElement element)
    {
        var markup = element.ToString(SaveOptions.DisableFormatting);
        if (sheet.Sections.Find(s => s.Name == "autoFilter" && s.Markup != null) is { } section)
            section.Markup = markup;
        else
            RangeEditor.Insert(sheet, "autoFilter", markup);
        FilterMode(sheet, element.Elements().Any(e => e.Name.LocalName == "filterColumn"));
    }

    /// <summary>Whether the sheet is marked as filtered (filterMode of sheetPr).</summary>
    internal static bool Filtered(Worksheet sheet) =>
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
            string[] order = ["syncHorizontal", "syncVertical", "syncRef", "transitionEvaluation", "transitionEntry", "published", "codeName", "filterMode", "enableFormatConditionsCalculation"];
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
        sheet.Touch();
        Calc.Functions.FiltersChanged(sheet);
        sheet.Workbook.Edited();
    }
}
