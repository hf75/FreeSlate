using System.Xml.Linq;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Editing;

/// <summary>
/// What Excel refuses to do to cells, checked before anything changes, with Excel's reason (measured against Excel 16:
/// each of these leaves the workbook as it was).
/// </summary>
static class Refusals
{
    public const string Array = "You can't change part of an array.";
    public const string DataTable = "You can't change part of a data table.";
    public const string Merged = "We can't do that to a merged cell.";
    /// <summary>What Excel says where cells are to be copied more than once onto a range that holds part of them.</summary>
    public const string Overlapping = "The cells to copy and those to copy them to may not overlap unless they are of one size and shape.";

    public const string MergedSizes = "To do this, all the merged cells need to be the same size.";
    public const string Table = "This won't work because it would move cells in a table on your worksheet.";
    public const string Tables = "This won't work because it would change more than one table on your worksheet at once.";
    public const string TableHeader = "This won't work: it would take the header row of a table and leave the rest of the table.";
    public const string OffSheet = "Microsoft Excel can't insert new cells because it would push non-empty cells off the end of the worksheet.";
    public const string Protected = "The cell or chart you're trying to change is on a protected sheet.";
    public const string Pivot = "We can't make this change for the selected cells because it will affect a PivotTable.";
    public const string Filtered = "This will change a filtered range on your worksheet. To complete this task, please remove AutoFilters.";

    /// <summary>What a shared workbook refuses is what its history could not tell.</summary>
    public const string Shared = "This cannot be done while the workbook is shared.";

    /// <summary>
    /// Refuses a change Excel does not make while a workbook is shared (measured: cells put in or taken out among others, sheets deleted or
    /// copied, merged cells, conditional formats, validation, drawings and charts, hyperlinks, tables, protection, groups and subtotals, data
    /// tables, threads of comments, pivot tables, slicers and timelines, duplicates removed, texts split into columns, the
    /// colors of tabs).
    /// </summary>
    public static void Unshared(Workbook book)
    {
        if (book.Refuses)
            throw new InvalidOperationException(Shared);
    }

    public static void Check(LineEdit edit)
    {
        var sheet = edit.Sheet;
        if (!edit.Whole)
            Unshared(sheet.Workbook);
        Protection(edit);
        if (edit.Insert)
            OffTheSheet(edit);
        foreach (var array in sheet.Arrays.Values)
        {
            if (!array.Dynamic && !array.Range.IsSingleCell && Cuts(edit, array.Range))
                throw new InvalidOperationException(Array);
        }
        foreach (var table in sheet.DataTables.Values)
        {
            // A data table is its results with the row and the column before them, which hold its inputs and formulas:
            // lines and cells cut through those are refused too, unless the results go whole (measured: row 4 taken out
            // above the results C5:D8 is refused, and so is column E put in between the results E5:I5 and their
            // formula in D5; column B taken out with all results of B5:B11 is not).
            var whole = new RangeRef(Math.Max(0, table.Range.Row - 1), Math.Max(0, table.Range.Column - 1), table.Range.LastRow, table.Range.LastColumn);
            if (Cuts(edit, table.Range) || Cuts(edit, whole) && !TakenOut(edit, table.Range))
                throw new InvalidOperationException(DataTable);
        }
        // Cells put in to the right through the sheet's filter are refused; cells put in below it, or taken out, are not
        // (measured: A16 to the right in the filter A1:E32 is refused, C16:D16 down and C16:C17 to the left are done).
        if (edit is { Rows: false, Insert: true, Whole: false } && Filter(sheet) is { } filter
            && edit.BandFirst <= filter.LastRow && edit.BandLast >= filter.Row && edit.At <= filter.LastColumn)
            throw new InvalidOperationException(Filtered);
        // Excel refuses rows and columns through a pivot table; cells shifted through one it lays out anew from its
        // cache, which this does not do: it refuses them too.
        foreach (var location in PivotTables(sheet))
        {
            if (Cuts(edit, location))
                throw new InvalidOperationException(Pivot);
        }
        // Whole lines may go through one table, but not touch another one with it (measured: column B put in with tables in A5:E6
        // and B1:C2 is refused, and so is B taken out; where every table they touch begins with the first of them, B5:E6 and
        // C1:D2 with B:C, putting them in moves both; tables they hold whole are taken out together). A cell bound to XML by
        // itself is a table in this.
        if (edit.Whole)
        {
            var touched = sheet.Workbook.Tables.Where(t => ReferenceEquals(t.Sheet, sheet)).Select(t => t.Range).Concat(XmlData.XmlBindings.Cells(sheet)).Where(r => Touches(edit, r)).ToList();
            if (touched.Count > 1 && touched.Any(r => edit.Insert ? (edit.Rows ? r.Row : r.Column) < edit.At : !TakenOut(edit, r)))
                throw new InvalidOperationException(Tables);
        }
        foreach (var table in sheet.Workbook.Tables)
        {
            if (!ReferenceEquals(table.Sheet, sheet))
                continue;
            if (!edit.Whole && Across(edit, table.Range))
                throw new InvalidOperationException(Table);
            // Rows taken out that hold the header row and leave rows of the table behind.
            if (edit is { Rows: true, Insert: false } && table.HeaderRows > 0 && table.Range.Row >= edit.At && table.Range.Row <= edit.Last
                && table.Range.LastRow > edit.Last && edit.BandFirst <= table.Range.Column && edit.BandLast >= table.Range.LastColumn)
                throw new InvalidOperationException(TableHeader);
        }
    }

    /// <summary>Whether a range has cells in the lines of an edit, those put in counted from where they go.</summary>
    static bool Touches(LineEdit edit, RangeRef range) => (edit.Rows ? range.Row : range.Column) <= edit.At + edit.Count - 1 && (edit.Rows ? range.LastRow : range.LastColumn) >= edit.At;

    /// <summary>The range of the sheet's filter, if it has one.</summary>
    static RangeRef? Filter(Worksheet sheet) =>
        sheet.Sections.Find(s => s.Name == "autoFilter")?.Markup is { } markup && SheetMarkup.Parse(markup) is { } element
        && (string?)element.Attribute("ref") is { } text && RangeRef.TryParse(text, out var range) ? range : null;

    /// <summary>Where the sheet's pivot tables are.</summary>
    internal static IEnumerable<RangeRef> PivotTables(Worksheet sheet)
    {
        if (sheet.Part == null)
            yield break;
        var package = sheet.Workbook.Package;
        foreach (var relationship in package.Relationships(sheet.Part).Where(r => r.Is("pivotTable") && !r.External && package.Exists(r.Target)))
        {
            var location = package.ReadXml(relationship.Target).Root!.Elements().FirstOrDefault(e => e.Name.LocalName == "location");
            if ((string?)location?.Attribute("ref") is { } text && RangeRef.TryParse(text, out var range))
                yield return range;
        }
    }

    /// <summary>The sheet's protection as it holds back whoever changes the sheet now; null for one that is not protected, and for macros where it is meant for users only, but for that of a chart sheet (measured).</summary>
    internal static XElement? Protection(Worksheet sheet) => sheet.ProtectsUsersOnly && sheet.Kind != SheetKind.Chart && sheet.Workbook.Application is { IsRunning: true } ? null : ProtectionOf(sheet);

    /// <summary>The sheet's protection where the sheet is protected; null for one that is not.</summary>
    internal static XElement? ProtectionOf(Worksheet sheet)
    {
        if (sheet.Kind == SheetKind.Chart)
            return SheetSections.Find(sheet, "sheetProtection") is { } given && (SheetSections.Flag(given, "content", false) || SheetSections.Flag(given, "objects", false)) ? given : null;
        var section = sheet.Sections.Find(s => s.Name == "sheetProtection" && s.Markup != null);
        if (section == null)
            return null;
        try
        {
            var protection = XElement.Parse(section.Markup!);
            return (string?)protection.Attribute("sheet") is "1" or "true" ? protection : null;
        }
        catch (System.Xml.XmlException)
        {
            return null;
        }
    }

    /// <summary>A protected sheet takes rows and columns put in or out only where its protection allows it, and no cells shifted.</summary>
    static void Protection(LineEdit edit)
    {
        if (Protection(edit.Sheet) is not { } protection)
            return;
        // An attribute of 0 allows what it names; one left out forbids it.
        var allowed = edit.Whole && (string?)protection.Attribute((edit.Rows, edit.Insert) switch
        {
            (true, true) => "insertRows",
            (true, false) => "deleteRows",
            (false, true) => "insertColumns",
            _ => "deleteColumns",
        }) is "0" or "false";
        // Lines with a locked cell stay, whatever the protection allows (measured).
        if (!allowed || !edit.Insert && !edit.Sheet.CanEdit(edit.Rows ? new RangeRef(edit.At, 0, edit.At + edit.Count - 1, Grid.Columns - 1) : new RangeRef(0, edit.At, Grid.Rows - 1, edit.At + edit.Count - 1)))
            throw new InvalidOperationException(Protected);
    }

    /// <summary>Lines put in push the last lines of the band off the sheet: they must say nothing.</summary>
    static void OffTheSheet(LineEdit edit)
    {
        var cells = edit.Sheet.Cells;
        var first = edit.Max - edit.Count + 1;
        if (edit.Rows)
        {
            for (var r = Math.Max(first, 0); r < cells.RowCount; r++)
            {
                if (cells.Row(r) is not { } row)
                    continue;
                if (edit.Whole && row.Count > 0 || edit.Whole && (row.Flags & Cells.RowFlags.CustomFormat) != 0)
                    throw new InvalidOperationException(OffSheet);
                for (var i = 0; i < row.Count; i++)
                {
                    if (row.Cells[i].Column >= edit.BandFirst && row.Cells[i].Column <= edit.BandLast)
                        throw new InvalidOperationException(OffSheet);
                }
            }
        }
        else
        {
            for (var r = edit.BandFirst; r <= Math.Min(edit.BandLast, cells.RowCount - 1); r++)
            {
                if (cells.Row(r) is { Count: > 0 } row && row.Cells[row.Count - 1].Column >= first)
                    throw new InvalidOperationException(OffSheet);
            }
        }
    }

    /// <summary>Whether lines or cells taken out take all of a range with them.</summary>
    static bool TakenOut(LineEdit edit, RangeRef range)
    {
        var (a1, a2, b1, b2) = edit.Rows ? (range.Row, range.LastRow, range.Column, range.LastColumn) : (range.Column, range.LastColumn, range.Row, range.LastRow);
        return !edit.Insert && b1 >= edit.BandFirst && b2 <= edit.BandLast && a1 >= edit.At && a2 <= edit.Last;
    }

    /// <summary>Whether an edit moves or takes some cells of a range and not all of them the same way.</summary>
    public static bool Cuts(LineEdit edit, RangeRef range)
    {
        var (a1, a2, b1, b2) = edit.Rows ? (range.Row, range.LastRow, range.Column, range.LastColumn) : (range.Column, range.LastColumn, range.Row, range.LastRow);
        // Lines that move or go reach the range only where the band reaches it.
        if (b2 < edit.BandFirst || b1 > edit.BandLast)
            return false;
        var inBand = b1 >= edit.BandFirst && b2 <= edit.BandLast;
        if (edit.Insert)
        {
            // Cells of the range from the place on move: all of them or none.
            if (a2 < edit.At)
                return false;
            return !inBand || a1 < edit.At;
        }
        if (a2 < edit.At)
            return false;
        if (!inBand)
            return true;
        // Taken out whole, or moved whole.
        return !(a1 >= edit.At && a2 <= edit.Last || a1 > edit.Last);
    }

    /// <summary>Whether a range lies partly in the band of cells that shift and partly beside it, where they shift.</summary>
    internal static bool Across(LineEdit edit, RangeRef range)
    {
        var (a2, b1, b2) = edit.Rows ? (range.LastRow, range.Column, range.LastColumn) : (range.LastColumn, range.Row, range.LastRow);
        if (a2 < edit.At || b2 < edit.BandFirst || b1 > edit.BandLast)
            return false;
        return b1 < edit.BandFirst || b2 > edit.BandLast;
    }
}
