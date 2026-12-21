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
    public const string Table = "This won't work because it would move cells in a table on your worksheet.";
    public const string TableHeader = "This won't work: it would take the header row of a table and leave the rest of the table.";
    public const string OffSheet = "Microsoft Excel can't insert new cells because it would push non-empty cells off the end of the worksheet.";
    public const string Protected = "The cell or chart you're trying to change is on a protected sheet.";

    public static void Check(LineEdit edit)
    {
        var sheet = edit.Sheet;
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
            if (Cuts(edit, table.Range))
                throw new InvalidOperationException(DataTable);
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

    /// <summary>A protected sheet takes rows and columns put in or out only where its protection allows it, and no cells shifted.</summary>
    static void Protection(LineEdit edit)
    {
        var section = edit.Sheet.Sections.Find(s => s.Name == "sheetProtection" && s.Markup != null);
        if (section == null)
            return;
        XElement protection;
        try
        {
            protection = XElement.Parse(section.Markup!);
        }
        catch (System.Xml.XmlException)
        {
            return;
        }
        if ((string?)protection.Attribute("sheet") is not ("1" or "true"))
            return;
        // An attribute of 0 allows what it names; one left out forbids it.
        var allowed = edit.Whole && (string?)protection.Attribute((edit.Rows, edit.Insert) switch
        {
            (true, true) => "insertRows",
            (true, false) => "deleteRows",
            (false, true) => "insertColumns",
            _ => "deleteColumns",
        }) is "0" or "false";
        if (!allowed)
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
