using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Pivot;

namespace FreeSlate;

public sealed partial class Workbook
{
    /// <summary>
    /// The pivot tables that stand on no sheet. Excel makes one for a chart on the data model that shows no table of a
    /// sheet; its values it keeps in the table's part and in the chart. What the table shows can be read as from any other,
    /// on a <see cref="PivotTable.Sheet"/> of its own that is none of the workbook's; to lay it out anew it needs the data
    /// model.
    /// </summary>
    public IReadOnlyList<PivotTable> SheetlessPivotTables
    {
        get
        {
            // The workbook names these tables itself (x15:pivotTableReference), all others are named by their sheets.
            var found = Package.Relationships(part).Where(r => r.Is("pivotTable") && !r.External && Package.Exists(r.Target)).Select(r => r.Target).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
            if (found.Count == 0)
                return [];
            var placed = PivotTables.Select(t => t.Part).ToHashSet(StringComparer.OrdinalIgnoreCase);
            return [.. found.Where(p => !placed.Contains(p)).Select(SheetlessOf)];
        }
    }

    /// <summary>
    /// What gives pivot tables their items and values that a data model or a server calculates: asked for each table that is
    /// laid out, null for one it knows nothing of, which is then made of its cache's records.
    /// </summary>
    internal Func<PivotTable, PivotAnswers?>? PivotAnswers { get; set; }

    internal PivotTable SheetlessOf(string tablePart)
    {
        if (pivotTables.TryGetValue(tablePart, out var known) && !known.OnSheet)
            return known;
        var sheet = new Worksheet(this, "", SheetKind.Worksheet, SheetVisibility.VeryHidden, null);
        var table = new PivotTable(sheet, tablePart);
        sheet.Sheetless = table;
        sheet.Name = table.Name;
        try
        {
            PivotLayout.Show(table);
        }
        catch (InvalidOperationException)
        {
            // Without a cache or with a place off the sheet it shows nothing.
        }
        return pivotTables[tablePart] = table;
    }
}
