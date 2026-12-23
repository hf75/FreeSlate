using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx.Model;

// Tables of the workbook in its model: "Add to Data Model", and getting their rows anew.
public sealed partial class DataModel
{
    /// <summary>Puts a table of the workbook into the model, as Excel's command "Add to Data Model" does.</summary>
    public ModelTable AddTable(Table table)
    {
        ArgumentNullException.ThrowIfNull(table);
        if (Book == null || table.Sheet.Workbook != Book)
            throw new InvalidOperationException("The table is in another workbook than the model.");
        var made = SheetColumns.Read(table.Sheet, table.Range with { LastRow = table.Range.LastRow - table.TotalsRows });
        var added = AddTable(table.Name);
        added.Take([.. made]);
        (added.SourceKind, added.Source) = (ModelSourceKind.Worksheet, table.Name);
        return added;
    }
}
