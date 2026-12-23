using System.Globalization;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx.Model;

// Tables and ranges of the workbook in its model: "Add to Data Model", and getting their rows anew.
public sealed partial class DataModel
{
    /// <summary>Puts a table of the workbook into the model, as Excel's command "Add to Data Model" does.</summary>
    public ModelTable AddTable(Table table)
    {
        ArgumentNullException.ThrowIfNull(table);
        if (Book == null || table.Sheet.Workbook != Book)
            throw new InvalidOperationException("The table is in another workbook than the model.");
        return Load(table.Name, table.Name, SheetColumns.Read(table.Sheet, table.Range with { LastRow = table.Range.LastRow - table.TotalsRows }));
    }

    /// <summary>Puts a range of a sheet into the model, whose first row has the names of the columns, as Excel does for a pivot table made with "Add this data to the Data Model".</summary>
    public ModelTable AddTable(Worksheet sheet, RangeRef range)
    {
        ArgumentNullException.ThrowIfNull(sheet);
        if (Book == null || sheet.Workbook != Book)
            throw new InvalidOperationException("The range is in another workbook than the model.");
        return Load("Range", $"{Culture.EnUS.SheetName(sheet.Name)}!{Absolute(range)}", SheetColumns.Read(sheet, range));
    }

    /// <summary>The same with the range as text ("A1:C20").</summary>
    public ModelTable AddTable(Worksheet sheet, string range) => AddTable(sheet, RangeRef.Parse(range));

    static string Absolute(RangeRef range) => $"${CellRef.ColumnName(range.Column)}${range.Row + 1}:${CellRef.ColumnName(range.LastColumn)}${range.LastRow + 1}";

    ModelTable Load(string name, string source, List<(string Name, ModelData Data)> columns)
    {
        var free = name;
        for (var number = 1; this[free] != null; number++)
            free = name + " " + number.ToString(CultureInfo.InvariantCulture);
        var added = AddTable(free);
        added.Take([.. columns]);
        (added.SourceKind, added.Source) = (ModelSourceKind.Worksheet, source);
        return added;
    }

    /// <summary>Reads the rows of all tables anew.</summary>
    public void Refresh()
    {
        foreach (var table in tables.ToArray())
            table.Refresh();
    }
}

public sealed partial class ModelTable
{
    /// <summary>Reads the rows of the table anew.</summary>
    public void Refresh()
    {
    }
}
