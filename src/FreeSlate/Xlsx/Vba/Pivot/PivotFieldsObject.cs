using FreeSlate.Vba;
using FreeSlate.Xlsx.Pivot;

namespace FreeSlate.Xlsx.Vba;

/// <summary>Which fields of a pivot table a collection has.</summary>
enum PivotFieldSet { All, Rows, Columns, Pages, Data, Hidden, Visible }

/// <summary>PivotFields: the fields of a pivot table, all of them or those of an axis.</summary>
sealed class PivotFieldsObject(PivotTable table, PivotFieldSet set) : PivotPart(table)
{
    public static readonly VbaType Described = VbaType.Of<PivotFieldsObject>("PivotFields", t =>
    {
        t.Collection("Object", o => o.List.Count, (o, index) => o.At(index) ?? throw ExcelErrors.CannotGet("Item", "PivotFields"));
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override object Identity => (OriginTable, set);

    List<PivotFieldObject> List
    {
        get
        {
            var table = Table;
            IEnumerable<PivotFieldObject> Fields(IEnumerable<PivotField> fields) => fields.Select(f => new PivotFieldObject(f));
            var data = table.DataFields.Select(d => new PivotFieldObject(d));
            bool IsShown(PivotField one) => one.Orientation != PivotAxis.None || table.DataFields.Any(d => d.SourceField.Index == one.Index);
            return
            [
                .. set switch
                {
                    PivotFieldSet.Rows => Fields(table.RowFields),
                    PivotFieldSet.Columns => Fields(table.ColumnFields),
                    PivotFieldSet.Pages => Fields(table.PageFields),
                    PivotFieldSet.Data => data,
                    PivotFieldSet.Hidden => Fields(table.Fields.Where(f => !IsShown(f))),
                    PivotFieldSet.Visible => Fields(table.Fields.Where(IsShown)),
                    _ => Fields(table.Fields),
                },
            ];
        }
    }

    /// <summary>A field by its place, its caption or its name in the source; among all fields a data field by its caption, too, and the field of the values by one of its names.</summary>
    PivotFieldObject? At(VbaValue index)
    {
        if (index.AsObject is PivotFieldObject given)
            return given;
        if (index.AsObject is { } holder)
            index = holder.GetDefault();
        var list = List;
        if (!index.IsText)
            return ArgumentReading.Place(index, list.Count) is >= 0 and var place ? list[place] : null;
        var name = index.ToText();
        // A data field goes before the field it summarizes where both have the name, as after "Amount" was made the caption "Amount ".
        if (set is PivotFieldSet.All or PivotFieldSet.Visible && Table.DataField(name) is { } data)
            return new PivotFieldObject(data);
        foreach (var own in new Func<PivotFieldObject, string?>[] { f => f.Data?.Caption ?? f.Source!.Caption, f => f.Data == null ? f.Source!.SourceName : null })
        {
            if (list.Find(f => string.Equals(own(f), name, StringComparison.OrdinalIgnoreCase)) is { } found)
                return found;
        }
        return set is PivotFieldSet.All or PivotFieldSet.Rows or PivotFieldSet.Columns && IsValues(Table, name) && Table.DataFields.Count > 0 ? new PivotFieldObject(Table.ValuesField) : null;
    }

    /// <summary>Whether a name is one of the field of the values: Excel has called it Data, and calls it Values, in the workbook's language too.</summary>
    public static bool IsValues(PivotTable table, string name) =>
        new[] { "Data", "Values", "Daten", PivotWords.For(table.Workbook.Culture).Values, table.ValuesField.Caption }.Contains(name, StringComparer.OrdinalIgnoreCase);

    /// <summary>The collection, or one of it where the member was given an index.</summary>
    public static VbaValue Of(PivotTable table, PivotFieldSet set, VbaArguments a, string property)
    {
        var all = new PivotFieldsObject(table, set);
        return !a.Has(0) ? all : all.At(a[0]) ?? throw ExcelErrors.CannotGet(property, "PivotTable");
    }
}

/// <summary>CalculatedFields: the fields of a pivot table that formulas calculate.</summary>
sealed class CalculatedFieldsObject(PivotTable table) : PivotPart(table)
{
    public static readonly VbaType Described = VbaType.Of<CalculatedFieldsObject>("CalculatedFields", t =>
    {
        t.Collection("PivotField", o => o.List.Count, (o, index) =>
        {
            var list = o.List;
            var place = ArgumentReading.Place(index, list.Count, i => list[i].SourceName);
            return place < 0 ? throw ExcelErrors.CannotGet("Item", "CalculatedFields") : new PivotFieldObject(list[place]);
        });
        t.Method("Add(Name As String, Formula As String, [UseStandardFormula]) As PivotField", (o, a) => o.Add(a));
        t.Method("_Add(Name As String, Formula As String) As PivotField", (o, a) => o.Add(a));
        t.Hide("_Add");
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override object Identity => (OriginTable, nameof(CalculatedFieldsObject));

    List<PivotField> List => [.. Table.Fields.Where(f => f.CacheField is { IsCalculated: true })];

    VbaValue Add(VbaArguments a)
    {
        var name = a[0].ToText();
        Do("Add", () => Table.AddCalculatedField(name, a[1].ToText().TrimStart('=')));
        return new PivotFieldObject(Table.Field(name) ?? throw ExcelErrors.MethodFailed("Add", "CalculatedFields"));
    }
}

/// <summary>PivotTables: the pivot tables of a sheet.</summary>
sealed class PivotTablesObject(Worksheet sheet) : SheetPart(sheet)
{
    public static readonly VbaType Described = VbaType.Of<PivotTablesObject>("PivotTables", t =>
    {
        t.Collection("PivotTable", o => o.Sheet.PivotTables.Count, (o, index) => o.At(index) ?? throw ExcelErrors.CannotGet("Item", "PivotTables"));
        t.Method("Add(PivotCache As PivotCache, TableDestination, [TableName], [ReadData], [DefaultVersion]) As PivotTable", async (o, a) =>
            await (a.Object<PivotCacheObject>(0) ?? throw ExcelErrors.Mismatch()).MakeAsync(o.Sheet, a[1], a.Text(2)));
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override object Identity => (OriginSheet, nameof(PivotTablesObject));

    PivotTableObject? At(VbaValue index)
    {
        var tables = Sheet.PivotTables;
        return ArgumentReading.Place(index, tables.Count, i => tables[i].Name) is >= 0 and var place ? new PivotTableObject(tables[place]) : null;
    }

    /// <summary>The collection, or one of it where the member was given an index.</summary>
    public static VbaValue Of(Worksheet sheet, VbaArguments a)
    {
        var all = new PivotTablesObject(sheet);
        return !a.Has(0) ? all : all.At(a[0]) ?? throw ExcelErrors.CannotGet("PivotTables", "Worksheet");
    }
}
