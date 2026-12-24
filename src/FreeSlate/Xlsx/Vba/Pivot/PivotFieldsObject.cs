using FreeSlate.Vba;
using FreeSlate.Xlsx.Pivot;

namespace FreeSlate.Xlsx.Vba;

/// <summary>Which fields of a pivot table a collection has.</summary>
enum PivotFieldSet { All, Rows, Columns, Pages, Data, Hidden, Visible }

/// <summary>PivotFields: the fields of a pivot table, all of them or those of an axis.</summary>
/// <param name="table">The table.</param>
/// <param name="set">Which of its fields.</param>
/// <param name="cube">The hierarchy of the data model whose levels they are; null for all.</param>
sealed class PivotFieldsObject(PivotTable table, PivotFieldSet set, string? cube = null) : PivotPart(table)
{
    public static readonly VbaType Described = VbaType.Of<PivotFieldsObject>("PivotFields", t =>
    {
        t.Collection("Object", o => o.List.Count, (o, index) => o.At(index) ?? throw ExcelErrors.CannotGet("Item", "PivotFields"));
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override object Identity => cube != null ? (OriginTable, set, cube) : (OriginTable, set);

    /// <summary>The fields a table on the data model has: those it shows, and those a macro made with CreatePivotFields; what it summarizes comes behind the others (measured).</summary>
    List<PivotFieldObject> OnModel(PivotTable table)
    {
        var known = ModelFields.Of(Book);
        var (all, made) = (new List<PivotFieldObject>(), new HashSet<ModelEntry>());
        foreach (var entry in known.Entries.Where(e => cube == null || e.Unique == cube))
        {
            if (!entry.IsMeasure && CubeFieldObject.IsCreated(Excel, table, entry.Unique))
                table.Join(entry);
        }
        foreach (var field in table.Fields)
        {
            if (field.Meaning is not { } of || cube != null && of.Entry.Unique != cube)
                continue;
            if (of.Entry.IsMeasure ? table.DataFields.Any(d => d.SourceField.Index == field.Index) : field.Orientation != PivotAxis.None || CubeFieldObject.IsCreated(Excel, table, of.Entry.Unique))
                all.Add(new PivotFieldObject(field));
        }
        all = [.. all.OrderBy(f => f.Source!.Meaning!.Value.Entry.IsMeasure)];
        if (cube == null && table.DataFields.Count > 1)
            all.Add(new PivotFieldObject(table.ValuesField));
        return all;
    }

    List<PivotFieldObject> List
    {
        get
        {
            var table = Table;
            IEnumerable<PivotFieldObject> Fields(IEnumerable<PivotField> fields) => fields.Select(f => new PivotFieldObject(f));
            var data = table.DataFields.Select(d => new PivotFieldObject(d));
            static int Order(PivotField one) => one.Index >= 0 ? one.Index : int.MaxValue;
            bool IsShown(PivotField one) => one.Orientation != PivotAxis.None || table.DataFields.Any(d => d.SourceField.Index == one.Index);
            return
            [
                .. set switch
                {
                    // Those of an axis come in the order of the table's fields, not of their places on it (measured with months inside years).
                    PivotFieldSet.Rows => Fields(table.RowFields.OrderBy(Order)),
                    PivotFieldSet.Columns => Fields(table.ColumnFields.OrderBy(Order)),
                    PivotFieldSet.Pages => Fields(table.PageFields),
                    PivotFieldSet.Data => data,
                    PivotFieldSet.Hidden => Fields(table.Fields.Where(f => !IsShown(f))),
                    PivotFieldSet.Visible => Fields(table.Fields.Where(IsShown)),
                    _ when table.IsOnModel => OnModel(table),
                    // Several data fields stand in a field of their own, which counts then (measured).
                    _ => table.DataFields.Count > 1 ? Fields([.. table.Fields, table.ValuesField]) : Fields(table.Fields),
                },
            ];
        }
    }

    /// <summary>A field by its place or its caption, which is its name in the source as long as it was given none; among all fields a data field by its caption, too, and the field of the values by one of its names.</summary>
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
        // Those of the data model are found by their whole names alone, "[Sales].[Region].[Region]" (measured).
        if (Table.IsOnModel && list.Find(f => string.Equals(f.Unique, name, StringComparison.OrdinalIgnoreCase)) is { } own)
            return own;
        // A data field goes before the field it summarizes where both have the name, as after "Amount" was made the caption "Amount ".
        if (set is PivotFieldSet.All or PivotFieldSet.Visible && Table.DataField(name) is { } data)
            return new PivotFieldObject(data);
        // A field with a caption of its own is found by that alone (measured).
        if (list.Find(f => (!Table.IsOnModel || f.Data != null || f.Source!.IsValues) && string.Equals(f.Data?.Caption ?? f.Source!.Caption, name, StringComparison.OrdinalIgnoreCase)) is { } found)
            return found;
        return set is PivotFieldSet.All or PivotFieldSet.Rows or PivotFieldSet.Columns && IsValues(Table, name) && Table.DataFields.Count > 0 ? new PivotFieldObject(Table.ValuesField) : null;
    }

    /// <summary>
    /// Whether a name is one of the field of the values. Tables of the kind Excel 2003 made call it Data, in English and in the workbook's language; those of
    /// Excel 2007 and later Values, and do not know the older name (measured in German: "Daten" and "Data", then "Werte").
    /// </summary>
    public static bool IsValues(PivotTable table, string name) =>
        (table.IsClassic ? new[] { "Data", PivotTable.DataWord(table.Workbook.Culture), table.ValuesField.Caption } : ["Values", PivotWords.For(table.Workbook.Culture).Values, table.ValuesField.Caption])
            .Contains(name, StringComparer.OrdinalIgnoreCase);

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
        var formula = a[1].ToText().Trim().TrimStart('=');
        // A formula that names something that is no field adds nothing and raises nothing (measured); what is told then is Nothing.
        if (PivotLayout.Substituted(formula, named => Table.Cache.Field(named) != null ? 1 : null) == null && Table.Field(name) == null)
            return VbaValue.Nothing;
        Do("Add", () => Table.AddCalculatedField(name, formula));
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
            await (a.Object<PivotCacheObject>(0) ?? throw ExcelErrors.Mismatch()).MakeAsync(o.Sheet, a[1], a.Text(2), a.Has(4) ? a[4].ToInt32() : null));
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

/// <summary>Workbook.PivotTables: those that stand behind charts, on no sheet (measured).</summary>
sealed class SheetlessTablesObject(Workbook book) : BookPart(book)
{
    static readonly VbaType Described = VbaType.Of<SheetlessTablesObject>("PivotTables", t =>
    {
        t.Collection("PivotTable", o => o.Book.SheetlessPivotTables.Count, (o, index) =>
        {
            var tables = o.Book.SheetlessPivotTables;
            return ArgumentReading.Place(index, tables.Count, i => tables[i].Name) is >= 0 and var place ? new PivotTableObject(tables[place]) : throw ExcelErrors.CannotGet("Item", "PivotTables");
        });
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override object Identity => (Origin, nameof(SheetlessTablesObject));
}
