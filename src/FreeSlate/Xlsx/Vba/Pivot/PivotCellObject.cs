using FreeSlate.Vba;
using FreeSlate.Xlsx.Pivot;

namespace FreeSlate.Xlsx.Vba;

/// <summary>What a cell of a pivot table stands for: a value, an item, a total, a field's button.</summary>
sealed class PivotCellObject(PivotTable table, CellRef cell) : PivotPart(table)
{
    public static readonly VbaType Described = VbaType.Of<PivotCellObject>("PivotCell", t =>
    {
        t.Get("PivotCellType As XlPivotCellType", o => (int)o.Told.Kind);
        t.Get("PivotTable As PivotTable", o => new PivotTableObject(o.Table));
        t.Get("Range As Range", o => o.Cells(new RangeRef(o.Place.Row, o.Place.Column, o.Place.Row, o.Place.Column)));
        t.Get("DataField As PivotField", o => new PivotFieldObject(o.Data ?? throw ExcelErrors.CannotGet("DataField", "PivotCell")));
        t.Get("PivotField As PivotField", o => o.Field ?? throw ExcelErrors.CannotGet("PivotField", "PivotCell"));
        t.Get("PivotItem As PivotItem", o => o.Item ?? throw ExcelErrors.CannotGet("PivotItem", "PivotCell"));
        t.Get("RowItems As PivotItemList", o => new PivotItemListObject(o.Table, o.ItemsOn(o.Table.RowFields, "RowItems"), "rows"));
        t.Get("ColumnItems As PivotItemList", o => new PivotItemListObject(o.Table, o.ItemsOn(o.Table.ColumnFields, "ColumnItems"), "columns"));
        // Values are of the lines of the axis the data fields stand on; asked for the other one they raise 1004, and a cell above or beside the labels gives none (measured).
        t.Get("PivotRowLine As PivotLine", o => o.LineOn(true));
        t.Get("PivotColumnLine As PivotLine", o => o.LineOn(false));
        t.Get("CustomSubtotalFunction As XlConsolidationFunction", o => PivotChoices.Functions.Of(new PivotReport(o.Table).FunctionAt(o.Place) ?? throw ExcelErrors.Failed()));
        t.Fails("AllocateChange, DiscardChange, DataSourceValue, CellChanged, MDX, ServerActions", () => ExcelErrors.Failed());
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override object Identity => (OriginTable, cell);

    CellRef Place => cell;

    /// <summary>The table a range's first cell lies in, its filters included; null for one outside of pivot tables.</summary>
    public static PivotTable? TableAt(RangeObject range) => range.Sheet.PivotTableAt(range.Area.Row, range.Area.Column);

    /// <summary>The first cell of a range as one of a pivot table, for the members of Range that ask for it.</summary>
    /// <exception cref="VbaException">Error 1004: it lies in none.</exception>
    public static PivotCellObject At(RangeObject range, string property) =>
        TableAt(range) is { } table && new PivotReport(table).Tell(range.Area.First) != null ? new PivotCellObject(table, range.Area.First) : throw ExcelErrors.CannotGet(property, "Range");

    VbaValue LineOn(bool isRows) => new PivotReport(Table).LineAt(cell, isRows) switch
    {
        null => throw ExcelErrors.Failed(),
        0 => VbaValue.Nothing,
        { } line => new PivotLineObject(Table, isRows, line),
    };

    PivotReport.Told Told => new PivotReport(Table).Tell(cell) ?? throw ExcelErrors.Failed();

    /// <summary>The field whose item, name or filter the cell shows; for a value, a grand total and a data field's name the data field.</summary>
    public PivotFieldObject? Field => Told switch
    {
        { Data: >= 0 and var data } => new PivotFieldObject(Table.DataFields[data]),
        { Field: >= 0 and var at } => new PivotFieldObject(Table.Fields[at]),
        { Field: -2 } => new PivotFieldObject(Table.ValuesField),
        _ => null,
    };

    /// <summary>The item whose label the cell is; for a value, a grand total and a data field's name the data field as an item of the field of the values.</summary>
    public PivotItemObject? Item => Told switch
    {
        { Data: >= 0 and var data } => new DataItemObject(Table.DataFields[data]),
        { Field: >= 0 and var at, Item: >= 0 and var item } => Table.Fields[at].Items.FirstOrDefault(i => i.Place == item) is { } found ? new PivotItemObject(found) : null,
        { Kind: PivotCellKind.FilterItem, Field: >= 0 and var page } => Table.Fields[page] is var filter && filter.ChosenItem is { } name && filter.Item(name) is { } chosen ? new PivotItemObject(chosen) : new AllItemsObject(filter),
        _ => null,
    };

    PivotDataField? Data => Told is { Data: >= 0 and var data, Kind: PivotCellKind.Value or PivotCellKind.DataField or PivotCellKind.GrandTotal } ? Table.DataFields[data] : null;

    /// <summary>Which part of the table the cell is in, as XlLocationInTable numbers them.</summary>
    /// <exception cref="VbaException">Error 1004: in none that has a number, as an empty cell above the labels.</exception>
    public int Location => Told switch
    {
        { Kind: PivotCellKind.Value } => 8,
        { Kind: PivotCellKind.FilterItem } => 6,
        { Data: >= 0 } => 7,
        { Item: >= 0, Rows: true } => 4,
        { Item: >= 0 } => 5,
        { Field: -2 } => 3,
        { Field: >= 0 and var at } => Table.PageFields.Any(f => f.Index == at) ? 2 : Table.RowFields.Any(f => f.Index == at) ? -4153 : -4110,
        _ => throw ExcelErrors.CannotGet("LocationInTable", "Range"),
    };

    List<PivotItem> ItemsOn(IReadOnlyList<PivotField> fields, string property) =>
        [.. (new PivotReport(Table).Items(cell) ?? throw ExcelErrors.CannotGet(property, "PivotCell")).Where(i => fields.Any(f => f.Index == i.Field))
            .Select(i => Table.Fields[i.Field].Items.FirstOrDefault(own => own.Place == i.Item)).OfType<PivotItem>()];
}

/// <summary>A data field as an item of the field the data fields stand in, which cells with its name and its values answer.</summary>
sealed class DataItemObject(PivotDataField data) : PivotItemObject(data.Table.Fields.SelectMany(f => f.Items).FirstOrDefault() ?? throw ExcelErrors.CannotGet("PivotItem", "Range"))
{
    protected override string Kind => "data " + data.Caption;

    protected override string Named => data.Caption;

    public override bool Shown => true;
}

/// <summary>PivotItemList: the items a cell is of on one axis.</summary>
sealed class PivotItemListObject(PivotTable table, List<PivotItem> items, string axis) : PivotPart(table)
{
    public static readonly VbaType Described = VbaType.Of<PivotItemListObject>("PivotItemList", t =>
    {
        t.Collection("PivotItem", o => o.List.Count, (o, index) => ArgumentReading.Place(index, o.List.Count, i => o.List[i].Name) is >= 0 and var place ? new PivotItemObject(o.List[place]) : throw ExcelErrors.CannotGet("Item", "PivotItemList"));
        t.Inherits(Shared);
    });

    List<PivotItem> List => items;

    public override VbaType Type => Described;

    public override object Identity => (OriginTable, axis, items);
}

/// <summary>PivotLayout: the pivot table a chart shows, with its fields.</summary>
sealed class PivotLayoutObject(PivotTable table) : PivotPart(table)
{
    public static readonly VbaType Described = VbaType.Of<PivotLayoutObject>("PivotLayout", t =>
    {
        t.Get("PivotTable As PivotTable", o => new PivotTableObject(o.Table));
        t.Get("PivotCache As PivotCache", o => new PivotCacheObject(o.Table.Cache));
        foreach (var (name, set) in new[]
        {
            ("PivotFields", PivotFieldSet.All), ("RowFields", PivotFieldSet.Rows), ("ColumnFields", PivotFieldSet.Columns), ("PageFields", PivotFieldSet.Pages), ("DataFields", PivotFieldSet.Data),
            ("HiddenFields", PivotFieldSet.Hidden), ("VisibleFields", PivotFieldSet.Visible),
        })
        {
            t.Get(name + "([Index]) As Object", (o, a) => PivotFieldsObject.Of(o.Table, set, a, name));
            t.Hide(name);
        }
        t.Method("AddFields([RowFields], [ColumnFields], [PageFields], [AppendField])", async (o, a) => await new PivotTableObject(o.Table).AddFieldsAsync(a));
        t.Hide("AddFields, PivotCache");
        t.Fails("CubeFields, InnerDetail", () => ExcelErrors.Failed());
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override object Identity => (OriginTable, nameof(PivotLayoutObject));
}
