using FreeSlate.Vba;
using FreeSlate.Xlsx.Pivot;

namespace FreeSlate.Xlsx.Vba;

/// <summary>What a cell of a pivot table stands for: a value, an item, a total, a field's button.</summary>
sealed class PivotCellObject(PivotTable table, CellRef cell) : PivotPart(table)
{
    public static readonly VbaType Described = VbaType.Of<PivotCellObject>("PivotCell", t =>
    {
        t.Get("PivotCellType As XlPivotCellType", o => o.Kind);
        t.Get("PivotTable As PivotTable", o => new PivotTableObject(o.Table));
        t.Get("Range As Range", o => o.Cells(new RangeRef(o.Place.Row, o.Place.Column, o.Place.Row, o.Place.Column)));
        t.Get("DataField As PivotField", o => o.DataField is { } data ? new PivotFieldObject(data) : throw ExcelErrors.CannotGet("DataField", "PivotCell"));
        t.Get("PivotField As PivotField", o => o.Field is { } field ? new PivotFieldObject(field) : throw ExcelErrors.CannotGet("PivotField", "PivotCell"));
        t.Get("PivotItem As PivotItem", o => o.Item is { } item ? new PivotItemObject(item) : throw ExcelErrors.CannotGet("PivotItem", "PivotCell"));
        t.Get("RowItems As PivotItemList", o => new PivotItemListObject(o.Table, o.ItemsOn(o.Table.RowFields), "rows"));
        t.Get("ColumnItems As PivotItemList", o => new PivotItemListObject(o.Table, o.ItemsOn(o.Table.ColumnFields), "columns"));
        t.Refused("PivotRowLine, PivotColumnLine, CustomSubtotalFunction", "is not done here");
        t.Refused("AllocateChange, DiscardChange, DataSourceValue, CellChanged, MDX, ServerActions", "only a table of a cube has it");
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override object Identity => (OriginTable, cell);

    CellRef Place => cell;

    /// <summary>What a cell stands for; null for one outside of pivot tables.</summary>
    public static PivotTable? TableAt(RangeObject range) => range.Sheet.PivotTableAt(range.Area.Row, range.Area.Column);

    List<(int Field, int Item)>? Items => new PivotReport(Table).Items(cell);

    /// <summary>The item whose label the cell is, or, among the values, the innermost item it is a value of.</summary>
    public PivotItem? Item
    {
        get
        {
            var report = new PivotReport(Table);
            if (report.Label(cell) is { } label)
                return At(label);
            return report.Items(cell) is [.., var last] ? At(last) : null;
        }
    }

    PivotItem? At((int Field, int Item) place) => Table.Fields[place.Field].Items.FirstOrDefault(i => i.Place == place.Item);

    /// <summary>The field of the item, or of the button the cell shows.</summary>
    public PivotField? Field => Item?.Field ?? Table.Fields.FirstOrDefault(f => f.Orientation != PivotAxis.None && f.LabelRanges.Any(r => r.Contains(cell.Row, cell.Column)))
        ?? (Table.TableRange.Contains(cell.Row, cell.Column) && Table.DataFields.Count == 1 && Table.DataRange.Contains(cell.Row, cell.Column) ? Table.DataFields[0].SourceField : null);

    PivotDataField? DataField
    {
        get
        {
            if (new PivotReport(Table).DataField(cell) is >= 0 and var at && at < Table.DataFields.Count)
                return Table.DataFields[at];
            return Table.DataFields.FirstOrDefault(d => d.LabelRanges.Any(r => r.Contains(cell.Row, cell.Column))) ?? (Table.DataFields is [var only] ? only : null);
        }
    }

    List<PivotItem> ItemsOn(IReadOnlyList<PivotField> fields)
    {
        var items = Items ?? (new PivotReport(Table).Label(cell) is { } label ? [label] : []);
        return [.. items.Where(i => fields.Any(f => f.Index == i.Field)).Select(At).OfType<PivotItem>()];
    }

    /// <summary>The kind of the cell, as XlPivotCellType numbers them.</summary>
    int Kind => new PivotReport(Table).KindOf(cell) is { } kind ? (int)kind : throw ExcelErrors.CannotGet("PivotCellType", "PivotCell");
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
        t.Refused("CubeFields, InnerDetail", "only a table of a cube has it");
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override object Identity => (OriginTable, nameof(PivotLayoutObject));
}
