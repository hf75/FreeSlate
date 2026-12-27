using FreeSlate.Vba;
using FreeSlate.Xlsx.Pivot;

namespace FreeSlate.Xlsx.Vba;

/// <summary>An item of a field of a pivot table: one of the values its records have, a group of them, or a calculated one.</summary>
class PivotItemObject(PivotItem item) : PivotPart(item.Field.Table)
{
    public static readonly VbaType Described = VbaType.Of<PivotItemObject>("PivotItem", t =>
    {
        // An item of the data model goes by its whole name, "[Sales].[Region].&[East]" (measured).
        foreach (var name in new[] { "Name", "Caption", "Value", "_Default" })
            t.Property(name + " As String", o => name != "Caption" && o.Item.UniqueName is { } unique ? unique : o.Named, (o, v) => o.Rename(v.ToText()));
        t.Default("_Default");
        t.Hide("_Default");
        t.Get("SourceName", o => o.Item.UniqueName is { } unique ? unique : Of(o.Item.Value));
        t.Get("SourceNameStandard As String", o => o.Item.UniqueName ?? PivotText.Label(o.Item.Value, o.Book));
        t.Property("Visible As Boolean", o => o.Shown, (o, v) => o.Show(v.ToBoolean()));
        t.Property("Position As Long", o => (double)o.Item.Position, (o, v) => o.Set("Position", () => o.Item.Position = v.ToInt32()));
        t.Property("ShowDetail As Boolean", o => o.Item.ShowDetail, (o, v) => o.Set("ShowDetail", () => o.Item.ShowDetail = v.ToBoolean()));
        t.Property("DrilledDown As Boolean", _ => throw ExcelErrors.CannotGet("DrilledDown", "PivotItem"), (o, v) => o.Set("DrilledDown", () => o.Item.ShowDetail = v.ToBoolean()));
        t.Get("DataRange As Range", o => o.Cells(o.Item.DataRanges, "DataRange"));
        t.Get("LabelRange As Range", o => o.Cells(o.Item.LabelRanges, "LabelRange"));
        t.Get("RecordCount As Long", o => o.Item.RecordCount);
        t.Get("IsCalculated As Boolean", o => o.Item.IsCalculated);
        t.Property("Formula As String", o => o.Told is { } formula ? "=" + formula : throw ExcelErrors.CannotGet("Formula", "PivotItem"), (o, v) => o.Set("Formula", () => o.Item.Formula = v.ToText()));
        t.Property("StandardFormula As String", o => o.Told is { } formula ? "=" + formula : throw ExcelErrors.CannotGet("StandardFormula", "PivotItem"), (o, v) => o.Set("StandardFormula", () => o.Item.Formula = v.ToText()));
        t.Method("Delete", (o, _) => o.Do("Delete", o.Item.Delete));
        // The items grouped in it, and the group it is in: one in none raises 1004, and has no details that could be shown there (measured).
        t.Get("ChildItems([Index]) As Variant", (o, a) => PivotItemsObject.Of(o.Item, a, "ChildItems"));
        t.Get("ParentShowDetail As Boolean", o => o.Item.Group is { } group ? group.ShowDetail : VbaValue.Error(2042));
        t.Get("ParentItem As PivotItem", o => o.Item.Group is { } group ? new PivotItemObject(group) : throw ExcelErrors.CannotGet("ParentItem", "PivotItem"));
        // Refused of items of the data model, too (measured); PivotTable.DrillTo does it.
        t.Method("DrillTo(Field As String)", (_, _) => throw ExcelErrors.Failed());
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override object Identity => (OriginTable, item.Field.Index, item.CacheIndex, Kind);

    /// <summary>What tells it from the item it stands on.</summary>
    protected virtual string Kind => "";

    public PivotItem Item
    {
        get
        {
            _ = Table;
            return item;
        }
    }

    public override VbaObject? Parent => new PivotFieldObject(Item.Field);

    /// <summary>The formula of a calculated item as Excel tells it: items of its own field without the field's name, "Ann+Bob" for "Rep[Ann]+Rep[Bob]" in the file.</summary>
    string? Told
    {
        get
        {
            if (Item.Formula is not { } formula)
                return null;
            var own = Item.Field.SourceName + "[";
            for (var at = formula.IndexOf(own, StringComparison.OrdinalIgnoreCase); at >= 0; at = formula.IndexOf(own, at, StringComparison.OrdinalIgnoreCase))
            {
                var end = formula.IndexOf(']', at);
                if (end < 0)
                    break;
                formula = string.Concat(formula.AsSpan(0, at), formula.AsSpan(at + own.Length, end - at - own.Length), formula.AsSpan(end + 1));
            }
            return formula;
        }
    }

    protected virtual string Named => Item.Name;

    /// <summary>Whether the table shows it: of a filter above the table the one item that is chosen, none where it shows all of them, unless it takes several (measured).</summary>
    public virtual bool Shown => Item.Visible && (Item.Field.Orientation != PivotAxis.Page || Item.Field.MultipleItems || Item.Field.ChosenItem is { } chosen && string.Equals(chosen, Item.Name, StringComparison.OrdinalIgnoreCase));

    /// <summary>Gives it another caption; one another item has is error 5 (measured).</summary>
    void Rename(string caption)
    {
        try
        {
            Item.Caption = caption;
        }
        catch (Exception e) when (e is ArgumentException or InvalidOperationException)
        {
            throw ExcelErrors.Invalid();
        }
    }

    void Show(bool visible)
    {
        if (this is AllItemsObject)
            throw ExcelErrors.CannotSet("Visible", "PivotItem");
        try
        {
            Set("Visible", () =>
            {
                var own = Item;
                // Items of a filter are chosen one by one only where it takes several.
                if (own.Field.Orientation == PivotAxis.Page && !own.Field.MultipleItems)
                    own.Field.MultipleItems = true;
                own.Visible = visible;
            });
        }
        catch (InvalidOperationException)
        {
            throw ExcelErrors.CannotSet("Visible", "PivotItem");
        }
    }

    /// <summary>What a value of the records is to a program.</summary>
    public static VbaValue Of(in PivotValue value) => value.Kind switch
    {
        PivotValueKind.Number => VbaValue.Double(value.Number),
        PivotValueKind.Date => VbaValue.Date(value.Number),
        PivotValueKind.Logical => VbaValue.Boolean(value.Logical),
        PivotValueKind.Error => VbaValue.Error(2000 + (int)value.Error),
        PivotValueKind.Text => VbaValue.Text(value.Text),
        _ => "(blank)",
    };
}

/// <summary>What a filter shows that shows all items: Excel gives it as an item of the name "(All)".</summary>
sealed class AllItemsObject(PivotField field) : PivotItemObject(field.Items.Count > 0 ? field.Items[0] : throw ExcelErrors.CannotGet("CurrentPage", "PivotField"))
{
    protected override string Kind => "all";

    // Its name is English in every language, whatever the cell shows (measured).
    protected override string Named => PivotWords.English.All;

    public override bool Shown => true;

    public static bool IsAll(string name, Culture culture) =>
        string.Equals(name, PivotWords.For(culture).All, StringComparison.OrdinalIgnoreCase) || string.Equals(name, PivotWords.English.All, StringComparison.OrdinalIgnoreCase);
}

/// <summary>Which items of a field a collection has.</summary>
enum PivotItemSet { All, Visible, Hidden, None }

/// <summary>PivotItems: the items of a field, all of them, those shown or those hidden.</summary>
sealed class PivotItemsObject(PivotField on, PivotItemSet set, PivotItem? group = null) : PivotPart(on.Table)
{
    public static readonly VbaType Described = VbaType.Of<PivotItemsObject>("PivotItems", t =>
    {
        t.Collection("Object", o => o.List.Count, (o, index) => o.At(index) is { } item ? new PivotItemObject(item) : throw ExcelErrors.CannotGet("Item", "PivotItems"));
        t.Method("Add(Name As String)", (_, _) => throw ExcelErrors.NotDone("a new item of a filter"));
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override object Identity => (OriginTable, on.Index, set, group?.CacheIndex);

    public override VbaObject? Parent => new PivotFieldObject(on);

    List<PivotItem> List
    {
        get
        {
            _ = Table;
            return set == PivotItemSet.None ? [] : group != null ? [.. group.Members] : [.. on.Items.Where(i => set == PivotItemSet.All || (set == PivotItemSet.Visible) == new PivotItemObject(i).Shown)];
        }
    }

    PivotItem? At(VbaValue index) => index.AsObject == null && !index.IsText ? ArgumentReading.Place(index, List.Count) is >= 0 and var place ? List[place] : null : set == PivotItemSet.None ? null : Find(on, index);

    /// <summary>The item a name means: its caption, or the value it stands for as a cell would be typed ("2024", "1/31/2024").</summary>
    public static PivotItem? Find(PivotField field, VbaValue index)
    {
        if (index.AsObject is { } holder)
            index = holder.GetDefault();
        var text = index.ToText();
        if (field.Item(text) is { } named)
            return named;
        foreach (var item in field.Items)
        {
            var value = PivotItemObject.Of(item.Value);
            if (value.Kind is VbaKind.Double or VbaKind.Date && string.Equals(value.ToText(), text, StringComparison.OrdinalIgnoreCase))
                return item;
        }
        return null;
    }

    /// <summary>The collection, or one of it where the member was given an index.</summary>
    public static VbaValue Of(PivotField field, PivotItemSet set, VbaArguments a, string property)
    {
        var all = new PivotItemsObject(field, set);
        return !a.Has(0) ? all : all.At(a[0]) is { } item ? new PivotItemObject(item) : throw ExcelErrors.CannotGet(property, "PivotField");
    }

    /// <summary>The items in a group, or one of them.</summary>
    public static VbaValue Of(PivotItem group, VbaArguments a, string property)
    {
        var all = new PivotItemsObject(group.Field, PivotItemSet.All, group);
        return !a.Has(0) ? all : all.At(a[0]) is { } item ? new PivotItemObject(item) : throw ExcelErrors.CannotGet(property, "PivotItem");
    }
}

/// <summary>CalculatedItems: the items of a field that formulas calculate.</summary>
sealed class CalculatedItemsObject(PivotField on) : PivotPart(on.Table)
{
    public static readonly VbaType Described = VbaType.Of<CalculatedItemsObject>("CalculatedItems", t =>
    {
        t.Collection("PivotItem", o => o.List.Count, (o, index) =>
        {
            var place = ArgumentReading.Place(index, o.List.Count, i => o.List[i].Name);
            return place < 0 ? throw ExcelErrors.CannotGet("Item", "CalculatedItems") : new PivotItemObject(o.List[place]);
        });
        t.Method("Add(Name As String, Formula As String, [UseStandardFormula]) As PivotItem", (o, a) => o.Add(a));
        t.Method("_Add(Name As String, Formula As String) As PivotItem", (o, a) => o.Add(a));
        t.Hide("_Add");
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override object Identity => (OriginTable, on.Index, nameof(CalculatedItemsObject));

    public override VbaObject? Parent => new PivotFieldObject(on);

    List<PivotItem> List
    {
        get
        {
            _ = Table;
            return [.. on.Items.Where(i => i.IsCalculated)];
        }
    }

    VbaValue Add(VbaArguments a)
    {
        PivotItem? made = null;
        Do("Add", () => made = on.AddCalculatedItem(a[0].ToText(), a[1].ToText().TrimStart('=')));
        return new PivotItemObject(made!);
    }
}
