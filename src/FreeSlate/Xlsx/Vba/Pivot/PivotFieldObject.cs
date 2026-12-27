using FreeSlate.Vba;
using FreeSlate.Xlsx.Pivot;

namespace FreeSlate.Xlsx.Vba;

/// <summary>
/// A field of a pivot table as macros see it: one of the source, the field of the values, or a data field ("Sum of Sales"). A field of the source that is put among the data fields
/// stands for the data field from then on, as macros go on with it: "With Table.PivotFields("Sales"): .Orientation = xlDataField: .Function = xlAverage".
/// </summary>
sealed partial class PivotFieldObject : PivotPart
{
    static readonly Choices<PivotAxis> Axes = new((PivotAxis.None, 0), (PivotAxis.Row, 1), (PivotAxis.Column, 2), (PivotAxis.Page, 3));

    /// <summary>What the values are to be shown as, before all of it was said: Excel's object model takes the kind, the field and the item one by one.</summary>
    internal sealed class Wish
    {
        public PivotShowAs Kind;
        public string? Field, Item;
    }

    PivotField? plain;
    PivotDataField? data;

    public PivotFieldObject(PivotField field) : base(field.Table) => plain = field;

    public PivotFieldObject(PivotDataField data) : base(data.Table) => this.data = data;

    public static readonly VbaType Described = VbaType.Of<PivotFieldObject>("PivotField", t =>
    {
        foreach (var name in new[] { "Name", "Caption", "Value", "_Default" })
            t.Property(name + " As String", o => name == "Caption" ? o.Named : o.Unique ?? o.Named, (o, v) => o.Rename(name, v.ToText()));
        t.Default("_Default");
        t.Hide("_Default");
        t.Get("SourceName As String", o => o.Own.IsValues ? throw ExcelErrors.CannotGet("SourceName", "PivotField") : o.Own.SourceName);
        t.Get("SourceCaption As String", o => o.Own.IsValues ? throw ExcelErrors.CannotGet("SourceCaption", "PivotField") : o.Own.Meaning is { } of ? of.Entry.FieldCaption(of.Level) : o.Own.SourceName);
        DescribePlace(t);
        DescribeValues(t);
        DescribeItems(t);
        DescribeLayout(t);
        DescribeOrder(t);
        t.Refused("ServerBased", "a source that sends one page at a time");
        DescribeCube(t);
        t.Get("MemberPropertyCaption As String", _ => throw ExcelErrors.CannotGet("MemberPropertyCaption", "PivotField"));
        t.Get("IsMemberProperty As Boolean", _ => false);
        t.Kept("DatabaseSort As Boolean", true);
        t.Get("MemoryUsed As Long", _ => 0);
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override object Identity => data is { } summed ? (OriginTable, "data", summed.Caption) : (OriginTable, plain!.Index);

    /// <summary>The data field it stands for; null for another field.</summary>
    public PivotDataField? Data => data;

    /// <summary>The field of the source, or the one of the values; for a data field the field it summarizes.</summary>
    public PivotField? Source => plain ?? data?.SourceField;

    PivotField Own
    {
        get
        {
            _ = Table;
            return Source!;
        }
    }

    PivotField Items(string property) => data == null && !Own.IsValues ? Own : throw ExcelErrors.CannotGet(property, "PivotField");

    /// <summary>The data field, for the members only data fields have.</summary>
    PivotDataField Summed(string property, bool sets = false)
    {
        _ = Table;
        return data ?? throw (sets ? ExcelErrors.CannotSet(property, "PivotField") : ExcelErrors.CannotGet(property, "PivotField"));
    }

    string Named => data is { } summed && Table != null ? summed.Caption : Own.Caption;

    void Rename(string property, string name) => Set(property, () =>
    {
        if (data is { } summed)
            summed.Caption = name;
        else
            Own.Caption = name;
    });

    // ---- What it is in the data model

    /// <summary>What the model calls it, "[Sales].[Region].[Region]"; null for a field of another table, and for that of the values.</summary>
    internal string? Unique => Own.Meaning != null ? Own.SourceName : null;

    bool IsShownMeasure => Own.Meaning is { Entry.IsMeasure: true } && Table.DataFields.Any(d => d.SourceField.Index == Own.Index);

    ModelEntry Cube(string property) => Own.Meaning is { Entry: var entry } ? entry : throw ExcelErrors.CannotGet(property, "PivotField");

    static void DescribeCube(VbaTypeBuilder<PivotFieldObject> t)
    {
        t.Get("CubeField As CubeField", o => new CubeFieldObject(o.Table, o.Cube("CubeField")));
        t.Get("Hidden As Boolean", o => o.Cube("Hidden").IsMeasure ? false : o.Own.Orientation == PivotAxis.None);
        t.Property("CurrentPageName As String", o => o.Chosen(o.Cube("CurrentPageName"), "PivotField"), async (o, v) => await o.ChooseAsync(o.Cube("CurrentPageName"), v.ToText(), "PivotField"));
        // The members it shows by their whole names; an array with an empty text for all of them (measured).
        t.Property("VisibleItemsList", o =>
        {
            var (names, except) = o.Table.Choice(o.Cube("VisibleItemsList"));
            if (except)
                names = [.. PivotTable.Members(o.Book, o.Own.Meaning!.Value.Entry, o.Own.Meaning!.Value.Level).Select(m => m.UniqueName).Except(names, StringComparer.OrdinalIgnoreCase)];
            return CellValues.List([.. (names.Count > 0 ? names : [""]).Select(n => (VbaValue)n)]);
        }, async (o, v) =>
        {
            _ = o.Cube("VisibleItemsList");
            var names = PivotPlaces.Names(v)?.Where(n => n.Length > 0).ToArray() ?? [];
            o.Set("VisibleItemsList", () =>
            {
                if (names.Length == 0)
                    o.Own.ShowHiddenItems();
                else
                    o.Own.ShowOnly(names);
            });
            await o.UpdatedAsync();
        });
        t.Property("UseMemberPropertyAsCaption As Boolean", o => o.Cube("UseMemberPropertyAsCaption") == null, (_, _) => throw ExcelErrors.CannotSet("UseMemberPropertyAsCaption", "PivotField"));
        // Those of a member property, which a data model has not, and the list of what is hidden (measured: 1004, read and set).
        foreach (var signature in new[] { "HiddenItemsList", "CurrentPageList", "DisplayAsCaption As Boolean", "DisplayAsTooltip As Boolean", "DisplayInReport As Boolean", "PropertyOrder As Long" })
        {
            var name = signature.Split(' ')[0];
            t.Property(signature, _ => throw ExcelErrors.CannotGet(name, "PivotField"), (_, _) => throw ExcelErrors.CannotSet(name, "PivotField"));
        }
        t.Get("PropertyParentField As PivotField", _ => throw ExcelErrors.CannotGet("PropertyParentField", "PivotField"));
        t.Method("AddPageItem(Item As String, [ClearList])", async (o, a) =>
        {
            var own = o.Items("AddPageItem");
            var names = a.Flag(1, false) || own.Meaning is not { } of ? [] : o.Table.Choice(of.Entry) is { Except: false } chosen ? chosen.Names : [];
            o.Do("AddPageItem", () => own.ShowOnly([.. names.Append(a[0].ToText()).Distinct(StringComparer.OrdinalIgnoreCase)]));
            await o.UpdatedAsync();
            return default;
        });
        // The items of the field drilled to close, and those of the fields around it open, from this one on (measured: vbaexcel3/27).
        t.Method("DrillTo(Field As String)", async (o, a) =>
        {
            var (own, name) = (o.Own, a[0].ToText());
            if (own.Orientation is not (PivotAxis.Row or PivotAxis.Column))
                throw ExcelErrors.Failed();
            var axis = own.Orientation == PivotAxis.Row ? o.Table.RowFields : o.Table.ColumnFields;
            var steps = axis.Where(f => o.Hierarchy.Exists(h => h.Index == f.Index)).ToList();
            var to = steps.FindIndex(f => string.Equals(f.Caption, name, StringComparison.OrdinalIgnoreCase) || string.Equals(f.SourceName, name, StringComparison.OrdinalIgnoreCase));
            if (steps.Count < 2 || to < 0)
                throw new VbaException(-2147319765, "The method DrillTo of the PivotField object failed.");
            o.Do("DrillTo", () => o.Table.Change(() =>
            {
                for (var step = steps.FindIndex(f => f.Index == own.Index); step < to; step++)
                    steps[step].ShowDetail(true);
                if (steps[to].Index != axis[^1].Index)
                    steps[to].ShowDetail(false);
            }));
            await o.UpdatedAsync();
            return default;
        });
    }

    // ---- Where it stands

    static void DescribePlace(VbaTypeBuilder<PivotFieldObject> t)
    {
        // The field of the values stands nowhere as long as there is one data field only (measured).
        // Numbers with a point, as Excel tells both of them (measured).
        t.Property("Orientation As XlPivotFieldOrientation", o => (double)(o.Data != null || o.IsShownMeasure ? 4 : o.Own.IsValues && o.Table.DataFields.Count < 2 ? 0 : Axes.Of(o.Own.Orientation)), (o, v) => o.Place(v.ToInt32()));
        // A Double, and the error value #N/A for a field on no axis (measured).
        t.Property("Position", o => o.Data != null ? (VbaValue)(double)o.Summed("Position").Position : o.Own.IsValues && o.Table.DataFields.Count < 2 ? throw ExcelErrors.CannotGet("Position", "PivotField")
            : o.Own.Orientation != PivotAxis.None && o.Own.Position is > 0 and var place ? (VbaValue)(double)place : VbaValue.Error(2042), (o, v) => o.Set("Position", () =>
        {
            var place = v.ToInt32();
            if (o.data is { } summed)
                summed.Position = place;
            else
                o.Own.Position = place;
        }));
        t.Get("DataRange As Range", o => o.Cells(o.data is { } summed ? summed.DataRanges : o.Own.DataRanges, "DataRange"));
        t.Get("LabelRange As Range", o => o.Cells(o.data is { } summed ? summed.LabelRanges : o.Own.LabelRanges, "LabelRange"));
        t.Get("ShowingInAxis As Boolean", o => o.Data != null || o.Own.Orientation != PivotAxis.None);
        foreach (var (name, read, write) in new (string, Func<PivotField, bool>, Action<PivotField, bool>)[]
        {
            ("DragToRow", f => f.DragToRows, (f, on) => f.DragToRows = on), ("DragToColumn", f => f.DragToColumns, (f, on) => f.DragToColumns = on), ("DragToPage", f => f.DragToFilters, (f, on) => f.DragToFilters = on),
            ("DragToData", f => f.DragToValues, (f, on) => f.DragToValues = on), ("DragToHide", f => f.DragOff, (f, on) => f.DragOff = on), ("EnableItemSelection", f => f.ShowFilterButton, (f, on) => f.ShowFilterButton = on),
        })
            t.Property(name + " As Boolean", o => read(o.Own), (o, v) => o.Set(name, () => write(o.Own, v.ToBoolean())));
        // Fields inside and around others: the next one on the axis, the one before.
        t.Get("ChildField As PivotField", o => o.Beside(1) is { } next ? new PivotFieldObject(next) : throw ExcelErrors.CannotGet("ChildField", "PivotField"));
        t.Get("ParentField As PivotField", o => o.Group(true) is { } outer ? new PivotFieldObject(outer) : throw ExcelErrors.CannotGet("ParentField", "PivotField"));
        t.Get("GroupLevel", o => o.Own.CacheField?.Group is { } group ? (int)group.By : throw ExcelErrors.CannotGet("GroupLevel", "PivotField"));
        t.Get("TotalLevels", o => (double)Math.Max(1, o.Hierarchy.Count));
    }

    /// <summary>The field that stands so many places further in on the same axis.</summary>
    PivotField? Beside(int step)
    {
        var all = Own.Orientation switch { PivotAxis.Row => Table.RowFields, PivotAxis.Column => Table.ColumnFields, _ => [] };
        var at = all.ToList().FindIndex(f => f.Index == Own.Index);
        return at >= 0 && at + step >= 0 && at + step < all.Count ? all[at + step] : null;
    }

    /// <summary>The field with those that group it, in steps of time or by hand: what Excel calls a hierarchy.</summary>
    List<PivotField> Hierarchy
    {
        get
        {
            if (data != null || Own.IsValues)
                return [];
            var root = Own.CacheField?.Group is { BaseField: >= 0 and var from } ? from : Own.Index;
            return [.. Table.Fields.Where(f => f.Index == root || f.CacheField?.Group is { } group && group.BaseField == root)];
        }
    }

    PivotField? Group(bool outer) => Own.CacheField?.Group is { } group && (outer ? group.ParentField : group.BaseField) is >= 0 and var at && at != Own.Index ? Table.Fields[at] : null;

    /// <summary>Puts the field on an axis, among the data fields (xlDataField), or takes it off the table (xlHidden).</summary>
    void Place(int orientation) => Set("Orientation", () =>
    {
        var table = Table;
        if (orientation == 4)
        {
            if (data != null)
                return;
            if (plain!.IsValues)
                throw new ArgumentException("the field of the values");
            if (plain.Orientation != PivotAxis.None)
                plain.Orientation = PivotAxis.None;
            data = table.AddDataField(plain.SourceName);
            plain = null;
            return;
        }
        if (!Axes.TryGet(orientation, out var axis))
            throw new ArgumentException("no axis");
        if (data is { } summed)
        {
            var source = summed.SourceField;
            summed.Remove();
            (plain, data) = (source, null);
            if (axis != PivotAxis.None)
                source.Orientation = axis;
            return;
        }
        if (plain!.IsValues && axis == PivotAxis.None)
        {
            // Without its plain there are no values.
            foreach (var one in table.DataFields.Reverse().ToList())
                one.Remove();
            return;
        }
        plain.Orientation = axis;
        // A filter is put before the others (measured by the package of pivot tables).
        if (axis == PivotAxis.Page && plain.Position > 1)
            plain.Position = 1;
    });

    // ---- What a data field shows

    static void DescribeValues(VbaTypeBuilder<PivotFieldObject> t)
    {
        t.Property("Function As XlConsolidationFunction", o => PivotChoices.Functions.Of(o.Summed("Function").Function), (o, v) => o.Set("Function", () =>
        {
            var summed = o.Summed("Function", true);
            var (function, before, name) = (PivotChoices.Functions.TryGet(v, out var chosen) ? chosen : throw new ArgumentException("no such function"), summed.Function, summed.Caption);
            summed.Function = function;
            // A macro gives it Excel's own name again, whatever it was called (measured: "Revenue" becomes "Count of Sales").
            if (function != before && summed.Caption == name && !o.Table.IsOnModel)
                summed.Caption = PivotSource.Unique(PivotWords.For(o.Book.Culture).Caption(function, summed.SourceField.SourceName), [.. o.Table.DataFields.Where(d => d != summed).Select(d => d.Caption)]);
        }));
        t.Property("NumberFormat As String", o => (o.data is { } summed ? summed.NumberFormat : o.Items("NumberFormat").NumberFormat)
            ?? (o.data == null && o.KindOfData == -4158 ? throw ExcelErrors.CannotGet("NumberFormat", "PivotField") : o.data == null && o.KindOfData == 2 ? "m/d/yyyy" : "General"), (o, v) => o.Set("NumberFormat", () =>
        {
            var format = v.ToText();
            if (o.data is { } summed)
                summed.NumberFormat = format;
            else
                o.Items("NumberFormat").NumberFormat = format;
        }));
        t.Property("Calculation As XlPivotFieldCalculation", o => PivotChoices.Shows.Of(o.WishOf()?.Kind ?? o.Summed("Calculation").ShowAs), (o, v) =>
            o.Show("Calculation", w => w.Kind = PivotChoices.Shows.TryGet(v, out var kind) ? kind : throw ExcelErrors.CannotSet("Calculation", "PivotField")));
        t.Property("BaseField", o => o.WishOf()?.Field ?? o.Summed("BaseField").BaseField?.Caption ?? throw ExcelErrors.CannotGet("BaseField", "PivotField"), (o, v) => o.Show("BaseField", w =>
        {
            var name = v.ToText();
            w.Field = o.Table.Field(name)?.SourceName ?? throw ExcelErrors.CannotSet("BaseField", "PivotField");
        }));
        t.Property("BaseItem", o => o.WishOf()?.Item ?? o.Summed("BaseItem").BaseItem?.Name ?? throw ExcelErrors.CannotGet("BaseItem", "PivotField"), (o, v) => o.Show("BaseItem", w => w.Item = v.ToText()));
        t.Property("Formula As String", o => o.Own.Formula is { } formula ? "=" + formula : throw ExcelErrors.CannotGet("Formula", "PivotField"), (o, v) => o.Reckon("Formula", v.ToText()));
        t.Property("StandardFormula As String", o => o.Own.Formula is { } formula ? "=" + formula : throw ExcelErrors.CannotGet("StandardFormula", "PivotField"), (o, v) => o.Reckon("StandardFormula", v.ToText()));
        t.Get("IsCalculated As Boolean", o => o.Own.CacheField?.IsCalculated ?? false);
        t.Get("DataType As XlPivotFieldDataType", o => o.KindOfData);
        t.Method("Delete", (o, _) => o.Do("Delete", o.Own.Delete));
    }

    /// <summary>The values of a field whose items the table does not list, as it lies nowhere: those of the records, in their order.</summary>
    internal IReadOnlyList<PivotValue> Unlisted
    {
        get
        {
            if (Source is not { IsValues: false, CacheField: { Items.Count: 0 } own } || Table.IsOnModel)
                return [];
            var records = Table.Cache.Records;
            var index = 0;
            while (index < Table.Cache.Fields.Count && Table.Cache.Fields[index] != own)
                index++;
            return records.Holds(index) ? [.. Enumerable.Range(0, records.Count).Select(r => records.Value(r, index, own.Items))] : [];
        }
    }

    /// <summary>What its values are, as XlPivotFieldDataType numbers it: dates 2, numbers -4145, texts and all others -4158.</summary>
    int KindOfData
    {
        get
        {
            _ = Table;
            if (Source is not { IsValues: false } own)
                return -4158;
            var kinds = (own.CacheField is { Items.Count: > 0 } listed ? listed.Items : Unlisted).Select(i => i.Kind).Where(k => k != PivotValueKind.Missing).Distinct().ToArray();
            return kinds is [PivotValueKind.Date] ? 2 : kinds is [PivotValueKind.Number] or [] ? -4145 : -4158;
        }
    }

    Dictionary<string, Wish> Wishes => Excel.PivotWishes.GetValue(OriginTable, _ => new Dictionary<string, Wish>(StringComparer.OrdinalIgnoreCase));

    Wish? WishOf() => data is { } summed && Wishes.TryGetValue(summed.Caption, out var wish) ? wish : null;

    /// <summary>
    /// Takes one of the three things that say how values are shown. The table follows once all are known that the kind needs; a base field or item that was not said is the first one.
    /// </summary>
    void Show(string property, Action<Wish> say)
    {
        var summed = Summed(property, true);
        var wish = WishOf() ?? new Wish { Kind = summed.ShowAs, Field = summed.BaseField?.SourceName, Item = summed.BaseItem?.Name };
        say(wish);
        var toItem = wish.Kind is PivotShowAs.Difference or PivotShowAs.Percent or PivotShowAs.PercentDifference;
        var along = wish.Kind is PivotShowAs.RunningTotal or PivotShowAs.PercentOfRunningTotal or PivotShowAs.RankAscending or PivotShowAs.RankDescending or PivotShowAs.PercentOfParent;
        Set(property, () =>
        {
            if (!toItem && !along)
            {
                if (property == "Calculation" || wish.Kind != PivotShowAs.Normal)
                    summed.Show(wish.Kind);
                Wishes.Remove(summed.Caption);
                if (property != "Calculation")
                    Wishes[summed.Caption] = wish;
                return;
            }
            Wishes[summed.Caption] = wish;
            var based = wish.Field is { } name ? Table.Field(name) : null;
            // Excel begins with the source's first field and its first item; a table that shows neither has errors in place of the values, so the change waits for them here.
            if (based == null || toItem && wish.Item == null)
                return;
            if (toItem && Previous.Contains(wish.Item!, StringComparer.OrdinalIgnoreCase))
                summed.ShowToPrevious(wish.Kind, based);
            else if (toItem && Next.Contains(wish.Item!, StringComparer.OrdinalIgnoreCase))
                summed.ShowToNext(wish.Kind, based);
            else if (toItem)
                summed.Show(wish.Kind, based, wish.Item!);
            else
                summed.Show(wish.Kind, based);
        });
    }

    static readonly string[] Previous = ["(previous)", "(zurück)", "(vorheriger)"], Next = ["(next)", "(nächster)", "(weiter)"];

    /// <summary>Gives a calculated field another formula: the engine makes it anew under its name.</summary>
    void Reckon(string property, string formula)
    {
        if (Own.CacheField is not { IsCalculated: true })
            throw ExcelErrors.CannotSet(property, "PivotField");
        Set(property, () => Own.Formula = formula);
    }

    // ---- Its items and what is shown of them

    static void DescribeItems(VbaTypeBuilder<PivotFieldObject> t)
    {
        t.Method("PivotItems([Index]) As Variant", (o, a) => PivotItemsObject.Of(o.Data is { } summed ? summed.SourceField : o.Items("PivotItems"), o.Data != null ? PivotItemSet.None : PivotItemSet.All, a, "PivotItems"));
        t.Get("VisibleItems([Index]) As Variant", (o, a) => PivotItemsObject.Of(o.Items("VisibleItems"), PivotItemSet.Visible, a, "VisibleItems"));
        t.Get("HiddenItems([Index]) As Variant", (o, a) => PivotItemsObject.Of(o.Items("HiddenItems"), PivotItemSet.Hidden, a, "HiddenItems"));
        t.Get("ChildItems([Index]) As Variant", (o, a) => PivotItemsObject.Of(o.Items("ChildItems"), PivotItemSet.All, a, "ChildItems"));
        t.Get("ParentItems([Index]) As Variant", (o, a) => o.Group(true) is { } outer ? PivotItemsObject.Of(outer, PivotItemSet.All, a, "ParentItems") : throw ExcelErrors.CannotGet("ParentItems", "PivotField"));
        t.Method("CalculatedItems As CalculatedItems", (o, _) => new CalculatedItemsObject(o.Items("CalculatedItems")));
        t.Property("CurrentPage", o =>
        {
            var field = o.Items("CurrentPage");
            if (field.Orientation != PivotAxis.Page)
                throw ExcelErrors.CannotGet("CurrentPage", "PivotField");
            return field.ChosenItem is { } name && field.Item(name) is { } item ? new PivotItemObject(item) : new AllItemsObject(field);
        }, (o, v) => o.Set("CurrentPage", () =>
        {
            var field = o.Items("CurrentPage");
            if (v.AsObject is { } holder)
                v = holder.GetDefault();
            var name = v.ToText();
            // A name no item has is no error (measured); here nothing happens then.
            if (AllItemsObject.IsAll(name, o.Book.Culture) && field.Item(name) == null)
                field.ChosenItem = null;
            else if (PivotItemsObject.Find(field, v) is { } item)
                field.ChosenItem = item.Name;
        }));
        t.Property("EnableMultiplePageItems As Boolean", o => o.Items("EnableMultiplePageItems").MultipleItems, (o, v) => o.Set("EnableMultiplePageItems", () => o.Items("EnableMultiplePageItems").MultipleItems = v.ToBoolean()));
        t.Property("IncludeNewItemsInFilter As Boolean", o => o.Items("IncludeNewItemsInFilter").IncludeNewItems, (o, v) => o.Set("IncludeNewItemsInFilter", () => o.Items("IncludeNewItemsInFilter").IncludeNewItems = v.ToBoolean()));
        t.Property("ShowAllItems As Boolean", o => o.Items("ShowAllItems").ShowAllItems, (o, v) => o.Set("ShowAllItems", () => o.Items("ShowAllItems").ShowAllItems = v.ToBoolean()));
        t.Get("AllItemsVisible As Boolean", o => o.Own.Meaning != null ? throw ExcelErrors.Invalid() : o.Items("AllItemsVisible") is var own && own.ChosenItem == null && own.Filters.Count == 0 && own.Items.All(i => i.Visible));
        t.Get("PivotFilters As PivotFilters", o => new PivotFiltersObject(o.Table, o.Items("PivotFilters")));
        t.Method("ClearAllFilters", async (o, _) => { o.Do("ClearAllFilters", o.Items("ClearAllFilters").ClearFilters); await o.UpdatedAsync(); return default; });
        t.Method("ClearLabelFilters", async (o, _) => { o.Do("ClearLabelFilters", o.Items("ClearLabelFilters").ClearLabelFilters); await o.UpdatedAsync(); return default; });
        t.Method("ClearValueFilters", async (o, _) => { o.Do("ClearValueFilters", o.Items("ClearValueFilters").ClearValueFilters); await o.UpdatedAsync(); return default; });
        t.Method("ClearManualFilter", async (o, _) => { o.Do("ClearManualFilter", o.Items("ClearManualFilter").ShowHiddenItems); await o.UpdatedAsync(); return default; });
        // They can be set for a whole field, but not read (measured).
        t.Property("ShowDetail As Boolean", _ => throw ExcelErrors.CannotGet("ShowDetail", "PivotField"), (o, v) => o.Set("ShowDetail", () => o.Items("ShowDetail").ShowDetail(v.ToBoolean())));
        t.Property("DrilledDown As Boolean", _ => throw ExcelErrors.CannotGet("DrilledDown", "PivotField"), (o, v) => o.Set("DrilledDown", () => o.Items("DrilledDown").ShowDetail(v.ToBoolean())));
        t.Method("AutoGroup", (o, _) => o.Do("AutoGroup", () => o.Items("AutoGroup").GroupDates(PivotGroupBy.Months, PivotGroupBy.Quarters, PivotGroupBy.Years)));
    }

    // ---- Totals and layout

    static void DescribeLayout(VbaTypeBuilder<PivotFieldObject> t)
    {
        t.Property("Subtotals([Index])", (o, a) =>
        {
            var field = o.Items("Subtotals");
            var on = new bool[12];
            on[0] = field.AutomaticSubtotal;
            for (var i = 0; i < PivotChoices.Subtotals.Length; i++)
                on[i + 1] = field.Subtotals.Contains(PivotChoices.Subtotals[i]);
            if (a.Has(0))
                return a[0].ToInt32() is >= 1 and <= 12 and var at ? on[at - 1] : throw ExcelErrors.CannotGet("Subtotals", "PivotField");
            return CellValues.List([.. on.Select(b => (VbaValue)b)]);
        }, (o, a, value) => o.Set("Subtotals", () =>
        {
            var field = o.Items("Subtotals");
            var chosen = field.Subtotals.ToList();
            var automatic = field.AutomaticSubtotal;
            void Say(int at, bool on)
            {
                if (at == 0)
                {
                    // The automatic subtotal stands alone (measured by the package of pivot tables).
                    automatic = on;
                    if (on)
                        chosen.Clear();
                    return;
                }
                var function = PivotChoices.Subtotals[at - 1];
                chosen.Remove(function);
                if (on)
                {
                    chosen.Add(function);
                    automatic = false;
                }
            }
            if (a.Has(0))
                Say(a[0].ToInt32() is >= 1 and <= 12 and var at ? at - 1 : throw new ArgumentException("no such subtotal"), value.ToBoolean());
            else if (value.AsArray is { } array)
            {
                chosen.Clear();
                automatic = false;
                for (var i = 0; i < Math.Min(array.Length, 12); i++)
                {
                    if (array.ElementAt(i).ToBoolean())
                        Say(i, true);
                    if (automatic)
                        break;
                }
            }
            else
                throw new ArgumentException("neither an index nor an array");
            if (chosen.Count > 0)
                field.Subtotals = chosen;
            else
                field.AutomaticSubtotal = automatic;
        }));
        t.Property("SubtotalName As String", o => o.Items("SubtotalName").SubtotalCaption ?? "", (o, v) => o.Set("SubtotalName", () => o.Items("SubtotalName").SubtotalCaption = v.ToText()));
        t.Property("LayoutForm As XlLayoutFormType", o => o.Items("LayoutForm").Form == PivotForm.Tabular ? 0 : 1, (o, v) => o.Set("LayoutForm", () =>
        {
            var field = o.Own;
            var form = v.ToInt32() switch { 0 => PivotForm.Tabular, 1 => field.Form == PivotForm.Tabular ? PivotForm.Outline : field.Form, _ => throw new ArgumentException("no such form") };
            if (field.IsValues)
                o.Table.ValuesForm = form;
            else
                field.Form = form;
        }));
        t.Property("LayoutCompactRow As Boolean", o => o.Items("LayoutCompactRow").Form == PivotForm.Compact, (o, v) => o.Set("LayoutCompactRow", () =>
        {
            var field = o.Items("LayoutCompactRow");
            if (field.Form != PivotForm.Tabular)
                field.Form = v.ToBoolean() ? PivotForm.Compact : PivotForm.Outline;
        }));
        t.Property("LayoutSubtotalLocation As XlSubtototalLocationType", o => o.Items("LayoutSubtotalLocation").SubtotalsAtTop ? 1 : 2, (o, v) => o.Set("LayoutSubtotalLocation", () =>
            o.Items("LayoutSubtotalLocation").SubtotalsAtTop = v.ToInt32() switch { 1 => true, 2 => false, _ => throw new ArgumentException("no such place") }));
        foreach (var (name, read, write) in new (string, Func<PivotField, bool>, Action<PivotField, bool>)[]
        {
            ("LayoutBlankLine", f => f.BlankLines, (f, on) => f.BlankLines = on), ("LayoutPageBreak", f => f.PageBreaks, (f, on) => f.PageBreaks = on), ("RepeatLabels", f => f.RepeatLabels, (f, on) => f.RepeatLabels = on),
        })
            t.Property(name + " As Boolean", o => read(o.Items(name)), (o, v) => o.Set(name, () => write(o.Items(name), v.ToBoolean())));
    }

    // ---- Order

    static void DescribeOrder(VbaTypeBuilder<PivotFieldObject> t)
    {
        t.Method("AutoSort(Order As Long, Field As String, [PivotLine], [CustomSubtotal])", async (o, a) =>
        {
            // One line of the values, of the other axis: anything else is error 5, as a subtotal without it (measured).
            var line = a.Has(2) ? (a[2].AsObject as PivotLineObject ?? throw ExcelErrors.Invalid()).Line : a.Has(3) ? throw ExcelErrors.Invalid() : null;
            if (line != null && line.IsRow == (o.Own.Orientation == PivotAxis.Row))
                throw ExcelErrors.Invalid();
            // By a line that shows another data field the items are not sorted at all, and nothing says so (measured).
            if (line?.DataField is { } shown && !string.Equals(shown.Caption, a[1].ToText(), StringComparison.OrdinalIgnoreCase))
                o.Items("AutoSort").Sort(PivotSortOrder.Manual);
            else
                o.Sort(a[0], a[1].ToText(), line);
            await o.UpdatedAsync();
            return default;
        });
        t.Method("_AutoSort(Order As Long, Field As String)", async (o, a) => { o.Sort(a[0], a[1].ToText()); await o.UpdatedAsync(); return default; });
        t.Hide("_AutoSort");
        t.Get("AutoSortOrder As Long", o => PivotChoices.Orders.Of(o.Items("AutoSortOrder").SortOrder));
        t.Get("AutoSortField As String", o => o.Items("AutoSortField") is var own && own.SortedBy is { } by ? by.Caption : o.Unique ?? own.Caption);
        t.Get("AutoSortCustomSubtotal As Long", _ => 1);
        t.Get("AutoSortPivotLine As PivotLine", o => o.Items("AutoSortPivotLine").SortedByLine is { } line ? new PivotLineObject(o.Table, line.IsRow, line.Position) : VbaValue.Nothing);
        // The first or last items: a filter of its own in today's files.
        t.Method("AutoShow(Type As Long, Range As Long, Count As Long, Field As String)", async (o, a) =>
        {
            var field = o.Items("AutoShow");
            o.Do("AutoShow", () =>
            {
                // Tables of Excel 2007 and later refuse it: they have filters of their own for that (measured).
                if ((o.Table.Root.Attribute("createdVersion") is { Value: var made } && int.TryParse(made, System.Globalization.CultureInfo.InvariantCulture, out var version) ? version : 0) >= 3)
                    throw new ArgumentException("the table is too new");
                field.ClearValueFilters();
                if (a[0].ToInt32() == -4105)
                    field.FilterTop(o.Table.DataField(a[3].ToText()) ?? throw new ArgumentException("no such data field"), a[2].ToInt32(), PivotTopFilter.Items, a[1].ToInt32() switch { -4160 => false, -4107 => true, _ => throw new ArgumentException("neither top nor bottom") });
            });
            await o.UpdatedAsync();
            return default;
        });
        PivotFilter? Top(PivotFieldObject o, string property) => o.Items(property).Filters.FirstOrDefault(f => f.Type == "count");
        t.Get("AutoShowType As Long", o => Top(o, "AutoShowType") != null ? -4105 : -4135);
        t.Get("AutoShowRange As Long", o => Top(o, "AutoShowRange") is { Bottom: true } ? -4107 : -4160);
        t.Get("AutoShowCount As Long", o => Top(o, "AutoShowCount") is { First: { } count } && double.TryParse(count, System.Globalization.CultureInfo.InvariantCulture, out var number) ? (int)number : 10);
        t.Get("AutoShowField As String", o => Top(o, "AutoShowField")?.DataField?.Caption ?? "");
    }

    void Sort(VbaValue order, string by, PivotLine? line = null)
    {
        var own = Items("AutoSort");
        Do("AutoSort", () =>
        {
            if (!PivotChoices.Orders.TryGet(order, out var direction))
                throw new ArgumentException("no such order");
            var itself = string.Equals(by, own.Caption, StringComparison.OrdinalIgnoreCase) || string.Equals(by, own.SourceName, StringComparison.OrdinalIgnoreCase);
            var data = itself && Table.DataField(by) == null ? null : Table.DataField(by) ?? throw new ArgumentException("no such field");
            if (data != null && line != null)
                own.Sort(direction, data, line);
            else
                own.Sort(direction, data);
        });
    }
}
