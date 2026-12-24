using FreeSlate.Vba;
using FreeSlate.Xlsx.Pivot;

namespace FreeSlate.Xlsx.Vba;

/// <summary>CubeFields: what a pivot table on the data model can show, the columns and hierarchies of its tables first, then the measures. Measured: questions/vba/vbaexcel3/16-rest and 17-model.</summary>
sealed class CubeFieldsObject(PivotTable table) : PivotPart(table)
{
    public static readonly VbaType Described = VbaType.Of<CubeFieldsObject>("CubeFields", t =>
    {
        t.Collection("CubeField", o => o.All.Count, (o, index) =>
        {
            var all = o.All;
            return ArgumentReading.Place(index, all.Count, i => all[i].Unique) is >= 0 and var at ? new CubeFieldObject(o.Table, all[at]) : throw (index.IsText ? ExcelErrors.OutOfRange() : ExcelErrors.Failed());
        });
        t.Method("GetMeasure(AttributeHierarchy, Function As XlConsolidationFunction, [Caption]) As CubeField", (o, a) => o.Summarize(a));
        t.Unsupported("AddSet(Name As String, Caption As String) As CubeField", "sets belong to the cube of a server");
        t.Inherits(Shared);
    });

    /// <summary>Those the cache lists, but the columns of a table in the order the model has them (measured), not by their names.</summary>
    IReadOnlyList<ModelEntry> All
    {
        get
        {
            _ = Table;
            var all = ModelFields.Of(Book).Entries;
            return [.. all.Where(e => !e.IsMeasure).OrderBy(e => e.Hidden).ThenBy(e => e.Table!.Name, StringComparer.OrdinalIgnoreCase).ThenBy(e => e.IsMade)
                .ThenBy(e => e.IsMade ? 0 : e.Table!.Columns.ToList().IndexOf(e.Hierarchy!.Levels[1].Column!.Model!)), .. all.Where(e => e.IsMeasure)];
        }
    }

    /// <summary>The measure that summarizes a column, made where the model has none: hidden, "Sum of Units" in the workbook's language.</summary>
    VbaValue Summarize(VbaArguments a)
    {
        var name = a[0].AsObject is CubeFieldObject given ? given.Entry.Unique : a[0].ToText();
        if (ModelFields.Of(Book)[name] is not { Hierarchy: { IsMade: false } hierarchy })
            throw ExcelErrors.OutOfRange();
        if (!PivotChoices.Functions.TryGet(a[1], out var function))
            throw ExcelErrors.MethodFailed("GetMeasure", "CubeFields");
        Model.ModelMeasure? measure = null;
        Do("GetMeasure", () => measure = ModelFields.Summary(Book, hierarchy.Levels[1].Column!.Model!, function));
        var made = new CubeFieldObject(Table, ModelFields.Of(Book).Of(measure!));
        if (a.Text(2) is { Length: > 0 } caption)
            made.Caption = caption;
        return made;
    }

    public override VbaType Type => Described;

    public override object Identity => (OriginTable, nameof(CubeFieldsObject));
}

/// <summary>CubeField: a column, a hierarchy or a measure of the model, whether the table shows it or not.</summary>
sealed class CubeFieldObject(PivotTable table, string unique) : PivotPart(table)
{
    const string Created = "CreatePivotFields";

    public CubeFieldObject(PivotTable table, ModelEntry entry) : this(table, entry.Unique)
    {
    }

    public static readonly VbaType Described = VbaType.Of<CubeFieldObject>("CubeField", t =>
    {
        t.Get("Name As String", o => o.Entry.Unique);
        t.Get("Value As String", o => o.Entry.Unique);
        t.Property("Caption As String", o => o.Caption, (o, value) => o.Caption = value.ToText());
        t.Get("_Caption As String", o => o.Caption);
        t.Hide("_Caption");
        t.Get("CubeFieldType As XlCubeFieldType", o => o.Entry.IsMeasure ? 2 : 1);
        // A hierarchy somebody made of columns, a column, a measure; the one Excel lists where there is none is a calculated one (measured).
        t.Get("CubeFieldSubType As XlCubeFieldSubType", o => o.Entry is { IsMeasure: true } entry ? entry.Measure == null && entry.Table == null ? 5 : 2 : o.Entry.IsMade ? 1 : 4);
        t.Property("Orientation As XlPivotFieldOrientation", o => o.Orientation, async (o, value) => await o.PlaceAsync(value.ToInt32()));
        t.Property("Position As Long", o => o.Orientation != 0 ? o.Position : throw ExcelErrors.CannotGet("Position", "CubeField"), async (o, value) => await o.MoveAsync(value.ToInt32()));
        t.Get("PivotFields As PivotFields", o => new PivotFieldsObject(o.Table, PivotFieldSet.All, o.Entry.Unique));
        t.Method("CreatePivotFields", o => o.Kept[Created] = true);
        t.Get("IsDate As Boolean", o => o.Entry.Hierarchy is { IsMade: false } own && own.Levels[1].Column?.Model?.Type == Model.ModelType.Date);
        t.Get("HasMemberProperties As Boolean", _ => false);
        t.Get("AllItemsVisible As Boolean", o => o.Entry.IsMeasure || o.Table.Choice(o.Entry).Names.Count == 0);
        t.Property("CurrentPageName As String", o => o.Chosen(o.Entry, "CubeField"), async (o, value) => await o.ChooseAsync(o.Entry, value.ToText(), "CubeField"));
        t.Property("EnableMultiplePageItems As Boolean", o => o.Kept.TryGetValue("EnableMultiplePageItems", out var on) ? on : o.Shown is { Orientation: PivotAxis.Page } page && page.MultipleItems,
            (o, value) => o.Kept["EnableMultiplePageItems"] = value.ToBoolean());
        t.Method("ClearManualFilter", async (o, _) =>
        {
            if (o.Shown is { } field)
                o.Do("ClearManualFilter", field.ShowHiddenItems);
            await o.UpdatedAsync();
            return default;
        });
        t.Property("IncludeNewItemsInFilter As Boolean", o => o.Table.Choice(o.Entry) is { Except: true, Names.Count: > 0 }, (o, value) => o.Kept["IncludeNewItemsInFilter"] = value.ToBoolean());
        // They tell what was said to them, not what the field in the table has (measured: 0 and 2 in a table of the compact form).
        t.Property("LayoutForm As XlLayoutFormType", o => o.Kept.TryGetValue("LayoutForm", out var said) ? said : 0, (o, value) => o.OfField("LayoutForm", value));
        t.Property("LayoutSubtotalLocation As XlSubtototalLocationType", o => o.Kept.TryGetValue("LayoutSubtotalLocation", out var said) ? said : 2, (o, value) => o.OfField("LayoutSubtotalLocation", value));
        t.Property("HiddenLevels As Long", _ => 0, (_, value) => { if (value.ToInt32() != 0) throw ExcelErrors.NotDone("levels of a hierarchy hidden"); });
        foreach (var name in new[] { "DragToColumn", "DragToHide", "DragToPage", "DragToRow", "DragToData", "ShowInFieldList" })
            t.Kept(name + " As Boolean", true, o => o.Kept);
        // What only sets have (measured of a column).
        foreach (var name in new[] { "FlattenHierarchies", "HierarchizeDistinct" })
            t.Property(name + " As Boolean", _ => throw ExcelErrors.CannotGet(name, "CubeField"), (_, _) => throw ExcelErrors.CannotSet(name, "CubeField"));
        t.Method("AutoGroup([Orientation], [Position])", (_, _) => throw ExcelErrors.NotDone("dates of the data model grouped"));
        t.Method("Delete", (_, _) => throw ExcelErrors.MethodFailed("Delete", "CubeField"));
        t.Refused("TreeviewControl, AddMemberPropertyField, _AddMemberPropertyField", "only the cube of a server has it");
        t.Inherits(Shared);
    });

    public ModelEntry Entry => Table != null && ModelFields.Of(Book)[unique] is { } entry ? entry : throw ExcelErrors.Deleted();

    IDictionary<string, VbaValue> Kept => Excel.KeptOf(Identity);

    /// <summary>What it is called in lists: the name of the column or measure, or one said for it, which is kept as long as the workbook is open.</summary>
    public string Caption
    {
        get => Kept.TryGetValue("Caption", out var said) ? said.ToText() : Entry.Caption;
        set => Kept["Caption"] = value;
    }

    /// <summary>The field of its first level in the table, where it stands on an axis.</summary>
    PivotField? Shown => Table.Fields.FirstOrDefault(f => f.Orientation != PivotAxis.None && f.Meaning?.Entry == Entry);

    PivotDataField? Data => Table.DataFields.FirstOrDefault(d => d.SourceField.Meaning?.Entry == Entry);

    int Orientation => Data != null ? 4 : Shown?.Orientation switch { PivotAxis.Row => 1, PivotAxis.Column => 2, PivotAxis.Page => 3, _ => 0 };

    int Position => Data?.Position ?? Shown?.Position ?? 0;

    async ValueTask PlaceAsync(int orientation)
    {
        var entry = Entry;
        // A measure is summarized alone, a column stands on an axis alone (measured: 5).
        if (orientation is < 0 or > 4 || orientation != 0 && (orientation == 4) != entry.IsMeasure)
            throw ExcelErrors.Invalid();
        Set("Orientation", () =>
        {
            switch (orientation)
            {
                case 0:
                    Data?.Remove();
                    if (Shown is { } field)
                        field.Orientation = PivotAxis.None;
                    Kept.Remove(Created);
                    break;
                case 1:
                    Table.AddRowField(entry.Unique);
                    break;
                case 2:
                    Table.AddColumnField(entry.Unique);
                    break;
                case 3:
                    Table.AddPageField(entry.Unique);
                    break;
                default:
                    if (Data == null)
                        Table.AddDataField(entry.Unique, null, Kept.TryGetValue("Caption", out var said) ? said.ToText() : null);
                    break;
            }
        });
        await UpdatedAsync();
    }

    async ValueTask MoveAsync(int place)
    {
        Set("Position", () =>
        {
            if (Data is { } data)
                data.Position = place;
            else
                (Shown ?? throw new ArgumentException("it stands nowhere")).Position = place;
        });
        await UpdatedAsync();
    }

    void OfField(string name, VbaValue value)
    {
        if (Shown is not { } field)
            throw ExcelErrors.CannotSet(name, "CubeField");
        new PivotFieldObject(field).Let(name, value);
        Kept[name] = value.ToInt32();
    }

    /// <summary>Whether a macro made its pivot fields before the table shows it.</summary>
    public static bool IsCreated(ExcelApplication excel, PivotTable table, string unique) => excel.KeptOf((table, "cube", unique.ToUpperInvariant())).ContainsKey(Created);

    public override VbaType Type => Described;

    public override object Identity => (OriginTable, "cube", unique.ToUpperInvariant());
}

/// <summary>CalculatedMembers: what a workbook adds to the cube of a server; a data model has measures instead, so there are none.</summary>
sealed class CalculatedMembersObject(PivotTable table) : PivotPart(table)
{
    public static readonly VbaType Described = VbaType.Of<CalculatedMembersObject>("CalculatedMembers", t =>
    {
        t.Collection("CalculatedMember", _ => 0, (_, _) => throw ExcelErrors.Failed());
        const string measures = "a data model has measures in their place";
        t.Unsupported("Add(Name As String, Formula, [SolveOrder], [Type], [Dynamic], [DisplayFolder], [HierarchizeDistinct]) As CalculatedMember", measures);
        t.Unsupported("_Add(Name As String, Formula As String, [SolveOrder], [Type]) As CalculatedMember", measures);
        t.Unsupported("AddCalculatedMember(Name As String, Formula, [SolveOrder], [Type], [DisplayFolder], [MeasureGroup], [ParentHierarchy], [ParentMember], [NumberFormat]) As CalculatedMember", measures);
        t.Hide("_Add");
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override object Identity => (OriginTable, nameof(CalculatedMembersObject));
}

abstract partial class PivotPart
{
    /// <summary>What a filter above a table on the model shows: a member by its whole name, "[Sales].[Region].&amp;[East]", or all, "[Sales].[Region].[All]".</summary>
    internal string Chosen(ModelEntry entry, string type) =>
        ModelView.Read(Table, ModelFields.Of(Book)).Pages.Find(p => p.Entry == entry) is { } page ? page.Several ? entry.All : page.Page : throw ExcelErrors.CannotGet("CurrentPageName", type);

    internal async ValueTask ChooseAsync(ModelEntry entry, string name, string type)
    {
        var field = Table.PageFields.FirstOrDefault(f => f.Meaning?.Entry == entry) ?? throw ExcelErrors.CannotSet("CurrentPageName", type);
        Set("CurrentPageName", () => field.ChosenItem = string.Equals(name, entry.All, StringComparison.OrdinalIgnoreCase) ? null : name);
        await UpdatedAsync();
    }
}
