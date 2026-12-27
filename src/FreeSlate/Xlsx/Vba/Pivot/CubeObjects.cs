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
        t.Method("AddSet(Name As String, Caption As String) As CubeField", (o, a) => o.AddSet(a[0].ToText(), a[1].ToText()));
        t.Inherits(Shared);
    });

    /// <summary>Those the cache lists, but the columns of a table in the order the model has them (measured), not by their names.</summary>
    IReadOnlyList<ModelEntry> All
    {
        get
        {
            var all = ModelFields.Of(Table.Cache).Entries;
            var waiting = Waiting(Excel, Table);
            return [.. all.Where(e => !e.IsMeasure && e.Set == null).OrderBy(e => e.Hidden).ThenBy(e => e.Table!.Name, StringComparer.OrdinalIgnoreCase).ThenBy(e => e.IsMade)
                .ThenBy(e => e.IsMade ? 0 : e.Table!.Columns.ToList().IndexOf(e.Hierarchy!.Levels[1].Column!.Model!)), .. all.Where(e => e.IsMeasure), .. all.Where(e => e.Set != null && !waiting.ContainsKey(e.Unique.ToUpperInvariant()))];
        }
    }

    /// <summary>The sets that are defined but are no fields: a macro defines one first (CalculatedMembers.Add) and makes it a field then (measured).</summary>
    public static IDictionary<string, VbaValue> Waiting(ExcelApplication excel, PivotTable table) => excel.KeptOf((table.Cache, "sets that are no fields"));

    VbaValue AddSet(string name, string caption)
    {
        if (CalculatedMembersObject.Find(Table, name) is not { } set)
            throw ExcelErrors.Failed();
        if (!Waiting(Excel, Table).Remove(set.UniqueName.ToUpperInvariant()))
            throw ExcelErrors.Invalid();
        Do("AddSet", () => set.Call(caption));
        return new CubeFieldObject(Table, set.UniqueName);
    }

    /// <summary>The measure that summarizes a column, made where the model has none: hidden, "Sum of Units" in the workbook's language.</summary>
    VbaValue Summarize(VbaArguments a)
    {
        var name = a[0].AsObject is CubeFieldObject given ? given.Entry.Unique : a[0].ToText();
        if (ModelFields.Of(Table.Cache)[name] is not { Hierarchy: { IsMade: false } hierarchy })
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
        t.Get("CubeFieldType As XlCubeFieldType", o => o.NamedSet != null ? 3 : o.Entry.IsMeasure ? 2 : 1);
        // A hierarchy somebody made of columns, a column, a measure; the one Excel lists where there is none is a calculated one (measured).
        t.Get("CubeFieldSubType As XlCubeFieldSubType", o => o.NamedSet != null ? 3 : o.Entry is { IsMeasure: true } entry ? entry.Measure == null && entry.Table == null ? 5 : 2 : o.Entry.IsMade ? 1 : 4);
        t.Property("Orientation As XlPivotFieldOrientation", o => o.Orientation, async (o, value) => await o.PlaceAsync(value.ToInt32()));
        t.Property("Position As Long", o => o.Orientation != 0 ? o.Position : throw ExcelErrors.CannotGet("Position", "CubeField"), async (o, value) => await o.MoveAsync(value.ToInt32()));
        t.Get("PivotFields As PivotFields", o => new PivotFieldsObject(o.Table, PivotFieldSet.All, o.Entry.Unique));
        t.Method("CreatePivotFields", o => o.Said[Created] = true);
        t.Get("IsDate As Boolean", o => o.Entry.Hierarchy is { IsMade: false } own && own.Levels[1].Column?.Model?.Type == Model.ModelType.Date);
        t.Get("HasMemberProperties As Boolean", _ => false);
        t.Get("AllItemsVisible As Boolean", o => o.Entry.IsMeasure || o.Table.Choice(o.Entry).Names.Count == 0);
        t.Property("CurrentPageName As String", o => o.Chosen(o.Entry, "CubeField"), async (o, value) => await o.ChooseAsync(o.Entry, value.ToText(), "CubeField"));
        t.Property("EnableMultiplePageItems As Boolean", o => o.Said.TryGetValue("EnableMultiplePageItems", out var on) ? on : o.Shown is { Orientation: PivotAxis.Page } page && page.MultipleItems,
            (o, value) => o.Said["EnableMultiplePageItems"] = value.ToBoolean());
        t.Method("ClearManualFilter", async (o, _) =>
        {
            if (o.Shown is { } field)
                o.Do("ClearManualFilter", field.ShowHiddenItems);
            await o.UpdatedAsync();
            return default;
        });
        t.Property("IncludeNewItemsInFilter As Boolean", o => o.Table.Choice(o.Entry) is { Except: true, Names.Count: > 0 }, (o, value) => o.Said["IncludeNewItemsInFilter"] = value.ToBoolean());
        // They tell what was said to them, not what the field in the table has (measured: 0 and 2 in a table of the compact form).
        t.Property("LayoutForm As XlLayoutFormType", o => o.Said.TryGetValue("LayoutForm", out var said) ? said : 0, (o, value) => o.OfField("LayoutForm", value));
        t.Property("LayoutSubtotalLocation As XlSubtototalLocationType", o => o.Said.TryGetValue("LayoutSubtotalLocation", out var said) ? said : 2, (o, value) => o.OfField("LayoutSubtotalLocation", value));
        t.Property("HiddenLevels As Long", _ => 0, (_, value) => { if (value.ToInt32() != 0) throw ExcelErrors.NotDone("levels of a hierarchy hidden"); });
        foreach (var name in new[] { "DragToColumn", "DragToHide", "DragToPage", "DragToRow", "DragToData", "ShowInFieldList" })
            t.Kept(name + " As Boolean", true, o => o.Said);
        // What only sets have (measured of a column and of a set).
        t.Property("HierarchizeDistinct As Boolean", o => !(o.NamedSet ?? throw ExcelErrors.CannotGet("HierarchizeDistinct", "CubeField")).KeepsOrder, async (o, value) =>
        {
            var set = o.NamedSet ?? throw ExcelErrors.CannotSet("HierarchizeDistinct", "CubeField");
            o.Set("HierarchizeDistinct", () => set.KeepsOrder = !value.ToBoolean());
            await o.UpdatedAsync();
        });
        t.Property("FlattenHierarchies As Boolean", o => o.NamedSet == null ? throw ExcelErrors.CannotGet("FlattenHierarchies", "CubeField") : o.Said.TryGetValue("FlattenHierarchies", out var on) ? on : true,
            (o, value) => o.Said["FlattenHierarchies"] = o.NamedSet == null ? throw ExcelErrors.CannotSet("FlattenHierarchies", "CubeField") : value.ToBoolean());
        t.Method("AutoGroup([Orientation], [Position])", async (o, a) => { await o.GroupAsync(a); return default; });
        // A set is a field no more, but is defined still (measured).
        t.Method("Delete", async (o, _) =>
        {
            if (o.NamedSet is not { } set)
                throw ExcelErrors.MethodFailed("Delete", "CubeField");
            if (set.Orientation != PivotAxis.None)
                await o.PlaceAsync(0);
            CubeFieldsObject.Waiting(o.Excel, o.Table)[set.UniqueName.ToUpperInvariant()] = true;
            return default;
        });
        t.Refused("TreeviewControl, AddMemberPropertyField, _AddMemberPropertyField", "only the cube of a server has it");
        t.Inherits(Shared);
    });

    public ModelEntry Entry => ModelFields.Of(Table.Cache)[unique] is { } entry && !(entry.Set != null && CubeFieldsObject.Waiting(Excel, OriginTable).ContainsKey(unique.ToUpperInvariant())) ? entry
        : throw ExcelErrors.Deleted();

    /// <summary>The set it is; null for a column, a hierarchy and a measure.</summary>
    PivotSet? NamedSet => Entry.Set != null ? CalculatedMembersObject.Find(Table, unique) : null;

    IDictionary<string, VbaValue> Said => Excel.KeptOf(Identity);

    /// <summary>What it is called in lists: the name of the column or measure, or one said for it, which is kept as long as the workbook is open.</summary>
    public string Caption
    {
        get => NamedSet?.Caption ?? (Said.TryGetValue("Caption", out var said) ? said.ToText() : Entry.Caption);
        set
        {
            if (NamedSet is { } set)
                Set("Caption", () => set.Caption = value);
            else
                Said["Caption"] = value;
        }
    }

    /// <summary>The field of its first level in the table, where it stands on an axis.</summary>
    PivotField? Shown => Table.Fields.FirstOrDefault(f => f.Orientation != PivotAxis.None && f.Meaning?.Entry == Entry);

    PivotDataField? Data => Table.DataFields.FirstOrDefault(d => d.SourceField.Meaning?.Entry == Entry);

    int Orientation => Data != null ? 4 : Shown?.Orientation switch { PivotAxis.Row => 1, PivotAxis.Column => 2, PivotAxis.Page => 3, _ => 0 };

    int Position => Data?.Position ?? Shown?.Position ?? 0;

    async ValueTask PlaceAsync(int orientation)
    {
        var entry = Entry;
        if (entry.Set != null && orientation == 3)
            throw ExcelErrors.CannotSet("Orientation", "CubeField");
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
                    Said.Remove(Created);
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
                        Table.AddDataField(entry.Unique, null, Said.TryGetValue("Caption", out var said) ? said.ToText() : null);
                    break;
            }
        });
        await UpdatedAsync();
    }

    /// <summary>Puts dates on the rows or the columns by years, quarters and months; both arguments are needed, and of texts nothing is done (measured).</summary>
    async ValueTask GroupAsync(VbaArguments a)
    {
        var entry = Entry;
        if (!a.Has(0) || !a.Has(1) || a[0].ToInt32() is not (1 or 2))
            throw ExcelErrors.Invalid();
        if (entry.Hierarchy is not { IsMade: false } own || own.Levels[1].Column?.Model?.Type != Model.ModelType.Date)
            return;
        var place = a[1].ToInt32();
        Do("AutoGroup", () =>
        {
            foreach (var field in Table.AddDateFields(entry.Unique, a[0].ToInt32() == 2))
                field.Position = place++;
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
        Said[name] = value.ToInt32();
    }

    /// <summary>Whether a macro made its pivot fields before the table shows it.</summary>
    public static bool IsCreated(ExcelApplication excel, PivotTable table, string unique) => excel.KeptOf((table, "cube", unique.ToUpperInvariant())).ContainsKey(Created);

    public override VbaType Type => Described;

    public override object Identity => (OriginTable, "cube", unique.ToUpperInvariant());
}

/// <summary>
/// CalculatedMembers: what a workbook adds to a cube. On the data model those are named sets of members alone; it has measures for all else, and Excel refuses others (measured: 1004). The model's
/// connection has the same ones as the pivot tables over it.
/// </summary>
sealed class CalculatedMembersObject(PivotTable table, ExcelObject? connection = null) : PivotPart(table)
{
    /// <summary>The sets of the data model that belong to its connection (measured: ModelConnection.CalculatedMembers).</summary>
    public static CalculatedMembersObject? Of(Workbook book, ExcelObject connection) =>
        book.Sheets.SelectMany(s => s.PivotTables).Concat(book.SheetlessPivotTables).FirstOrDefault(t => t.IsOnModel) is { } table ? new CalculatedMembersObject(table, connection) : null;

    public override VbaObject? Parent => connection ?? base.Parent;

    public static readonly VbaType Described = VbaType.Of<CalculatedMembersObject>("CalculatedMembers", t =>
    {
        t.Collection("CalculatedMember", o => o.Table.Sets.Count, (o, index) =>
        {
            var sets = o.Table.Sets;
            return ArgumentReading.Place(index, sets.Count, i => sets[i].UniqueName) is >= 0 and var at ? new CalculatedMemberObject(o.Table, sets[at].UniqueName, o.Connection) : throw ExcelErrors.Invalid();
        });
        t.Method("Add(Name As String, Formula, [SolveOrder], [Type], [Dynamic], [DisplayFolder], [HierarchizeDistinct]) As CalculatedMember", (o, a) => o.Add(a, a.Text(5), a.Flag(6, true)));
        t.Method("_Add(Name As String, Formula As String, [SolveOrder], [Type]) As CalculatedMember", (o, a) => o.Add(a, null, true));
        t.Method("AddCalculatedMember(Name As String, Formula, [SolveOrder], [Type], [DisplayFolder], [MeasureGroup], [ParentHierarchy], [ParentMember], [NumberFormat]) As CalculatedMember",
            (_, _) => throw ExcelErrors.Failed());
        t.Hide("_Add");
        t.Inherits(Shared);
    });

    public static PivotSet? Find(PivotTable table, string name) => table.Sets.FirstOrDefault(s => s.UniqueName.Equals(name, StringComparison.OrdinalIgnoreCase));

    VbaValue Add(VbaArguments a, string? folder, bool isDistinct)
    {
        const int set = 1;
        if (a.Whole(3, 0) != set)
            throw ExcelErrors.Failed();
        PivotSet? made = null;
        Do("Add", () => made = Table.AddSet(a[0].ToText(), ConnectionText.Joined(a[1]), null, folder, keepOrder: !isDistinct));
        CubeFieldsObject.Waiting(Excel, Table)[made!.UniqueName.ToUpperInvariant()] = true;
        return new CalculatedMemberObject(Table, made.UniqueName, connection);
    }

    ExcelObject? Connection => connection;

    public override VbaType Type => Described;

    public override object Identity => (OriginTable, nameof(CalculatedMembersObject), connection?.Identity);
}

/// <summary>CalculatedMember: a named set of members (measured: that of a data model has a formula and a folder, but no source).</summary>
sealed class CalculatedMemberObject(PivotTable table, string unique, ExcelObject? connection = null) : PivotPart(table)
{
    public override VbaObject? Parent => connection ?? base.Parent;

    public static readonly VbaType Described = VbaType.Of<CalculatedMemberObject>("CalculatedMember", t =>
    {
        t.Get("_Default As String", o => o.NamedSet.UniqueName);
        t.Default("_Default");
        t.Get("Name As String", o => o.NamedSet.UniqueName);
        t.Get("Formula As String", o => o.NamedSet.Mdx);
        t.Get("Type As XlCalculatedMemberType", _ => 1);
        t.Get("Dynamic As Boolean", _ => false);
        t.Get("DisplayFolder As String", o => o.NamedSet.Folder);
        t.Property("HierarchizeDistinct As Boolean", o => !o.NamedSet.KeepsOrder, (o, value) => o.Set("HierarchizeDistinct", () => o.NamedSet.KeepsOrder = !value.ToBoolean()));
        t.Property("FlattenHierarchies As Boolean", o => o.NamedSet.SeparatesLevels, (o, value) => o.Set("FlattenHierarchies", () => o.NamedSet.SeparatesLevels = value.ToBoolean()));
        t.Get("IsValid As Boolean", o => ModelFields.Of(o.Table.Cache)[o.NamedSet.UniqueName]?.Depth > 0);
        t.Get("SourceName As String", _ => throw ExcelErrors.CannotGet("SourceName", "CalculatedMember"));
        foreach (var name in new[] { "MeasureGroup", "ParentHierarchy", "ParentMember" })
            t.Get(name + " As String", _ => "");
        foreach (var signature in new[] { "SolveOrder As Long", "NumberFormat As XlCalcMemNumberFormatType" })
            t.Get(signature, _ => 0);
        t.Method("Delete", async (o, _) =>
        {
            o.Do("Delete", o.NamedSet.Remove);
            await o.UpdatedAsync();
            return default;
        });
        t.Inherits(Shared);
    });

    PivotSet NamedSet => CalculatedMembersObject.Find(Table, unique) ?? throw ExcelErrors.Deleted();

    public override VbaType Type => Described;

    public override object Identity => (OriginTable, nameof(CalculatedMemberObject), unique.ToUpperInvariant());
}

abstract partial class PivotPart
{
    /// <summary>What a filter above a table on the model shows: a member by its whole name, "[Sales].[Region].&amp;[East]", or all, "[Sales].[Region].[All]".</summary>
    internal string Chosen(ModelEntry entry, string type) =>
        ModelView.Read(Table, ModelFields.Of(Table.Cache)).Pages.Find(p => p.Entry == entry) is { } page ? page.Several ? entry.All : page.Page : throw ExcelErrors.CannotGet("CurrentPageName", type);

    internal async ValueTask ChooseAsync(ModelEntry entry, string name, string type)
    {
        var field = Table.PageFields.FirstOrDefault(f => f.Meaning?.Entry == entry) ?? throw ExcelErrors.CannotSet("CurrentPageName", type);
        Set("CurrentPageName", () => field.ChosenItem = string.Equals(name, entry.All, StringComparison.OrdinalIgnoreCase) ? null : name);
        await UpdatedAsync();
    }
}
