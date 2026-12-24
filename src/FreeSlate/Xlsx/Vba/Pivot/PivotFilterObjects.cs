using System.Globalization;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Pivot;

namespace FreeSlate.Xlsx.Vba;

/// <summary>PivotFilters: the filters of a field by its labels, dates or values, or those of all fields of a table.</summary>
sealed class PivotFiltersObject(PivotTable table, PivotField? on) : PivotPart(table)
{
    public static readonly VbaType Described = VbaType.Of<PivotFiltersObject>("PivotFilters", t =>
    {
        t.Collection("PivotFilter", o => o.List.Count, (o, index) =>
            ArgumentReading.Place(index, o.List.Count) is >= 0 and var place ? new PivotFilterObject(o.List[place].Field, o.List[place].Place) : throw ExcelErrors.CannotGet("Item", "PivotFilters"));
        t.Method("Add2(Type As XlPivotFilterType, [DataField], [Value1], [Value2], [Order], [Name], [Description], [MemberPropertyField], [WholeDayFilter]) As PivotFilter", async (o, a) => await o.AddAsync("Add2", a));
        t.Method("Add(Type As XlPivotFilterType, [DataField], [Value1], [Value2], [Order], [Name], [Description], [MemberPropertyField]) As PivotFilter", async (o, a) => await o.AddAsync("Add", a));
        t.Hide("Add");
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override object Identity => (OriginTable, on?.Index ?? -1, nameof(PivotFiltersObject));

    public override VbaObject? Parent => on != null ? new PivotFieldObject(on) : base.Parent;

    List<(PivotField Field, int Place)> List => [.. (on != null ? new[] { on } : Table.Fields).SelectMany(f => f.Filters.Select((_, i) => (f, i)))];

    /// <summary>From this number of XlPivotFilterType on they are of labels and dates (xlCaptionEquals); those before are of values.</summary>
    const int FirstOfLabels = 15;

    async ValueTask<VbaValue> AddAsync(string method, VbaArguments a)
    {
        var own = on ?? throw ExcelErrors.MethodFailed(method, "PivotFilters");
        // A second filter of labels takes the place of the first only where that one was cleared (measured).
        if (a[0].ToInt32() >= FirstOfLabels && own.Filters.Any(f => PivotChoices.TypeOf(f) >= FirstOfLabels))
            throw ExcelErrors.MethodFailed(method, "PivotFilters");
        var data = a[1].AsObject is PivotFieldObject given ? given.Data : null;
        Do(method, () => PivotChoices.Filter(own, a[0].ToInt32(), data, a[2], a[3], Book.Culture));
        await UpdatedAsync();
        // The last one of its kind is the one just added.
        var kind = a[0].ToInt32();
        for (var i = own.Filters.Count - 1; i >= 0; i--)
        {
            if (PivotChoices.TypeOf(own.Filters[i]) == kind)
                return new PivotFilterObject(own, i);
        }
        return new PivotFilterObject(own, 0);
    }
}

/// <summary>A filter of a field by its labels, dates or values.</summary>
sealed class PivotFilterObject(PivotField on, int place) : PivotPart(on.Table)
{
    public static readonly VbaType Described = VbaType.Of<PivotFilterObject>("PivotFilter", t =>
    {
        t.Get("FilterType As XlPivotFilterType", o => PivotChoices.TypeOf(o.Filter));
        t.Get("PivotField As PivotField", o => new PivotFieldObject(o.Field));
        t.Get("DataField As PivotField", o => o.Filter.DataField is { } data ? new PivotFieldObject(data) : throw ExcelErrors.CannotGet("DataField", "PivotFilter"));
        t.Get("Value1", o => o.Told(o.Filter.First, "Value1"));
        t.Get("Value2", o => o.Filter.Second == null ? default : o.Told(o.Filter.Second, "Value2"));
        t.Get("Active As Boolean", o => true);
        // Where a field has one filter at most its order says nothing: -1 (measured).
        t.Property("Order As Long", o => o.Table.AllowMultipleFilters ? o.Place + 1 : -1, (_, _) => throw ExcelErrors.NotDone("the order of filters"));
        t.Get("Name As String", o => "");
        t.Get("Description As String", o => "");
        t.Get("IsMemberPropertyFilter As Boolean", _ => false);
        t.Kept("WholeDayFilter As Boolean", true);
        t.Method("Delete", async (o, _) =>
        {
            var own = o.Field;
            var isOfValues = o.Filter.DataField != null;
            o.Do("Delete", isOfValues ? own.ClearValueFilters : own.ClearLabelFilters);
            await o.UpdatedAsync();
            return default;
        });
        t.Refused("DataCubeField, MemberPropertyField", "only a field of a cube has it");
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override object Identity => (OriginTable, on.Index, place, nameof(PivotFilterObject));

    public override VbaObject? Parent => new PivotFieldObject(Field);

    int Place => place;

    PivotField Field
    {
        get
        {
            _ = Table;
            return on;
        }
    }

    PivotFilter Filter => Field.Filters is var all && place < all.Count ? all[place] : throw ExcelErrors.Deleted();

    /// <summary>What a filter compares with: a number, a date where it is one of dates, or a text.</summary>
    VbaValue Told(string? value, string property)
    {
        if (value == null)
            throw ExcelErrors.CannotGet(property, "PivotFilter");
        var kind = PivotChoices.TypeOf(Filter);
        if (double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) && kind is < 15 or >= 29)
            return kind is >= 29 and <= 36 ? VbaValue.Date(number) : number;
        return value;
    }
}
