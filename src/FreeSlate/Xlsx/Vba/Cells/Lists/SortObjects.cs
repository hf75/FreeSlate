using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>A sort macros fill with keys and carry out: of a sheet's cells, of a filter, of a table.</summary>
sealed class SortObject(SortPlan plan) : SheetPart(plan.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<SortObject>("Sort", t =>
    {
        t.Get("Rng As Range", o => o.Plan.Range ?? throw ExcelErrors.Failed());
        t.Property("Header As XlYesNoGuess", o => o.Plan.Header, (o, value) =>
        {
            // The first row of a filter and of a table holds headers, whatever a macro says.
            if (value.ToInt32() is not (>= 0 and <= 2) || !o.Plan.IsFree && value.ToInt32() != 1)
                throw ExcelErrors.Invalid();
            o.Plan.Header = value.ToInt32();
        });
        t.Property("MatchCase As Boolean", o => o.Plan.MatchCase, (o, value) => o.Plan.MatchCase = value.ToBoolean());
        t.Property("Orientation As XlSortOrientation", o => o.Plan.Orientation, (o, value) =>
        {
            if (value.ToInt32() is not (1 or 2) || !o.Plan.IsFree && value.ToInt32() != 1)
                throw ExcelErrors.Invalid();
            o.Plan.Orientation = value.ToInt32();
        });
        t.Property("SortMethod As XlSortMethod", o => o.Plan.Method, (o, value) => o.Plan.Method = value.ToInt32() is 1 or 2 ? value.ToInt32() : throw ExcelErrors.Invalid());
        t.Get("SortFields As SortFields", o => new SortFieldsObject(o.Plan));
        t.Method("SetRange(Rng As Range)", (o, a) =>
        {
            if (!o.Plan.IsFree)
                throw ExcelErrors.Failed();
            var cells = a.Range(0);
            o.Plan.Range = cells.HasSeveral ? throw ExcelErrors.Invalid() : new RangeObject(cells.Sheet, cells.Area);
        });
        t.Method("Apply", (o, _) => o.Plan.Apply() ? o.Excel.Affected(o.Book) : ValueTask.CompletedTask);
        t.Inherits(Shared);
    });

    SortPlan Plan => plan;

    public override VbaType Type => Described;

    public override object Identity => plan;

    public override VbaObject? Parent => plan.Parent;
}

/// <summary>The keys of a sort, the first the most important.</summary>
sealed class SortFieldsObject(SortPlan plan) : SheetPart(plan.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<SortFieldsObject>("SortFields", t =>
    {
        t.Collection("SortField", o => o.Plan.Keys.Count, (o, index) => index.ToInt32() is var number && number < 1 ? throw ExcelErrors.Failed()
            : number > o.Plan.Keys.Count ? throw ExcelErrors.OutOfRange() : new SortFieldObject(o.Plan, o.Plan.Keys[number - 1]));
        t.Method("Add(Key As Range, [SortOn], [Order], [CustomOrder], [DataOption]) As SortField", (o, a) => o.Add(a));
        t.Method("Add2(Key As Range, [SortOn], [Order], [CustomOrder], [DataOption], [SubField]) As SortField", (o, a) => o.Add(a));
        t.Method("Clear", o => o.Plan.Clear());
        t.Inherits(Shared);
    });

    SortPlan Plan => plan;

    SortFieldObject Add(VbaArguments a)
    {
        var cells = a.Range(0);
        var key = new SortKey(new RangeObject(cells.Sheet, cells.Area));
        if (!SortFieldObject.Kinds.TryGet(a.Whole(1, 0), out var on) || a.Whole(2, 1) is not (1 or 2) || a.Whole(4, 0) is not (0 or 1))
            throw ExcelErrors.MethodFailed(a.Count > 5 ? "Add2" : "Add", "SortFields");
        (key.On, key.Descending, key.TextAsNumbers) = (on, a.Whole(2, 1) == 2, a.Whole(4, 0) == 1);
        if (a.Has(3))
            key.Order = SortFieldObject.OrderOf(Book, a[3]) ?? throw ExcelErrors.MethodFailed("Add", "SortFields");
        if (a.Has(5))
            key.SubField = a[5];
        if (plan.Keys.Count >= Sorting.Sorter.MostKeys)
            throw ExcelErrors.MethodFailed("Add", "SortFields");
        plan.Keys.Add(key);
        return new SortFieldObject(plan, key);
    }

    public override VbaType Type => Described;

    public override VbaObject? Parent => new SortObject(plan);
}

/// <summary>A key of a sort.</summary>
sealed class SortFieldObject(SortPlan plan, SortKey key) : SheetPart(plan.Sheet)
{
    internal static readonly Choices<SortOn> Kinds = new((Xlsx.SortOn.Values, 0), (Xlsx.SortOn.CellColor, 1), (Xlsx.SortOn.FontColor, 2), (Xlsx.SortOn.Icon, 3));

    public static readonly VbaType Described = VbaType.Of<SortFieldObject>("SortField", t =>
    {
        t.Get("Key As Range", o => new RangeObject(o.Key.Cells.Sheet, o.Key.Cells.Area));
        t.Property("SortOn As XlSortOn", o => Kinds.Of(o.Key.On), (o, value) => o.Key.On = Kinds.TryGet(value, out var on) ? on : throw ExcelErrors.Invalid());
        t.Property("Order As XlSortOrder", o => o.Key.Descending ? 2 : 1, (o, value) => o.Key.Descending = value.ToInt32() switch { 1 => false, 2 => true, _ => throw ExcelErrors.Invalid() });
        t.Property("DataOption As XlSortDataOption", o => o.Key.TextAsNumbers ? 1 : 0, (o, value) => o.Key.TextAsNumbers = value.ToInt32() switch { 0 => false, 1 => true, _ => throw ExcelErrors.Invalid() });
        t.Property("CustomOrder", o => o.Key.Order.IsEmpty ? "" : o.Key.Order, (o, value) => o.Key.Order = OrderOf(o.Book, value) ?? throw ExcelErrors.Invalid());
        t.Property("SubField", o => o.Key.SubField, (o, value) => o.Key.SubField = value);
        t.Property("Priority As Long", o => o.Plan.Keys.IndexOf(o.Key) + 1, (o, value) =>
        {
            var (keys, one, place) = (o.Plan.Keys, o.Key, value.ToInt32() - 1);
            if (place < 0 || place >= keys.Count)
                throw ExcelErrors.Invalid();
            keys.Remove(one);
            keys.Insert(place, one);
        });
        t.Get("SortOnValue As Object", o =>
        {
            var (one, book) = (o.Key, o.Book);
            var look = new ChangeLook(book, o, () => one.Look, wanted => one.Look = wanted);
            return one.On switch
            {
                Xlsx.SortOn.CellColor => new InteriorObject(look),
                Xlsx.SortOn.FontColor => new FontObject(look),
                Xlsx.SortOn.Icon => one.Icon is { } icon ? new IconObject(o.Origin, icon.Set, icon.Number) : VbaValue.Nothing,
                _ => throw ExcelErrors.CannotGet("SortOnValue", "SortField"),
            };
        });
        t.Method("SetIcon(Icon As Icon)", (o, a) => o.Key.Icon = a.Object<IconObject>(0) is { } icon ? (icon.Set, icon.Number) : throw ExcelErrors.Mismatch());
        t.Method("ModifyKey(Key As Range)", (o, a) =>
        {
            var cells = a.Range(0);
            o.Key.Cells = new RangeObject(cells.Sheet, cells.Area);
        });
        t.Method("Delete", o => o.Plan.Keys.Remove(o.Key));
        t.Inherits(Shared);
    });

    /// <summary>An order of its own as macros give it: words with commas between them, or the number of a list the application knows; null for what is neither.</summary>
    internal static VbaValue? OrderOf(Workbook book, VbaValue value)
    {
        if (value.IsArray)
            throw ExcelErrors.Mismatch();
        if (value.IsEmpty || value.IsText)
            return value.IsEmpty || value.ToText().Length == 0 ? default(VbaValue) : (VbaValue)value.ToText();
        var number = value.ToInt32();
        return number == 0 ? default(VbaValue) : SortPlan.List(book, number) == null ? (VbaValue?)null : number;
    }

    SortPlan Plan => plan;

    /// <exception cref="VbaException">Error 424: the key was taken away.</exception>
    SortKey Key => plan.Keys.Contains(key) ? key : throw ExcelErrors.Deleted();

    public override VbaType Type => Described;

    public override object Identity => key;

    public override VbaObject? Parent => new SortFieldsObject(plan);
}
