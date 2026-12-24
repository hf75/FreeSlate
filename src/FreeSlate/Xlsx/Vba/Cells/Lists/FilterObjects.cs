using System.Globalization;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Sorting;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Vba;

/// <summary>The filter of a sheet or of a table.</summary>
sealed class AutoFilterObject(Worksheet sheet, Table? table) : SheetPart(sheet)
{
    public static readonly VbaType Described = VbaType.Of<AutoFilterObject>("AutoFilter", t =>
    {
        t.Get("Range As Range", o => new RangeObject(o.Sheet, o.Area));
        t.Get("Filters As Filters", o => new FiltersObject(o));
        t.Get("FilterMode As Boolean", o => o.Filters);
        t.Get("Sort As Sort", o => new SortObject(o.Sort));
        t.Get("_Sort As Sort", o => new SortObject(o.Sort));
        t.Hide("_Sort");
        t.Method("ApplyFilter", (o, _) =>
        {
            o.Excel.Settle(o.Book);
            if (o.table is { } of)
                of.ApplyFilter();
            else
                o.Sheet.ApplyFilter();
            return o.Excel.Affected(o.Book);
        });
        // Where nothing filters nothing happens, other than with Worksheet.ShowAllData.
        t.Method("ShowAllData", (o, _) =>
        {
            if (!o.Filters)
                return ValueTask.CompletedTask;
            if (o.table is { } of)
                of.ShowAllData();
            else
                o.Sheet.ShowAllData();
            return o.Excel.Affected(o.Book);
        });
        t.Inherits(Shared);
    });

    readonly Table? table = table;

    /// <summary>The headers and the rows filtered.</summary>
    /// <exception cref="VbaException">Error 424: the filter was turned off.</exception>
    public RangeRef Area => (table is { } of ? of.AutoFilterRange : Sheet.AutoFilterRange) ?? throw ExcelErrors.Deleted();

    /// <summary>Whether a column keeps some rows alone.</summary>
    bool Filters => Enumerable.Range(1, Area.Columns).Any(n => Of(n) != null);

    SortPlan Sort => table is { } of ? Excel.SortOf(of) : Excel.FilterSortOf(Sheet);

    /// <summary>What a column keeps, by its number from 1; null for one that keeps all.</summary>
    public ColumnFilter? Of(int field) => table is { } of ? of.FilterOf(field) : Sheet.FilterOf(field);

    public override VbaType Type => Described;

    public override object Identity => (OriginSheet, table);

    public override VbaObject? Parent => table is { } of ? new ListObjectObject(of) : Excel.ObjectOf(Sheet);
}

/// <summary>The columns of a filter.</summary>
sealed class FiltersObject(AutoFilterObject filter) : SheetPart(filter.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<FiltersObject>("Filters", t =>
    {
        t.Collection("Filter", o => o.Of.Area.Columns, (o, index) => index.ToInt32() is >= 1 and var field && field <= o.Of.Area.Columns ? new FilterObject(o.Of, field) : throw ExcelErrors.OutOfRange());
        t.Inherits(Shared);
    });

    AutoFilterObject Of => filter;

    public override VbaType Type => Described;

    public override VbaObject? Parent => filter;
}

/// <summary>What a column of a filter keeps, in the terms of Range.AutoFilter. Numbers in criteria read in the user's language, though they are given in the American one (measured).</summary>
sealed class FilterObject(AutoFilterObject filter, int number) : SheetPart(filter.Sheet)
{
    // The numbers of XlAutoFilterOperator.
    internal const int And = 1, Or = 2, Top = 3, Bottom = 4, TopPercent = 5, BottomPercent = 6, Values = 7, CellColor = 8, FontColor = 9, Icon = 10, Dynamic = 11, NoFill = 12, AutomaticFontColor = 13, NoIcon = 14;

    public static readonly VbaType Described = VbaType.Of<FilterObject>("Filter", t =>
    {
        t.Get("On As Boolean", o => o.Given != null);
        t.Get("Criteria1", o => o.First ?? throw ExcelErrors.Failed());
        t.Get("Criteria2", o => o.Criteria is [_, var second] ? second : throw ExcelErrors.Failed());
        t.Property("Operator As XlAutoFilterOperator", o => o.Operator, (_, _) => throw ExcelErrors.CannotSet("Operator", "Filter"));
        t.Get("_Operator As XlAutoFilterOperator", o => o.Operator);
        t.Hide("_Operator");
        t.Get("Count As Long", o => o.Given is null or { Dates.Count: > 0 } ? throw ExcelErrors.Failed() : o.Criteria?.Count ?? 1);
        t.Inherits(Shared);
    });

    ColumnFilter? Given => filter.Of(number);

    int Operator => Given switch
    {
        null => throw ExcelErrors.Failed(),
        { Kind: ColumnFilterKind.Values, Dates.Count: > 0 } => 0,
        { Kind: ColumnFilterKind.Values } => Criteria!.Count switch { 0 or 1 => 0, 2 => Or, _ => Values },
        { Kind: ColumnFilterKind.Criteria } criteria => criteria.Criteria2 == null ? 0 : criteria.Or ? Or : And,
        { Kind: ColumnFilterKind.Top } top => (top.Bottom ? Bottom : Top) + (top.Percent ? 2 : 0),
        { Kind: ColumnFilterKind.CellColor } color => color.Color == null ? NoFill : CellColor,
        { Kind: ColumnFilterKind.FontColor } color => color.Color == null ? AutomaticFontColor : FontColor,
        { Kind: ColumnFilterKind.Icon } icon => icon.IconSet == null ? NoIcon : Icon,
        _ => Dynamic,
    };

    /// <summary>The criteria that are texts: one, two, or as many values as are kept; null where the column keeps something else.</summary>
    IReadOnlyList<VbaValue>? Criteria => Given switch
    {
        { Kind: ColumnFilterKind.Values, Dates.Count: 0 } kept => [.. kept.Values.Select(v => (VbaValue)("=" + v)), .. kept.Blanks ? ["="] : Array.Empty<VbaValue>()],
        { Kind: ColumnFilterKind.Criteria, Criteria1: { } first, Criteria2: var second } => second == null ? [Local(first)] : [Local(first), Local(second)],
        { Kind: ColumnFilterKind.Top, Edge: { } edge, Bottom: var bottom } => [(bottom ? "<=" : ">=") + Book.Culture.General(edge, 21)],
        _ => null,
    };

    VbaValue? First => Given switch
    {
        { Kind: ColumnFilterKind.Dynamic } kept => (int)kept.Dynamic + 1,
        { Kind: ColumnFilterKind.CellColor } kept => new InteriorObject(new ChangeLook(Book, this, () => new FormatChange { Fill = kept.Color is { } rgb ? CellFill.Solid(StyleColor.FromRgb(rgb)) : CellFill.None }, _ => { })),
        { Kind: ColumnFilterKind.FontColor } kept => kept.Color is { } rgb ? (int)((rgb & 0xFF) << 16 | rgb & 0xFF00 | rgb >> 16 & 0xFF) : 0,
        { Kind: ColumnFilterKind.Icon } kept => kept.IconSet is { } set ? new IconObject(Book, set, kept.Icon) : VbaValue.Empty,
        _ => Criteria switch { null or { Count: 0 } => (VbaValue?)null, { Count: <= 2 } few => few[0], var many => CellValues.List(many) },
    };

    /// <summary>A condition with its number as the user writes it.</summary>
    VbaValue Local(string condition)
    {
        var value = condition.AsSpan().TrimStart("<>=");
        return value.Length > 0 && double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var number)
            ? string.Concat(condition.AsSpan(0, condition.Length - value.Length), Book.Culture.General(number, 21)) : condition;
    }

    public override VbaType Type => Described;

    public override object Identity => (filter.Identity, number);

    public override VbaObject? Parent => filter;
}
