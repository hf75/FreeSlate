using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Pivot;

namespace FreeSlate.Xlsx.Vba;

/// <summary>What the engine's names for parts of pivot tables are as numbers of Excel's constants.</summary>
static class PivotChoices
{
    public static readonly Choices<PivotFunction> Functions = new((PivotFunction.Sum, -4157), (PivotFunction.Count, -4112), (PivotFunction.Average, -4106), (PivotFunction.Max, -4136), (PivotFunction.Min, -4139),
        (PivotFunction.Product, -4149), (PivotFunction.CountNumbers, -4113), (PivotFunction.StdDev, -4155), (PivotFunction.StdDevP, -4156), (PivotFunction.Var, -4164), (PivotFunction.VarP, -4165));

    /// <summary>The functions in the order PivotField.Subtotals counts them, from 2 on; 1 is the automatic subtotal.</summary>
    public static readonly PivotFunction[] Subtotals = [PivotFunction.Sum, PivotFunction.Count, PivotFunction.Average, PivotFunction.Max, PivotFunction.Min, PivotFunction.Product, PivotFunction.CountNumbers,
        PivotFunction.StdDev, PivotFunction.StdDevP, PivotFunction.Var, PivotFunction.VarP];

    public static readonly Choices<PivotForm> Forms = new((PivotForm.Compact, 0), (PivotForm.Tabular, 1), (PivotForm.Outline, 2));

    public static readonly Choices<PivotShowAs> Shows = new((PivotShowAs.Normal, -4143), (PivotShowAs.Difference, 2), (PivotShowAs.Percent, 3), (PivotShowAs.PercentDifference, 4), (PivotShowAs.RunningTotal, 5),
        (PivotShowAs.PercentOfRow, 6), (PivotShowAs.PercentOfColumn, 7), (PivotShowAs.PercentOfTotal, 8), (PivotShowAs.Index, 9), (PivotShowAs.PercentOfParentRow, 10), (PivotShowAs.PercentOfParentColumn, 11),
        (PivotShowAs.PercentOfParent, 12), (PivotShowAs.PercentOfRunningTotal, 13), (PivotShowAs.RankAscending, 14), (PivotShowAs.RankDescending, 15));

    public static readonly Choices<PivotSortOrder> Orders = new((PivotSortOrder.Manual, -4135), (PivotSortOrder.Ascending, 1), (PivotSortOrder.Descending, 2));

    /// <summary>The filters by numbers of XlPivotFilterType: the first and last filters, those of values, of labels, of dates, then the periods.</summary>
    static readonly string[] Types =
    [
        "", "count", "count", "percent", "percent", "sum", "sum",
        "valueEqual", "valueNotEqual", "valueGreaterThan", "valueGreaterThanOrEqual", "valueLessThan", "valueLessThanOrEqual", "valueBetween", "valueNotBetween",
        "captionEqual", "captionNotEqual", "captionBeginsWith", "captionNotBeginsWith", "captionEndsWith", "captionNotEndsWith", "captionContains", "captionNotContains",
        "captionGreaterThan", "captionGreaterThanOrEqual", "captionLessThan", "captionLessThanOrEqual", "captionBetween", "captionNotBetween",
        "dateEqual", "dateNotEqual", "dateOlderThan", "dateOlderThanOrEqual", "dateNewerThan", "dateNewerThanOrEqual", "dateBetween", "dateNotBetween",
        "tomorrow", "today", "yesterday", "nextWeek", "thisWeek", "lastWeek", "nextMonth", "thisMonth", "lastMonth", "nextQuarter", "thisQuarter", "lastQuarter", "nextYear", "thisYear", "lastYear", "yearToDate",
        "Q1", "Q2", "Q3", "Q4", "M1", "M2", "M3", "M4", "M5", "M6", "M7", "M8", "M9", "M10", "M11", "M12",
    ];

    static readonly DynamicFilter[] Periods =
    [
        DynamicFilter.Tomorrow, DynamicFilter.Today, DynamicFilter.Yesterday, DynamicFilter.NextWeek, DynamicFilter.ThisWeek, DynamicFilter.LastWeek, DynamicFilter.NextMonth, DynamicFilter.ThisMonth, DynamicFilter.LastMonth,
        DynamicFilter.NextQuarter, DynamicFilter.ThisQuarter, DynamicFilter.LastQuarter, DynamicFilter.NextYear, DynamicFilter.ThisYear, DynamicFilter.LastYear, DynamicFilter.YearToDate,
        DynamicFilter.Quarter1, DynamicFilter.Quarter2, DynamicFilter.Quarter3, DynamicFilter.Quarter4, DynamicFilter.January, DynamicFilter.February, DynamicFilter.March, DynamicFilter.April, DynamicFilter.May,
        DynamicFilter.June, DynamicFilter.July, DynamicFilter.August, DynamicFilter.September, DynamicFilter.October, DynamicFilter.November, DynamicFilter.December,
    ];

    /// <summary>The number of a filter's kind; 0 for one Excel has none for.</summary>
    public static int TypeOf(PivotFilter filter)
    {
        var at = Array.FindIndex(Types, 1, t => string.Equals(t, filter.Type, StringComparison.OrdinalIgnoreCase));
        return at < 0 ? 0 : at is 1 or 3 or 5 && filter.Bottom ? at + 1 : at;
    }

    /// <summary>Gives a field a filter by its number, as PivotFilters.Add takes it.</summary>
    /// <exception cref="ArgumentException">There is no such filter, or something it needs is missing.</exception>
    public static void Filter(PivotField field, int type, PivotDataField? data, VbaValue first, VbaValue second, Culture culture)
    {
        PivotDataField Data() => data ?? throw new ArgumentException("a data field is missing");
        double Number(VbaValue value) => value.IsMissing ? throw new ArgumentException("a value is missing") : value.ToDouble();
        // A label may be given as a number or a date, too.
        string Label(VbaValue value) => value.IsMissing ? throw new ArgumentException("a label is missing") : value.ToText();
        DateTime Date(VbaValue value) => value.IsMissing ? throw new ArgumentException("a date is missing") : VbaDates.ToDateTime(VbaRegion.Current.ToDate(value));
        switch (type)
        {
            case >= 1 and <= 6:
                field.FilterTop(Data(), Number(first), type switch { 1 or 2 => PivotTopFilter.Items, 3 or 4 => PivotTopFilter.Percent, _ => PivotTopFilter.Sum }, type % 2 == 0);
                break;
            case >= 7 and <= 14:
                field.FilterValues(Data(), (PivotValueFilter)(type - 7), Number(first), type >= 13 ? Number(second) : null);
                break;
            case >= 15 and <= 28:
                field.FilterLabels((PivotLabelFilter)(type - 15), Label(first), type >= 27 ? Label(second) : null);
                break;
            case >= 29 and <= 36:
                field.FilterDates((PivotDateFilter)(type - 29), Date(first), type >= 35 ? Date(second) : null);
                break;
            case >= 37 and <= 68:
                field.FilterDates(Periods[type - 37]);
                break;
            default:
                throw new ArgumentException("no such filter");
        }
    }

    /// <summary>The version a table or a cache was made by, as XlPivotTableVersionList counts them.</summary>
    public static int Version(XElement root, string attribute) => int.TryParse((string?)root.Attribute(attribute), NumberStyles.None, CultureInfo.InvariantCulture, out var version) ? version : 0;
}
