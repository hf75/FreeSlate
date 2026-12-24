using System.Xml.Linq;
using FreeSlate.Xlsx.Sorting;

namespace FreeSlate.Xlsx.Pivot;

/// <summary>What a filter asks of the labels of a pivot field's items.</summary>
public enum PivotLabelFilter
{
    Equal, NotEqual, BeginsWith, NotBeginsWith, EndsWith, NotEndsWith, Contains, NotContains,
    GreaterThan, GreaterThanOrEqual, LessThan, LessThanOrEqual, Between, NotBetween,
}

/// <summary>What a filter asks of the values a pivot field's items have in a data field.</summary>
public enum PivotValueFilter
{
    Equal, NotEqual, GreaterThan, GreaterThanOrEqual, LessThan, LessThanOrEqual, Between, NotBetween,
}

/// <summary>What a filter asks of a pivot field's dates.</summary>
public enum PivotDateFilter
{
    Equal, NotEqual, Before, BeforeOrEqual, After, AfterOrEqual, Between, NotBetween,
}

/// <summary>By what the first or last items of a pivot field are chosen.</summary>
public enum PivotTopFilter
{
    /// <summary>So many items.</summary>
    Items,

    /// <summary>As many items as make up a share of the total, in percent.</summary>
    Percent,

    /// <summary>As many items as add up to a sum.</summary>
    Sum,
}

/// <summary>A filter of a pivot field, as the table keeps it.</summary>
/// <param name="Type">What it asks, as files name it: captionContains, valueGreaterThan, dateBetween, count, percent, sum, thisYear, Q1.</param>
/// <param name="First">The text, number or date it compares with, dates as numbers; null for none.</param>
/// <param name="Second">The upper bound of "between".</param>
/// <param name="DataField">The data field whose values it asks; null for labels and dates.</param>
/// <param name="Bottom">Whether it takes the last items rather than the first ones.</param>
public sealed record PivotFilter(string Type, string? First, string? Second, PivotDataField? DataField, bool Bottom);

// Filters by labels, dates and values (measured: p112 to p115, p142 to p146, p156 to p161).
public sealed partial class PivotField
{
    /// <summary>The field's filters by labels, dates and values.</summary>
    public IReadOnlyList<PivotFilter> Filters
    {
        get
        {
            var index = Index;
            return Table.Definition.Filters.Where(f => f.Field == index).Select(f =>
            {
                var top = f.Criteria?.Name.LocalName == "top10" ? f.Criteria : null;
                var values = f.Criteria?.Elements().Select(e => PivotMarkup.Decode((string?)e.Attribute("val"))).ToList() ?? [];
                return new PivotFilter(f.Type, f.Text1 ?? (top != null ? (string?)top.Attribute("val") : values.ElementAtOrDefault(0)), f.Text2 ?? values.ElementAtOrDefault(1),
                    f.OfValues && Table.DataOf(f) is >= 0 and var data && data < Table.Definition.DataFields.Count ? new PivotDataField(Table, data) : null, top != null && !PivotMarkup.Flag(top, "top", true));
            }).ToList();
        }
    }

    /// <summary>
    /// Shows the items whose labels a condition holds for: "*" and "?" in a text stand for any letters, letters in either
    /// case are alike, a number compares with numbers. It takes the place of the field's other filters of labels and dates;
    /// one of its values stays beside it.
    /// </summary>
    public void FilterLabels(PivotLabelFilter filter, string value, string? second = null)
    {
        ArgumentNullException.ThrowIfNull(value);
        var between = filter is PivotLabelFilter.Between or PivotLabelFilter.NotBetween;
        if (between && second == null)
            throw new ArgumentException("The filter needs a second value.", nameof(second));
        var (name, conditions) = filter switch
        {
            PivotLabelFilter.Equal => ("captionEqual", ((string?, string)[])[(null, value)]),
            PivotLabelFilter.NotEqual => ("captionNotEqual", [("notEqual", value)]),
            PivotLabelFilter.BeginsWith => ("captionBeginsWith", [(null, value + "*")]),
            PivotLabelFilter.NotBeginsWith => ("captionNotBeginsWith", [("notEqual", value + "*")]),
            PivotLabelFilter.EndsWith => ("captionEndsWith", [(null, "*" + value)]),
            PivotLabelFilter.NotEndsWith => ("captionNotEndsWith", [("notEqual", "*" + value)]),
            PivotLabelFilter.Contains => ("captionContains", [(null, "*" + value + "*")]),
            PivotLabelFilter.NotContains => ("captionNotContains", [("notEqual", "*" + value + "*")]),
            _ => (Named("caption", Compared((int)filter - (int)PivotLabelFilter.GreaterThan + (int)PivotValueFilter.GreaterThan)), Conditions((int)filter - (int)PivotLabelFilter.GreaterThan + (int)PivotValueFilter.GreaterThan, value, second)),
        };
        // An exact text is written as a list of one, as a sheet's filter has it.
        var criteria = filter == PivotLabelFilter.Equal && value.AsSpan().IndexOfAny('*', '?') < 0
            ? new XElement(Main + "filters", new XElement(Main + "filter", new XAttribute("val", PivotMarkup.Encode(value))))
            : Custom(conditions);
        Add(name, criteria, -1, value, between ? second : null);
    }

    /// <summary>Shows the items whose values in a data field a condition holds for, within each item of the fields outside.</summary>
    public void FilterValues(PivotDataField data, PivotValueFilter filter, double value, double? second = null)
    {
        ArgumentNullException.ThrowIfNull(data);
        if (filter is PivotValueFilter.Between or PivotValueFilter.NotBetween && second == null)
            throw new ArgumentException("The filter needs a second value.", nameof(second));
        Add(Named("value", Compared((int)filter)), Custom(Conditions((int)filter, PivotMarkup.Text(value), second is { } s ? PivotMarkup.Text(s) : null)), data.Index);
    }

    /// <summary>Shows the items with the highest values in a data field, or the lowest: so many of them, or as many as make up a share or a sum.</summary>
    /// <param name="data">The data field whose values count.</param>
    /// <param name="amount">The number of items, the percentage or the sum.</param>
    /// <param name="by">What the amount is.</param>
    /// <param name="bottom">Whether the items with the lowest values are shown.</param>
    public void FilterTop(PivotDataField data, double amount, PivotTopFilter by = PivotTopFilter.Items, bool bottom = false)
    {
        ArgumentNullException.ThrowIfNull(data);
        if (by == PivotTopFilter.Items && (amount < 1 || amount != Math.Floor(amount)) || by == PivotTopFilter.Percent && amount is < 0 or > 100 || !double.IsFinite(amount))
            throw new ArgumentOutOfRangeException(nameof(amount), amount, "The filter takes a whole number of items, or a percentage.");
        var top = new XElement(Main + "top10");
        if (bottom)
            top.SetAttributeValue("top", "0");
        if (by == PivotTopFilter.Percent)
            top.SetAttributeValue("percent", "1");
        top.SetAttributeValue("val", PivotMarkup.Text(amount));
        top.SetAttributeValue("filterVal", PivotMarkup.Text(amount));
        Add(by switch { PivotTopFilter.Items => "count", PivotTopFilter.Percent => "percent", _ => "sum" }, top, data.Index);
    }

    /// <summary>Shows the dates a condition holds for.</summary>
    public void FilterDates(PivotDateFilter filter, DateTime value, DateTime? second = null)
    {
        if (filter is PivotDateFilter.Between or PivotDateFilter.NotBetween && second == null)
            throw new ArgumentException("The filter needs a second value.", nameof(second));
        string Serial(DateTime date) => PivotMarkup.Text(DateSerial.FromDateTime(date, Table.Workbook.Date1904));
        // The conditions of values under other names: before is less than.
        var condition = filter switch
        {
            PivotDateFilter.Before => PivotValueFilter.LessThan,
            PivotDateFilter.BeforeOrEqual => PivotValueFilter.LessThanOrEqual,
            PivotDateFilter.After => PivotValueFilter.GreaterThan,
            PivotDateFilter.AfterOrEqual => PivotValueFilter.GreaterThanOrEqual,
            _ => (PivotValueFilter)(int)filter,
        };
        var name = filter switch
        {
            PivotDateFilter.Before => "dateOlderThan",
            PivotDateFilter.BeforeOrEqual => "dateOlderThanOrEqual",
            PivotDateFilter.After => "dateNewerThan",
            PivotDateFilter.AfterOrEqual => "dateNewerThanOrEqual",
            _ => Named("date", Compared((int)condition)),
        };
        Add(name, Custom(Conditions((int)condition, Serial(value), second is { } s ? Serial(s) : null)), -1);
    }

    /// <summary>Shows the dates of a period: of this week, last month, a quarter of any year.</summary>
    public void FilterDates(DynamicFilter period)
    {
        if (period is DynamicFilter.AboveAverage or DynamicFilter.BelowAverage)
            throw new ArgumentException("The filter is one of numbers.", nameof(period));
        var name = FilterColumns.DynamicName(period);
        Add(name, new XElement(Main + "dynamicFilter", new XAttribute("type", name)), -1);
    }

    XNamespace Main => Table.Main;

    static string Named(string what, string condition) => what + char.ToUpperInvariant(condition[0]) + condition[1..];

    static string Compared(int condition) => (PivotValueFilter)condition switch
    {
        PivotValueFilter.Equal => "equal",
        PivotValueFilter.NotEqual => "notEqual",
        PivotValueFilter.GreaterThan => "greaterThan",
        PivotValueFilter.GreaterThanOrEqual => "greaterThanOrEqual",
        PivotValueFilter.LessThan => "lessThan",
        PivotValueFilter.LessThanOrEqual => "lessThanOrEqual",
        PivotValueFilter.Between => "between",
        _ => "notBetween",
    };

    /// <summary>The conditions of a comparison: its operator, or the two bounds of "between".</summary>
    static (string? Operator, string Value)[] Conditions(int condition, string value, string? second) => (PivotValueFilter)condition switch
    {
        PivotValueFilter.Equal => [(null, value)],
        PivotValueFilter.Between => [("greaterThanOrEqual", value), ("lessThanOrEqual", second!)],
        PivotValueFilter.NotBetween => [("lessThan", value), ("greaterThan", second!)],
        _ => [(Compared(condition), value)],
    };

    XElement Custom((string? Operator, string Value)[] conditions)
    {
        var custom = new XElement(Main + "customFilters");
        if (conditions is [("greaterThanOrEqual", _), ("lessThanOrEqual", _)])
            custom.SetAttributeValue("and", "1");
        foreach (var (op, value) in conditions)
        {
            var element = new XElement(Main + "customFilter");
            if (op != null)
                element.SetAttributeValue("operator", op);
            element.SetAttributeValue("val", PivotMarkup.Encode(value));
            custom.Add(element);
        }
        return custom;
    }

    void Add(string type, XElement criteria, int data, string? first = null, string? second = null)
    {
        if (IsValues || Orientation is not (PivotAxis.Row or PivotAxis.Column))
            throw new InvalidOperationException("Labels and values are filtered in fields on the rows and the columns.");
        Change(field =>
        {
            var root = Table.Root;
            // One filter of the labels and one of the values for each field. Excel's object model keeps both whether the
            // table allows several filters for a field or not: that decides what its menus offer (measured: make p8).
            Table.RemoveFilters(Index, t => FilterDefinition.IsOfValues(t) == data >= 0);
            var list = PivotMarkup.Child(root, "filters", PivotMarkup.TableOrder);
            var id = list.Elements().Select(f => PivotMarkup.Int(f, "id") ?? 0).DefaultIfEmpty(0).Max() + 1;
            if (Meaning is { Entry.Set: not null })
                throw new InvalidOperationException("A set shows the members it holds: they are not filtered.");
            var filter = new XElement(Main + "filter", new XAttribute("fld", Index), new XAttribute("type", type), new XAttribute("evalOrder", "-1"), new XAttribute("id", id));
            if (data >= 0)
            {
                filter.SetAttributeValue("iMeasureFld", PivotMarkup.Text(data));
                field.SetAttributeValue("measureFilter", "1");
            }
            if (first != null)
                filter.SetAttributeValue("stringValue1", PivotMarkup.Encode(first));
            if (second != null)
                filter.SetAttributeValue("stringValue2", PivotMarkup.Encode(second));
            filter.Add(new XElement(Main + "autoFilter", new XAttribute("ref", "A1"), new XElement(Main + "filterColumn", new XAttribute("colId", "0"), criteria)));
            if (Slicers.TimelineCache.IsOfDates(type) && !Table.IsOnModel)
                filter.Add(Slicers.TimelineCache.WholeDays(Main));
            list.Add(filter);
            list.SetAttributeValue("count", list.Elements().Count());
        });
    }
}
