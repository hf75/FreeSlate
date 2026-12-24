using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Sorting;

/// <summary>What a column of a filter keeps, read from its markup (filterColumn) into what <see cref="ColumnFilter"/> says of it: the way back of <see cref="FilterColumns.Make"/>.</summary>
static class FilterReading
{
    /// <summary>The markup of a column of a filter, by its number from 1; null where the filter says nothing of the column.</summary>
    public static XElement? Column(XElement? filter, int field) =>
        filter?.Elements().FirstOrDefault(e => e.Name.LocalName == "filterColumn" && Whole(e, "colId") == field - 1);

    /// <summary>What the column keeps; null for one that keeps everything.</summary>
    public static ColumnFilter? Of(Workbook book, XElement? column)
    {
        foreach (var child in column?.Elements() ?? [])
        {
            switch (child.Name.LocalName)
            {
                case "filters":
                    return Values(child);
                case "customFilters":
                    var conditions = child.Elements().Where(e => e.Name.LocalName == "customFilter").Take(2).Select(Condition).ToList();
                    return conditions.Count == 0 ? null : ColumnFilter.Matching(conditions[0], conditions.Count > 1 ? conditions[1] : null, or: !Flag(child, "and"));
                case "top10":
                    var (count, percent) = (Number(child, "val") ?? 10, Flag(child, "percent"));
                    return ((string?)child.Attribute("top") is "0" or "false" ? ColumnFilter.Least(count, percent) : ColumnFilter.Top(count, percent)).Reaching(Number(child, "filterVal"));
                case "dynamicFilter":
                    for (var filter = DynamicFilter.Today; filter <= DynamicFilter.BelowAverage; filter++)
                    {
                        if (FilterColumns.DynamicName(filter) == (string?)child.Attribute("type"))
                            return ColumnFilter.Of(filter);
                    }
                    return null;
                case "colorFilter":
                    var fill = Whole(child, "dxfId") is { } id && id < book.Styles.DifferentialFormats.Count ? book.Styles.DifferentialFormats[id].Fill : null;
                    var color = fill is { Pattern: not FillPattern.None } && (fill.Foreground ?? fill.Background) is { Kind: not ColorKind.Automatic } given ? book.Styles.Resolve(given) : null;
                    return (string?)child.Attribute("cellColor") is "0" or "false" ? ColumnFilter.Font(color) : ColumnFilter.Filled(color);
                case "iconFilter":
                    return IconMarkup.Of(child) is not { } icon ? ColumnFilter.WithoutIcon()
                        : IconSetLook.Sets.Contains(icon.Set) && icon.Index < icon.Set[0] - '0' ? ColumnFilter.WithIcon(icon.Set, icon.Index + 1) : null;
                case "AlternateContent" when IconMarkup.Chosen(child) is { } chosen:
                    return Of(book, chosen);
                case "extLst":
                    // Values with groups of dates among them stand in an extension.
                    if (child.Descendants().FirstOrDefault(e => e.Name.LocalName == "filters") is { } filters)
                        return Values(filters);
                    break;
            }
        }
        return null;
    }

    static ColumnFilter Values(XElement filters) => ColumnFilter.Equal(
        filters.Elements().Where(e => e.Name.LocalName == "filter").Select(e => (string?)e.Attribute("val")).OfType<string>(), Flag(filters, "blank"),
        filters.Elements().Where(e => e.Name.LocalName == "dateGroupItem").Select(Group).OfType<DateGroup>());

    static DateGroup? Group(XElement item)
    {
        var grouping = (string?)item.Attribute("dateTimeGrouping") switch
        {
            "year" => DateGrouping.Year, "month" => DateGrouping.Month, "day" => DateGrouping.Day, "hour" => DateGrouping.Hour, "minute" => DateGrouping.Minute, _ => DateGrouping.Second,
        };
        var (year, month, day) = (Whole(item, "year") ?? 0, Whole(item, "month") ?? 1, Whole(item, "day") ?? 1);
        if (year is < 1 or > 9999 || month is < 1 or > 12 || day < 1 || day > DateTime.DaysInMonth(year, month))
            return null;
        return new DateGroup(grouping, new DateTime(year, month, day).AddHours(Whole(item, "hour") ?? 0).AddMinutes(Whole(item, "minute") ?? 0).AddSeconds(Whole(item, "second") ?? 0));
    }

    /// <summary>A condition as it is typed: its sign and its value.</summary>
    static string Condition(XElement condition)
    {
        var value = (string?)condition.Attribute("val") ?? "";
        return (string?)condition.Attribute("operator") switch
        {
            // What is not empty is a value of one blank in files.
            "notEqual" => "<>" + (value == " " ? "" : value),
            "lessThan" => "<" + value,
            "lessThanOrEqual" => "<=" + value,
            "greaterThan" => ">" + value,
            "greaterThanOrEqual" => ">=" + value,
            _ => "=" + value,
        };
    }

    static bool Flag(XElement element, string name) => (string?)element.Attribute(name) is "1" or "true";

    internal static int? Whole(XElement element, string name) => int.TryParse((string?)element.Attribute(name), NumberStyles.None, CultureInfo.InvariantCulture, out var number) ? number : null;

    static double? Number(XElement element, string name) => double.TryParse((string?)element.Attribute(name), NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? number : null;
}
