using System.Xml.Linq;
using FreeSlate.Xlsx.Formats;

namespace FreeSlate.Xlsx.Pivot;

/// <summary>
/// The groups of a field grouped by ranges, with the names Excel gives them in the workbook's language: the ranges of
/// numbers ("10-19"), the periods of dates (Jan, Qtr1, 2024, "1/6/2023 - 1/12/2023"), and the ones before and after them.
/// </summary>
static class PivotGroups
{
    /// <summary>The groups of numbers between two bounds in steps: whole numbers name the last one of a step, others where the next begins.</summary>
    public static List<PivotValue> Numbers(double start, double end, double interval, bool whole, Culture culture)
    {
        var count = Math.Max(1, (int)Math.Min(MaxGroups, Math.Ceiling((end - start) / interval - 1e-9)));
        if (count >= MaxGroups)
            throw new InvalidOperationException("The steps are too small for the range: there would be more groups than a field can have.");
        string Text(double number) => culture.General(number);
        var list = new List<PivotValue>(count + 2) { PivotValue.FromText("<" + Text(start)) };
        for (var k = 0; k < count; k++)
        {
            var from = start + k * interval;
            var to = start + (k + 1) * interval;
            // The last group takes the end where a step ends there: 10 to 90 in tens ends with 80-90 (measured).
            if (whole && !(k == count - 1 && to == end))
                to--;
            list.Add(PivotValue.FromText(Text(from) + "-" + Text(to)));
        }
        list.Add(PivotValue.FromText(">" + Text(start + count * interval)));
        return list;
    }

    const int MaxGroups = 32_000;

    /// <summary>The groups of dates by a period between two bounds, the second one the day after the last date.</summary>
    public static List<PivotValue> Dates(PivotGroupBy by, double start, double end, int days, Workbook book)
    {
        var culture = book.Culture;
        var words = FormatWords.Of(culture);
        string Shown(double serial, int format) => book.Styles.Format(format, culture).Format(CellValue.From(serial), culture, book.Date1904).Text;
        string Day(double serial) => Shown(Math.Floor(serial), 14);
        var list = new List<PivotValue> { PivotValue.FromText("<" + Day(start)) };
        void Add(string text) => list.Add(PivotValue.FromText(text));
        switch (by)
        {
            case PivotGroupBy.Years:
                var last = Math.Floor(end) == end ? end - 1 : end;
                for (var year = Year(start, book); year <= Year(Math.Max(start, last), book); year++)
                    Add(year.ToString("0000", System.Globalization.CultureInfo.InvariantCulture));
                break;
            case PivotGroupBy.Quarters:
                for (var quarter = 1; quarter <= 4; quarter++)
                    Add(string.Format(System.Globalization.CultureInfo.InvariantCulture, PivotWords.For(culture).Quarter, quarter));
                break;
            case PivotGroupBy.Months:
                foreach (var month in words.Names.ShortMonths)
                    Add(month);
                break;
            case PivotGroupBy.Days when days > 1:
                if ((end - start) / days > MaxGroups)
                    throw new InvalidOperationException("The steps are too small for the range: there would be more groups than a field can have.");
                for (var day = Math.Floor(start); day < Math.Ceiling(end); day += days)
                    Add(Day(day) + " - " + Day(day + days - 1));
                break;
            case PivotGroupBy.Days:
                // The days of a leap year, whatever year they are of.
                for (var day = 0; day < 366; day++)
                    Add(book.Styles.Format(16, culture).Format(CellValue.From(LeapYear + day), culture, false).Text);
                break;
            case PivotGroupBy.Hours:
                var twelve = culture.Name.StartsWith("en", StringComparison.OrdinalIgnoreCase);
                for (var hour = 0; hour < 24; hour++)
                    Add(twelve ? $"{(hour + 11) % 12 + 1} {(hour < 12 ? words.Names.Am : words.Names.Pm)}" : hour.ToString("00", System.Globalization.CultureInfo.InvariantCulture));
                break;
            default:
                for (var part = 0; part < 60; part++)
                    Add(":" + part.ToString("00", System.Globalization.CultureInfo.InvariantCulture));
                break;
        }
        Add(">" + Day(end));
        return list;
    }

    /// <summary>1 January 2000, the first day of a leap year.</summary>
    const int LeapYear = 36526;

    static int Year(double serial, Workbook book) => DateSerial.ToDate((int)Math.Clamp(Math.Floor(serial), 0, int.MaxValue), book.Date1904).Item1;

    /// <summary>The name of a grouping in the file (rangePr groupBy).</summary>
    public static string Name(PivotGroupBy by) => by switch
    {
        PivotGroupBy.Seconds => "seconds",
        PivotGroupBy.Minutes => "minutes",
        PivotGroupBy.Hours => "hours",
        PivotGroupBy.Days => "days",
        PivotGroupBy.Months => "months",
        PivotGroupBy.Quarters => "quarters",
        PivotGroupBy.Years => "years",
        _ => "range",
    };

    /// <summary>
    /// Works a grouping by ranges out anew for the values its base field has now: the bounds that are not set by hand
    /// and the groups between them.
    /// </summary>
    /// <param name="group">The grouping (fieldGroup).</param>
    /// <param name="values">The values of the field it groups.</param>
    /// <param name="book">The workbook, for its language and its dates.</param>
    /// <param name="own">Whether the field groups its own values: a blank one then has the first group to itself (measured).</param>
    public static void Renew(XElement group, IReadOnlyCollection<PivotValue> values, Workbook book, bool own)
    {
        var main = group.Name.Namespace;
        if (group.Element(main + "rangePr") is not { } range)
            return;
        double min = double.MaxValue, max = double.MinValue;
        var whole = true;
        var any = false;
        foreach (var value in values)
        {
            if (value.Kind is not (PivotValueKind.Number or PivotValueKind.Date))
                continue;
            any = true;
            whole &= Math.Floor(value.Number) == value.Number;
            (min, max) = (Math.Min(min, value.Number), Math.Max(max, value.Number));
        }
        if (!any)
            return;
        var by = (string?)range.Attribute("groupBy") ?? "range";
        var (autoStart, autoEnd) = (PivotMarkup.Flag(range, "autoStart", true), PivotMarkup.Flag(range, "autoEnd", true));
        var interval = PivotMarkup.Double(range, "groupInterval") ?? 1;
        if (!(interval > 0))
            interval = 1;
        List<PivotValue> items;
        if (by == "range" && range.Attribute("startDate") == null)
        {
            var start = autoStart ? min : PivotMarkup.Double(range, "startNum") ?? min;
            var end = autoEnd ? max : PivotMarkup.Double(range, "endNum") ?? max;
            range.SetAttributeValue("startNum", PivotMarkup.Text(start));
            range.SetAttributeValue("endNum", PivotMarkup.Text(end));
            items = Numbers(start, Math.Max(start, end), interval, whole && Math.Floor(start) == start && Math.Floor(interval) == interval, book.Culture);
        }
        else
        {
            var start = autoStart ? min : PivotValue.ParseDate((string?)range.Attribute("startDate") ?? "", book.Date1904) ?? min;
            var end = autoEnd ? PivotItems.End(max) : PivotValue.ParseDate((string?)range.Attribute("endDate") ?? "", book.Date1904) ?? max;
            range.SetAttributeValue("startDate", PivotValue.DateText(start, book.Date1904));
            range.SetAttributeValue("endDate", PivotValue.DateText(end, book.Date1904));
            items = Dates(Of(by), start, Math.Max(start, end), (int)interval, book);
        }
        if (own && values.Any(v => v.Kind == PivotValueKind.Missing))
            items[0] = PivotValue.FromText(PivotWords.For(book.Culture).Blank);
        PivotMarkup.Replace(group, "groupItems", Markup(main, items, book.Date1904), GroupOrder);
    }

    /// <summary>Writes the groups made item by item: for each item of the base field the group it is in, and the groups.</summary>
    public static void Discrete(XElement group, IReadOnlyList<int> member, IReadOnlyList<PivotValue> groups, bool date1904)
    {
        var main = group.Name.Namespace;
        PivotMarkup.Replace(group, "discretePr", new XElement(main + "discretePr", new XAttribute("count", member.Count),
            member.Select(m => new XElement(main + "x", new XAttribute("v", m)))), GroupOrder);
        PivotMarkup.Replace(group, "groupItems", Markup(main, groups, date1904), GroupOrder);
    }

    public static XElement Markup(XNamespace main, IReadOnlyList<PivotValue> items, bool date1904) =>
        new(main + "groupItems", new XAttribute("count", items.Count), items.Select(i => PivotItems.Item(main, i, date1904)));

    public static readonly string[] GroupOrder = ["rangePr", "discretePr", "groupItems"];

    static PivotGroupBy Of(string by) => by switch
    {
        "seconds" => PivotGroupBy.Seconds,
        "minutes" => PivotGroupBy.Minutes,
        "hours" => PivotGroupBy.Hours,
        "days" => PivotGroupBy.Days,
        "months" => PivotGroupBy.Months,
        "quarters" => PivotGroupBy.Quarters,
        _ => PivotGroupBy.Years,
    };
}
