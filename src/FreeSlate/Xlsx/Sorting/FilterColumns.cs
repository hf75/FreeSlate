using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Calc;
using FreeSlate.Xlsx.Formats;
using FreeSlate.Xlsx.Rich;

namespace FreeSlate.Xlsx.Sorting;

/// <summary>
/// The filter of one column of an AutoFilter (filterColumn): made from a <see cref="ColumnFilter"/> as Excel writes it,
/// and read back into a test of the column's cells, measured against Excel 16 (tests/corpus/xlsx/questions/filter).
/// </summary>
static partial class FilterColumns
{
    /// <summary>
    /// The extension Excel 16 keeps filters by a field of rich values in ([MS-XLSX]) and the date groups of a values filter,
    /// without them in the filter itself (measured; one under {68452572-C921-441B-96FD-77FB3E787301}, as the specification has it for
    /// filters by a field, Excel does not read).
    /// </summary>
    const string DateGroupsUri = "{1AD28BCE-077C-4C59-8B6E-1921CE8616D4}";

    static readonly XNamespace DateGroups = "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2";
    const string DateGroupsPrefix = "xlrd2";

    /// <summary>The most cells (or percent) a top filter takes, as Excel's AutoFilter.</summary>
    const int MostTop = 500;

    // ---------------------------------------------------------------- making

    public static XElement Make(Worksheet sheet, RangeRef area, int colId, ColumnFilter criteria, bool inTable = false)
    {
        var main = XNamespace.Get(sheet.MainNamespace);
        var column = new XElement(main + "filterColumn", new XAttribute("colId", colId.ToString(CultureInfo.InvariantCulture)));
        var c = new Asked(sheet, area.Column + colId, criteria.Field);
        switch (criteria.Kind)
        {
            case ColumnFilterKind.Values:
                column.Add(Values(sheet, criteria.Values, criteria.Blanks, criteria.Dates));
                break;
            case ColumnFilterKind.Criteria:
                column.Add(Conditions(sheet, criteria.Criteria1!, criteria.Criteria2, criteria.Or));
                break;
            case ColumnFilterKind.Top:
                {
                    // Excel takes whole cells or percent, from one to 500 (measured: 0.5 and 501 are refused, 1.5 is 1,
                    // 101 percent and 500 percent are taken), of a column that has numbers and no error, entity or picture.
                    var count = Math.Truncate(criteria.Count);
                    if (!(count >= 1 && count <= MostTop) || !c.Ranked(area))
                        throw new InvalidOperationException(Filtering.Failed);
                    var top = new XElement(main + "top10");
                    if (criteria.Bottom)
                        top.SetAttributeValue("top", "0");
                    if (criteria.Percent)
                        top.SetAttributeValue("percent", "1");
                    top.SetAttributeValue("val", Number(count));
                    column.Add(top);
                    break;
                }
            case ColumnFilterKind.Dynamic:
                if (criteria.Dynamic is DynamicFilter.AboveAverage or DynamicFilter.BelowAverage && !c.Ranked(area))
                    throw new InvalidOperationException(Filtering.Failed);
                column.Add(new XElement(main + "dynamicFilter", new XAttribute("type", DynamicName(criteria.Dynamic))));
                break;
            case ColumnFilterKind.CellColor:
                column.Add(new XElement(main + "colorFilter", new XAttribute("dxfId", ColorFormats.FilterFill(sheet.Workbook, criteria.Color))));
                break;
            case ColumnFilterKind.FontColor:
                column.Add(new XElement(main + "colorFilter", new XAttribute("dxfId", ColorFormats.FilterFont(sheet.Workbook, criteria.Color)), new XAttribute("cellColor", "0")));
                break;
            default:
                column.Add(IconMarkup.Filter(main, criteria.IconSet, criteria.Icon, inTable));
                break;
        }
        if (criteria.Field != null)
            OfField(column, criteria.Field);
        return column;

        XElement Values(Worksheet sheet, IReadOnlyList<string> values, bool blanks, IReadOnlyList<DateGroup> dates)
        {
            // The values once each, letters in either case alike (measured: apple, APPLE, fig keep apple and fig).
            var culture = sheet.Workbook.Culture;
            var once = new List<string>();
            foreach (var value in values)
            {
                if (!once.Any(v => v.Length == value.Length && culture.SameStretch(v, value)))
                    once.Add(value);
            }
            // One value or two with wildcards, the blanks counted, are conditions that either keeps, the blanks first
            // (measured: "APPLE", "Kiwi?" keep apple and kiwi?; "a*" with the blanks is "" or "a*"; three values are
            // kept as they are written, wildcards and all).
            if (dates.Count == 0 && once.Count + (blanks ? 1 : 0) is 1 or 2 && once.Any(v => v.AsSpan().IndexOfAny('*', '?') >= 0))
                return new XElement(main + "customFilters", (blanks ? [""] : Array.Empty<string>()).Concat(once).Select(v => new XElement(main + "customFilter", new XAttribute("val", v))));
            // The values in the order of texts, letters in either case alike (measured: apple, Banana, date, fig; #N/A,
            // *star, elder; 12 before 5).
            var sorted = once;
            sorted.Sort((a, b) => culture.Compare(a, b) is var order and not 0 ? order : string.CompareOrdinal(a, b));
            if (dates.Count == 0)
                return Filters(main, sorted, blanks);
            // Date groups go into Excel's extension in the order of its tree of dates: the latest year first, in a year
            // the year itself, then its months from January, in a month the month, then its days and so on (measured:
            // 2026-12-21, 2025-06-01, 2024-01-15 for the days given the other way; 2025, 2025-06-01, 2024-01, 2024-06,
            // 2024-12; 2024, 2024-01, 2024-01-15).
            var groups = dates.OrderByDescending(g => g.Date.Year).ThenBy(g => Key(g, DateGrouping.Month, g.Date.Month)).ThenBy(g => Key(g, DateGrouping.Day, g.Date.Day))
                .ThenBy(g => Key(g, DateGrouping.Hour, g.Date.Hour)).ThenBy(g => Key(g, DateGrouping.Minute, g.Date.Minute)).ThenBy(g => Key(g, DateGrouping.Second, g.Date.Second));
            var inner = Filters(DateGroups, sorted, blanks);
            foreach (var group in groups)
                inner.Add(Item(DateGroups, group));
            return new XElement(main + "extLst",
                new XElement(main + "ext", new XAttribute(XNamespace.Xmlns + DateGroupsPrefix, DateGroups.NamespaceName), new XAttribute("uri", DateGroupsUri),
                    new XElement(DateGroups + "filterColumn", inner)));
        }
    }

    /// <summary>
    /// Makes a column's filter one by a field of rich values, as Excel 16 writes it (measured): in its extension, the field at
    /// each condition; the empty cells kept are a value of their own there, and a single condition with wildcards stays a value
    /// (val="*a*"). A condition &lt;&gt; and a period of dates name no field.
    /// </summary>
    static void OfField(XElement column, string field)
    {
        var filter = column.Elements().First();
        if (filter.Name.LocalName == "extLst")
            filter = filter.Descendants(DateGroups + "filters").First();
        var asked = filter.Name.LocalName == "customFilters" ? filter.Elements().Where(e => (string?)e.Attribute("operator") == "notEqual" && (string?)e.Attribute("val") == " ") : [];
        if (asked.Any() || filter.Name.LocalName == "dynamicFilter" && (string?)filter.Attribute("type") is not ("aboveAverage" or "belowAverage"))
            return;
        var key = new XAttribute("key", FieldKey(field));
        XElement rich;
        switch (filter.Name.LocalName)
        {
            case "filters":
                rich = new XElement(DateGroups + "filters");
                if (filter.Attribute("blank") != null)
                    rich.Add(new XElement(DateGroups + "filter", key, new XAttribute("blank", "1")));
                foreach (var item in filter.Elements())
                    rich.Add(new XElement(DateGroups + item.Name.LocalName, item.Name.LocalName == "filter" ? [key, item.Attributes()] : new object[] { item.Attributes(), key }));
                break;
            case "customFilters" when filter.Elements().Take(2).Count() == 1 && filter.Elements().First() is var one && one.Attribute("operator") == null:
                rich = new XElement(DateGroups + "filters", new XElement(DateGroups + "filter", key, one.Attributes()));
                break;
            case "customFilters":
                rich = new XElement(DateGroups + "customFilters", filter.Attributes(), filter.Elements().Select(e => new XElement(DateGroups + "customFilter", e.Attributes(), key)));
                break;
            default:
                rich = new XElement(DateGroups + filter.Name.LocalName, filter.Attributes(), key);
                break;
        }
        var main = column.Name.Namespace;
        column.RemoveNodes();
        column.Add(new XElement(main + "extLst",
            new XElement(main + "ext", new XAttribute("uri", DateGroupsUri), new XAttribute(XNamespace.Xmlns + DateGroupsPrefix, DateGroups.NamespaceName),
                new XElement(DateGroups + "filterColumn", rich))));
    }

    /// <summary>A field's name as filters write it: one that begins with # as a step of a path with its length (#14##5#Mayor#3#Age, measured; [MS-XLSX] 2.6.177).</summary>
    static string FieldKey(string name) => name.StartsWith('#') ? "#" + name.Length.ToString(CultureInfo.InvariantCulture) + "#" + name : name;

    /// <summary>The names a key of a filter or a sort leads through: one, or those of a path, each with its length before it; none for a path that is broken.</summary>
    internal static string[] FieldPath(string key)
    {
        if (!key.StartsWith('#'))
            return [key];
        var names = new List<string>();
        for (var at = 0; at < key.Length && names.Count < RichValue.Deepest;)
        {
            var end = key[at] == '#' ? key.IndexOf('#', at + 1) : -1;
            if (end < 0 || !int.TryParse(key.AsSpan(at + 1, end - at - 1), NumberStyles.None, CultureInfo.InvariantCulture, out var length) || length > key.Length - end - 1)
                return [];
            names.Add(key.Substring(end + 1, length));
            at = end + 1 + length;
        }
        return [.. names];
    }

    static XElement Filters(XNamespace ns, IEnumerable<string> values, bool blanks)
    {
        var filters = new XElement(ns + "filters");
        if (blanks)
            filters.SetAttributeValue("blank", "1");
        foreach (var value in values)
            filters.Add(new XElement(ns + "filter", new XAttribute("val", value)));
        return filters;
    }

    /// <summary>A date group as files write it: its parts down to its own, then its grouping.</summary>
    internal static XElement Item(XNamespace ns, DateGroup group)
    {
        var (date, level) = (group.Date, group.Grouping);
        var item = new XElement(ns + "dateGroupItem", new XAttribute("year", date.Year.ToString(CultureInfo.InvariantCulture)));
        if (level >= DateGrouping.Month)
            item.SetAttributeValue("month", date.Month.ToString(CultureInfo.InvariantCulture));
        if (level >= DateGrouping.Day)
            item.SetAttributeValue("day", date.Day.ToString(CultureInfo.InvariantCulture));
        if (level >= DateGrouping.Hour)
            item.SetAttributeValue("hour", date.Hour.ToString(CultureInfo.InvariantCulture));
        if (level >= DateGrouping.Minute)
            item.SetAttributeValue("minute", date.Minute.ToString(CultureInfo.InvariantCulture));
        if (level >= DateGrouping.Second)
            item.SetAttributeValue("second", date.Second.ToString(CultureInfo.InvariantCulture));
        item.SetAttributeValue("dateTimeGrouping", level.ToString().ToLowerInvariant());
        return item;
    }

    /// <summary>A part of a date group where the group reaches down to it; before every part where it does not.</summary>
    static int Key(DateGroup group, DateGrouping level, int part) => group.Grouping >= level ? part : -1;

    /// <summary>
    /// The conditions of a custom filter as Excel writes them (measured): =x without wildcards keeps the value x (=~*star
    /// the value *star), and =x or =y both values; = alone keeps the empty cells and &lt;&gt; alone those that are not;
    /// a number, or a date as an American Excel writes it, is written as a number (1/1/2024 as 45292, 1E3 as 1000);
    /// everything else as it is given, wildcards and all.
    /// </summary>
    static XElement Conditions(Worksheet sheet, string criteria1, string? criteria2, bool or)
    {
        var main = XNamespace.Get(sheet.MainNamespace);
        var first = Split(criteria1);
        if (criteria2 == null)
        {
            if (first.Operator == "equal" && first.Value.Length == 0)
                return Filters(main, [], blanks: true);
            if (first.Operator == "equal" && Literal(first.Value) is { } value)
                return Filters(main, [value], blanks: false);
            return new XElement(main + "customFilters", Condition(sheet, main, first));
        }
        var second = Split(criteria2);
        if (or && first.Operator == "equal" && second.Operator == "equal" && first.Value.Length > 0 && second.Value.Length > 0
            && Literal(first.Value) is { } one && Literal(second.Value) is { } two)
            return Filters(main, [one, two], blanks: false);
        var filters = new XElement(main + "customFilters");
        if (!or)
            filters.SetAttributeValue("and", "1");
        filters.Add(Condition(sheet, main, first), Condition(sheet, main, second));
        return filters;
    }

    static XElement Condition(Worksheet sheet, XNamespace main, (string Operator, string Value) condition)
    {
        var element = new XElement(main + "customFilter");
        if (condition.Operator != "equal")
            element.SetAttributeValue("operator", condition.Operator);
        var value = condition.Value;
        if (condition.Operator == "notEqual" && value.Length == 0)
            value = " ";
        else if (!(condition.Operator is "equal" or "notEqual" && value.AsSpan().IndexOfAny('*', '?') >= 0) && Parse(sheet, value) is { } number)
            value = Number(number);
        element.SetAttributeValue("val", value);
        return element;
    }

    /// <summary>A condition's operator as files name it, and its value.</summary>
    static (string Operator, string Value) Split(string criteria)
    {
        // Blanks at the end do not count (measured: "=Ulm " keeps Ulm).
        criteria = criteria.TrimEnd(' ');
        return criteria switch
        {
            _ when criteria.StartsWith("<>", StringComparison.Ordinal) => ("notEqual", criteria[2..]),
            _ when criteria.StartsWith("<=", StringComparison.Ordinal) => ("lessThanOrEqual", criteria[2..]),
            _ when criteria.StartsWith(">=", StringComparison.Ordinal) => ("greaterThanOrEqual", criteria[2..]),
            _ when criteria.StartsWith('<') => ("lessThan", criteria[1..]),
            _ when criteria.StartsWith('>') => ("greaterThan", criteria[1..]),
            _ when criteria.StartsWith('=') => ("equal", criteria[1..]),
            _ => ("equal", criteria),
        };
    }

    /// <summary>A value without wildcards, its tildes taken away (~* is *); null where it has wildcards.</summary>
    static string? Literal(string value)
    {
        if (value.AsSpan().IndexOfAny('*', '?', '~') < 0)
            return value;
        var text = new System.Text.StringBuilder(value.Length);
        for (var i = 0; i < value.Length; i++)
        {
            var c = value[i];
            if (c is '*' or '?')
                return null;
            if (c == '~' && i + 1 < value.Length)
                c = value[++i];
            text.Append(c);
        }
        return text.ToString();
    }

    /// <summary>
    /// A condition's value read as a number the way an American Excel reads what is typed (measured: 1.5, 1E3,
    /// 1/1/2024 and 2026-01-01 are numbers; 1,5 is a text).
    /// </summary>
    internal static double? Parse(Worksheet sheet, string value)
    {
        var book = sheet.Workbook;
        var year = (book.Clock?.Invoke() ?? DateTime.Now).Year;
        if (value.Contains(',', StringComparison.Ordinal) && !Grouped(value))
            return null;
        return Culture.EnUS.TryParseNumber(value, book.Date1904, year, out var number) ? number : null;

        // Thousands in groups of three digits (1,000) and nothing else with a comma.
        static bool Grouped(string value)
        {
            var parts = value.Split(',');
            for (var i = 1; i < parts.Length; i++)
            {
                var digits = 0;
                while (digits < parts[i].Length && char.IsAsciiDigit(parts[i][digits]))
                    digits++;
                if (digits != 3)
                    return false;
            }
            return true;
        }
    }

    /// <summary>A number as files write it: the shortest digits that read back the same.</summary>
    static string Number(double number) => number.ToString("R", CultureInfo.InvariantCulture);

    /// <summary>The text by which the values of a filter find a cell, without the blanks around it.</summary>
    internal static string Shown(Worksheet sheet, int row, int column) => new Asked(sheet, column, null).Text(row)?.Trim(' ') ?? "";

    /// <summary>What a filter asks of the rows: the values of its column's cells, or a field of the entities in them.</summary>
    readonly struct Asked(Worksheet sheet, int column, string? field)
    {
        readonly string[]? path = field == null ? null : FieldPath(field);

        public int Column => column;

        /// <summary>
        /// The value of a row's cell or of the field in it; null where the value has no such field (measured): a field is found by
        /// just its letters, not one that is kept out of lists nor one whose name begins with #; a condition does not find one that
        /// formulas do not read, either.
        /// </summary>
        CellValue? Held(int row, bool condition)
        {
            var value = sheet[row, column];
            if (path == null)
                return value;
            if (path.Length == 0)
                return null;
            foreach (var name in path)
            {
                if (value.Rich is not { } holder || holder.Listed(name, exact: true) is not { } held || condition && !holder.HasField(name))
                    return null;
                value = held;
            }
            return value;
        }

        /// <summary>
        /// The value of a row that conditions are put to: of a cell with an entity, a link, a picture or an error that is a rich value
        /// the text (&lt;&gt;*e* hides #FELD! as it hides Berlin); of a field no text for these, which only &lt;&gt; keeps (measured).
        /// </summary>
        public CellValue? Value(int row)
        {
            if (Held(row, condition: true) is not { } value)
                return null;
            var culture = sheet.Workbook.Culture;
            if (path == null)
                return value.IsRichError || value.Rich?.Picture != null ? CellValue.From(Word(value, culture)) : RichShown.Of(value, culture);
            return value.Rich is { Kind: not (RichKind.FormattedNumber or RichKind.Annotated) } ? CellValue.From(CellError.Value) : value;
        }

        string Word(CellValue value, Culture culture) => value.Rich is { } rich ? RichShown.Text(rich, culture, sheet.Workbook.Date1904) : culture.ErrorText(value.Error);

        /// <summary>
        /// The text of a row that a list of values is held against: what its cell shows; of a field its value as it is entered, but a
        /// date and a number with a format of its own as they are shown (measured: 0,125 finds 12.5% in German, 2025-12-09 a day in
        /// that format, 3,000 the formatted 3); null for what no value finds, several values and a field that is not there, "" for nothing.
        /// </summary>
        public string? Text(int row)
        {
            if (Held(row, condition: false) is not { } value)
                return null;
            var (culture, date1904) = (sheet.Workbook.Culture, sheet.Workbook.Date1904);
            if (path == null)
            {
                if (value.IsRichError || value.Rich?.Picture != null)
                    return Word(value, culture);
                value = RichShown.Of(value, culture);
                return value.IsEmpty ? "" : Format(row).Format(value, culture, date1904).Text;
            }
            if (value.Rich is { } rich)
                return rich.Kind == RichKind.Array ? null : RichShown.Text(rich, culture, date1904);
            return value.Kind switch
            {
                ValueKind.Empty => "",
                ValueKind.Number when Format(row) is { IsDateTime: true } format => format.Format(value, culture, date1904).Text,
                ValueKind.Number => culture.General(value.Number),
                ValueKind.Logical => culture.Logical(value.Logical),
                ValueKind.Error => culture.ErrorText(value.Error),
                _ => value.Text,
            };
        }

        /// <summary>Whether a row's cell, or the field in it, holds nothing or a text of nothing but blanks.</summary>
        public bool IsBlank(int row) => Held(row, condition: false) is { Rich: null } value && (value.IsEmpty || value.IsText && value.Text.AsSpan().Trim(' ').Length == 0);

        /// <summary>The number format a row's value is shown in.</summary>
        public NumberFormat Format(int row)
        {
            var culture = sheet.Workbook.Culture;
            if (path == null)
            {
                var format = sheet.Style(row, column).NumberFormat(culture);
                return format.IsGeneral && sheet[row, column].Rich?.ShownFormat is { } own ? own : format;
            }
            var value = sheet[row, column];
            for (var i = 0; i < path.Length - 1; i++)
                value = value.Rich?.Field(path[i]) ?? default;
            if (value.Rich is not { } holder)
                return NumberFormat.General;
            return holder.FormatOf(path[^1]) is { } code && NumberFormat.TryParse(code, out var given) ? given : holder.Field(path[^1]).Rich?.ShownFormat ?? NumberFormat.General;
        }

        /// <summary>
        /// Whether the numbers of the filter's data have an order and an average for Excel: there are some, and no error, entity,
        /// picture or link stands among them, of the values of a field no number with a format of its own, either (measured).
        /// </summary>
        public bool Ranked(RangeRef area)
        {
            var last = Filtering.Last(sheet, area);
            for (var r = area.Row + 1; r <= last; r++)
            {
                if (Held(r, condition: true) is { } value && (value.IsError || path != null && value.Rich != null))
                    return false;
            }
            return Numbers(area).Count > 0;
        }

        /// <summary>The numbers of the filter's data, row by row.</summary>
        public List<double> Numbers(RangeRef area)
        {
            var numbers = new List<double>();
            var last = Filtering.Last(sheet, area);
            for (var r = area.Row + 1; r <= last; r++)
            {
                if (Value(r) is { IsNumber: true } value)
                    numbers.Add(value.Number);
            }
            return numbers;
        }

        /// <summary>A row's date: a number its format shows as a date or a time.</summary>
        public double? Date(int row) => Value(row) is { IsNumber: true } value && Format(row).IsDateTime ? value.Number : null;
    }

    static readonly string[] DynamicNames =
    [
        "today", "yesterday", "tomorrow", "thisWeek", "lastWeek", "nextWeek", "thisMonth", "lastMonth", "nextMonth",
        "thisQuarter", "lastQuarter", "nextQuarter", "thisYear", "lastYear", "nextYear", "yearToDate",
        "Q1", "Q2", "Q3", "Q4", "M1", "M2", "M3", "M4", "M5", "M6", "M7", "M8", "M9", "M10", "M11", "M12",
        "aboveAverage", "belowAverage",
    ];

    internal static string DynamicName(DynamicFilter filter) => DynamicNames[(int)filter];

    /// <summary>The period or average a name in files stands for; null for a name of none.</summary>
    internal static DynamicFilter? DynamicKind(string name) => Array.IndexOf(DynamicNames, name) is >= 0 and var index ? (DynamicFilter)index : null;

    // ---------------------------------------------------------------- testing

    /// <summary>
    /// The test a column's filter puts to the cells of a row, null where it keeps every row. The filters that count from
    /// the data or from today (the top, the average, the periods) are counted anew and written into the element.
    /// </summary>
    public static Func<int, bool>? Test(Worksheet sheet, RangeRef area, int column, XElement element)
    {
        var cells = new Asked(sheet, column, null);
        foreach (var child in element.Elements())
        {
            switch (child.Name.LocalName)
            {
                case "filters":
                    return ValuesTest(sheet, cells, child);
                case "customFilters":
                    return ConditionsTest(sheet, cells, child);
                case "top10":
                    return TopTest(cells, area, child);
                case "dynamicFilter":
                    return DynamicTest(sheet, cells, area, child);
                case "colorFilter":
                    return ColorTest(sheet, column, child);
                case "iconFilter":
                    return IconMarkup.Test(sheet, column, child);
                case "AlternateContent" when IconMarkup.Chosen(child) is { } chosen:
                    return Test(sheet, area, column, chosen);
                case "extLst":
                    foreach (var ext in child.Elements().Where(e => e.Name.LocalName == "ext"))
                    {
                        if ((string?)ext.Attribute("uri") == DateGroupsUri && ext.Elements().FirstOrDefault(e => e.Name.LocalName == "filterColumn")?.Elements().FirstOrDefault() is { } filter)
                            return RichTest(sheet, area, column, filter);
                    }
                    break;
            }
        }
        return null;
    }

    /// <summary>The test of a filter in Excel's extension: a field of the rich values where its conditions name one, else the cells.</summary>
    static Func<int, bool>? RichTest(Worksheet sheet, RangeRef area, int column, XElement filter)
    {
        // The conditions of one filter may each name a field of its own ([MS-XLSX]); Excel's have the same (measured).
        var keys = filter.DescendantsAndSelf().Where(e => e.Name.LocalName is "filter" or "customFilter" or "dateGroupItem" or "top10" or "dynamicFilter").Select(e => (string?)e.Attribute("key")).Distinct().ToList();
        if (keys.Count > 1)
        {
            var tests = new List<Func<int, bool>>();
            foreach (var key in keys)
            {
                var part = new XElement(filter);
                part.Elements().Where(e => (string?)e.Attribute("key") != key).Remove();
                if (RichTest(sheet, area, column, part) is { } test)
                    tests.Add(test);
            }
            return (string?)filter.Attribute("and") is "1" or "true" ? row => tests.TrueForAll(t => t(row)) : row => tests.Exists(t => t(row));
        }
        var asked = new Asked(sheet, column, keys.Count > 0 ? keys[0] : null);
        return filter.Name.LocalName switch
        {
            "filters" => ValuesTest(sheet, asked, filter),
            "customFilters" => ConditionsTest(sheet, asked, filter),
            "top10" => TopTest(asked, area, filter),
            "dynamicFilter" => DynamicTest(sheet, asked, area, filter),
            _ => null,
        };
    }

    /// <summary>
    /// A values filter: the cells shown as one of the values, in their number formats and the workbook's language,
    /// letters in either case alike (measured: 1,50 keeps 1.5 shown with 0.00 in German, WAHR keeps TRUE, 1.50 and TRUE
    /// keep nothing there; apple keeps apple, not apple pie), blanks around the text left out (East keeps "  East", and a
    /// cell of blanks alone is an empty one); empty cells where blank is set; dates in the groups. The values
    /// of a filter by a field are patterns with wildcards for texts (*a* keeps Germany and France, measured; read from a file Excel
    /// takes them by the letter, since it writes a condition =*a* as the value *a*), and blank keeps no cell that has not the field.
    /// </summary>
    static Func<int, bool> ValuesTest(Worksheet sheet, Asked asked, XElement filters)
    {
        var book = sheet.Workbook;
        var culture = book.Culture;
        var blanks = (string?)filters.Attribute("blank") is "1" or "true";
        var values = new List<string>();
        var patterns = new List<Wildcards>();
        var groups = new List<(int[] Parts, int Level)>();
        foreach (var child in filters.Elements())
        {
            if (child.Name.LocalName == "filter" && (string?)child.Attribute("val") is { } value)
            {
                if (child.Attribute("key") != null && value.AsSpan().IndexOfAny('*', '?') >= 0)
                    patterns.Add(new Wildcards(value));
                else
                    values.Add(value.Trim(' '));
            }
            else if (child.Name.LocalName == "filter" && (string?)child.Attribute("blank") is "1" or "true")
                blanks = true;
            else if (child.Name.LocalName == "dateGroupItem" && Group(child) is { } group)
                groups.Add(group);
        }
        return row =>
        {
            if (asked.IsBlank(row))
                return blanks;
            if (values.Count > 0 && asked.Text(row)?.Trim(' ') is { } shown)
            {
                foreach (var text in values)
                {
                    if (text.Length == shown.Length && culture.SameStretch(text, shown))
                        return true;
                }
            }
            if (patterns.Count > 0 && asked.Value(row) is { IsText: true } told && patterns.Exists(p => p.Match(told.Text, culture)))
                return true;
            return groups.Count > 0 && asked.Date(row) is { } date && Parts(date, book.Date1904) is { } parts && groups.Exists(g => Within(parts, g));
        };
    }

    /// <summary>Whether a date with its parts belongs to a group.</summary>
    static bool Within(int[] parts, (int[] Parts, int Level) group) => parts.AsSpan(0, group.Level + 1).SequenceEqual(group.Parts.AsSpan(0, group.Level + 1));

    // ---------------------------------------------------------------- days as values

    /// <summary>
    /// The dates in the cells of a column that the groups of a filter keep, as a file says them whose filters know values alone: the days ("2024-01-31", with the time
    /// where there is one), by which LibreOffice finds the cells, and the texts they show, by which Excel does, those aside that dates show which are not kept.
    /// </summary>
    internal static List<string> Days(Worksheet sheet, RangeRef area, int colId, XElement filters)
    {
        var groups = filters.Elements().Where(e => e.Name.LocalName == "dateGroupItem").Select(Group).OfType<(int[] Parts, int Level)>().ToList();
        if (groups.Count == 0)
            return [];
        var (days, shown, others) = (new List<string>(), new List<string>(), new HashSet<string>(StringComparer.OrdinalIgnoreCase));
        foreach (var (row, parts) in Dates(sheet, area, colId))
        {
            var text = Shown(sheet, row, area.Column + colId);
            if (!groups.Exists(g => Within(parts, g)))
                others.Add(text);
            else
            {
                days.Add(Day(parts));
                shown.Add(text);
            }
        }
        // Where no cell holds one, the days the groups name themselves: the filter keeps nothing then, as it did.
        if (days.Count == 0)
            days.AddRange(groups.Where(g => g.Level >= 2).Select(g => Day(g.Parts)));
        return [.. days.Concat(shown.Where(t => t.Length > 0 && !others.Contains(t))).Distinct()];
    }

    /// <summary>
    /// The filter by values of such a file: the values that are days of dates in the column's cells become groups of dates, and the texts these cells show go with them.
    /// Null where none is one.
    /// </summary>
    internal static ColumnFilter? OfDays(Worksheet sheet, RangeRef area, int colId, List<string> values, bool blanks)
    {
        var groups = new Dictionary<string, DateGroup>();
        foreach (var value in values)
        {
            if (DateTime.TryParseExact(value, ["yyyy-MM-dd", "yyyy-MM-ddTHH:mm:ss"], CultureInfo.InvariantCulture, DateTimeStyles.None, out var day))
                groups[value] = new DateGroup(value.Length > 10 ? DateGrouping.Second : DateGrouping.Day, day);
        }
        if (groups.Count == 0)
            return null;
        var (held, shown) = (new HashSet<string>(), new HashSet<string>(StringComparer.OrdinalIgnoreCase));
        foreach (var (row, parts) in Dates(sheet, area, colId))
        {
            var day = Day(parts);
            if (groups.ContainsKey(day) || groups.ContainsKey(day = day[..10]))
            {
                held.Add(day);
                shown.Add(Shown(sheet, row, area.Column + colId));
            }
        }
        return held.Count == 0 ? null : ColumnFilter.Equal(values.Where(v => !held.Contains(v) && !shown.Contains(v)), blanks, held.Select(d => groups[d]));
    }

    /// <summary>The rows of a filter's data whose cell in a column holds a date, with its parts.</summary>
    static IEnumerable<(int Row, int[] Parts)> Dates(Worksheet sheet, RangeRef area, int colId)
    {
        var asked = new Asked(sheet, area.Column + colId, null);
        var last = Filtering.Last(sheet, area);
        for (var row = area.Row + 1; row <= last; row++)
        {
            if (asked.Date(row) is { } date && Parts(date, sheet.Workbook.Date1904) is { } parts)
                yield return (row, parts);
        }
    }

    static string Day(int[] parts) => string.Create(CultureInfo.InvariantCulture, $"{parts[0]:0000}-{parts[1]:00}-{parts[2]:00}")
        + (parts[3] + parts[4] + parts[5] == 0 ? "" : string.Create(CultureInfo.InvariantCulture, $"T{parts[3]:00}:{parts[4]:00}:{parts[5]:00}"));

    /// <summary>A date group's year, month, day, hour, minute and second, and its level among them.</summary>
    static (int[] Parts, int Level)? Group(XElement item)
    {
        var level = (string?)item.Attribute("dateTimeGrouping") switch
        {
            "year" => 0,
            "month" => 1,
            "day" => 2,
            "hour" => 3,
            "minute" => 4,
            "second" => 5,
            _ => -1,
        };
        if (level < 0)
            return null;
        string[] names = ["year", "month", "day", "hour", "minute", "second"];
        var parts = new int[6];
        for (var i = 0; i <= level; i++)
        {
            if (!int.TryParse((string?)item.Attribute(names[i]), NumberStyles.None, CultureInfo.InvariantCulture, out parts[i]))
                return null;
        }
        return (parts, level);
    }

    /// <summary>A date's year, month, day, hour, minute and second.</summary>
    static int[]? Parts(double serial, bool date1904)
    {
        if (!(serial >= 0 && serial < 2958466))
            return null;
        var day = (int)Math.Floor(serial);
        var (year, month, date) = DateSerial.ToDate(day, date1904);
        var (hour, minute, second) = DateSerial.ToTime(serial - day);
        return [year, month, date, hour, minute, second];
    }

    /// <summary>
    /// A custom filter, its conditions both or either (measured): a number compares with numbers alone, a text with texts
    /// alone in the order of texts, letters in either case alike (&gt;m keeps Nectarine, &lt;=c keeps *star, &gt;9
    /// keeps no text of digits); = and &lt;&gt; take wildcards and find texts alone (=1* keeps no number shown 1,50);
    /// &lt;&gt; keeps everything else, empty cells and errors too, but &lt;&gt; with a space keeps what is not empty.
    /// </summary>
    static Func<int, bool> ConditionsTest(Worksheet sheet, Asked asked, XElement filters)
    {
        var test = ConditionsTest(sheet, filters);
        return row => asked.Value(row) is { } value && test(value);
    }

    /// <summary>The test a condition puts to values that stand in no cell, as the items of pivot fields; null for one that asks nothing.</summary>
    internal static Func<CellValue, bool, bool>? Values(Worksheet sheet, XElement criteria)
    {
        var book = sheet.Workbook;
        switch (criteria.Name.LocalName)
        {
            case "customFilters":
                var conditions = ConditionsTest(sheet, criteria);
                return (value, _) => conditions(value);
            case "filters":
                var texts = criteria.Elements().Where(e => e.Name.LocalName == "filter").Select(e => Condition(sheet, "equal", (string?)e.Attribute("val") ?? "")).ToList();
                return (value, _) => texts.Exists(t => t(value));
            case "dynamicFilter":
                var index = Array.IndexOf(DynamicNames, (string?)criteria.Attribute("type"));
                if (index < 0 || (DynamicFilter)index is DynamicFilter.AboveAverage or DynamicFilter.BelowAverage)
                    return null;
                var kind = (DynamicFilter)index;
                if (kind >= DynamicFilter.Quarter1)
                {
                    var (quarter, month) = kind <= DynamicFilter.Quarter4 ? (kind - DynamicFilter.Quarter1 + 1, 0) : (0, kind - DynamicFilter.January + 1);
                    return (value, date) => date && value.IsNumber && Parts(value.Number, book.Date1904) is { } parts
                        && (quarter > 0 ? (parts[1] - 1) / 3 + 1 == quarter : parts[1] == month);
                }
                var (from, to) = Period(book, kind);
                return (value, date) => date && value.IsNumber && value.Number >= from && value.Number < to;
            default:
                return null;
        }
    }

    static Func<CellValue, bool> ConditionsTest(Worksheet sheet, XElement filters)
    {
        var and = (string?)filters.Attribute("and") is "1" or "true";
        var conditions = filters.Elements().Where(e => e.Name.LocalName == "customFilter").Take(2)
            .Select(e => Condition(sheet, (string?)e.Attribute("operator") ?? "equal", (string?)e.Attribute("val") ?? "")).ToList();
        if (conditions.Count == 0)
            return _ => true;
        return value =>
        {
            if (and)
            {
                foreach (var condition in conditions)
                {
                    if (!condition(value))
                        return false;
                }
                return true;
            }
            foreach (var condition in conditions)
            {
                if (condition(value))
                    return true;
            }
            return false;
        };
    }

    static Func<CellValue, bool> Condition(Worksheet sheet, string op, string val)
    {
        var culture = sheet.Workbook.Culture;
        var (equal, notEqual) = (op == "equal", op == "notEqual");
        if (notEqual && val == " ")
            return value => !value.IsEmpty && !(value.IsText && value.Text.Length == 0);
        if (equal && val.Length == 0)
            return value => value.IsEmpty || value.IsText && value.Text.Length == 0;
        if (double.TryParse(val, NumberStyles.Float, CultureInfo.InvariantCulture, out var number))
            return value => value.IsNumber ? Holds(op, Operators.CompareNumbers(value.Number, number)) : notEqual;
        if (val.Equals("TRUE", StringComparison.OrdinalIgnoreCase) || val.Equals("FALSE", StringComparison.OrdinalIgnoreCase))
        {
            var logical = val.Equals("TRUE", StringComparison.OrdinalIgnoreCase);
            return value => value.IsLogical ? Holds(op, value.Logical.CompareTo(logical)) : notEqual;
        }
        if (equal || notEqual)
        {
            var pattern = new Wildcards(val);
            return value => value.IsText ? pattern.Match(value.Text, culture) == equal : notEqual;
        }
        return value => value.IsText && Holds(op, culture.Compare(value.Text, val));
    }

    static bool Holds(string op, int order) => op switch
    {
        "equal" => order == 0,
        "notEqual" => order != 0,
        "lessThan" => order < 0,
        "lessThanOrEqual" => order <= 0,
        "greaterThan" => order > 0,
        "greaterThanOrEqual" => order >= 0,
        _ => false,
    };

    /// <summary>
    /// The top or bottom numbers: so many of the column's numbers, all rows counted, those hidden by other columns too, or
    /// so many percent of them (rounded down, one at least), and every number as high as the last of them (measured:
    /// the bottom 6 of 19 keep seven where two are 5; 10 percent of 19 keep one, 25 percent four). The last number kept
    /// is written as filterVal.
    /// </summary>
    static Func<int, bool>? TopTest(Asked asked, RangeRef area, XElement top)
    {
        var numbers = asked.Numbers(area);
        var highest = (string?)top.Attribute("top") is not ("0" or "false");
        var percent = (string?)top.Attribute("percent") is "1" or "true";
        if (!double.TryParse((string?)top.Attribute("val"), NumberStyles.Float, CultureInfo.InvariantCulture, out var val) || numbers.Count == 0)
            return null;
        numbers.Sort();
        if (highest)
            numbers.Reverse();
        var count = percent ? Math.Max(1, (int)Math.Floor(numbers.Count * Math.Min(val, 1e6) / 100)) : (int)Math.Min(Math.Truncate(val), int.MaxValue);
        count = Math.Clamp(count, 1, numbers.Count);
        var last = numbers[count - 1];
        top.SetAttributeValue("filterVal", Number(last));
        return row => asked.Value(row) is { IsNumber: true } value && (highest ? value.Number >= last : value.Number <= last);
    }

    /// <summary>
    /// A dynamic filter: numbers above or below the average of the column's numbers, all rows counted (measured: the
    /// average written as val); dates of a period from today, from val up to maxVal, written anew against the workbook's
    /// clock; dates of a quarter or month of any year. A period keeps dates alone: numbers the cell's format shows as dates
    /// (measured: Q1 keeps no number shown as General).
    /// </summary>
    static Func<int, bool>? DynamicTest(Worksheet sheet, Asked asked, RangeRef area, XElement filter)
    {
        var book = sheet.Workbook;
        var type = (string?)filter.Attribute("type");
        var index = Array.IndexOf(DynamicNames, type);
        if (index < 0)
            return null;
        var kind = (DynamicFilter)index;
        if (kind is DynamicFilter.AboveAverage or DynamicFilter.BelowAverage)
        {
            var numbers = asked.Numbers(area);
            if (numbers.Count == 0)
                return null;
            var average = numbers.Sum() / numbers.Count;
            filter.SetAttributeValue("val", Number(average));
            var above = kind == DynamicFilter.AboveAverage;
            return row => asked.Value(row) is { IsNumber: true } value && (above ? value.Number > average : value.Number < average);
        }
        if (kind >= DynamicFilter.Quarter1)
        {
            filter.SetAttributeValue("val", null);
            filter.SetAttributeValue("maxVal", null);
            var (quarter, month) = kind <= DynamicFilter.Quarter4 ? (kind - DynamicFilter.Quarter1 + 1, 0) : (0, kind - DynamicFilter.January + 1);
            return row => asked.Date(row) is { } serial && Parts(serial, book.Date1904) is { } parts
                && (quarter > 0 ? (parts[1] - 1) / 3 + 1 == quarter : parts[1] == month);
        }
        var (from, to) = Period(book, kind);
        filter.SetAttributeValue("val", Number(from));
        filter.SetAttributeValue("maxVal", Number(to));
        return row => asked.Date(row) is { } serial && serial >= from && serial < to;
    }

    /// <summary>
    /// The days of a period counted from today, its first and the first after it (measured on Monday 2026-12-21: this
    /// week from Sunday 46376 to 46383, this quarter 46296 to 46388, the year to date 46023 to 46378).
    /// </summary>
    internal static (int From, int To) Period(Workbook book, DynamicFilter kind)
    {
        var now = book.Clock?.Invoke() ?? DateTime.Now;
        var date1904 = book.Date1904;
        int Day(int year, int month, int day) => DateSerial.FromDate(year, month, day, date1904) ?? 0;
        var today = Day(now.Year, now.Month, now.Day);
        var sunday = today - DateSerial.DayOfWeek(today, date1904);
        var (year, month) = (now.Year, now.Month);
        int Month(int shift)
        {
            var m = year * 12 + month - 1 + shift;
            return Day(m / 12, m % 12 + 1, 1);
        }
        int Quarter(int shift)
        {
            var q = year * 4 + (month - 1) / 3 + shift;
            return Day(q / 4, q % 4 * 3 + 1, 1);
        }
        return kind switch
        {
            DynamicFilter.Today => (today, today + 1),
            DynamicFilter.Yesterday => (today - 1, today),
            DynamicFilter.Tomorrow => (today + 1, today + 2),
            DynamicFilter.ThisWeek => (sunday, sunday + 7),
            DynamicFilter.LastWeek => (sunday - 7, sunday),
            DynamicFilter.NextWeek => (sunday + 7, sunday + 14),
            DynamicFilter.ThisMonth => (Month(0), Month(1)),
            DynamicFilter.LastMonth => (Month(-1), Month(0)),
            DynamicFilter.NextMonth => (Month(1), Month(2)),
            DynamicFilter.ThisQuarter => (Quarter(0), Quarter(1)),
            DynamicFilter.LastQuarter => (Quarter(-1), Quarter(0)),
            DynamicFilter.NextQuarter => (Quarter(1), Quarter(2)),
            DynamicFilter.ThisYear => (Day(year, 1, 1), Day(year + 1, 1, 1)),
            DynamicFilter.LastYear => (Day(year - 1, 1, 1), Day(year, 1, 1)),
            DynamicFilter.NextYear => (Day(year + 1, 1, 1), Day(year + 2, 1, 1)),
            _ => (Day(year, 1, 1), today + 1),
        };
    }

    /// <summary>
    /// A filter by a color: the cells filled with the color of the differential format's fill, or without a fill where
    /// it has none; with cellColor="0" the cells whose font has that color, or the automatic color (the Normal font's,
    /// measured: cells of the Normal font are kept by the automatic color). The colors are those the cells show
    /// (<see cref="Sorter.FillColor"/>).
    /// </summary>
    static Func<int, bool>? ColorTest(Worksheet sheet, int column, XElement filter)
    {
        var styles = sheet.Workbook.Styles;
        if (!int.TryParse((string?)filter.Attribute("dxfId"), NumberStyles.None, CultureInfo.InvariantCulture, out var id) || id >= styles.DifferentialFormats.Count)
            return null;
        var fill = styles.DifferentialFormats[id].Fill;
        var font = (string?)filter.Attribute("cellColor") is "0" or "false";
        var color = fill?.Foreground ?? fill?.Background;
        if (font)
        {
            uint? wanted = color is { Kind: not Styles.ColorKind.Automatic } given ? styles.Resolve(given) : null;
            return row => Sorter.FontColor(sheet, row, column, automatic: true) == wanted;
        }
        if (fill == null || fill.Pattern == Styles.FillPattern.None)
            return row => Sorter.FillColor(sheet, row, column) == null;
        var rgb = color is { } shown ? styles.Resolve(shown) : null;
        return row => Sorter.FillColor(sheet, row, column) is { } cell && cell == rgb;
    }
}
