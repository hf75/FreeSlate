using System.Xml.Linq;
using FreeSlate.Xlsx.Formats;

namespace FreeSlate.Xlsx.Pivot;

/// <summary>
/// The order the items of a field take where a table sorts them, and where a field is first put on an axis: numbers,
/// texts, FALSE and TRUE, errors, dates, and the blank one last; descending all of it backwards (measured). Texts that are
/// items of one of Excel's lists (the days and months, long and short, in the workbook's language and in English) come
/// in the list's order before all others.
/// </summary>
sealed class PivotItemOrder : IComparer<PivotValue>
{
    readonly Culture culture;
    readonly Dictionary<string, int> listed = new(StringComparer.OrdinalIgnoreCase);

    /// <param name="culture">The culture whose order texts have.</param>
    /// <param name="items">The items to put in order: of the lists they are in, the one with most of them counts first.</param>
    /// <param name="lists">Whether Excel's lists count (customListSort).</param>
    public PivotItemOrder(Culture culture, IEnumerable<PivotValue> items, bool lists = true)
    {
        this.culture = culture;
        if (!lists)
            return;
        var texts = items.Where(i => i.Kind == PivotValueKind.Text).Select(i => i.Text).ToList();
        var known = Lists(culture).Select((list, index) => (list, index, count: texts.Count(t => Array.FindIndex(list, w => Same(w, t)) >= 0)))
            .Where(l => l.count > 0).OrderByDescending(l => l.count).ThenBy(l => l.index);
        var place = 0;
        foreach (var (list, _, _) in known)
        {
            foreach (var word in list)
                listed.TryAdd(word, place++);
        }
    }

    static bool Same(string a, string b) => string.Equals(a, b, StringComparison.OrdinalIgnoreCase);

    static IEnumerable<string[]> Lists(Culture culture)
    {
        var own = FormatWords.Of(culture).Names;
        // In English the week begins on Sunday, elsewhere on Monday.
        var english = culture.Name.StartsWith("en", StringComparison.OrdinalIgnoreCase);
        foreach (var names in english ? new[] { own } : [own, DateNames.English])
        {
            yield return english ? names.ShortDays : [.. names.ShortDays[1..], names.ShortDays[0]];
            yield return english ? names.Days : [.. names.Days[1..], names.Days[0]];
            yield return names.ShortMonths;
            yield return names.Months;
        }
    }

    public int Compare(PivotValue a, PivotValue b)
    {
        var order = Rank(a).CompareTo(Rank(b));
        if (order != 0 || a.Kind == PivotValueKind.Missing)
            return order;
        if (a.Kind != PivotValueKind.Text)
            return a.Number.CompareTo(b.Number);
        var (x, y) = (listed.GetValueOrDefault(a.Text, int.MaxValue), listed.GetValueOrDefault(b.Text, int.MaxValue));
        return x != y ? x.CompareTo(y) : culture.Compare(a.Text, b.Text);
    }

    static int Rank(PivotValue value) => value.Kind switch
    {
        PivotValueKind.Number => 0,
        PivotValueKind.Text => 1,
        PivotValueKind.Logical => 2,
        PivotValueKind.Error => 3,
        PivotValueKind.Date => 4,
        _ => 5,
    };

    /// <summary>The places of items put in order.</summary>
    public static int[] Sorted(IReadOnlyList<PivotValue> items, Culture culture, bool lists, bool descending = false)
    {
        var order = new PivotItemOrder(culture, items, lists);
        var places = Enumerable.Range(0, items.Count).ToArray();
        Array.Sort(places, (a, b) =>
        {
            var compared = order.Compare(items[a], items[b]);
            return compared != 0 ? descending ? -compared : compared : a.CompareTo(b);
        });
        return places;
    }
}

/// <summary>An item a cache field's records share, or one it keeps though no record has it.</summary>
/// <param name="Value">The item's value.</param>
/// <param name="Lost">Whether the source no longer has it (u).</param>
/// <param name="Calculated">Whether a formula makes it (f).</param>
readonly record struct SharedItem(PivotValue Value, bool Lost = false, bool Calculated = false);

/// <summary>What a cache field says of its values (sharedItems), as Excel writes it.</summary>
static class PivotItems
{
    /// <summary>The items of a column of values in the order of their first record, and for each record its item.</summary>
    public static (List<PivotValue> Items, int[] Index) Share(PivotValue[] column)
    {
        var items = new List<PivotValue>();
        var places = new Dictionary<PivotValue, int>(PivotValueComparer.Instance);
        var index = new int[column.Length];
        for (var r = 0; r < column.Length; r++)
        {
            if (!places.TryGetValue(column[r], out var place))
            {
                places[column[r]] = place = items.Count;
                items.Add(column[r]);
            }
            index[r] = place;
        }
        return (items, index);
    }

    /// <summary>The markup of a field's values: what kinds they are and between what bounds, and the items where tables list them.</summary>
    public static XElement Markup(XNamespace main, IReadOnlyList<PivotValue> column, IReadOnlyList<SharedItem>? items, bool date1904)
    {
        bool words = false, numbers = false, dates = false, blanks = false, whole = true, lengthy = false, wordsNow = false, numbersNow = false;
        double min = double.MaxValue, max = double.MinValue, first = double.MaxValue, last = double.MinValue;
        void See(PivotValue value, bool present)
        {
            switch (value.Kind)
            {
                case PivotValueKind.Missing:
                    blanks = true;
                    break;
                case PivotValueKind.Number:
                    numbers = true;
                    numbersNow |= present;
                    whole &= Math.Floor(value.Number) == value.Number;
                    (min, max) = (Math.Min(min, value.Number), Math.Max(max, value.Number));
                    break;
                case PivotValueKind.Date:
                    dates = true;
                    (first, last) = (Math.Min(first, value.Number), Math.Max(last, value.Number));
                    break;
                default:
                    words = true;
                    wordsNow |= present;
                    lengthy |= value.Kind == PivotValueKind.Text && value.Text.Length > 255;
                    break;
            }
        }
        foreach (var value in column)
            See(value, present: true);
        foreach (var item in items ?? [])
        {
            if (item.Lost || item.Calculated)
                See(item.Value, present: false);
        }
        var element = new XElement(main + "sharedItems");
        void Set(string name, string? value) => element.SetAttributeValue(name, value);
        if (!words && !blanks)
            Set("containsSemiMixedTypes", "0");
        if (!wordsNow && !numbersNow && (dates || blanks))
            Set("containsNonDate", "0");
        if (dates)
            Set("containsDate", "1");
        if (!words)
            Set("containsString", "0");
        if (blanks)
            Set("containsBlank", "1");
        if ((words ? 1 : 0) + (numbers ? 1 : 0) + (dates ? 1 : 0) > 1)
            Set("containsMixedTypes", "1");
        if (numbers && !dates)
        {
            Set("containsNumber", "1");
            if (whole)
                Set("containsInteger", "1");
            Set("minValue", PivotMarkup.Text(min));
            Set("maxValue", PivotMarkup.Text(max));
        }
        if (dates)
        {
            Set("minDate", PivotValue.DateText(first, date1904));
            Set("maxDate", PivotValue.DateText(End(last), date1904));
        }
        if (items != null)
        {
            Set("count", PivotMarkup.Text(items.Count));
            foreach (var item in items)
            {
                var made = Item(main, item.Value, date1904);
                if (item.Lost)
                    made.SetAttributeValue("u", "1");
                if (item.Calculated)
                    made.SetAttributeValue("f", "1");
                element.Add(made);
            }
        }
        if (lengthy)
            Set("longText", "1");
        return element;
    }

    /// <summary>Where dates end: the day after the last one, or the last moment itself where it has a time (measured).</summary>
    public static double End(double last) => Math.Floor(last) == last ? last + 1 : last;

    /// <summary>A value among a cache's items (m, n, s, b, e, d).</summary>
    public static XElement Item(XNamespace main, PivotValue value, bool date1904) => value.Kind switch
    {
        PivotValueKind.Number => new XElement(main + "n", new XAttribute("v", PivotMarkup.Text(value.Number))),
        PivotValueKind.Text => new XElement(main + "s", new XAttribute("v", PivotMarkup.Encode(value.Text))),
        PivotValueKind.Logical => new XElement(main + "b", new XAttribute("v", value.Logical ? "1" : "0")),
        PivotValueKind.Error => new XElement(main + "e", new XAttribute("v", CellErrors.Text(value.Error))),
        PivotValueKind.Date => new XElement(main + "d", new XAttribute("v", PivotValue.DateText(value.Number, date1904))),
        _ => new XElement(main + "m"),
    };
}
