using System.Xml.Linq;
using FreeSlate.Xlsx.Sorting;

namespace FreeSlate.Xlsx.Pivot;

/// <summary>A filter of a pivot field: of its items' labels or dates, or of their values in a data field.</summary>
sealed class FilterDefinition
{
    public int Field;

    /// <summary>What the filter asks for, as files name it: captionContains, valueGreaterThan, dateBetween, count …</summary>
    public string Type = "";

    /// <summary>The data field a filter of values asks, by its place among the data fields.</summary>
    public int Data;

    public string? Text1, Text2;

    public XElement? Element;

    /// <summary>The condition itself, a column's filter as sheets have them.</summary>
    public XElement? Criteria;

    /// <summary>Whether the filter asks the values of a data field: conditions, or the first or last of them.</summary>
    public bool OfValues => IsOfValues(Type);

    public static bool IsOfValues(string type) => type.StartsWith("value", StringComparison.Ordinal) || type is "count" or "percent" or "sum";

    public static FilterDefinition Read(XElement filter)
    {
        var main = filter.Name.Namespace;
        return new FilterDefinition
        {
            Element = filter,
            Field = PivotMarkup.Int(filter, "fld") ?? 0,
            Type = (string?)filter.Attribute("type") ?? "",
            Data = PivotMarkup.Int(filter, "iMeasureFld") ?? 0,
            Text1 = PivotMarkup.Decode((string?)filter.Attribute("stringValue1")),
            Text2 = PivotMarkup.Decode((string?)filter.Attribute("stringValue2")),
            Criteria = filter.Element(main + "autoFilter")?.Element(main + "filterColumn")?.Elements().FirstOrDefault(),
        };
    }
}

// The filters of labels, dates and values (measured: p112 to p115, p142 to p146).
sealed partial class PivotLayout
{
    readonly Dictionary<int, bool[]> away = [];

    /// <summary>For each place of a field's items whether the table's filters of labels or a choice by hand hide it.</summary>
    internal static bool[] HiddenItems(PivotTable table, int field) => new PivotLayout(table).Hidden(field);

    /// <summary>For each place of a field's items whether the table does not show it: hidden by hand, or kept away by a filter of labels or dates.</summary>
    bool[] Hidden(int field)
    {
        if (away.TryGetValue(field, out var known))
            return known;
        var items = definition.Fields[field].Items;
        var hidden = items.Select(i => i.Hidden).ToArray();
        if (definition.Fields[field].Axis is PivotAxis.Row or PivotAxis.Column)
        {
            foreach (var filter in definition.Filters.Where(f => f.Field == field && !f.OfValues && f.Criteria != null && !(AsksRecords(field) && Slicers.TimelineCache.IsOfDates(f.Type))))
            {
                var test = FilterColumns.Values(table.Sheet, filter.Criteria!);
                for (var p = 0; test != null && p < hidden.Length; p++)
                {
                    if (items[p].Type != "data")
                        continue;
                    var value = ItemValue(field, items[p]);
                    var dates = filter.Type.StartsWith("caption", StringComparison.Ordinal);
                    // Labels compare as they are shown, numbers as numbers; a blank one as its word.
                    var cell = items[p].Caption != null ? items[p].Caption!
                        : value.Kind == PivotValueKind.Missing && dates ? words.Blank
                        : dates && value.Kind is PivotValueKind.Date or PivotValueKind.Logical or PivotValueKind.Error ? PivotText.Label(value, book, FieldFormat(field))
                        : Asked(filter, value);
                    hidden[p] |= !test(cell, value.Kind == PivotValueKind.Date);
                }
            }
        }
        return away[field] = hidden;
    }

    /// <summary>
    /// Takes the records away that filters of values keep out, filter by filter: within each item of the fields outside
    /// it, the items of the field whose values do not hold, or are not among the first or last ones.
    /// </summary>
    void FilterValues()
    {
        foreach (var filter in definition.Filters.Where(f => f.OfValues && f.Criteria != null))
        {
            var axis = definition.RowFields.Contains(filter.Field) ? definition.RowFields : definition.ColumnFields;
            if (!axis.Contains(filter.Field) || (uint)filter.Data >= (uint)dataCount)
                continue;
            var outer = axis.TakeWhile(f => f != filter.Field).Where(f => f >= 0).ToList();
            var kept = new List<int>(Included.Count);
            Within(Included, 0);
            kept.Sort();
            Included = kept;

            void Within(List<int> among, int level)
            {
                var field = level < outer.Count ? outer[level] : filter.Field;
                var places = Places(field);
                var groups = among.GroupBy(r => places[r]).Select(g => g.ToList());
                if (level < outer.Count)
                {
                    foreach (var group in groups)
                        Within(group, level + 1);
                    return;
                }
                var values = groups.Select(g => (Records: g, Value: DataTotal(g, filter.Data))).ToList();
                foreach (var (group, _) in Holding(filter, values))
                    kept.AddRange(group);
            }
        }
    }

    /// <summary>The items a filter of values keeps.</summary>
    IEnumerable<(List<int> Records, CellValue Value)> Holding(FilterDefinition filter, List<(List<int> Records, CellValue Value)> items)
    {
        if (filter.Type is not ("count" or "percent" or "sum"))
        {
            var test = FilterColumns.Values(table.Sheet, filter.Criteria!);
            return test == null ? items : items.Where(i => test(i.Value.IsEmpty ? 0 : i.Value, false));
        }
        var highest = PivotMarkup.Flag(filter.Criteria!, "top", true);
        var amount = PivotMarkup.Double(filter.Criteria!, "val") ?? 10;
        var numbers = items.Where(i => i.Value.IsNumber).OrderBy(i => highest ? -i.Value.Number : i.Value.Number).ToList();
        if (numbers.Count == 0)
            return numbers;
        int count;
        if (filter.Type == "count")
            count = Math.Clamp((int)amount, 1, numbers.Count);
        else
        {
            // So many items as together reach the sum, or the share of all of them.
            var goal = filter.Type == "sum" ? amount : numbers.Sum(i => i.Value.Number) * amount / 100;
            var sum = 0.0;
            count = 0;
            while (count < numbers.Count && (sum < goal || count == 0))
                sum += numbers[count++].Value.Number;
        }
        // Items as high as the last of them stay with it.
        var last = numbers[count - 1].Value.Number;
        return numbers.Where(i => highest ? i.Value.Number >= last : i.Value.Number <= last);
    }

    /// <summary>What a data field makes of records, whatever way it shows it.</summary>
    CellValue DataTotal(List<int> among, int d)
    {
        var data = definition.DataFields[d];
        var node = new Node { Id = nodes++ };
        node.Records.AddRange(among);
        if ((uint)data.Field < (uint)cacheFields.Count && cacheFields[data.Field].IsCalculated)
        {
            everything ??= new Node { Id = nodes++ };
            if (everything.Records.Count == 0)
                everything.Records.AddRange(Enumerable.Range(0, records.Count));
            return Calculated(node, everything, data.Field);
        }
        var gathered = new PivotAccumulator();
        foreach (var r in among)
            gathered.Add(Value(r, data.Field));
        return gathered.Result(data.Function, onlyCounts);
    }

    /// <summary>A node that stands for all records, where a value is one of a row alone.</summary>
    Node? everything;
}
