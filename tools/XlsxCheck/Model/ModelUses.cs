using System.Globalization;
using FreeSlate.Xlsx.Model;
using FreeSlate.Xlsx.Model.Storage;

namespace XlsxCheck.Model;

/// <summary>
/// What a model answers by its indexes, a line for each thing: in which order the values of a column stand, which rows of other tables belong to a
/// key, which members a hierarchy has. The values alone do not tell whether a file's indexes are right.
/// </summary>
static class ModelUses
{
    /// <summary>Columns with more values are not asked.</summary>
    public const int Most = 3000;

    public static List<string> Of(DataModel model)
    {
        var facts = new List<string>();
        foreach (var table in model.Tables)
        {
            foreach (var column in table.Columns)
            {
                // A table rows of others look for in vain has one more row, a blank one, which stands last.
                if (IsAsked(column))
                    facts.Add(Order(column, Shown(column).Concat(IsBroken(table) ? [ModelValue.Blank] : [])));
            }
            foreach (var hierarchy in table.Hierarchies)
                facts.AddRange(Members(hierarchy));
        }
        foreach (var relationship in model.Relationships)
        {
            if (!IsAsked(relationship.To))
                continue;
            var counts = new Dictionary<ModelValue, int>();
            ModelData many = relationship.From.Data, one = relationship.To.Data;
            for (var row = 0; row < many.Count; row++)
                counts[ColumnNumbers.Key(many[row])] = counts.GetValueOrDefault(ColumnNumbers.Key(many[row])) + 1;
            var rows = new List<string>();
            for (var row = 0; row < one.Count; row++)
            {
                if (counts.Remove(ColumnNumbers.Key(one[row]), out var count))
                    rows.Add($"{ModelFacts.Text(one[row])}: {count}");
            }
            // Rows whose key the other table does not have belong to its blank row.
            if (counts.Count > 0)
                rows.Add($"~: {counts.Values.Sum()}");
            facts.Add(Related(relationship.ToString(), rows));
        }
        return facts;
    }

    /// <summary>Whether rows of other tables look for a row the table does not have.</summary>
    static bool IsBroken(ModelTable table, int depth = 0) => depth < table.Model.Relationships.Count && table.Model.Relationships.Any(r => r.To.Table == table && (IsBroken(r.From.Table, depth + 1)
        || Values(r.From.Data).Select(ColumnNumbers.Key).Except(Values(r.To.Data).Select(ColumnNumbers.Key)).Any()));

    public static bool IsAsked(ModelColumn column) => column.Type != ModelType.Binary && column.Data.Distinct.Length <= Most;

    /// <summary>
    /// The order of the values of a column. Texts with ideographs or with signs that are on no keyboard are left out, for some of which the order is
    /// not known; those that count as alike ("Straße" and "STRASSE") are told by the numbers of their characters, as Excel gives them in no order.
    /// </summary>
    public static string Order(ModelColumn column, IEnumerable<ModelValue> values)
    {
        var told = values.Where(v => v.IsBlank || v.Type != ModelType.Text || v.Text.All(IsKnown)).ToList();
        if (column.Type == ModelType.Text)
        {
            var order = ModelTexts.Order(column.Table.Model.Language, false);
            for (int from = 0, to = 1; from < told.Count; from = to++)
            {
                while (to < told.Count && !told[from].IsBlank && !told[to].IsBlank && order(told[from].Text, told[to].Text) == 0)
                    to++;
                told.Sort(from, to - from, Comparer<ModelValue>.Create((a, b) => string.CompareOrdinal(a.Text, b.Text)));
            }
        }
        return $"order {column}: {List(told.Select(Member))}";

        // Latin, Greek, Cyrillic, Hebrew, Arabic, Hindi, Thai, Georgian, kana, Hangul.
        static bool IsKnown(char c) => c is >= ' ' and <= '~' or >= 'À' and <= 'ž' and not ('×' or '÷')
            || char.IsLetter(c) && c is >= 'Ά' and <= 'ώ' or >= 'А' and <= 'я' or >= 'א' and <= 'ת' or >= 'ء' and <= 'ي' or >= 'अ' and <= 'ह' or >= 'ก' and <= 'ฮ' or >= 'ა' and <= 'ჰ'
                or >= 'ぁ' and <= 'ゖ' or >= 'ァ' and <= 'ヺ' or >= '가' and <= '힣';
    }

    public static string Related(string relationship, IEnumerable<string> rows) => $"rows {relationship}: {List(rows.Order(StringComparer.Ordinal))}";
    public static string Level(string hierarchy, string level, IEnumerable<string> members) => $"members {hierarchy}[{level}]: {List(members)}";

    static string List(IEnumerable<string> values)
    {
        var all = values.ToList();
        if (all.Count <= ModelFacts.Told)
            return string.Join(" | ", all.Select(v => v.Length > 80 ? $"{v[..77]}… ({v.Length})" : v));
        var sum = 0xCBF29CE484222325;
        foreach (var value in all)
        {
            foreach (var c in value)
                sum = (sum ^ c) * 0x100000001B3;
            sum = (sum ^ '\n') * 0x100000001B3;
        }
        return $"{all.Count} {sum:x16}";
    }

    /// <summary>
    /// A value as MDX tells it: an empty text has no key, as a blank has none, numbers have fifteen digits and times no fractions of a second.
    /// </summary>
    public static string Member(ModelValue value) => value.IsBlank ? "~" : value.Type switch
    {
        ModelType.Text when value.Text.Length == 0 => "~",
        ModelType.DecimalNumber => value.Number.ToString("G15", CultureInfo.InvariantCulture),
        ModelType.Date => DateTime.FromOADate(value.Number).ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture),
        _ => ModelFacts.Text(value),
    };

    /// <summary>The distinct values of a column in the order field lists show them in.</summary>
    static List<ModelValue> Shown(ModelColumn column)
    {
        var texts = ModelTexts.Order(column.Table.Model.Language);
        var keys = Keys(column, texts);
        return [.. Values(column.Data).Order(Comparer<ModelValue>.Create((a, b) => Compare(a, b, keys, texts)))];
    }

    static IEnumerable<ModelValue> Values(ModelData data) =>
        Enumerable.Range(0, data.Count).Select(row => data[row]).DistinctBy(ColumnNumbers.Key);

    /// <summary>For each value of a column sorted by another the value of that.</summary>
    static Dictionary<ModelValue, ModelValue>? Keys(ModelColumn column, Comparison<string> texts)
    {
        if (column.SortBy is not { } by)
            return null;
        var keys = new Dictionary<ModelValue, ModelValue>();
        for (var row = 0; row < column.Data.Count; row++)
            keys.TryAdd(ColumnNumbers.Key(column.Data[row]), by.Data[row]);
        return keys;
    }

    static int Compare(ModelValue a, ModelValue b, Dictionary<ModelValue, ModelValue>? keys, Comparison<string> texts)
    {
        var order = keys == null ? 0 : ColumnNumbers.Compare(keys[ColumnNumbers.Key(a)], keys[ColumnNumbers.Key(b)], texts);
        return order != 0 ? order : ColumnNumbers.Compare(a, b, texts);
    }

    /// <summary>The members of each level, those below one member after those below the one before, and last the blank one that rows of other tables belong to.</summary>
    static IEnumerable<string> Members(ModelHierarchy hierarchy)
    {
        var last = IsBroken(hierarchy.Table) ? new[] { ModelValue.Blank } : [];
        var texts = ModelTexts.Order(hierarchy.Table.Model.Language);
        var rows = Enumerable.Range(0, hierarchy.Table.Rows).ToList();
        var groups = new List<List<int>> { rows };
        foreach (var (name, column) in hierarchy.Levels)
        {
            var keys = Keys(column, texts);
            var data = column.Data;
            groups = [.. groups.SelectMany(g => g.GroupBy(row => ColumnNumbers.Key(data[row]))
                .OrderBy(m => data[m.First()], Comparer<ModelValue>.Create((a, b) => Compare(a, b, keys, texts))).Select(m => m.ToList()))];
            if (groups.Count > Most)
                yield break;
            yield return Level(hierarchy.ToString(), name, groups.Select(g => data[g[0]]).Concat(last).Select(Member));
        }
    }
}
