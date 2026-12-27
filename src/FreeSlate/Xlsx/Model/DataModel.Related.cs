using FreeSlate.Xlsx.Model.Dax;
using FreeSlate.Xlsx.Pivot;

namespace FreeSlate.Xlsx.Model;

partial class DataModel
{
    /// <summary>From this similarity on two words count as the same (0 to 1).</summary>
    const double Alike = 0.75;

    /// <summary>The rows, and the values, that may lack a key of all the rows and values there are.</summary>
    const double RowsWithoutKey = 0.02, ValuesWithoutKey = 0.05;

    /// <summary>
    /// Looks for the relationships a pivot table needs and makes them, as Excel's "Auto-Detect" does: where the table shows a measure of one table and fields of another that no relationship joins, so
    /// that it repeats the total for each of its rows. Two columns belong together by their names (Orders[Town], Orders[TownId] or Orders[City] and Towns[Id] or Towns[City]); the best pair of two tables
    /// is taken if the second column holds each value once and nearly all of the first. Other tables of the model may lie between the two.
    /// </summary>
    /// <returns>The relationships that were made; none where nothing was missing or found.</returns>
    /// <exception cref="ArgumentException">The table shows no fields of this model.</exception>
    public IReadOnlyList<ModelRelationship> DetectRelationships(PivotTable table)
    {
        ArgumentNullException.ThrowIfNull(table);
        if (!table.IsOnModel || table.Sheet.Workbook != Book)
            throw new ArgumentException("The pivot table is not over this data model.", nameof(table));
        var entries = table.Fields.Where(f => f.Orientation != PivotAxis.None).Select(f => f.Meaning?.Entry).OfType<ModelEntry>().Concat(table.DataFields.Select(f => ModelFields.Of(table.Cache).Find(table.Cache.Fields[table.Definition.DataFields[f.Index].Field].Name)?.Entry).OfType<ModelEntry>())
            .Distinct().ToList();
        var shown = entries.Where(e => !e.IsMeasure).Select(e => e.Table).OfType<ModelTable>().Distinct().ToList();
        var made = new List<ModelRelationship>();
        foreach (var start in entries.Where(e => e.IsMeasure).Select(e => e.Table).OfType<ModelTable>().Distinct())
        {
            foreach (var end in shown.Where(t => t != start))
            {
                if (Led(start, r => r.Active).Contains(end))
                    continue;
                foreach (var (from, to) in Way(start, end))
                    made.Add(Relate(from, to));
            }
        }
        return made;
    }

    /// <summary>The shortest way from a table to another over relationships there are and ones that could be: the pairs of columns that are still to be related; none where no way leads there.</summary>
    List<(ModelColumn From, ModelColumn To)> Way(ModelTable start, ModelTable end)
    {
        var before = new Dictionary<ModelTable, (ModelTable Table, (ModelColumn From, ModelColumn To)? Pair)>();
        var open = new Queue<ModelTable>([start]);
        while (open.TryDequeue(out var at) && !before.ContainsKey(end))
        {
            foreach (var next in tables.Where(t => t != start && t != at && !before.ContainsKey(t)).ToList())
            {
                if (relationships.Exists(r => r.Active && r.From.Table == at && r.To.Table == next))
                    before[next] = (at, null);
                else if (!Led(next, _ => true).Contains(at) && !relationships.Exists(r => r.From.Table == at && r.To.Table == next) && Pair(at, next) is { } pair)
                    before[next] = (at, pair);
                else
                    continue;
                open.Enqueue(next);
            }
        }
        var pairs = new List<(ModelColumn, ModelColumn)>();
        for (var at = end; before.TryGetValue(at, out var step); at = step.Table)
        {
            if (step.Pair is { } pair)
                pairs.Insert(0, pair);
        }
        return pairs;
    }

    /// <summary>The columns by which the rows of a table belong to those of another: the pair whose names fit best, if its values do.</summary>
    (ModelColumn From, ModelColumn To)? Pair(ModelTable many, ModelTable one)
    {
        var (best, fit) = (default((ModelColumn From, ModelColumn To)?), 0.0);
        foreach (var from in many.Columns.Where(IsKey))
        {
            foreach (var to in one.Columns.Where(c => c.Type == from.Type && IsKey(c)))
            {
                if (Fit(from.Name, to.Name, one.Name) is var said && said > fit)
                    (best, fit) = ((from, to), said);
            }
        }
        return best is { } pair && pair.To.KeyFault == null && Holds(pair.From.Data, pair.To.Data, ModelStore.Of(this).Collation) ? best : null;

        static bool IsKey(ModelColumn column) => column.Type is ModelType.Text or ModelType.WholeNumber or ModelType.Date;
    }

    /// <summary>
    /// How well the name of a column fits that of a key and of the key's table: 0 for not at all. Measured on pairs: Town, T, Tower and Town_Id fit the table Towns, Total does not; Code fits Town Code;
    /// TownId fits the Id of Towns better than Id does.
    /// </summary>
    static double Fit(string name, string key, string table)
    {
        var words = Words(name);
        var (keyShare, tableShare) = (Share(Words(key), words), Share(Words(table), words));
        if (keyShare < 0.5 && tableShare < 0.5)
            return 0;
        var own = words.Count == 0 ? 0 : words.Average(w => Math.Max(Best(w, Words(key)), Best(w, Words(table))));
        return own + keyShare + tableShare / 2 + (string.Equals(name, key, StringComparison.OrdinalIgnoreCase) ? 0.01 : 0);

        static double Best(string word, List<string> others) => others.Select(o => Similarity(word, o)).Where(s => s >= Alike).DefaultIfEmpty(0).Max();

        // How many of the words are said by the others too.
        static double Share(List<string> words, List<string> others) => words.Count == 0 ? 0 : words.Average(w => Best(w, others));
    }

    /// <summary>The words of a name: they begin at capital letters behind small ones, at digits, and behind signs and blanks (FK_Town, Town Id, TownId).</summary>
    static List<string> Words(string name)
    {
        var words = new List<string>();
        var start = 0;
        for (var i = 0; i <= name.Length; i++)
        {
            var isIn = i < name.Length && char.IsLetterOrDigit(name[i]);
            if (isIn && (i == start || !(char.IsUpper(name[i]) && char.IsLower(name[i - 1])) && char.IsDigit(name[i]) == char.IsDigit(name[i - 1])))
                continue;
            if (i > start)
                words.Add(name[start..i].ToUpperInvariant());
            start = isIn ? i : i + 1;
        }
        return words;
    }

    /// <summary>
    /// How alike two words are (Jaro's measure with Winkler's preference for equal beginnings): the letters both have at about the same place, and how many of these are in another order.
    /// Words that begin otherwise are not alike (measured: Ownt is not, Tawnz is like Towns).
    /// </summary>
    static double Similarity(string a, string b)
    {
        if (a == b)
            return 1;
        if (a[0] != b[0])
            return 0;
        var reach = Math.Max(Math.Max(a.Length, b.Length) / 2 - 1, 0);
        var taken = new bool[b.Length];
        var (ofA, places) = (new List<char>(), new List<int>());
        for (var i = 0; i < a.Length; i++)
        {
            for (var k = Math.Max(0, i - reach); k <= Math.Min(b.Length - 1, i + reach); k++)
            {
                if (taken[k] || a[i] != b[k])
                    continue;
                taken[k] = true;
                ofA.Add(a[i]);
                places.Add(k);
                break;
            }
        }
        double same = ofA.Count;
        places.Sort();
        var moved = places.Where((k, i) => b[k] != ofA[i]).Count() / 2;
        var alike = (same / a.Length + same / b.Length + (same - moved) / same) / 3;
        var begin = 0;
        while (begin < Math.Min(4, Math.Min(a.Length, b.Length)) && a[begin] == b[begin])
            begin++;
        return alike + 0.1 * begin * (1 - alike);
    }

    /// <summary>Whether a key has the values of a column but for a few: at most one row of fifty and one value of twenty may lack theirs (measured on 200 rows and fewer).</summary>
    static bool Holds(ModelData values, ModelData keys, IEqualityComparer<ModelValue> equal)
    {
        var known = new HashSet<ModelValue>(equal);
        foreach (var key in keys.Distinct)
            known.Add(key);
        var lacks = new bool[values.Distinct.Length];
        var (missing, all) = (0, 0);
        var used = new bool[lacks.Length];
        foreach (var code in values.Codes)
            used[code] = true;
        for (var i = 1; i < lacks.Length; i++)
        {
            if (!used[i])
                continue;
            all++;
            if (!known.Contains(values.Distinct[i]))
                (lacks[i], missing) = (true, missing + 1);
        }
        if (all == 0 || missing > all * ValuesWithoutKey)
            return false;
        var rows = 0;
        foreach (var code in values.Codes)
            rows += lacks[code] ? 1 : 0;
        return rows <= values.Count * RowsWithoutKey;
    }
}
