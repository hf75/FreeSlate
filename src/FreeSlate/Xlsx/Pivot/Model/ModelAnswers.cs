using FreeSlate.Xlsx.Calc.Cubes;
using FreeSlate.Xlsx.Model;

namespace FreeSlate.Xlsx.Pivot;

/// <summary>
/// The items and values of a pivot table on the data model: what the model answers to the table's query (<see cref="ModelQuery"/>), the tuples of
/// each axis put together to a tree of members.
/// </summary>
sealed class ModelAnswers : PivotAnswers
{
    /// <summary>A member on an axis, within those around it.</summary>
    public sealed class Item
    {
        /// <summary>The member; null for the root, which is the total of all.</summary>
        public MdxMember? Member;

        /// <summary>The hierarchy and the level of the member.</summary>
        public ModelEntry? Entry;
        public int Level;

        public Item? Parent;

        /// <summary>The members inside it, in the order the model gives them.</summary>
        public readonly List<Item> Inside = [];

        readonly Dictionary<(ModelEntry, string), Item> named = [];

        /// <summary>The tuples of the axis the item is, by the data fields where these stand on the axis; -1 for none.</summary>
        public readonly Dictionary<int, int> Tuples = [];

        public Item Get(ModelEntry entry, MdxMember member, int level)
        {
            if (!named.TryGetValue((entry, member.UniqueName), out var item))
            {
                named[(entry, member.UniqueName)] = item = new Item { Member = member, Entry = entry, Level = level, Parent = this };
                Inside.Add(item);
            }
            // A set in its own order may name a member again (measured: make 57, "a set in its own order").
            else if (entry.Set is { KeepsOrder: true, Hierarchies.Count: 1 } && Inside[^1] != item)
                Inside.Add(item);
            return item;
        }

        public Item? Find(ModelEntry entry, string name) => named.GetValueOrDefault((entry, name));

        /// <summary>
        /// The members that show inside it. A member that is open shows those below it and has the hierarchies inside with them, a closed one shows
        /// these itself (measured: make 41, "a hierarchy with a field inside").
        /// </summary>
        public IEnumerable<Item> Shown
        {
            get
            {
                if (Inside.Count == 0)
                    return [];
                var below = Inside.Find(i => i.Entry == Entry);
                var entry = below != null ? Entry : Inside[0].Entry;
                return Inside.Where(i => i.Entry == entry);
            }
        }
    }

    readonly PivotTable table;

    /// <summary>What the table shows, by the names it had when the model was asked.</summary>
    public ModelView View { get; }

    public string Query { get; }

    /// <summary>The state of the model that answered.</summary>
    public int Version { get; }

    public Item Rows { get; } = new();
    public Item Columns { get; } = new();

    readonly MdxResult result;
    readonly bool turned;

    /// <summary>Has the model answer what a table shows.</summary>
    public ModelAnswers(PivotTable table, ModelView view)
    {
        (this.table, View) = (table, view);
        var model = table.Workbook.Model;
        (Query, Version) = (ModelQuery.Text(view, whole: true), model.Version);
        result = model.EvaluateMdx(Query);
        var (rows, columns) = (Stands(view.Rows), Stands(view.Columns));
        // The rows are the first axis where nothing stands on the columns.
        turned = rows && !columns;
        if (columns)
            Read(Columns, view.Columns, 0);
        else
            Columns.Tuples[0] = 0;
        if (rows)
            Read(Rows, view.Rows, columns ? 1 : 0);
        else
            Rows.Tuples[0] = 0;

        bool Stands(List<ModelView.Part> parts) => parts.Exists(p => p.Entry != null && p.Levels.Length > 0) || parts.Exists(p => p.Entry == null) && view.Data.Count > 1;
    }

    /// <summary>Refuses a table with a value that cannot be calculated, as Excel does not show it either (measured: make 41, "a measure that fails").</summary>
    /// <exception cref="InvalidOperationException">A measure fails.</exception>
    public void Check()
    {
        foreach (var cell in result.Cells)
        {
            if (cell.Error is { } error)
                throw new InvalidOperationException($"The data model gives no values for the PivotTable report: {error.Message}");
        }
    }

    void Read(Item root, List<ModelView.Part> parts, int axis)
    {
        var (hierarchies, tuples) = (result.Axes[axis].Hierarchies, result.Axes[axis].Tuples);
        // A hierarchy may be one of those a set's members are of: then the place among these is the level.
        var entries = hierarchies.Select(h => parts.Find(p => p.Entry != null && (Is(p.Entry, h) || p.Entry.Set?.Hierarchies.Exists(e => Is(e, h)) == true))?.Entry).ToArray();
        var levels = hierarchies.Select((h, i) => entries[i]?.Set?.Hierarchies.FindIndex(e => Is(e, h)) + 1 ?? 0).ToArray();
        for (var t = 0; t < tuples.Count; t++)
        {
            var (at, data, total, shown) = (root, 0, false, true);
            for (var h = 0; h < entries.Length && shown; h++)
            {
                var member = tuples[t][h];
                if (entries[h] is not { } entry)
                {
                    data = Math.Max(View.Data.FindIndex(d => string.Equals(d.Unique, member.UniqueName, StringComparison.OrdinalIgnoreCase)), 0);
                    continue;
                }
                if (member.Depth == 0)
                {
                    total = true;
                    continue;
                }
                // The members of an inner hierarchy across all of the one around them are not shown.
                shown = !total;
                if (shown)
                    at = levels[h] > 0 ? at.Get(entry, member, levels[h]) : Down(at, entry, member);
            }
            if (shown)
                at.Tuples.TryAdd(data, t);
        }

        static Item Down(Item at, ModelEntry entry, MdxMember member) =>
            (member.Parent is { Depth: > 0 } parent ? Down(at, entry, parent) : at).Get(entry, member, member.Depth);

        static bool Is(ModelEntry entry, string hierarchy) => string.Equals(entry.Unique, hierarchy, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>Sets have a total, and one for a member of the first of several hierarchies, only where the member of all is among theirs (measured: make 57, "a set of pairs side by side").</summary>
    public override bool Total(bool rows, PivotLayout.Node node) =>
        !(rows ? View.Rows : View.Columns).Exists(p => p.Entry?.Set != null) || Find(node, rows) is { Tuples.Count: > 0 };

    // ------------------------------------------------------------------------------------------------------------
    // For the layout

    readonly Dictionary<int, string[]> names = [];
    readonly Dictionary<PivotLayout.Node, Item?> found = new(ReferenceEqualityComparer.Instance);
    List<(ModelEntry Entry, int Level)?>? fields;

    /// <summary>Forgets how the table numbers its fields and items: it was written anew.</summary>
    public void Renumbered()
    {
        names.Clear();
        found.Clear();
        fields = null;
    }

    string[] Names(int field)
    {
        if (!names.TryGetValue(field, out var known))
            names[field] = known = ModelView.Names(table.Cache.Fields[field]);
        return known;
    }

    (ModelEntry Entry, int Level)? Field(int field)
    {
        if (fields == null)
        {
            var model = ModelFields.Of(table.Cache);
            fields = [.. table.Cache.Fields.Select(f => model.Find(f.Name))];
        }
        return (uint)field < (uint)fields.Count ? fields[field] : null;
    }

    /// <summary>The member an item of the layout stands for.</summary>
    Item? Find(PivotLayout.Node node, bool rows)
    {
        if (node.Parent == null)
            return rows ? Rows : Columns;
        if (found.TryGetValue(node, out var known))
            return known;
        var items = table.Definition.Fields[node.Field].Items;
        var name = Names(node.Field).ElementAtOrDefault(items[node.Place].Index) ?? "";
        return found[node] = Find(node.Parent, rows) is { } around && Field(node.Field) is { } field ? around.Find(field.Entry, name) : null;
    }

    public override IEnumerable<int> Items(bool rows, PivotLayout.Node around, int field)
    {
        if (Find(around, rows) is not { } item || Field(field) is not { } of)
            return [];
        var definition = table.Definition.Fields[field];
        var places = new Dictionary<string, int>(StringComparer.Ordinal);
        var all = Names(field);
        for (var p = 0; p < definition.Items.Count; p++)
        {
            if (definition.Items[p].Type == "data" && (uint)definition.Items[p].Index < (uint)all.Length)
                places.TryAdd(all[definition.Items[p].Index], p);
        }
        var shown = item.Shown.Where(i => i.Entry == of.Entry && i.Level == of.Level && places.ContainsKey(i.Member!.UniqueName)).Select(i => (Item: i, Place: places[i.Member!.UniqueName])).ToList();
        if (definition.SortType == "manual")
            return shown.Select(s => s.Place);
        var descending = definition.SortType == "descending";
        // By labels the items stand in the table's list as they are to be; by values the totals across the other axis count.
        if (definition.SortByData < 0 || definition.SortByData >= View.Data.Count)
            return shown.OrderBy(s => s.Place).Select(s => s.Place);
        var other = rows ? Columns : Rows;
        var keyed = shown.Select((s, i) => (s.Place, Index: i, Value: Cell(rows ? s.Item : other, rows ? other : s.Item, definition.SortByData) is { Error: null, Value: { IsBlank: false, Kind: not ModelValue.TextKind } value } ? value.Number : double.NegativeInfinity)).ToList();
        keyed.Sort((a, b) =>
        {
            var order = a.Value.CompareTo(b.Value);
            if (order == 0)
                order = a.Index.CompareTo(b.Index);
            return descending ? -order : order;
        });
        return keyed.Select(k => k.Place);
    }

    public override int Next(bool rows, PivotLayout.Node around, List<int> onAxis, int level)
    {
        if (Find(around, rows)?.Shown.FirstOrDefault() is not { } first)
            return onAxis.Count;
        for (var l = level; l < onAxis.Count; l++)
        {
            if (onAxis[l] >= 0 && Field(onAxis[l]) is { } field && field.Entry == first.Entry && field.Level == first.Level)
                return l;
        }
        return onAxis.Count;
    }

    public override bool? Closed(bool rows, PivotLayout.Node node) => Find(node, rows) is not { } item || item.Inside.Count == 0;

    MdxCell Cell(Item row, Item column, int data)
    {
        var (r, c) = (row.Tuples.GetValueOrDefault(View.ValuesOnRows ? data : 0, -1), column.Tuples.GetValueOrDefault(View.ValuesOnColumns ? data : 0, -1));
        if (r < 0 || c < 0)
            return default;
        return result.Axes.Count switch
        {
            0 => result.Cells[0],
            1 => result.Cells[turned ? r : c],
            _ => result.Cells[c + r * result.Axes[0].Tuples.Count],
        };
    }

    public override CellValue Value(PivotLayout layout, PivotLayout.Line row, PivotLayout.Line column, int data) => layout.Shown(row.Node, column.Node, data);

    /// <summary>The value of a measure where two items meet; an error where the measure fails.</summary>
    public override CellValue Plain(PivotLayout.Node row, PivotLayout.Node column, int data)
    {
        if (Find(row, rows: true) is not { } r || Find(column, rows: false) is not { } c)
            return default;
        var cell = Cell(r, c, data);
        return cell.Error != null ? CellError.NotAvailable : Shown(cell.Value);
    }

    /// <summary>A value of the model in a cell.</summary>
    public static CellValue Shown(in ModelValue value) => value.Kind switch
    {
        0 or ModelValue.BinaryKind => default,
        ModelValue.TextKind => value.Text,
        ModelValue.LogicalKind => value.Logical,
        _ when !double.IsFinite(value.Number) => CellError.Number,
        _ => value.Number,
    };

    public override int? Format(PivotLayout.Node row, PivotLayout.Node column, int data)
    {
        // The measure's format holds for all its cells, also for those without a value; not for ranks (measured: "a rank").
        if (table.Definition.DataFields[data].ShowAs is PivotShowAs.RankAscending or PivotShowAs.RankDescending)
            return 0;
        // Where a set leaves out the total there is no value to show (measured: make 57, "a set inside a field").
        if (!Total(true, row) || !Total(false, column))
            return 0;
        if (View.Data.ElementAtOrDefault(data)?.Measure is not { } measure)
            return null;
        return Number(table.Workbook, measure.Format);
    }

    public override string? ServerFormat(int data) => View.Data.ElementAtOrDefault(data)?.Measure?.Format is { Length: > 0 } format ? format : null;

    /// <summary>The number of the format cells show a measure in (measured: make 41, "measures of all types").</summary>
    public static int Number(Workbook book, string format)
    {
        var known = CubeFormat.Of(format);
        if (known.BuiltIn is { } id)
            return id;
        if (known.Code is not { } code)
            return 0;
        // #,0.00 is written as Excel's own #,##0.00, a minus as a sign that stands as it is.
        code = code.Replace("#,0", "#,##0", StringComparison.Ordinal);
        var written = new System.Text.StringBuilder();
        var quoted = false;
        for (var i = 0; i < code.Length; i++)
        {
            if (code[i] == '"')
                quoted = !quoted;
            else if (code[i] == '\\' && !quoted && i + 1 < code.Length)
            {
                written.Append(code, i++, 2);
                continue;
            }
            else if (code[i] == '-' && !quoted)
                written.Append('\\');
            written.Append(code[i]);
        }
        return book.Styles.EnsureNumberFormat(written.ToString());
    }
}
