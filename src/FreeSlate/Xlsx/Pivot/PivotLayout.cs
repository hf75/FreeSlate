using System.Xml.Linq;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Pivot;

/// <summary>
/// A pivot table laid out as Excel's refresh lays it out: the lines of its row and column fields with their subtotals,
/// blank lines and grand totals (the definition's rowItems and colItems), its place on the sheet (location), and its
/// cells: captions, labels and values with their formats, and the filters above it.
/// </summary>
sealed partial class PivotLayout
{
    /// <summary>An item on an axis: the records of its own and the items of the next field inside it.</summary>
    internal sealed class Node
    {
        /// <summary>The table field; -1 for the root, which stands for all records.</summary>
        public int Field = -1;

        /// <summary>The item's place among the field's items in the definition.</summary>
        public int Place = -1;

        /// <summary>The place of the node's field among the axis's fields (the values field counted); -1 for the root.</summary>
        public int Level = -1;

        public Node? Parent;
        public readonly List<Node> Children = [];

        /// <summary>The records of the item, in the order of the cache.</summary>
        public readonly List<int> Records = [];

        /// <summary>Whether the item is collapsed: shown without the items inside it.</summary>
        public bool Collapsed;

        /// <summary>Whether a formula makes the item of others: its records are those of all of them, to know what lies inside it.</summary>
        public bool Calculated;

        public int Id;
    }

    /// <summary>A step of a line's way down an axis: an item, or a data field where the data fields stand on the axis.</summary>
    internal readonly record struct Step(Node? Node, int Data);

    /// <summary>A line of an axis: a row of the table, or a column; an item of rowItems or colItems.</summary>
    internal sealed class Line
    {
        /// <summary>"data" for an item's line, the subtotal's type (default, sum, countA …), "blank" or "grand".</summary>
        public string Type = "data";

        /// <summary>The steps from the axis's first field to the line's last one; empty for a grand total.</summary>
        public List<Step> Path = [];

        /// <summary>The number of steps the line has in common with the line before it (r).</summary>
        public int Repeat;

        /// <summary>The data field the line shows (i); -1 where the data fields are not on the line's axis.</summary>
        public int Data = -1;

        /// <summary>The item whose records the line summarizes; the root for a grand total and a line of no field.</summary>
        public Node Node = null!;

        /// <summary>The function of a subtotal of its own (not the automatic one).</summary>
        public PivotFunction? Function;

        /// <summary>Whether the line shows values (a parent's line does only where it shows its subtotal).</summary>
        public bool Values = true;

        /// <summary>Whether the line is a total of the innermost field's items across those around them, below all others.</summary>
        public bool Block;

        /// <summary>The x values written for the line: an item's place or a data field's for each step from Repeat on.</summary>
        public List<int> X = [];
    }

    internal sealed class Axis
    {
        public bool Rows;

        /// <summary>The axis's fields, the values field as -2 where the data fields stand on the axis.</summary>
        public List<int> Fields = [];

        /// <summary>The place of the values field among the axis's fields; -1 where it is not on the axis.</summary>
        public int DataLevel = -1;

        public Node Root = new();
        public List<Line> Lines = [];

        /// <summary>The place of the last field that is no values field; -1 for none.</summary>
        public int LastReal = -1;
    }

    readonly PivotTable table;
    readonly PivotDefinition definition;
    readonly PivotCache cache;
    readonly IReadOnlyList<PivotCacheField> cacheFields;
    readonly PivotRecords records;

    /// <summary>What gives the items and values of a table without records; null where the layout makes them of the records.</summary>
    readonly PivotAnswers? answers;

    readonly Workbook book;
    readonly PivotWords words;
    readonly int dataCount;
    readonly int[]?[] places;
    int nodes;

    internal Axis Rows { get; }
    internal Axis Columns { get; }

    /// <summary>The records the table summarizes: those its filters let through.</summary>
    internal List<int> Included { get; private set; }

    /// <summary>The records whose items the axes show; null for tables that are answered by others.</summary>
    readonly List<int>? onRows, onColumns;

    bool HasValueFilter(IReadOnlyList<int> fields) => definition.Filters.Any(f => f.OfValues && f.Criteria != null && fields.Contains(f.Field) && (uint)f.Data < (uint)dataCount);

    PivotLayout(PivotTable table)
    {
        this.table = table;
        definition = table.Definition;
        onlyCounts = definition.DataFields.All(d => d.Function is PivotFunction.Count or PivotFunction.CountNumbers);
        cache = table.Cache;
        cacheFields = cache.Fields;
        answers = table.Answers;
        records = answers != null ? PivotRecords.Empty(cacheFields.Count) : cache.Records;
        book = table.Workbook;
        words = PivotWords.For(book.Culture);
        dataCount = definition.DataFields.Count;
        if (definition.Fields.Count > cacheFields.Count)
            throw new InvalidDataException($"The pivot table {definition.Name} has more fields than its cache.");
        places = new int[]?[definition.Fields.Count];
        ReadItemFormulas();
        Included = [];
        if (answers == null)
        {
            Included = Filter();
            var all = Included;
            FilterValues();
            // Filters of values take no items from the other axis: its items are those of all records that labels and pages let through (measured: vbaexcel3/18). Where both axes have such
            // filters, which nobody measured, each has the items of the records left.
            var (ofRows, ofColumns) = (HasValueFilter(definition.RowFields), HasValueFilter(definition.ColumnFields));
            (onRows, onColumns) = (ofColumns && !ofRows ? all : Included, ofRows && !ofColumns ? all : Included);
        }
        Rows = MakeAxis(rows: true);
        Columns = MakeAxis(rows: false);
    }

    /// <summary>Excel's words where a pivot table would lie over another.</summary>
    internal const string Overlap = "A PivotTable report cannot overlap another PivotTable report.";

    /// <summary>
    /// Lays tables out from their definitions and their caches: the lines, the places and the cells, written into the
    /// sheets and the definitions. All of them are worked out, and what lies in their way is looked for, before the first
    /// cell changes.
    /// </summary>
    /// <param name="tables">The tables, each with the cells it filled before; null for a new one.</param>
    public static void Apply(IReadOnlyList<(PivotTable Table, List<RangeRef>? Before)> tables)
    {
        ModelRenewal.Run([.. tables.Select(t => t.Table)]);
        var layouts = new List<(PivotLayout Layout, List<RangeRef>? Before)>(tables.Count);
        foreach (var (table, before) in tables)
        {
            table.Sheet.Load();
            var layout = new PivotLayout(table);
            layout.Geometry();
            // The values first: a calculated field's formula is calculated while the sheets are as they were.
            layout.cells = layout.ValueCells();
            layouts.Add((layout, before));
        }
        foreach (var (layout, before) in layouts)
        {
            var sheet = layout.table.Sheet;
            var range = layout.Taken;
            foreach (var other in sheet.PivotTables)
            {
                if (ReferenceEquals(other, layout.table))
                    continue;
                var taken = layouts.Find(l => ReferenceEquals(l.Layout.table, other)).Layout?.Taken ?? other.TableRange;
                if (taken.Intersects(range))
                    throw new InvalidOperationException(Overlap);
            }
            var filled = layout.Filled;
            if (before != null && filled.TrueForAll(f => before.Exists(b => b.Contains(f))))
                continue;
            if (sheet.Workbook.Tables.Any(t => ReferenceEquals(t.Sheet, sheet) && filled.Exists(t.Range.Intersects)))
                throw new InvalidOperationException("A PivotTable report cannot overlap a table.");
            if (sheet.Arrays.Values.Any(a => filled.Exists(a.Range.Intersects)))
                throw new InvalidOperationException(Editing.Refusals.Array);
            // What is merged in the table itself are its own labels.
            if (sheet.MergedRanges.Any(m => filled.Exists(m.Intersects) && before?.Exists(b => b.Contains(m)) != true))
                throw new InvalidOperationException(Editing.Refusals.Merged);
        }
        foreach (var (layout, before) in layouts)
        {
            if (before == null)
                continue;
            var sheet = layout.table.Sheet;
            if (sheet.MergedRanges.Count > 0)
                Editing.RangeEditor.Unmerge(sheet, m => before.Exists(b => b.Contains(m)));
            before.ForEach(sheet.ClearPivotCells);
        }
        foreach (var (layout, _) in layouts)
        {
            layout.Write();
            layout.table.Workbook.LaidOut(layout.table);
        }
    }

    // ------------------------------------------------------------------------------------------------------------
    // Records and items

    /// <summary>For each record the place of its item among a table field's items; -1 where it has none there.</summary>
    internal int[] Places(int field)
    {
        if (places[field] is { } known)
            return known;
        var items = definition.Fields[field].Items;
        var tableItems = cacheFields[field].TableItems;
        var placeOf = new int[tableItems.Count];
        Array.Fill(placeOf, -1);
        for (var p = 0; p < items.Count; p++)
        {
            var index = items[p].Index;
            if (items[p].Type == "data" && (uint)index < (uint)placeOf.Length && placeOf[index] < 0)
                placeOf[index] = p;
        }
        var count = records.Count;
        var result = new int[count];
        var grouping = Grouping(field);
        for (var r = 0; r < count; r++)
        {
            var item = CacheItem(r, field, grouping);
            result[r] = (uint)item < (uint)placeOf.Length ? placeOf[item] : -1;
        }
        return places[field] = result;
    }

    /// <summary>A field's grouping where it groups by ranges or into named groups; null for a field without one.</summary>
    PivotGroup? Grouping(int field)
    {
        var group = cacheFields[field].Group;
        if (group == null)
            return null;
        if (group.Discrete.Length > 0 || group.Element.Element(group.Element.Name.Namespace + "rangePr") != null)
            return group;
        return null;
    }

    readonly Dictionary<int, Dictionary<PivotValue, int>> lookups = [];

    /// <summary>The item of a field's (shared or group items) a record has; -1 for none.</summary>
    int CacheItem(int record, int field, PivotGroup? group)
    {
        if (group == null)
            return SharedItem(record, field);
        var baseField = group.BaseField;
        if (group.Discrete.Length > 0)
        {
            if (baseField == field || (uint)baseField >= (uint)cacheFields.Count)
                return -1;
            var item = SharedItem(record, baseField);
            return (uint)item < (uint)group.Discrete.Length ? group.Discrete[item] : -1;
        }
        if ((uint)baseField >= (uint)cacheFields.Count)
            return -1;
        var value = records.Value(record, baseField, cacheFields[baseField].Items);
        return PivotGrouping.Item(group, value, book.Date1904);
    }

    /// <summary>The shared item of a field a record has: the one it names, or the one equal to its own value.</summary>
    int SharedItem(int record, int field)
    {
        var item = records.Item(record, field);
        if (item >= 0 || !records.Holds(field))
            return item;
        var value = records.Value(record, field, cacheFields[field].Items);
        if (!lookups.TryGetValue(field, out var lookup))
        {
            lookup = new Dictionary<PivotValue, int>(PivotValueComparer.Instance);
            var shared = cacheFields[field].Items;
            for (var i = 0; i < shared.Count; i++)
                lookup.TryAdd(shared[i], i);
            lookups[field] = lookup;
        }
        return lookup.TryGetValue(value, out var found) ? found : -1;
    }

    /// <summary>The records the filters let through: the items shown of the fields on rows, columns and filters, the item chosen of a filter.</summary>
    List<int> Filter()
    {
        var tests = new List<(int[] Places, bool[] Hidden, int Chosen)>();
        for (var f = 0; f < definition.Fields.Count; f++)
        {
            var field = definition.Fields[f];
            if (field.Axis == PivotAxis.None || f == apart)
                continue;
            var hidden = Hidden(f);
            var chosen = -1;
            if (field.Axis == PivotAxis.Page)
            {
                // A filter shows the item chosen, or the items it does not hide.
                if (definition.PageFields.FirstOrDefault(p => p.Field == f) is { Item: >= 0 } page)
                    chosen = page.Item;
                if (chosen < 0 && !hidden.Any(h => h))
                    continue;
            }
            tests.Add((Places(f), hidden, chosen));
        }
        Sliced(tests);
        var included = new List<int>(records.Count);
        for (var r = 0; r < records.Count; r++)
        {
            var ok = true;
            foreach (var (fieldPlaces, hidden, chosen) in tests)
            {
                var place = fieldPlaces[r];
                if (place < 0 || place < hidden.Length && hidden[place] || chosen >= 0 && place != chosen)
                {
                    ok = false;
                    break;
                }
            }
            if (ok)
                included.Add(r);
        }
        return included;
    }

    // ------------------------------------------------------------------------------------------------------------
    // Axes

    Axis MakeAxis(bool rows)
    {
        var axis = new Axis { Rows = rows, Fields = [.. rows ? definition.RowFields : definition.ColumnFields] };
        // Only fields the table has, and the values field only where there are data fields to stand for.
        axis.Fields.RemoveAll(f => f == -2 ? dataCount == 0 : (uint)f >= (uint)definition.Fields.Count);
        axis.DataLevel = axis.Fields.IndexOf(-2);
        axis.LastReal = axis.Fields.FindLastIndex(f => f >= 0);
        axis.Root = new Node { Id = nodes++ };
        axis.Root.Records.AddRange((rows ? onRows : onColumns) ?? Included);
        Grow(axis, axis.Root, 0);
        Lines(axis);
        return axis;
    }

    /// <summary>The items inside a node: those of the next field that have records, in the order of the field's items.</summary>
    void Grow(Axis axis, Node node, int level)
    {
        while (level < axis.Fields.Count && axis.Fields[level] < 0)
            level++;
        if (answers != null && level < axis.Fields.Count)
            level = answers.Next(axis.Rows, node, axis.Fields, level);
        if (level >= axis.Fields.Count)
            return;
        var field = axis.Fields[level];
        var definitionField = definition.Fields[field];
        if (answers != null)
        {
            foreach (var place in answers.Items(axis.Rows, node, field))
            {
                if ((uint)place < (uint)definitionField.Items.Count)
                    Put(place, new Node { Field = field, Place = place, Level = level, Parent = node, Id = nodes++ });
            }
            return;
        }
        var fieldPlaces = Places(field);
        var children = new Dictionary<int, Node>();
        foreach (var r in node.Records)
        {
            var place = fieldPlaces[r];
            if (place < 0)
                continue;
            if (!children.TryGetValue(place, out var child))
                children[place] = child = new Node { Field = field, Place = place, Level = level, Parent = node, Id = nodes++ };
            child.Records.Add(r);
        }
        var hidden = Hidden(field);
        for (var p = 0; p < definitionField.Items.Count; p++)
        {
            var item = definitionField.Items[p];
            if (item.Type != "data" || hidden[p])
                continue;
            if (IsCalculated(field, item))
            {
                children[p] = new Node { Field = field, Place = p, Level = level, Parent = node, Id = nodes++, Calculated = true };
                children[p].Records.AddRange(node.Records);
            }
            if (!children.TryGetValue(p, out var child))
            {
                if (!definitionField.ShowAll || item.Missing)
                    continue;
                child = new Node { Field = field, Place = p, Level = level, Parent = node, Id = nodes++ };
            }
            Put(p, child);
        }
        if (definitionField.SortByData >= 0 && definitionField.SortType != "manual" && definitionField.SortByData < dataCount)
            SortByValue(node, definitionField.SortByData, definitionField.SortItems, definitionField.SortType == "descending");

        void Put(int place, Node child)
        {
            child.Collapsed = level < axis.LastReal && (answers?.Closed(axis.Rows, child) ?? !definitionField.Items[place].ShowDetail);
            node.Children.Add(child);
            if (nodes > MaxNodes)
                throw new InvalidOperationException($"The pivot table {definition.Name} has more items than a sheet has room for.");
            if (!child.Collapsed)
                Grow(axis, child, level + 1);
        }
    }

    const int MaxNodes = 4_000_000;

    /// <summary>Sorts a node's items by a data field's values (autoSortScope): their totals across the other axis, or those of one line of it.</summary>
    void SortByValue(Node node, int data, List<(int Field, int Item)> items, bool descending)
    {
        var keyed = node.Children.Select((child, index) => (child, index, value: SortValue(child, data, items))).ToList();
        keyed.Sort((a, b) =>
        {
            // Items with the same value turn round as well where the order is descending.
            var order = a.value.CompareTo(b.value);
            if (order == 0)
                order = a.index.CompareTo(b.index);
            return descending ? -order : order;
        });
        node.Children.Clear();
        node.Children.AddRange(keyed.Select(k => k.child));
    }

    double SortValue(Node node, int data, List<(int Field, int Item)> items) => DataTotal(ReferenceEquals(onRows, onColumns) && items.Count == 0 ? node.Records
        : [.. (ReferenceEquals(onRows, onColumns) ? node.Records : Intersect(node.Records, Included)).Where(r => items.TrueForAll(i => (uint)i.Field < (uint)definition.Fields.Count && Places(i.Field)[r] == i.Item))], data) is { IsNumber: true } value ? value.Number : double.NegativeInfinity;

    /// <summary>A record's value of a field: its own, or for a field that groups another the group it falls in.</summary>
    internal PivotValue Value(int record, int field)
    {
        if ((uint)field >= (uint)cacheFields.Count)
            return PivotValue.Missing;
        var cacheField = cacheFields[field];
        if (cacheField.IsDatabaseField || Grouping(field) is not { } group)
            return records.Value(record, field, cacheField.Items);
        var item = CacheItem(record, field, group);
        var items = cacheField.TableItems;
        return (uint)item < (uint)items.Count ? items[item] : PivotValue.Missing;
    }

    // ------------------------------------------------------------------------------------------------------------
    // Lines

    void Lines(Axis axis)
    {
        if (axis.Fields.Count == 0)
        {
            // An axis without fields has one line, which summarizes all records, where the table shows anything; without
            // data fields the line takes no room on the sheet (measured).
            if (dataCount > 0 || Other(axis).Count > 0)
                axis.Lines.Add(new Line { Node = axis.Root, X = [], Data = -1 });
            return;
        }
        var path = new List<Step>();
        Walk(axis, axis.Root, 0, path, -1);
        Blocks(axis);
        // Measured: rowGrandTotals is the row of grand totals at the bottom, colGrandTotals the column at the right.
        var grand = axis.Rows ? definition.RowGrandTotals : definition.ColumnGrandTotals;
        // With items inside items there are no totals where a filter of values left none (measured); one field alone keeps them.
        if (axis.LastReal > 0 && axis.Lines.Count == 0 && HasValueFilter(axis.Fields))
            grand = false;
        if (axis.LastReal >= 0 && grand && answers?.Total(axis.Rows, axis.Root) != false)
        {
            if (axis.DataLevel >= 0)
            {
                for (var d = 0; d < dataCount; d++)
                    Add(axis, new Line { Type = "grand", Node = axis.Root, Data = d });
            }
            else
                Add(axis, new Line { Type = "grand", Node = axis.Root });
        }
    }

    /// <summary>
    /// Where the innermost field has subtotals of its own functions, the totals of its items across all those around them
    /// stand below the other lines, unless one of those is collapsed (measured: p171 to p184).
    /// </summary>
    void Blocks(Axis axis)
    {
        var level = axis.Fields.Count - 1;
        if (answers != null || axis.LastReal != level || axis.Fields.Count(f => f >= 0) < 2 || definition.Fields[axis.Fields[level]].Subtotals is not { Count: > 0 } functions || Closed(axis.Root))
            return;
        var all = new Node { Id = nodes++ };
        all.Records.AddRange(axis.Root.Records);
        Grow(axis, all, level);
        // In the order of the field's items, even where the field is sorted by values.
        all.Children.Sort((a, b) => a.Place.CompareTo(b.Place));
        var path = Enumerable.Repeat(new Step(null, -1), axis.Fields.Count).ToList();
        foreach (var child in all.Children)
        {
            path[level] = new Step(child, -1);
            foreach (var function in functions)
            {
                foreach (var d in axis.DataLevel >= 0 ? Enumerable.Range(0, dataCount) : [-1])
                {
                    var line = Subtotal(PivotDefinition.SubtotalType(function), path, child, d, function);
                    line.Block = true;
                    Add(axis, line);
                }
            }
        }

        static bool Closed(Node node) => node.Collapsed || node.Children.Exists(Closed);
    }

    List<int> Other(Axis axis) => axis.Rows ? definition.ColumnFields : definition.RowFields;

    /// <summary>Whether an axis field at a level is shown in outline form: its items on lines of their own above the items inside them.</summary>
    bool Outline(Axis axis, int level)
    {
        if (!axis.Rows)
            return false;
        var field = axis.Fields[level];
        return field < 0 ? definition.OutlineData : definition.Fields[field].Outline;
    }

    /// <summary>
    /// Whether a field at a level shares its column with the next one (compact form): on rows a field in outline form
    /// that is compact, the values field after compactData and outlineData; on columns the field's compact flag alone.
    /// </summary>
    bool Compact(Axis axis, int level)
    {
        var field = axis.Fields[level];
        if (field < 0)
            return definition.CompactData && (!axis.Rows || definition.OutlineData);
        return definition.Fields[field].Compact && (!axis.Rows || definition.Fields[field].Outline);
    }

    /// <summary>The lines of the items of a level below a node, or of the data fields where they stand at the level.</summary>
    void Walk(Axis axis, Node node, int level, List<Step> path, int data)
    {
        if (level >= axis.Fields.Count)
            return;
        if (axis.Fields[level] >= 0 && node.Children.Count > 0 && node.Children[0].Level > level)
        {
            // The levels of a closed member's hierarchy, before those of the next one that is inside it, are of no item.
            var skipped = 0;
            for (; axis.Fields[level] >= 0 && level < node.Children[0].Level; level++, skipped++)
                path.Add(new Step(null, -1));
            Walk(axis, node, level, path, data);
            path.RemoveRange(path.Count - skipped, skipped);
            return;
        }
        if (axis.Fields[level] == -2)
        {
            // Nothing below the data fields: no field after them, or an item collapsed.
            var last = level > axis.LastReal || node.Collapsed;
            for (var d = 0; d < dataCount; d++)
            {
                path.Add(new Step(null, d));
                if (last)
                    Add(axis, Make("data", path, node, d, values: true));
                else
                {
                    if (Outline(axis, level))
                        Add(axis, Make("data", path, node, d, values: false));
                    Walk(axis, node, level + 1, path, d);
                }
                path.RemoveAt(path.Count - 1);
            }
            return;
        }
        var field = definition.Fields[axis.Fields[level]];
        var realBelow = level < axis.LastReal;
        var dataBelow = axis.DataLevel > level;
        foreach (var child in node.Children)
        {
            path.Add(new Step(child, -1));
            var below = realBelow && !child.Collapsed || dataBelow;
            if (!below)
                Add(axis, Make("data", path, child, data, values: true));
            else
            {
                var outline = Outline(axis, level);
                var top = outline && field.SubtotalTop && field.SingleSubtotal && !dataBelow && realBelow && !child.Collapsed;
                if (outline || child.Collapsed && !dataBelow)
                {
                    var line = Make("data", path, child, data, values: top || child.Collapsed);
                    // The items inside are summed up by the subtotal's own function; a collapsed item shows the data field's.
                    if (top && field.Subtotals.Count == 1)
                        line.Function = field.Subtotals[0];
                    Add(axis, line);
                }
                if (child.Collapsed)
                {
                    if (dataBelow)
                    {
                        // The data fields keep their level, the ones between are of no item.
                        var between = axis.DataLevel - level - 1;
                        path.AddRange(Enumerable.Repeat(new Step(null, -1), between));
                        Walk(axis, child, axis.DataLevel, path, data);
                        path.RemoveRange(path.Count - between, between);
                    }
                }
                else
                    Walk(axis, child, level + 1, path, data);
                if (realBelow && !child.Collapsed)
                {
                    var datas = dataBelow ? Enumerable.Range(0, dataCount) : [data];
                    if (field.Subtotals.Count > 0 && !top)
                    {
                        foreach (var function in field.Subtotals)
                        {
                            foreach (var d in datas)
                                Add(axis, Subtotal(PivotDefinition.SubtotalType(function), path, child, d, function));
                        }
                    }
                    else if (field.DefaultSubtotal && !top && answers?.Total(axis.Rows, child) != false)
                    {
                        foreach (var d in datas)
                            Add(axis, Subtotal("default", path, child, d, null));
                    }
                    if (axis.Rows && field.InsertBlankRow)
                        Add(axis, Subtotal("blank", path, child, data, null));
                }
            }
            path.RemoveAt(path.Count - 1);
        }
    }

    static Line Make(string type, List<Step> path, Node node, int data, bool values) =>
        new() { Type = type, Path = [.. path], Node = node, Data = data, Values = values };

    static Line Subtotal(string type, List<Step> path, Node node, int data, PivotFunction? function) =>
        new() { Type = type, Path = [.. path], Node = node, Data = data, Function = function, Values = type != "blank" };

    /// <summary>Adds a line with what it repeats of the line before it and the x values it writes.</summary>
    void Add(Axis axis, Line line)
    {
        if (axis.Lines.Count >= MaxLines)
            throw new InvalidOperationException($"The pivot table {definition.Name} has more lines than a sheet has room for.");
        if (line.Type == "grand")
        {
            line.Repeat = 0;
            line.X = [0];
        }
        else if (line.Type != "data")
        {
            // A subtotal or a blank line names its item again, after the items around it.
            // The first total across the items around them says so for each of their levels.
            line.Repeat = line.Block && !axis.Lines[^1].Block ? 0 : line.Path.Count - 1;
            line.X = line.Path.Skip(line.Repeat).Select(X).ToList();
        }
        else
        {
            var previous = axis.Lines.Count > 0 ? axis.Lines[^1].Path : [];
            var common = 0;
            while (common < line.Path.Count - 1 && (line.Path[common] == new Step(null, -1) || common < previous.Count && previous[common] == line.Path[common]))
                common++;
            line.Repeat = common;
            line.X = line.Path.Skip(common).Select(X).ToList();
        }
        axis.Lines.Add(line);
    }

    const int MaxLines = 1_048_576;

    static int X(Step step) => step.Node != null ? step.Node.Place : step.Data >= 0 ? step.Data : NoItem;

    /// <summary>What stands for an item where a line is of none (rowItems, colItems, baseItem).</summary>
    internal const int NoItem = 1_048_832;
}
