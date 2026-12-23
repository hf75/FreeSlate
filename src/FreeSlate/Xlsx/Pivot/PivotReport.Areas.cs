using Kind = FreeSlate.Xlsx.Painting.PivotFrame.Kind;
using Reference = FreeSlate.Xlsx.Pivot.PivotArea.Reference;

namespace FreeSlate.Xlsx.Pivot;

// The parts of a pivot table that cells of it are, as Excel writes them when the cells are formatted (measured with 1,200
// ranges and selections of 24 tables: questions/pivot/areas, b01 to b24; the comments name the cells).
sealed partial class PivotReport
{
    /// <summary>
    /// The parts of the table a range of cells is: its values first, then its labels from the corner on; none for cells
    /// beside the table, and for the filters above it but for a single cell of theirs.
    /// </summary>
    public List<PivotArea> Areas(RangeRef range)
    {
        var parts = new List<PivotArea>();
        if (range.Intersect(table.TableRange) is { IsSingleCell: true } single && Filter(single.First) is { } filter)
        {
            parts.Add(filter);
            return parts;
        }
        if (range.Intersect(body) is not { } part)
            return parts;
        // All of the table is written as one part, and by its parts as well.
        if (part == body)
            parts.Add(new PivotArea { Type = PivotArea.Kind.All, DataOnly = false, Outline = false, FieldPosition = 0 });
        if (part.Intersect(data) is { } values)
            Values(parts, values);
        Headers(parts, part);
        return parts;
    }

    /// <summary>The part a cell of the filters is: the button of its field, or what the filter shows; the other filters that show one item say so (b17: B1).</summary>
    PivotArea? Filter(CellRef cell)
    {
        for (var i = 0; i < definition.PageFields.Count; i++)
        {
            if (FilterCell(i) is not { } name || name.Row != cell.Row || cell.Column - name.Column is not (0 or 1))
                continue;
            var page = definition.PageFields[i];
            if (cell.Column == name.Column)
                return new PivotArea { Type = PivotArea.Kind.Button, Field = page.Field, DataOnly = false, LabelOnly = true, Outline = false, Axis = "axisPage", FieldPosition = i };
            var references = new List<Reference>();
            foreach (var other in definition.PageFields)
            {
                if (other.Field == page.Field || other.Item >= 0)
                    references.Add(new Reference { Field = other.Field, Items = other.Item >= 0 ? [other.Item] : [], Selected = other.Field == page.Field });
            }
            return new PivotArea { DataOnly = false, LabelOnly = true, Outline = false, FieldPosition = 0, References = [.. references.OrderBy(r => r.Field)] };
        }
        return null;
    }

    // ------------------------------------------------------------------------------------------------------------
    // Values

    /// <summary>
    /// Whether the rows are laid out with heading lines: one of their fields has another form than the tabular one. The
    /// table's own word for it says nothing (b01: a table made without it; b18: three fields of three forms).
    /// </summary>
    bool Outlined => rows.Fields.Exists(f => f >= 0 && f < definition.Fields.Count && definition.Fields[f].Outline);

    /// <summary>The items of one level a group of lines has, and which of their totals.</summary>
    sealed record Named(int Level, List<int> Items, bool Automatic, List<PivotFunction> Functions)
    {
        public bool SumsUp => Automatic || Functions.Count > 0;
        public bool SameTotals(Named other) => Automatic == other.Automatic && Functions.SequenceEqual(other.Functions);
        public bool Same(Named other) => Level == other.Level && SameTotals(other) && Items.SequenceEqual(other.Items);
    }

    /// <summary>
    /// Lines of an axis whose values one area names: by the items of their levels, outermost first; all lines of the axis
    /// where it names none. A total alone is told apart from an item with its totals, though a file writes both alike.
    /// </summary>
    /// <param name="Whole">Whether the lines are all that the items of the first level have.</param>
    sealed record Group(bool Grand, List<Named> Names, bool TotalAlone = false, bool Whole = false);

    void Values(List<PivotArea> parts, RangeRef part, bool explicitly = false)
    {
        var across = Groups(columns, part.Column - data.Column, part.LastColumn - data.Column, headings: false);
        foreach (var down in Groups(rows, part.Row - data.Row, part.LastRow - data.Row, headings: Outlined))
        {
            foreach (var column in across)
                parts.Add(Area(down, column, explicitly));
        }
    }

    /// <param name="explicitly">Whether all items of a field are named one by one, too, as conditional formats name them.</param>
    PivotArea Area(Group down, Group across, bool explicitly = false)
    {
        // The first line of an item counts where the table's form is an outline: the innermost item on the rows is then the one chosen (b01, b12).
        var outline = Outlined && !down.Grand && down.Names.Count > 0;
        var references = new List<Reference>();
        void Add(Side side, Group group, bool chosen)
        {
            for (var i = 0; i < group.Names.Count; i++)
            {
                var name = group.Names[i];
                references.Add(new Reference
                {
                    Field = side.Fields[name.Level], Items = explicitly ? name.Items : Listed(side, name), Selected = chosen && i == group.Names.Count - 1, Automatic = name.Automatic, Functions = name.Functions,
                    WithItems = name.SumsUp && !group.TotalAlone && i == group.Names.Count - 1,
                });
            }
        }
        Add(rows, down, outline);
        Add(columns, across, false);
        // A total of one axis names the innermost field of the other, or, where only data fields are named, the first field of its own axis.
        var (field, position, axis) = ((int?)null, 0, (string?)null);
        if (down.Grand != across.Grand && references.Count > 0)
        {
            var (other, named) = down.Grand ? (columns, across) : (rows, down);
            var own = down.Grand ? rows : columns;
            var level = named.Names.Where(n => other.Fields[n.Level] != -2).Select(n => n.Level).DefaultIfEmpty(-1).Max();
            if (level < 0)
                (other, level) = (own, own.Fields.FindIndex(f => f != -2));
            if (level >= 0)
                (field, position, axis) = (other.Fields[level], level, other.Rows ? "axisRow" : "axisCol");
        }
        return new PivotArea
        {
            Field = field, GrandRow = down.Grand, GrandColumn = across.Grand, Outline = outline, Collapsed = references.Count == 0 || definition.Compact, Axis = axis, FieldPosition = position,
            References = [.. references.OrderBy(r => r.Field)],
        };
    }

    /// <summary>The items as a file lists them: none where they are all the field has; the data fields always by their places.</summary>
    List<int> Listed(Side side, Named name) =>
        side.Fields[name.Level] is >= 0 and var field && name.Items.Count >= Count(field) ? [] : name.Items;

    /// <summary>How many items a field has that the table can show; those it hides are none of them (b27: the one item shown is all).</summary>
    int Count(int field) => (uint)field < (uint)definition.Fields.Count ? definition.Fields[field].Items.Count(i => i.Type == "data" && !i.Hidden) : int.MaxValue;

    List<Group> Groups(Side side, int first, int last, bool headings)
    {
        (first, last) = (Math.Max(first, 0), Math.Min(last, side.Lines.Length - 1));
        if (side.Fields.Count == 0 || first <= 0 && last >= side.Lines.Length - 1)
            return [new Group(false, [])];
        var end = side.Lines.Length - 1;
        while (end >= 0 && side.Lines[end].Kind == Kind.Grand)
            end--;
        var groups = headings ? Headings(side, first, Math.Min(last, end)) : Items(side, 0, 0, end, first, last);
        if (last > end)
        {
            // The grand totals, one for each data field where these stand on the axis.
            var totals = new List<int>();
            for (var i = Math.Max(first, end + 1); i <= last; i++)
                totals.Add(side.Lines[i].Data);
            groups.Add(new Group(true, side.DataLevel >= 0 ? [new Named(side.DataLevel, totals, false, [])] : []));
        }
        return groups;
    }

    /// <summary>The last line of the item a line belongs to at a level.</summary>
    static int Last(Side side, int level, int line, int end)
    {
        var last = line;
        while (last < end && side.Paths[last + 1].Length > level && side.Paths[last + 1].AsSpan(0, level + 1).SequenceEqual(side.Paths[line].AsSpan(0, level + 1)))
            last++;
        return last;
    }

    /// <summary>
    /// Lines from one to another within an item, those of whole items together: an item with its totals by its own name,
    /// one without totals by what lies inside it; equal neighbours are named together (b03, b11, b15).
    /// </summary>
    static List<Group> Items(Side side, int level, int start, int end, int first, int last)
    {
        var groups = new List<Group>();
        for (var line = start; line <= end; line++)
        {
            var path = side.Paths[line];
            if (path.Length <= level)
                continue;
            var (from, to) = (line, Last(side, level, line, end));
            line = to;
            if (to < first || from > last)
                continue;
            List<int> item = [path[level]];
            var totals = Enumerable.Range(from, to - from + 1).Where(i => side.Lines[i].Kind == Kind.Subtotal && side.Paths[i].Length == level + 1).ToList();
            Named Name(IEnumerable<int> lines)
            {
                var functions = lines.Select(i => side.Lines[i].Function).ToList();
                return new Named(level, item, functions.Contains(null), [.. functions.OfType<PivotFunction>()]);
            }
            var whole = first <= from && last >= to;
            var leaf = level == side.Fields.Count - 1 || side.Paths[from].Length == level + 1 && to == from;
            if (whole && (leaf || totals.Count > 0))
            {
                Join(groups, new Group(false, [Name(totals)]));
                continue;
            }
            // An item's lines with some of its totals are the item with those (b09: C5:E7); a blank line counts only as the
            // first one of the cells (b09: C9, C9:E10).
            var chosen = totals.Where(i => i >= first && i <= last).ToList();
            if (chosen.Count > 0 && first <= from && totals[0] > from && Enumerable.Range(from, totals[0] - from).All(i => i <= last))
            {
                Join(groups, new Group(false, [Name(chosen)]));
                continue;
            }
            if (first > from && first <= to && side.Lines[first].Kind == Kind.Blank && side.Paths[first].Length == level + 1)
                Join(groups, new Group(false, [Name([])], TotalAlone: true));
            var inside = Items(side, level + 1, from, to, first, last);
            foreach (var inner in inside)
                Join(groups, inner with { Names = [new Named(level, item, false, []), .. inner.Names], Whole = whole && inside.Count == 1 });
            if (chosen.Count > 0)
                Join(groups, new Group(false, [Name(chosen)], TotalAlone: true));
        }
        return groups;
    }

    /// <summary>
    /// Adds a group, or its items to those of the last one where both say the same of them. Two that are the whole of their
    /// items do so even where these have not the same items inside them (b26: C5:E7).
    /// </summary>
    static void Join(List<Group> groups, Group group)
    {
        if (groups.Count > 0 && groups[^1] is var before && before.TotalAlone == group.TotalAlone && !group.TotalAlone && before.Names.Count == group.Names.Count
            && before.Names[0].Level == group.Names[0].Level && before.Names[0].SameTotals(group.Names[0])
            && before.Names.Skip(1).Zip(group.Names.Skip(1)).All(p => p.First.Same(p.Second) || before.Whole && group.Whole && p.First.Level == p.Second.Level && p.First.SameTotals(p.Second)))
            groups[^1] = before with { Names = [.. before.Names.Zip(group.Names, (a, b) => a with { Items = [.. a.Items.Union(b.Items)] })] };
        else
            groups.Add(group);
    }

    /// <summary>
    /// Lines from one to another where items have heading lines: each heading and each total by itself, the items without
    /// lines inside them together with their neighbours of the same parent (b01, b04, b12, b13).
    /// </summary>
    static List<Group> Headings(Side side, int first, int last)
    {
        var groups = new List<Group>();
        var open = false;
        for (var i = first; i <= last; i++)
        {
            var (line, path) = (side.Lines[i], side.Paths[i]);
            if (line.Kind == Kind.Grand || path.Length == 0 || line.Kind == Kind.Blank && i != first)
            {
                open = false;
                continue;
            }
            var level = path.Length - 1;
            var names = new List<Named>();
            for (var k = 0; k <= level; k++)
            {
                var total = k == level && line.Kind == Kind.Subtotal;
                names.Add(new Named(k, [path[k]], total && line.Function == null, total && line.Function is { } function ? [function] : []));
            }
            var summed = line.Kind == Kind.Subtotal;
            // A closed item is one that could have lines inside it (b29: B8:D9); the totals of one item by several functions are one part (b33: B8:D9).
            var alone = line.Kind != Kind.Data || level < side.Fields.Count - 1;
            if (!alone && open && groups[^1].Names is var before && before.Count == names.Count && before.SkipLast(1).Zip(names.SkipLast(1)).All(p => p.First.Same(p.Second)))
                before[^1].Items.Add(path[level]);
            else if (summed && line.Function is { } further && groups.Count > 0 && groups[^1] is { TotalAlone: true, Names: var same } && same.Count == names.Count && same[^1].Functions.Count > 0
                && same.SkipLast(1).Zip(names.SkipLast(1)).All(p => p.First.Same(p.Second)) && same[^1].Items.SequenceEqual(names[^1].Items))
                same[^1].Functions.Add(further);
            else
                groups.Add(new Group(false, names, TotalAlone: summed));
            open = !alone;
        }
        return groups;
    }

    // ------------------------------------------------------------------------------------------------------------
    // Labels

    void Headers(List<PivotArea> parts, RangeRef part)
    {
        // The corner; where there are no row fields its last row, where their names would stand, comes after the headers at its right (b23).
        var corner = Corner;
        var last = rows.Fields.Count > 0 ? 0 : 1;
        if (corner.Rows > last && corner.Columns > 0 && part.Intersect(corner with { LastRow = corner.LastRow - last }) is { } upper)
            parts.Add(Cells(PivotArea.Kind.Origin, corner, upper));
        var caption = ValuesCaption is { } name && part.Contains(name) ? new PivotArea { DataOnly = false, LabelOnly = true, Outline = false, Axis = "axisValues", FieldPosition = 0 } : null;
        if (caption != null && rows.Fields.Count == 0 && columns.Fields.Count > 0)
            parts.Add(caption);
        // The names of the column fields and what is right of them stand in a row of their own above the labels, unless that is left out.
        if (columns.Fields.Count > 0 && headers > columns.Fields.Count)
        {
            for (var k = 0; k < columns.Fields.Count; k++)
            {
                if (part.Contains(body.Row, data.Column + k))
                    parts.Add(Button(columns, k));
            }
            if (TopRight is { Columns: > 0 } right && part.Intersect(right) is { } beside)
                parts.Add(Cells(PivotArea.Kind.TopRight, right, beside));
        }
        if (corner.Rows > 0 && corner.Columns > 0 && last > 0 && part.Intersect(corner with { Row = corner.LastRow }) is { } lower)
            parts.Add(Cells(PivotArea.Kind.Origin, corner, lower));
        for (var k = 0; k < rows.Fields.Count; k++)
        {
            if (frame.Leaders[k] == k && part.Contains(data.Row - 1, body.Column + frame.Places[k]))
                parts.Add(Button(rows, k));
        }
        Labels(parts, rows, part);
        Labels(parts, columns, part);
        if (caption != null && !parts.Contains(caption))
            parts.Add(caption);
    }

    static PivotArea Button(Side side, int level) => new()
    {
        Type = PivotArea.Kind.Button, Field = side.Fields[level], DataOnly = false, LabelOnly = true, Outline = false, Axis = side.Rows ? "axisRow" : "axisCol", FieldPosition = level,
    };

    static PivotArea Cells(PivotArea.Kind kind, RangeRef of, RangeRef part) => new()
    {
        Type = kind, DataOnly = false, LabelOnly = true, Outline = false, FieldPosition = 0,
        Offset = part == of ? null : new RangeRef(part.Row - of.Row, part.Column - of.Column, part.LastRow - of.Row, part.LastColumn - of.Column),
    };

    /// <summary>The part of a label's cells in the words of an area: null for all of them; the last column and row are 255, and so is the only one.</summary>
    static RangeRef? Offset(RangeRef label, RangeRef part)
    {
        if (part == label)
            return null;
        int Row(int row) => row == label.LastRow ? PivotArea.LastOffset : row - label.Row;
        int Column(int column) => column == label.LastColumn ? PivotArea.LastOffset : column - label.Column;
        return new RangeRef(Row(part.Row), Column(part.Column), Row(part.LastRow), Column(part.LastColumn));
    }

    /// <summary>
    /// The labels of an axis that cells hold, level by level, the grand totals' after the first. Neighbours of one parent are
    /// named together, the items and then their totals, until a label is there in part only: that one is named by itself.
    /// </summary>
    void Labels(List<PivotArea> parts, Side side, RangeRef part)
    {
        var end = side.Lines.Length - 1;
        while (end >= 0 && side.Lines[end].Kind == Kind.Grand)
            end--;
        for (var level = 0; level < side.Fields.Count; level++)
        {
            Level(parts, side, level, end, part);
            if (level == 0 && end < side.Lines.Length - 1)
                Totals(parts, side, end + 1, part);
        }
    }

    void Level(List<PivotArea> parts, Side side, int level, int end, RangeRef part)
    {
        var field = side.Fields[level];
        // Whether the first line of an item alone is meant hangs on the field's form alone, not on the table's (b18).
        var outline = field >= 0 && definition.Fields[field].Compact;
        // The totals of items inside the data fields are a case of their own (see below).
        var inside = side.DataLevel >= 0 && side.DataLevel < level;
        var (items, totals, later) = (new List<int>(), new List<(PivotFunction? Function, List<int> Items)>(), new List<(int Data, PivotFunction? Function, int Item, RangeRef? Offset)>());
        int[] parents = [];
        void Write(List<int> named, RangeRef? offset, bool automatic = false, PivotFunction? function = null)
        {
            var references = new List<Reference>();
            for (var k = 0; k < level; k++)
                references.Add(new Reference { Field = side.Fields[k], Items = [parents[k]], Selected = false });
            references.Add(new Reference { Field = field, Items = Listed(side, new Named(level, named, false, [])), Automatic = automatic, Functions = function is { } own ? [own] : [] });
            parts.Add(Label(references, outline, offset));
        }
        void Flush()
        {
            if (items.Count > 0)
                Write(items, null);
            items = [];
            foreach (var (function, named) in totals)
                Write(named, null, function == null, function);
            totals.Clear();
        }
        for (var line = 0; line <= end; line++)
        {
            var path = side.Paths[line];
            if (path.Length <= level || path[level] < 0)
                continue;
            var (from, to) = (line, Last(side, level, line, end));
            line = to;
            var item = path[level];
            if (!parents.AsSpan().SequenceEqual(path.AsSpan(0, level)))
            {
                Flush();
                parents = path[..level];
            }
            // The item's own lines without its totals and the blank line after them; its totals stand below them or alone in the heading line.
            var last = to;
            while (last > from && side.Paths[last].Length == level + 1 && side.Lines[last].Kind is Kind.Subtotal or Kind.Blank)
                last--;
            // A heading's label reaches over the columns of the fields inside its own; so does, downwards, that of a closed item on the columns (b31: B4, B5).
            var alone = level < side.Fields.Count - 1 && side.Paths[from].Length == level + 1;
            var headed = side.Rows && alone;
            var first = Label(side, level, from, headed ? from : last, wide: alone);
            RangeRef? below = headed && last > from && frame.Places[level + 1] > frame.Places[level] ? Label(side, level, from + 1, last, wide: false) : null;
            var (a, b) = (part.Intersect(first), below is { } under ? part.Intersect(under) : null);
            // A heading and the cells below it are two rectangles of one label: either of them whole stands for both (b12).
            if (a == first || below != null && b == below)
                items.Add(item);
            else
            {
                foreach (var (cells, of) in new[] { (a, first), (b, below ?? first) })
                {
                    if (cells is not { } there)
                        continue;
                    Flush();
                    Write([item], Offset(of, there));
                }
            }
            for (var i = last + 1; i <= to; i++)
            {
                if (side.Lines[i].Kind != Kind.Subtotal || part.Intersect(Label(side, level, i, i, wide: true)) is not { } cells)
                    continue;
                var (function, offset) = (side.Lines[i].Function, Offset(Label(side, level, i, i, wide: true), cells));
                if (inside)
                    later.Add((path[side.DataLevel], function, item, offset));
                else if (offset != null)
                {
                    Flush();
                    Write([item], offset, function == null, function);
                }
                else if (totals.FindIndex(t => t.Function == function) is >= 0 and var at)
                    totals[at].Items.Add(item);
                else
                    totals.Add((function, [item]));
            }
        }
        Flush();
        if (later.Count == 0)
            return;
        // Excel names the totals of all items for all data fields where one of their labels is formatted, and for the data
        // fields after the first the total itself as well (b15: C7, C16).
        foreach (var function in later.Select(t => t.Function).Distinct())
        {
            var own = later.Where(t => t.Function == function).ToList();
            foreach (var offset in own.Select(t => t.Offset).Distinct())
                parts.Add(Label([new Reference { Field = -2, Items = [.. Enumerable.Range(0, definition.DataFields.Count)], Selected = false }, Total(own.Select(t => t.Item), all: true)], outline, offset));
            foreach (var data in own.Where(t => t.Data > 0).GroupBy(t => (t.Data, t.Offset)))
                parts.Add(Label([new Reference { Field = -2, Items = [data.Key.Data], Selected = false }, Total(data.Select(t => t.Item), all: false)], outline, data.Key.Offset));

            Reference Total(IEnumerable<int> named, bool all) => new()
            {
                Field = field, Items = all ? [] : Listed(side, new Named(level, [.. named], false, [])), Automatic = function == null, Functions = function is { } given ? [given] : [],
            };
        }
    }

    static PivotArea Label(List<Reference> references, bool outline, RangeRef? offset) => new()
    {
        DataOnly = false, LabelOnly = true, Outline = outline, Offset = offset, FieldPosition = 0, References = [.. references.OrderBy(r => r.Field)],
    };

    /// <summary>The labels of the grand totals; where the data fields stand on the axis each of these is named, whichever's label is there (b06: A14).</summary>
    void Totals(List<PivotArea> parts, Side side, int first, RangeRef part)
    {
        var offsets = new List<RangeRef?>();
        for (var i = first; i < side.Lines.Length; i++)
        {
            var label = Label(side, 0, i, i, wide: true);
            if (part.Intersect(label) is { } cells && Offset(label, cells) is var offset && !offsets.Contains(offset))
                offsets.Add(offset);
        }
        var level = side.Fields.FindIndex(f => f != -2);
        foreach (var offset in offsets)
        {
            var area = new PivotArea { DataOnly = false, LabelOnly = true, GrandRow = side.Rows, GrandColumn = !side.Rows, Outline = false, Offset = offset, FieldPosition = 0 };
            if (side.DataLevel < 0 || level < 0)
                parts.Add(area);
            for (var d = 0; d < definition.DataFields.Count && side.DataLevel >= 0 && level >= 0; d++)
            {
                parts.Add(new PivotArea
                {
                    Field = side.Fields[level], DataOnly = false, LabelOnly = true, GrandRow = side.Rows, GrandColumn = !side.Rows, Outline = false, Offset = offset,
                    Axis = side.Rows ? "axisRow" : "axisCol", FieldPosition = level, References = [new Reference { Field = -2, Items = [d], Selected = false }],
                });
            }
        }
    }
}
