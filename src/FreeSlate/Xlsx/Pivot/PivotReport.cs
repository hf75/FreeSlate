using FreeSlate.Xlsx.Painting;
using Kind = FreeSlate.Xlsx.Painting.PivotFrame.Kind;
using Reference = FreeSlate.Xlsx.Pivot.PivotArea.Reference;

namespace FreeSlate.Xlsx.Pivot;

/// <summary>
/// A pivot table as it lies on its sheet: which cells the parts of it take that formats and conditional formats name
/// (pivotArea). It reads the lines the definition lists (rowItems, colItems), whoever laid the table out. How Excel reads
/// a part was measured with 1,500 areas of 21 tables (questions/pivot/areas, a01 to a21); the comments name the cells.
/// </summary>
sealed partial class PivotReport
{
    /// <summary>One axis of the table: its fields, and what its lines show.</summary>
    sealed class Side
    {
        public required bool Rows { get; init; }
        public required List<int> Fields { get; init; }
        public required PivotFrame.Line[] Lines { get; init; }

        /// <summary>For each line the items it shows, those it has in common with the lines above it included, by level; -1 for none.</summary>
        public required int[][] Paths { get; init; }

        /// <summary>The place of the data fields among the fields; -1 where they do not stand on the axis.</summary>
        public int DataLevel => Fields.IndexOf(-2);

        /// <summary>The data field a line shows; -1 for none, a heading above the data fields for one.</summary>
        public int Data(int line)
        {
            var level = DataLevel;
            if (level < 0)
                return -1;
            var path = Paths[line];
            return Lines[line].Kind is Kind.Grand or Kind.Subtotal && path.Length <= level ? Lines[line].Data : path.Length > level ? path[level] : -1;
        }

        /// <summary>The level of the innermost field whose item a line shows, the data fields not counted; -1 for none.</summary>
        public int Depth(int line)
        {
            var path = Paths[line];
            for (var level = path.Length - 1; level >= 0; level--)
            {
                if (path[level] >= 0 && Fields[level] != -2)
                    return level;
            }
            return -1;
        }
    }

    readonly PivotTable table;
    readonly PivotDefinition definition;
    readonly PivotFrame frame;
    readonly Side rows, columns;

    /// <summary>The table without its filters, the cells of its values, and how many columns and rows its labels take.</summary>
    readonly RangeRef body, data;
    readonly int labels, headers;

    public PivotReport(PivotTable table)
    {
        this.table = table;
        (definition, frame) = (table.Definition, table.Frame);
        (body, data) = (frame.Body, frame.Data);
        (labels, headers) = (definition.FirstDataColumn, definition.FirstDataRow);
        rows = Read(true, definition.RowFields, frame.Rows);
        columns = Read(false, definition.ColumnFields, frame.Columns);
    }

    /// <summary>The table's cells but those of its filters, and those of its values among them.</summary>
    public RangeRef Body => body;
    public RangeRef ValuesArea => data;

    static Side Read(bool rows, List<int> fields, PivotFrame.Line[] lines)
    {
        var paths = new int[lines.Length][];
        int[] before = [];
        for (var i = 0; i < lines.Length; i++)
        {
            var line = lines[i];
            if (line.Kind == Kind.Grand || fields.Count == 0)
            {
                paths[i] = [];
                continue;
            }
            var path = new int[Math.Clamp(line.First + line.Items.Length, 0, fields.Count)];
            for (var level = 0; level < path.Length; level++)
            {
                var item = level < line.First ? level < before.Length ? before[level] : -1 : line.Items[level - line.First];
                path[level] = item == PivotLayout.NoItem ? -1 : item;
            }
            paths[i] = before = path;
        }
        return new Side { Rows = rows, Fields = fields, Lines = lines, Paths = paths };
    }

    // ------------------------------------------------------------------------------------------------------------
    // The cells of a part

    /// <summary>The ranges of cells a part of the table takes, in no certain order; none where the table does not show it.</summary>
    public List<RangeRef> Cells(PivotArea area)
    {
        var ranges = new List<RangeRef>();
        if (area.References.Any(r => r.WithItems))
            return [.. area.Told().SelectMany(Cells)];
        switch (area.Type)
        {
            case PivotArea.Kind.None:
                break;
            case PivotArea.Kind.All:
                // All of the table: its values alone, all but its values, or both (a08: with the filters' names and items).
                if (area.LabelOnly || !area.DataOnly)
                {
                    for (var i = 0; i < definition.PageFields.Count; i++)
                    {
                        if (FilterCell(i) is { } name)
                            ranges.Add(new RangeRef(name.Row, name.Column, name.Row, name.Column + 1));
                    }
                    Add(ranges, new RangeRef(body.Row, body.Column, data.Row - 1, body.LastColumn));
                    Add(ranges, new RangeRef(data.Row, body.Column, body.LastRow, data.Column - 1));
                }
                if (!area.LabelOnly)
                    Add(ranges, data);
                break;
            case PivotArea.Kind.Origin:
                Part(ranges, Corner, area.Offset);
                break;
            case PivotArea.Kind.TopRight:
                Part(ranges, TopRight, area.Offset);
                break;
            case PivotArea.Kind.Button:
                if (area.Field is { } field && Button(field) is { } button)
                    ranges.Add(new RangeRef(button));
                break;
            default:
                Normal(ranges, area);
                break;
        }
        return ranges;
    }

    static void Add(List<RangeRef> ranges, RangeRef range)
    {
        if (range.Rows > 0 && range.Columns > 0 && range.First.IsValid && range.Last.IsValid)
            ranges.Add(range);
    }

    /// <summary>Adds a rectangle, or the part of it an offset names; the last column and row of it are 255 there.</summary>
    static void Part(List<RangeRef> ranges, RangeRef of, RangeRef? offset)
    {
        if (of.Rows <= 0 || of.Columns <= 0)
            return;
        if (offset is { } part)
        {
            int Row(int row) => row == PivotArea.LastOffset ? of.Rows - 1 : row;
            int Column(int column) => column == PivotArea.LastOffset ? of.Columns - 1 : column;
            var (top, left, bottom, right) = (Row(part.Row), Column(part.Column), Math.Min(Row(part.LastRow), of.Rows - 1), Math.Min(Column(part.LastColumn), of.Columns - 1));
            of = new RangeRef(of.Row + top, of.Column + left, of.Row + bottom, of.Column + right);
        }
        Add(ranges, of);
    }

    /// <summary>The headers above the names of the row fields; all of them where there are no row fields.</summary>
    RangeRef Corner => new(body.Row, body.Column, data.Row - (rows.Fields.Count > 0 ? 2 : 1), data.Column - 1);

    /// <summary>The first of the headers, right of the names of the column fields.</summary>
    RangeRef TopRight => new(body.Row, data.Column + columns.Fields.Count, body.Row, body.LastColumn);

    /// <summary>The cell of a filter's name; what it shows stands right of it.</summary>
    CellRef? FilterCell(int index)
    {
        var (taken, wrap) = (table.TableRange, definition.PageWrap > 0 ? definition.PageWrap : definition.PageFields.Count);
        if (definition.RowPageCount <= 0 || wrap <= 0)
            return null;
        var (across, down) = definition.PageOverThenDown ? (index % wrap, index / wrap) : (index / wrap, index % wrap);
        var cell = new CellRef(taken.Row + down, taken.Column + 3 * across);
        return down < definition.RowPageCount && cell.IsValid ? cell : null;
    }

    /// <summary>The cell with a field's name; null where the table shows none of its own.</summary>
    CellRef? Button(int field)
    {
        if (field < 0)
            return null;
        if (rows.Fields.IndexOf(field) is >= 0 and var row)
            return new CellRef(data.Row - 1, body.Column + frame.Places[row]);
        if (columns.Fields.IndexOf(field) is >= 0 and var column)
            return new CellRef(body.Row, data.Column + column);
        return definition.PageFields.FindIndex(p => p.Field == field) is >= 0 and var page ? FilterCell(page) : null;
    }

    void Normal(List<RangeRef> ranges, PivotArea area)
    {
        List<(int Level, Reference Reference)> onRows = [], onColumns = [];
        var filters = new List<int>();
        Reference? values = null;
        foreach (var given in area.References)
        {
            var reference = Known(given, area.CacheIndex);
            if (reference.Field == -2)
                values = reference;
            else if (rows.Fields.IndexOf(reference.Field) is >= 0 and var row)
                onRows.Add((row, reference));
            else if (columns.Fields.IndexOf(reference.Field) is >= 0 and var column)
                onColumns.Add((column, reference));
            else if (definition.PageFields.FindIndex(p => p.Field == reference.Field) is >= 0 and var page)
            {
                // A filter's item is there while the filter shows it alone, and has no total (a08, a17).
                if ((reference.Totals || reference.Items.Count > 0) && !(definition.PageFields[page].Item is >= 0 and var shown && reference.Has(shown)))
                    return;
                if (reference.Selected)
                    filters.Add(page);
            }
            else
                return;
        }
        var (dataOnRows, dataOnColumns) = (rows.DataLevel >= 0, columns.DataLevel >= 0);
        if (values != null && !dataOnRows && !dataOnColumns && definition.DataFields.Count == 0)
            return;
        var rowValues = dataOnRows ? values : null;
        var columnValues = dataOnColumns ? values : null;
        if (!area.LabelOnly)
        {
            var down = Mask(rows, onRows, rowValues, area.GrandRow, area);
            var across = Mask(columns, onColumns, columnValues, area.GrandColumn, area);
            var lines = Runs(rows, down, Innermost(rows, onRows, rowValues), area.Offset != null);
            foreach (var (from, to) in Runs(columns, across, Innermost(columns, onColumns, columnValues), area.Offset != null))
            {
                foreach (var (first, last) in lines)
                    Part(ranges, new RangeRef(data.Row + first, data.Column + from, data.Row + last, data.Column + to), area.Offset);
            }
        }
        if (!area.LabelOnly && area.DataOnly)
            return;
        if (area.References.Count == 0 && area.Axis == "axisValues" && !area.GrandRow && !area.GrandColumn)
        {
            if (ValuesCaption is { } caption)
                ranges.Add(new RangeRef(caption));
            return;
        }
        // Labels are meant where all that is chosen stands on one axis (a06: "dataOnly=0 -2(selected=0):1 0:1" has the
        // label of the item, "0:1 -2:1" has none).
        var axes = (onRows.Exists(r => r.Reference.Selected) || rowValues is { Selected: true } || area.GrandRow ? 1 : 0)
            + (onColumns.Exists(r => r.Reference.Selected) || columnValues is { Selected: true } || area.GrandColumn ? 2 : 0) + (filters.Count > 0 ? 4 : 0);
        if (axes == 1)
            Labels(ranges, rows, onRows, rowValues, area.GrandRow, area);
        else if (axes == 2)
            Labels(ranges, columns, onColumns, columnValues, area.GrandColumn, area);
        else if (axes == 4)
        {
            foreach (var filter in filters)
            {
                if (FilterCell(filter) is { } name)
                    ranges.Add(new RangeRef(name with { Column = name.Column + 1 }));
            }
        }
    }

    /// <summary>The cell that names the one data field; null where several do or none does.</summary>
    CellRef? ValuesCaption => definition.DataFields.Count != 1 || rows.DataLevel >= 0 || columns.DataLevel >= 0 ? null
        : columns.Fields.Count == 0 ? new CellRef(body.Row, data.Column)
        : rows.Fields.Count == 0 ? new CellRef(data.Row, body.Column) : null;

    /// <summary>
    /// A reference with the table's own places of items; items the field does not have are left out, and where none is left
    /// all are meant (measured).
    /// </summary>
    Reference Known(Reference reference, bool byCache)
    {
        if (reference.Items.Count == 0)
            return reference;
        List<int> items;
        if (reference.Field == -2)
            items = [.. reference.Items.Where(i => (uint)i < (uint)definition.DataFields.Count)];
        else if ((uint)reference.Field >= (uint)definition.Fields.Count)
            return reference;
        else
        {
            var own = definition.Fields[reference.Field].Items;
            items = byCache ? [.. reference.Items.Select(i => own.FindIndex(x => x.Type == "data" && x.Index == i)).Where(p => p >= 0)]
                : [.. reference.Items.Where(i => (uint)i < (uint)own.Count)];
        }
        return items.Count == reference.Items.Count && !byCache ? reference : new Reference
        {
            Field = reference.Field, Items = items, Selected = reference.Selected, Automatic = reference.Automatic, Functions = reference.Functions,
        };
    }

    static int Innermost(Side side, List<(int Level, Reference Reference)> references, Reference? values)
    {
        var level = values != null ? side.DataLevel : -1;
        foreach (var (own, _) in references)
            level = Math.Max(level, own);
        return level;
    }

    /// <summary>The runs of lines a mask holds; each item of a level a run of its own where that is asked for.</summary>
    static List<(int First, int Last)> Runs(Side side, bool[] mask, int level, bool apart)
    {
        var runs = new List<(int First, int Last)>();
        for (var i = 0; i < mask.Length; i++)
        {
            if (!mask[i])
                continue;
            var first = i;
            while (i + 1 < mask.Length && mask[i + 1] && !(apart && level >= 0 && side.Lines[i + 1].Begins(level)))
                i++;
            runs.Add((first, i));
        }
        return runs;
    }

    /// <summary>
    /// The lines of an axis whose values a part has: without a field of the axis all of them, else those of the items its
    /// references name, each reference narrowing the others.
    /// </summary>
    static bool[] Mask(Side side, List<(int Level, Reference Reference)> references, Reference? values, bool grand, PivotArea area)
    {
        var mask = new bool[side.Lines.Length];
        if (grand)
        {
            // The grand totals, whatever items of the same axis are named beside them; the one line of an axis without fields is one.
            for (var i = 0; i < mask.Length; i++)
                mask[i] = side.Fields.Count == 0 || side.Lines[i].Kind == Kind.Grand && (values == null || values.Has(side.Data(i)));
            return mask;
        }
        if (references.Count == 0 && values == null)
        {
            Array.Fill(mask, true);
            return mask;
        }
        references.Sort((a, b) => a.Level.CompareTo(b.Level));
        var (inner, last) = references.Count > 0 ? references[^1] : (-1, null);
        var level = Math.Max(inner, values != null ? side.DataLevel : -1);
        // Only the row fields know heading lines.
        var outline = area.Outline && side.Rows;
        // An item that only narrows others down has no first line of its own (a07: "0(selected=0):1" is no cell).
        if (outline && !area.Collapsed && last is { Selected: false } && values == null)
            return mask;
        // The data fields around the item, but not named: its total is meant beside its own lines, not instead of them (a14).
        var beside = area.Collapsed && values == null && side.DataLevel >= 0 && side.DataLevel < inner;
        var totals = area.Collapsed && !beside && last is { Totals: false } ? Totalled(side, inner) : null;
        for (var i = 0; i < mask.Length; i++)
        {
            var line = side.Lines[i];
            if (line.Kind == Kind.Blank || values != null && !values.Has(side.Data(i)) || values != null && side.Data(i) < 0)
                continue;
            if (line.Kind == Kind.Grand)
            {
                mask[i] = references.Count == 0;
                continue;
            }
            var own = false;
            if (!references.TrueForAll(r => Matches(side, i, r.Level, r.Reference, ref own)))
                continue;
            if (own)
            {
                // The line of an item's own total, which its references did not ask for by name.
                mask[i] = area.Collapsed && line.Function == null;
                continue;
            }
            if (last is { Totals: true })
                mask[i] = true;
            else if (area.Collapsed && !beside)
                mask[i] = (last != null ? side.Depth(i) <= inner : side.Depth(i) < side.DataLevel) && (totals == null || !totals[i]) && (!outline || line.Kind == Kind.Data && line.First <= level);
            else
                mask[i] = !outline || line.Kind == Kind.Data && line.First <= level;
        }
        return mask;
    }

    /// <summary>
    /// Whether a line is of an item a reference names: its totals where the reference names those, else all its lines but
    /// its own totals; <paramref name="own"/> says that the line is such a total.
    /// </summary>
    static bool Matches(Side side, int index, int level, Reference reference, ref bool own)
    {
        var (line, path) = (side.Lines[index], side.Paths[index]);
        if (path.Length <= level || path[level] < 0 || !reference.Has(path[level]))
            return false;
        var total = line.Kind == Kind.Subtotal && path.Length - 1 == level;
        if (reference.Totals)
            return total && (line.Function is { } function ? reference.Functions.Contains(function) : reference.Automatic);
        own |= total;
        return true;
    }

    /// <summary>For each line whether the item of a level it belongs to has an automatic total in a line of its own.</summary>
    static bool[] Totalled(Side side, int level)
    {
        var result = new bool[side.Lines.Length];
        var first = 0;
        for (var i = 0; i < result.Length; i++)
        {
            var line = side.Lines[i];
            if (line.Kind == Kind.Grand)
                break;
            if (line.Kind == Kind.Data && line.First <= level)
                first = i;
            if (line.Kind == Kind.Subtotal && line.Function == null && side.Paths[i].Length - 1 == level)
                Array.Fill(result, true, first, i - first);
        }
        return result;
    }

    /// <summary>The labels of a part on one axis: those of the innermost field it names there, where that one is chosen.</summary>
    void Labels(List<RangeRef> ranges, Side side, List<(int Level, Reference Reference)> references, Reference? values, bool grand, PivotArea area)
    {
        if (grand)
        {
            for (var i = 0; i < side.Lines.Length; i++)
            {
                if (side.Fields.Count == 0 || side.Lines[i].Kind == Kind.Grand && (values == null || values.Has(side.Data(i))))
                    Part(ranges, Label(side, 0, i, i, wide: true), area.Offset);
            }
            return;
        }
        references.Sort((a, b) => a.Level.CompareTo(b.Level));
        var level = Innermost(side, references, values);
        var innermost = values != null && level == side.DataLevel ? values : references[^1].Reference;
        if (!innermost.Selected)
            return;
        for (var i = 0; i < side.Lines.Length; i++)
        {
            var line = side.Lines[i];
            if (line.Kind is Kind.Grand or Kind.Blank)
                continue;
            var own = false;
            bool Here(int at) => (values == null || side.Paths[at].Length > side.DataLevel && values.Has(side.Paths[at][side.DataLevel])) && references.TrueForAll(r => Matches(side, at, r.Level, r.Reference, ref own));
            if (!Here(i) || own)
                continue;
            if (innermost.Totals)
            {
                // The label of a total runs over the columns (or headers) of the fields inside its own.
                Part(ranges, Label(side, level, i, i, wide: true), area.Offset);
                continue;
            }
            var first = i;
            while (i + 1 < side.Lines.Length && side.Lines[i + 1].Kind != Kind.Grand && !side.Lines[i + 1].Begins(level) && side.Lines[i + 1].Kind != Kind.Blank && Here(i + 1) && !own)
                i++;
            // An item with a line of its own above those inside it, or one that is closed: the first line's label alone,
            // or the item's column in all its lines ("outline" 0).
            if (area.Outline && side.Rows && level < side.Fields.Count - 1 && side.Depth(first) <= level && (side.Fields[level] != -2 || side.Paths[first].Length - 1 == level))
                Part(ranges, Label(side, level, first, first, wide: true), area.Offset);
            else
                Part(ranges, Label(side, level, first, i, wide: !side.Rows && level < side.Fields.Count - 1 && side.Paths[first].Length - 1 == level), area.Offset);
        }
    }

    /// <summary>The cells of a label of a level from one line to another: one column or row wide, or over those of the fields inside it as well.</summary>
    RangeRef Label(Side side, int level, int first, int last, bool wide)
    {
        if (side.Rows)
        {
            var column = body.Column + (level < frame.Places.Length ? frame.Places[level] : 0);
            return new RangeRef(data.Row + first, column, data.Row + last, wide ? data.Column - 1 : column);
        }
        var row = frame.LabelRow(level);
        return new RangeRef(row, data.Column + first, wide ? data.Row - 1 : row, data.Column + last);
    }
}
