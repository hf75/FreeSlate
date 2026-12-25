using System.Globalization;
using FreeSlate.Xlsx.Painting;

namespace FreeSlate.Xlsx.Pivot;

/// <summary>
/// Finds the cell of a pivot table that shows a value of given items, as GETPIVOTDATA does: by the lines of the table's
/// definition, so that only what the table shows is found (measured: tests/corpus/xlsx/questions/pivot, p121 to p123,
/// p166 to p170 and p192 to p208).
/// </summary>
static partial class PivotLookup
{
    /// <summary>What became of a question: the cell that answers it, #REF!, #N/A, or nothing to be known.</summary>
    public readonly record struct Answer(CellRef? Cell, CellError? Error, bool Unknown = false)
    {
        public static readonly Answer NoReference = new(null, CellError.Reference);
        public static readonly Answer NotAvailable = new(null, CellError.NotAvailable);
    }

    /// <summary>An item asked for: a field and a value, or the text that names one.</summary>
    public readonly record struct Asked(string Field, PivotValue Value);

    /// <summary>The pivot table a cell belongs to: to its body, or to its filters with the rows between them and the body.</summary>
    public static PivotTable? At(Worksheet sheet, int row, int column) => sheet.PivotTables.FirstOrDefault(table =>
    {
        var body = table.Location;
        if (body.Contains(row, column))
            return true;
        var filters = table.TableRange;
        return filters.Row < body.Row && row >= filters.Row && row < body.Row && column >= body.Column
               && column <= body.Column + 3 * Math.Max(1, table.Definition.ColumnPageCount) - 2;
    });

    /// <summary>The cell with a data field's value of the items asked for.</summary>
    public static Answer Find(PivotTable table, string data, IReadOnlyList<Asked> items)
    {
        if (table.CacheOrNull is not { } cache)
            return new Answer(null, null, Unknown: true);
        if (cache.IsOnModel)
            return InModel(table, cache, data, items);
        var definition = table.Definition;
        var d = DataField(definition, cache, data);
        if (d < 0)
            return Answer.NoReference;
        var places = new Dictionary<int, int>();
        foreach (var item in items)
        {
            var field = Field(definition, cache, item.Field);
            if (field < 0 || Item(table, cache, field, item.Value) is var place && place < 0 || !places.TryAdd(field, place))
                return Answer.NoReference;
        }
        return Find(table, d, places, null);
    }

    static bool Same(string? a, string? b) => a != null && string.Equals(a, b, StringComparison.OrdinalIgnoreCase);

    /// <summary>A data field by its caption, or by the name of the field it summarizes.</summary>
    static int DataField(PivotDefinition definition, PivotCache cache, string name)
    {
        if (name.Length == 0)
            return -1;
        var at = definition.DataFields.FindIndex(d => Same(d.Name, name));
        return at >= 0 ? at : definition.DataFields.FindIndex(d => (uint)d.Field < (uint)cache.Fields.Count && Same(cache.Fields[d.Field].Name, name));
    }

    static int Field(PivotDefinition definition, PivotCache cache, string name)
    {
        var at = definition.Fields.FindIndex(f => Same(f.Caption, name));
        for (var f = 0; f < cache.Fields.Count && at < 0; f++)
        {
            if (Same(cache.Fields[f].Name, name))
                at = f;
        }
        return at < definition.Fields.Count ? at : -1;
    }

    /// <summary>An item by the value or the text that names it, as its place among the items the table lists; -1 for none.</summary>
    static int Item(PivotTable table, PivotCache cache, int field, PivotValue asked)
    {
        var items = table.Definition.Fields[field].Items;
        var cached = cache.Fields[field];
        var values = cached.TableItems;
        var group = cached.Group is { Items.Count: > 0 } g ? g : null;
        int First(Func<ItemDefinition, PivotValue, bool> fits) => items.FindIndex(i => i.Type == "data" && fits(i, (uint)i.Index < (uint)values.Count ? values[i.Index] : PivotValue.Missing));
        if (asked.Kind == PivotValueKind.Text)
        {
            if (asked.Text.Length == 0)
                return -1;
            var place = First((i, _) => Same(i.Caption, asked.Text));
            if (place < 0)
                place = First((_, v) => Same(PivotText.Label(v, table.Workbook), asked.Text));
            // A date or a number written as a text.
            if (place < 0 && group == null && table.Workbook.Culture.TryParseNumber(asked.Text, table.Workbook.Date1904, (table.Workbook.Clock?.Invoke() ?? DateTime.Now).Year, out var typed))
                place = First((_, v) => v.Kind is PivotValueKind.Number or PivotValueKind.Date && v.Number == typed);
            return place;
        }
        if (asked.Kind == PivotValueKind.Number && group != null)
        {
            // Groups by their numbers: a range by its first one, a month by the number it has in the year, a year by itself.
            var number = asked.Number;
            var whole = Math.Truncate(number);
            var index = group.By switch
            {
                PivotGroupBy.Items => -1,
                PivotGroupBy.Range => Start(group, number),
                PivotGroupBy.Days when group.Interval > 1 => Start(group, whole),
                PivotGroupBy.Years => values.ToList().FindIndex(v => v.Kind == PivotValueKind.Text && v.Text == whole.ToString(CultureInfo.InvariantCulture)),
                PivotGroupBy.Hours or PivotGroupBy.Minutes or PivotGroupBy.Seconds => whole >= 0 && whole < values.Count - 2 ? (int)whole + 1 : -1,
                _ => whole >= 1 && whole <= values.Count - 2 ? (int)whole : -1,
            };
            if (index >= 0 || group.By != PivotGroupBy.Items)
                return index < 0 ? -1 : items.FindIndex(i => i.Type == "data" && i.Index == index);
        }
        return asked.Kind is PivotValueKind.Number or PivotValueKind.Date
            ? First((_, v) => v.Kind is PivotValueKind.Number or PivotValueKind.Date && v.Number == asked.Number)
            : First((_, v) => PivotValueComparer.Instance.Equals(v, asked));

        static int Start(PivotGroup group, double number)
        {
            var interval = group.Interval > 0 ? group.Interval : 1;
            var k = Math.Round((number - Math.Floor(group.Start)) / interval);
            if (group.By == PivotGroupBy.Range)
                k = Math.Round((number - group.Start) / interval);
            var start = (group.By == PivotGroupBy.Range ? group.Start : Math.Floor(group.Start)) + k * interval;
            return k >= 0 && k < group.Items.Count - 2 && Math.Abs(start - number) <= 1e-9 * Math.Max(1, Math.Abs(number)) ? (int)k + 1 : -1;
        }
    }

    /// <summary>The cell where the one row and the one column meet that show the items asked for.</summary>
    /// <param name="bare">Fields that show no item in that line: the levels below a member of the data model that is asked for itself.</param>
    static Answer Find(PivotTable table, int data, Dictionary<int, int> places, PivotFunction? function, HashSet<int>? bare = null)
    {
        var definition = table.Definition;
        var frame = table.Frame;
        if (frame.Rows.Length == 0 || frame.Columns.Length == 0)
            return new Answer(null, null, Unknown: true);
        foreach (var (field, place) in places)
        {
            if (definition.RowFields.Contains(field) || definition.ColumnFields.Contains(field))
                continue;
            // A filter answers for the item it shows.
            if (definition.PageFields.Find(p => p.Field == field) is not { } page || page.Item != place)
                return Answer.NoReference;
        }
        var row = Line(frame, frame.Rows, Laid(definition.RowFields), rows: true);
        var column = Line(frame, frame.Columns, Laid(definition.ColumnFields), rows: false);
        if (row < 0 || column < 0)
            return Answer.NoReference;
        return new Answer(new CellRef(frame.Data.Row + row, frame.Data.Column + column), null);

        // Other programs write the values field with one data field alone, where it has no lines of its own.
        List<int> Laid(List<int> fields) => definition.DataFields.Count > 1 ? fields : fields.FindAll(f => f >= 0);

        int Line(PivotFrame frame, PivotFrame.Line[] lines, List<int> fields, bool rows)
        {
            var values = fields.IndexOf(-2);
            var wanted = new int[fields.Count];
            Array.Fill(wanted, -1);
            var innermost = -1;
            for (var level = 0; level < fields.Count; level++)
            {
                if (places.TryGetValue(fields[level], out var place))
                    (wanted[level], innermost) = (place, level);
            }
            // A subtotal's function is meant for the axis with an item that has others inside it, or totals below all lines.
            var own = innermost >= 0 && (innermost < fields.FindLastIndex(f => f >= 0) || Array.Exists(lines, l => l.Kind == PivotFrame.Kind.Subtotal && l.Items is [PivotLayout.NoItem, ..])) ? function : null;
            var path = new int[fields.Count];
            var found = -1;
            // The lines inside the items asked for: they stand for them where these have no line of their own (see below).
            var (inside, first) = (0, -1);
            for (var i = 0; i < lines.Length; i++)
            {
                var line = lines[i];
                if (line.Kind is PivotFrame.Kind.Data or PivotFrame.Kind.Subtotal)
                {
                    for (var level = line.First; level <= line.Level && level < path.Length; level++)
                        path[level] = line.Items[level - line.First];
                    // Levels a line does not reach have no items, also not for a line that begins below them.
                    for (var level = line.Level + 1; level < path.Length; level++)
                        path[level] = PivotLayout.NoItem;
                }
                if (line.Kind == PivotFrame.Kind.Blank)
                    continue;
                if (line.Kind == PivotFrame.Kind.Grand)
                {
                    if (innermost < 0 && (values < 0 || line.Data == data))
                        return i;
                    continue;
                }
                // The line of the innermost item asked for, with the others on its way.
                var last = Math.Min(line.Level, fields.Count - 1);
                if (values >= 0 && (line.Kind == PivotFrame.Kind.Subtotal || values > last ? line.Kind != PivotFrame.Kind.Subtotal || line.Data != data : path[values] != data))
                    continue;
                if (values >= 0 && last == values)
                    last--;
                if (last < innermost || innermost < 0 && last >= 0)
                    continue;
                var fits = true;
                for (var level = 0; level <= last && fits; level++)
                    fits = wanted[level] < 0 ? path[level] == PivotLayout.NoItem || bare?.Contains(fields[level]) != true : wanted[level] == path[level];
                if (!fits)
                    continue;
                if (last > innermost)
                {
                    if (inside++ == 0)
                        first = i;
                    continue;
                }
                // It has a line of its own, with a value or without.
                inside = int.MinValue;
                if (!Shows(i, last))
                    continue;
                // Items named without those around them have to be there once only.
                if (found >= 0)
                    return -1;
                found = i;
            }
            // An item in tabular form without a subtotal begins in the first line of those inside it: the value of that line is
            // its value where it is the only one (measured: p198 to p205; a subtotal of an item inside is a line too).
            return found < 0 && inside == 1 && own == null && bare == null ? first : found;

            // Whether a line has values: the one of an item with others inside it only where its subtotal stands there.
            bool Shows(int at, int last)
            {
                var line = lines[at];
                if (line.Kind == PivotFrame.Kind.Subtotal)
                    return line.Function == own;
                if (own != null && !(last >= 0 && frame.Field(fields[last]) is { Subtotals.Count: 1, SubtotalTop: true, Outline: true }))
                    return false;
                if (last < 0 || (values > last ? values : last) == fields.Count - 1 || values >= 0 && last + 1 == values && values == fields.Count - 1)
                    return true;
                var field = frame.Field(fields[last]);
                // A member of the data model that is closed has the values of its hierarchy, but not of those inside it (measured: make 55, "a hierarchy in
                // tabular form", "tabular form", "an item that is closed on the columns").
                if (bare != null && field != null)
                    return rows && field is { SingleSubtotal: true, SubtotalTop: true, Outline: true } || last + 1 < fields.Count && bare.Contains(fields[last + 1]) && (at + 1 >= lines.Length || lines[at + 1].Kind != PivotFrame.Kind.Data || lines[at + 1].First <= last);
                return field == null || path[last] < field.Items.Count && !field.Items[path[last]].ShowDetail || field is { SingleSubtotal: true, SubtotalTop: true, Outline: true };
            }
        }
    }

    // ------------------------------------------------------------------------------------------------------------
    // The old form: GETPIVOTDATA(cell, "East Apples Total")

    /// <summary>
    /// The cell a text names: captions of items, of a data field, items with their field ("Region[East]", with a subtotal's
    /// function "Region[East;Sum]" or as "Region East"), the names of the fields that are summed up, in any order, between
    /// apostrophes where they are; nothing for the grand total. A word that is several of these is the field first, then an
    /// item, then a data field's caption (measured: p208), and one that begins or ends with a blank is found between
    /// apostrophes only (p197).
    /// </summary>
    public static Answer Find(PivotTable table, string text)
    {
        if (table.CacheOrNull is not { } cache)
            return new Answer(null, null, Unknown: true);
        var definition = table.Definition;
        var fields = definition.RowFields.Concat(definition.ColumnFields).Concat(definition.PageFields.Select(p => p.Field)).Where(f => f >= 0 && f < cache.Fields.Count).ToList();
        // Each with what it does where it is met: false where it is no more to be had.
        var names = new List<(string Name, Func<bool> Take)>();
        var places = new Dictionary<int, int>();
        var (data, lost, waiting) = (-1, false, -1);
        PivotFunction? function = null;
        for (var f = 0; f < cache.Fields.Count && f < definition.Fields.Count; f++)
        {
            var field = f;
            // The name of a field that is summed up stands for its data field, that of another for the item of it that follows.
            var summed = definition.DataFields.FindIndex(d => d.Field == field);
            Func<bool> take = summed >= 0 ? () => Data(summed) : () => Waits(field);
            names.Add((cache.Fields[field].Name, take));
            if (definition.Fields[field].Caption is { Length: > 0 } caption && !Same(caption, cache.Fields[field].Name))
                names.Add((caption, take));
        }
        foreach (var field in fields)
        {
            var values = cache.Fields[field].TableItems;
            var items = definition.Fields[field].Items;
            for (var p = 0; p < items.Count; p++)
            {
                if (items[p].Type != "data")
                    continue;
                var place = p;
                var name = items[p].Caption ?? PivotText.Label((uint)items[p].Index < (uint)values.Count ? values[items[p].Index] : PivotValue.Missing, table.Workbook);
                names.Add((name, () => Item(field, place)));
            }
        }
        for (var d = 0; d < definition.DataFields.Count; d++)
        {
            var place = d;
            names.Add((definition.DataFields[d].Name, () => Data(place)));
        }
        var at = 0;
        while (true)
        {
            while (at < text.Length && text[at] == ' ')
                at++;
            if (at == text.Length)
                break;
            var rest = text.AsSpan(at);
            if (InField(rest) is var (length, chosen) && length > 0)
            {
                chosen!();
                at += length;
                continue;
            }
            // The longest name that ends where the text ends or with a space.
            var quoted = rest[0] == '\'' && rest[1..].IndexOf('\'') is > 0 and var end ? rest.Slice(1, end).ToString() : null;
            var best = quoted ?? "";
            foreach (var (name, _) in names)
            {
                if (quoted == null && name.Length > best.Length && name[0] != ' ' && name[^1] != ' ' && Begins(rest, name) && (rest.Length == name.Length || rest[name.Length] == ' '))
                    best = name;
            }
            var meant = best.Length == 0 ? [] : names.FindAll(n => Same(n.Name, best));
            // A field named twice (measured: "Region Region" is #N/A, where Region has an item of that name too).
            if (meant.Count == 0 || waiting >= 0 && (Same(cache.Fields[waiting].Name, best) || Same(definition.Fields[waiting].Caption, best)))
                return Answer.NotAvailable;
            if (!meant.Exists(n => n.Take()))
                lost = true;
            at += quoted != null ? quoted.Length + 2 : best.Length;
        }
        if (data < 0)
            data = definition.DataFields.Count == 1 ? 0 : -1;
        return data < 0 || lost || waiting >= 0 ? Answer.NoReference : Find(table, data, places, function);

        bool Data(int place)
        {
            if (data >= 0 || waiting >= 0)
                return false;
            data = place;
            return true;
        }

        bool Waits(int field)
        {
            lost |= waiting >= 0;
            waiting = field;
            return true;
        }

        bool Item(int field, int place)
        {
            if (waiting >= 0 && waiting != field || !places.TryAdd(field, place))
                return false;
            waiting = -1;
            return true;
        }

        static bool Begins(ReadOnlySpan<char> text, string name) => text.StartsWith(name, StringComparison.OrdinalIgnoreCase);

        // An item behind its field's name: Region[East], Region[East;Sum].
        (int Length, Action? Chosen) InField(ReadOnlySpan<char> rest)
        {
            foreach (var field in fields)
            {
                foreach (var name in new[] { definition.Fields[field].Caption, cache.Fields[field].Name })
                {
                    if (string.IsNullOrEmpty(name) || !Begins(rest, name) || rest.Length <= name.Length || rest[name.Length] != '[' || rest[name.Length..].IndexOf(']') is not (> 0 and var close))
                        continue;
                    var inside = rest.Slice(name.Length + 1, close - 1).ToString();
                    PivotFunction? of = null;
                    if (inside.LastIndexOf(';') is > 0 and var mark && Function(inside[(mark + 1)..].Trim()) is { } own)
                        (inside, of) = (inside[..mark], own);
                    // Blanks around the item count between apostrophes only (measured: p197).
                    var place = PivotLookup.Item(table, cache, field, PivotValue.FromText(inside.Trim(' ').Trim('\'')));
                    if (place < 0)
                        return (0, null);
                    return (name.Length + close + 1, () =>
                    {
                        lost |= !Item(field, place);
                        function = of ?? function;
                    });
                }
            }
            return (0, null);
        }

        PivotFunction? Function(string name)
        {
            foreach (var words in new[] { PivotWords.For(table.Workbook.Culture), PivotWords.English })
            {
                var index = Array.FindIndex(words.Functions, w => Same(w, name));
                if (index >= 0)
                    return (PivotFunction)index;
            }
            return null;
        }
    }
}
