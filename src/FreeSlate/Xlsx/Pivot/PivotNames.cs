using Kind = FreeSlate.Xlsx.Pivot.PivotArea.Kind;
using Reference = FreeSlate.Xlsx.Pivot.PivotArea.Reference;

namespace FreeSlate.Xlsx.Pivot;

/// <summary>
/// Parts of a pivot table by names, in the words of Excel's PivotTable.PivotSelect: "Region[East] 'Sum of Sales'". What
/// Excel makes of them was measured with 900 selections (questions/pivot/areas, "pick" in b01 to b24).
/// </summary>
static class PivotNames
{
    const string ColumnGrand = "Column Grand Total", RowGrand = "Row Grand Total";

    public static PivotArea Area(PivotTable table, string names, PivotAreaCells cells, bool firstLine)
    {
        var report = new PivotReport(table);
        var definition = table.Definition;
        PivotArea Shown(PivotArea area) => report.Cells(area).Count > 0 ? area : throw new InvalidOperationException($"The pivot table shows no part {names}.");
        switch (cells)
        {
            // Where the corner is says no name (measured: any name the table has selects it).
            case PivotAreaCells.Corner or PivotAreaCells.TopRight:
                return Shown(new PivotArea { Type = cells == PivotAreaCells.Corner ? Kind.Origin : Kind.TopRight, DataOnly = false, LabelOnly = true, Outline = false, FieldPosition = 0 });
            case PivotAreaCells.Button:
                {
                    var field = Field(table, names.Trim() is ['\'', .., '\''] quoted ? quoted[1..^1].Replace("''", "'") : names.Trim());
                    var (axis, position) = field < 0 ? (null, -1) : Place(definition, field);
                    if (position < 0)
                        throw new ArgumentException($"The pivot table has no field {names} on its axes.", nameof(names));
                    return Shown(new PivotArea { Type = Kind.Button, Field = field, DataOnly = false, LabelOnly = true, Outline = false, Axis = axis, FieldPosition = position });
                }
        }
        var (labels, values) = (cells == PivotAreaCells.Labels, cells == PivotAreaCells.Values);
        var tokens = Tokens(names);
        if (tokens.Count == 0)
            return new PivotArea { Type = Kind.All, DataOnly = values, LabelOnly = labels, Outline = false, FieldPosition = 0 };
        var (grandRow, grandColumn) = (false, false);
        var references = new List<Reference>();
        foreach (var (name, inner) in tokens)
        {
            var first = references.Count == 0 && !grandRow && !grandColumn;
            if (inner == null && name is ColumnGrand or RowGrand)
            {
                (grandRow, grandColumn) = (grandRow || name == ColumnGrand, grandColumn || name == RowGrand);
                continue;
            }
            var reference = Named(table, name, inner).With(selected: first);
            if (references.Exists(r => r.Field == reference.Field))
                throw new ArgumentException($"'{names}' names items of one field twice.", nameof(names));
            references.Add(reference);
        }
        // One grand total names the innermost field beside it, or, where that is only the data fields, the first field of its own axis.
        var (own, at, on) = ((int?)null, 0, (string?)null);
        if (grandRow != grandColumn && references.Count > 0)
        {
            var places = references.Where(r => r.Field >= 0).Select(r => (r.Field, Place: Place(definition, r.Field))).Where(p => p.Place.Position >= 0).OrderBy(p => p.Place.Position).ToList();
            if (places.Count > 0)
                (own, at, on) = (places[^1].Field, places[^1].Place.Position, places[^1].Place.Axis);
            else if ((grandRow ? definition.RowFields : definition.ColumnFields).FindIndex(f => f >= 0) is >= 0 and var level)
                (own, at, on) = ((grandRow ? definition.RowFields : definition.ColumnFields)[level], level, grandRow ? "axisRow" : "axisCol");
        }
        PivotArea Made(bool dataOnly, bool labelOnly) => new()
        {
            Field = own, DataOnly = dataOnly, LabelOnly = labelOnly, GrandRow = grandRow, GrandColumn = grandColumn, Outline = firstLine, Axis = on, FieldPosition = at,
            References = [.. references.OrderBy(r => r.Field)],
        };
        // Where the label of the first name is not one of the table's, the values are meant alone (measured: "Ax Bx" of two fields on the rows).
        if (cells == PivotAreaCells.LabelsAndValues && references.Count > 0 && references.Count + (grandRow ? 1 : 0) + (grandColumn ? 1 : 0) > 1 && report.Cells(Made(false, true)).Count == 0)
            values = true;
        return Shown(Made(values, labels));
    }

    /// <summary>The axis a field stands on and its place there, the data fields counted; -1 for a field on none.</summary>
    static (string? Axis, int Position) Place(PivotDefinition definition, int field) =>
        definition.RowFields.IndexOf(field) is >= 0 and var row ? ("axisRow", row) : definition.ColumnFields.IndexOf(field) is >= 0 and var column ? ("axisCol", column)
        : definition.PageFields.FindIndex(p => p.Field == field) is >= 0 and var page ? ("axisPage", page) : (null, -1);

    static bool Same(string? a, string? b) => string.Equals(a, b, StringComparison.OrdinalIgnoreCase);

    static bool IsValues(PivotTable table, string name) => Same(name, "Values") || Same(name, PivotWords.For(table.Workbook.Culture).Values) || Same(name, table.Definition.DataCaption);

    /// <summary>A field by its caption or its name; -1 for none.</summary>
    static int Field(PivotTable table, string name)
    {
        var fields = table.Fields;
        for (var pass = 0; pass < 2; pass++)
        {
            for (var i = 0; i < fields.Count; i++)
            {
                if (Same(pass == 0 ? fields[i].Caption : fields[i].SourceName, name))
                    return i;
            }
        }
        return -1;
    }

    static int Data(PivotTable table, string name)
    {
        for (var i = 0; i < table.DataFields.Count; i++)
        {
            if (Same(table.DataFields[i].Caption, name))
                return i;
        }
        return -1;
    }

    static int Item(PivotTable table, int field, string name) => table.Fields[field].Items.FirstOrDefault(i => Same(i.Name, name))?.Place ?? -1;

    static Reference Named(PivotTable table, string name, List<string>? inner)
    {
        var definition = table.Definition;
        if (inner == null)
        {
            if (Data(table, name) is >= 0 and var data)
                return new Reference { Field = -2, Items = [data] };
            if (IsValues(table, name))
                return new Reference { Field = -2 };
            if (Field(table, name) is >= 0 and var field && Place(definition, field).Position >= 0)
                return new Reference { Field = field };
            foreach (var on in definition.RowFields.Concat(definition.ColumnFields).Concat(definition.PageFields.Select(p => p.Field)).Where(f => f >= 0))
            {
                if (Item(table, on, name) is >= 0 and var item)
                    return new Reference { Field = on, Items = [item] };
            }
            throw new ArgumentException($"The pivot table has no part {name}.", nameof(name));
        }
        var all = inner.Count == 0 || inner[0].Length == 0 || Same(inner[0], "All");
        if (IsValues(table, name))
        {
            var item = all ? -1 : Data(table, inner[0]);
            if (!all && item < 0 || inner.Count > 1)
                throw new ArgumentException($"The pivot table has no data field {string.Join(";", inner)}.", nameof(name));
            return new Reference { Field = -2, Items = all ? [] : [item] };
        }
        var of = Field(table, name);
        if (of < 0 || Place(definition, of).Position < 0)
            throw new ArgumentException($"The pivot table has no field {name} on its axes.", nameof(name));
        var place = all ? -1 : Item(table, of, inner[0]);
        if (!all && place < 0)
            throw new ArgumentException($"The field {name} has no item {inner[0]}.", nameof(name));
        // "Data" are the items' own lines, "Total" and the functions' names their totals; the blank lines between items are no part a file can name.
        var (data2, automatic, functions) = (false, false, new List<PivotFunction>());
        foreach (var word in inner.Skip(1))
        {
            if (Same(word, "Data"))
                data2 = true;
            else if (Same(word, "Total"))
                automatic = true;
            else if (Function(table, word) is { } function)
                functions.Add(function);
            else
                throw new ArgumentException($"'{word}' names no part of the item {inner[0]}.", nameof(name));
        }
        return new Reference { Field = of, Items = all ? [] : [place], Automatic = automatic, Functions = functions, WithItems = data2 && (automatic || functions.Count > 0) };
    }

    static PivotFunction? Function(PivotTable table, string word)
    {
        foreach (var words in new[] { PivotWords.English, PivotWords.For(table.Workbook.Culture) })
        {
            if (Array.FindIndex(words.Functions, f => Same(f, word)) is >= 0 and var at)
                return (PivotFunction)at;
        }
        return null;
    }

    /// <summary>The names of a selection, each with what stands in its brackets.</summary>
    static List<(string Name, List<string>? Inner)> Tokens(string text)
    {
        var tokens = new List<(string, List<string>?)>();
        var at = 0;
        while (true)
        {
            while (at < text.Length && text[at] == ' ')
                at++;
            if (at == text.Length)
                return tokens;
            var whole = Array.Find([ColumnGrand, RowGrand], g => string.Compare(text, at, g, 0, g.Length, StringComparison.OrdinalIgnoreCase) == 0 && (at + g.Length == text.Length || text[at + g.Length] == ' '));
            if (whole != null)
            {
                tokens.Add((whole, null));
                at += whole.Length;
                continue;
            }
            var quoted = text[at] == '\'';
            var name = quoted ? Quoted(text, ref at) : Until(text, ref at, " [");
            if (quoted && Array.Find([ColumnGrand, RowGrand], g => Same(g, name)) is { } grand)
                name = grand;
            List<string>? inner = null;
            if (at < text.Length && text[at] == '[')
            {
                at++;
                inner = [];
                while (true)
                {
                    inner.Add(at < text.Length && text[at] == '\'' ? Quoted(text, ref at) : Until(text, ref at, ";]").Trim());
                    if (at >= text.Length)
                        throw new ArgumentException($"'{text}' has a bracket that is not closed.", nameof(text));
                    if (text[at++] == ']')
                        break;
                }
            }
            else if (quoted && name.EndsWith(']') && name.Contains('['))
            {
                // The whole of a name with its brackets in apostrophes.
                tokens.AddRange(Tokens(name));
                continue;
            }
            tokens.Add((name, inner));
        }
    }

    static string Until(string text, ref int at, string ends)
    {
        var from = at;
        while (at < text.Length && !ends.Contains(text[at]))
            at++;
        return text[from..at];
    }

    static string Quoted(string text, ref int at)
    {
        var name = new System.Text.StringBuilder();
        for (at++; at < text.Length; at++)
        {
            if (text[at] == '\'')
            {
                if (at + 1 >= text.Length || text[at + 1] != '\'')
                {
                    at++;
                    return name.ToString();
                }
                at++;
            }
            name.Append(text[at]);
        }
        throw new ArgumentException($"'{text}' has an apostrophe that is not closed.", nameof(text));
    }
}
