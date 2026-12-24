using System.Globalization;
using System.Text;
using FreeSlate.Xlsx.Model;

namespace FreeSlate.Xlsx.Pivot;

// A table on the data model made formulas: what each of its cells becomes.
sealed partial class PivotLayout
{
    /// <summary>
    /// The formulas the cells of a table on the data model become, as Excel makes them (measured: make 41, "made formulas", "made formulas of two
    /// fields", "made formulas with the filters"): a label names its member together with those around it, a total the member of all with the total's
    /// caption, a value the cells of the filters, that of the measure in the corner, the last label of its row and that of its column:
    /// =CUBEVALUE("ThisWorkbookDataModel",$A$3,$A5,B$4). Slicers and timelines are named behind them (not measured), a filter that shows several
    /// members becomes a set (not measured).
    /// </summary>
    /// <param name="filters">Whether the filters above the table become formulas, too.</param>
    internal static List<(int Row, int Column, string Text, bool IsValue)> Formulas(PivotTable table, bool filters)
    {
        var layout = new PivotLayout(table);
        layout.Geometry();
        return layout.answers is ModelAnswers { View: var view } ? layout.Formulas(view, filters) : throw new InvalidOperationException("The PivotTable report is not on the data model.");
    }

    List<(int Row, int Column, string Text, bool IsValue)> Formulas(ModelView view, bool filters)
    {
        var found = new List<(int Row, int Column, string Text, bool IsValue)>();
        var model = ModelFields.Of(table.Cache);
        var names = new Dictionary<int, string[]>();
        var common = new StringBuilder();
        for (var j = 0; j < Math.Min(definition.PageFields.Count, view.Pages.Count); j++)
        {
            var (row, column) = FilterCell(j);
            common.Append(',').Append(Place(row, column + 1, "$", "$"));
            if (filters)
                found.Add((row, column + 1, Shown(view.Pages[j]), false));
        }
        var behind = new StringBuilder();
        foreach (var name in book.SlicerCaches.Where(c => c.IsOlap && c.PivotTables.Contains(table)).Select(c => c.Name).Concat(book.TimelineCaches.Where(c => c.PivotTables.Contains(table)).Select(c => c.Name)))
            behind.Append(',').Append(name);
        // The one measure stands in the corner where fields are on the columns.
        if (dataCount == 1 && (Columns.Fields.Count > 0 ? Rows.Fields.Count > 0 || Classic : Classic))
        {
            common.Append(',').Append(Place(top, left, "$", "$"));
            found.Add((top, left, Data(0), false));
        }

        var (rows, columns) = (new string?[Rows.Lines.Count], new string?[Columns.Lines.Count]);
        for (var i = 0; i < rows.Length; i++)
        {
            var (line, row) = (Rows.Lines[i], top + firstDataRow + i);
            switch (line.Type)
            {
                case "blank":
                    continue;
                case "data" when line.Path.Count == 0:
                    if (firstDataColumn > 0 && dataCount == 1 && !Classic)
                    {
                        found.Add((row, left, Data(0), false));
                        rows[i] = Place(row, left, "", "$");
                    }
                    continue;
                case "data":
                    for (var s = 0; s < line.Path.Count; s++)
                    {
                        if (s >= line.Repeat || Repeats(Rows, s))
                            found.Add((row, left + labelColumns[s], Member(line.Path.GetRange(0, s + 1), null), false));
                    }
                    rows[i] = Place(row, left + labelColumns[line.Path.Count - 1], "", "$");
                    continue;
                default:
                    var column = left + (line.Type == "grand" ? 0 : labelColumns[line.Path.Count - 1]);
                    found.Add((row, column, Total(Rows, line), false));
                    rows[i] = Place(row, column, "", "$");
                    continue;
            }
        }
        for (var j = 0; j < columns.Length; j++)
        {
            var (line, column) = (Columns.Lines[j], left + firstDataColumn + j);
            switch (line.Type)
            {
                case "blank":
                    continue;
                case "data" when line.Path.Count == 0:
                    if (dataCount == 1 && Rows.DataLevel < 0 && !Classic && Columns.Fields.Count == 0)
                    {
                        found.Add((top, column, Data(0), false));
                        columns[j] = Place(top, column, "$", "");
                    }
                    continue;
                case "data":
                    for (var s = 0; s < line.Path.Count; s++)
                    {
                        if (s >= line.Repeat || Repeats(Columns, s))
                            found.Add((top + firstHeaderRow + s, column, Member(line.Path.GetRange(0, s + 1), null), false));
                    }
                    columns[j] = Place(top + firstHeaderRow + line.Path.Count - 1, column, "$", "");
                    continue;
                default:
                    var row = top + firstHeaderRow + (line.Type == "grand" ? 0 : line.Path.Count - 1);
                    found.Add((row, column, Total(Columns, line), false));
                    columns[j] = Place(row, column, "$", "");
                    continue;
            }
        }
        for (var i = 0; i < rows.Length && dataCount > 0; i++)
        {
            for (var j = 0; j < columns.Length; j++)
            {
                if (Rows.Lines[i].Values && Columns.Lines[j].Values)
                    found.Add((top + firstDataRow + i, left + firstDataColumn + j, $"CUBEVALUE({Connection}{common}{(rows[i] == null ? "" : "," + rows[i])}{(columns[j] == null ? "" : "," + columns[j])}{behind})", true));
            }
        }
        return found;

        string Data(int d) => Cube([view.Data[d].Unique], definition.DataFields[d].Name is { Length: > 0 } name && name != view.Data[d].Caption ? name : null);

        // A member with those around it; of one hierarchy the last alone, whose name has those above it.
        string Member(List<Step> path, string? caption)
        {
            var parts = new List<(ModelEntry? Entry, string Name)>();
            foreach (var step in path)
            {
                if (step.Node is not { } node)
                {
                    parts.Add((null, view.Data[step.Data].Unique));
                    if (step == path[^1] && definition.DataFields[step.Data].Name is { Length: > 0 } name && name != view.Data[step.Data].Caption)
                        caption ??= name;
                    continue;
                }
                var entry = model.Find(cacheFields[node.Field].Name)?.Entry;
                parts.RemoveAll(p => entry != null && p.Entry == entry);
                if (!names.TryGetValue(node.Field, out var all))
                    names[node.Field] = all = ModelView.Names(cacheFields[node.Field]);
                var item = definition.Fields[node.Field].Items[node.Place];
                parts.Add((entry, all[item.Index]));
                if (step == path[^1])
                    caption ??= item.Caption;
            }
            return Cube([.. parts.Select(p => p.Name)], caption);
        }

        string Total(Axis axis, Line line)
        {
            if (line.Type != "grand")
            {
                var path = line.Path;
                return Member(line.Data >= 0 && !path.Exists(s => s.Node == null) ? [.. path, new Step(null, line.Data)] : path, SubtotalLabel(axis, line));
            }
            var all = model.Find(cacheFields[axis.Fields.Find(f => f >= 0)].Name)!.Value.Entry.All;
            return Cube(axis.DataLevel >= 0 && line.Data >= 0 ? [all, view.Data[line.Data].Unique] : [all], GrandLabel(axis, line));
        }

        // What a filter above the table shows: a member, or a set of several.
        string Shown(ModelView.Part page)
        {
            if (page is not { Several: true, Chosen.Count: > 0 } || page.Alone != null)
                return Cube([page.Alone ?? page.Page], null);
            var set = "{" + string.Join(",", page.Chosen) + "}";
            return $"CUBESET({Connection},{Quoted(page.Except ? $"Except({page.Entry!.Field(1)}.Members,{set})" : set)},{Quoted(words.MultipleItems)})";
        }
    }

    const string Connection = $"\"{ModelParts.ModelConnection}\"";

    static string Cube(IReadOnlyList<string> members, string? caption)
    {
        var text = new StringBuilder("CUBEMEMBER(").Append(Connection).Append(',');
        if (members.Count == 1)
            text.Append(Quoted(members[0]));
        else if (members.All(m => Quoted(m).Length <= 257))
            text.Append('{').AppendJoin(',', members.Select(Quoted)).Append('}');
        else
            // No text of an array has more than 255 signs: then the tuple is one text put together.
            text.Append(Quoted("(" + string.Join(",", members) + ")"));
        if (caption != null)
            text.Append(',').Append(Quoted(caption));
        return text.Append(')').ToString();
    }

    /// <summary>A text in a formula; one longer than the 255 signs a text may have there is put together of several.</summary>
    static string Quoted(string text)
    {
        const int most = 255;
        var written = new StringBuilder("\"");
        var length = 0;
        for (var i = 0; i < text.Length; i++)
        {
            var width = text[i] == '"' ? 2 : char.IsHighSurrogate(text[i]) && i + 1 < text.Length ? 2 : 1;
            if (length + width > most)
            {
                written.Append("\"&\"");
                length = 0;
            }
            length += width;
            written.Append(text[i]);
            if (text[i] == '"')
                written.Append('"');
            else if (width == 2)
                written.Append(text[++i]);
        }
        return written.Append('"').ToString();
    }

    static string Place(int row, int column, string rowFixed, string columnFixed) => string.Create(CultureInfo.InvariantCulture, $"{columnFixed}{CellRef.ColumnName(column)}{rowFixed}{row + 1}");
}
