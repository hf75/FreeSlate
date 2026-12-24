namespace FreeSlate.Xlsx.Pivot;

// GETPIVOTDATA of tables on the data model, which are asked by the names of MDX: GETPIVOTDATA("[Measures].[Total]",$A$3,"[Products].[Color]",
// "[Products].[Color].&[Red]") (measured: tests/corpus/xlsx/questions/make/55-model-lookup.txt, whose blocks the comments name).
static partial class PivotLookup
{
    static Answer InModel(PivotTable table, PivotCache cache, string data, IReadOnlyList<Asked> items)
    {
        // A measure has its whole name alone, whatever the table calls it: "[Total]", "Total" and a caption of the table find nothing ("measures").
        var (definition, fields) = (table.Definition, cache.Fields);
        var measure = definition.DataFields.FindIndex(d => (uint)d.Field < (uint)fields.Count && Same(fields[d.Field].Name, data));
        if (measure < 0)
            return Answer.NoReference;
        var listed = ModelView.Listed(cache);
        string Hierarchy(int field) => PivotMarkup.Int(fields[field].Element, "hierarchy") is { } place && (uint)place < (uint)listed.Count ? listed[place] : "";
        var places = new Dictionary<int, int>();
        foreach (var item in items)
        {
            // Numbers and dates mean no member, not even where a member is one ("items by other names").
            if (item.Value.Kind != PivotValueKind.Text || item.Field.Length == 0)
                return Answer.NoReference;
            var (of, called) = Meant(item.Field);
            if (of.Count == 0)
                return Answer.NoReference;
            // A filter above the table answers for the member it shows, by its name or its caption ("a filter above the table").
            if (definition.PageFields.Find(p => of.Contains(p.Field)) is { } page)
            {
                if (!Same(item.Value.Text, page.Name is { Length: > 0 } name ? name : Hierarchy(page.Field) + ".[All]") && !Same(item.Value.Text, page.Caption ?? "All"))
                    return Answer.NoReference;
                continue;
            }
            // The same field may be asked again, for the same member.
            if (Member(of, item.Value.Text, called) is not { } member || !places.TryAdd(member.Field, member.Place) && places[member.Field] != member.Place)
                return Answer.NoReference;
        }
        // A member that is open has no values of the hierarchies inside it: 2023 and red find nothing where the quarters of 2023 show ("a hierarchy with a field inside").
        var bare = new HashSet<int>();
        foreach (var field in places.Keys)
        {
            for (var below = 0; below < fields.Count; below++)
            {
                if (!places.ContainsKey(below) && Hierarchy(below) is { Length: > 0 } name && name == Hierarchy(field) && Level(below) > Level(field))
                    bare.Add(below);
            }
        }
        return Find(table, measure, places, null, bare);

        int Level(int field) => PivotMarkup.Int(fields[field].Element, "level") ?? 0;

        // The fields of a hierarchy, [Dates].[Calendar], one of its levels, [Dates].[Calendar].[Year], or those with a caption of the model, Color.
        (List<int> Fields, bool ByCaption) Meant(string name)
        {
            var all = Enumerable.Range(0, Math.Min(fields.Count, definition.Fields.Count)).Where(f => definition.Fields[f].Axis != PivotAxis.None || definition.PageFields.Exists(p => p.Field == f)).ToList();
            var found = all.Where(f => Same(Hierarchy(f), name) || Same(fields[f].Name, name)).ToList();
            return found.Count > 0 ? (found, false) : (all.Where(f => Same(fields[f].Caption, name)).ToList(), true);
        }

        // A member by its whole name; by its caption only where the field is named by its own.
        (int Field, int Place)? Member(List<int> of, string name, bool captions)
        {
            foreach (var field in of)
            {
                var (names, shown, values) = (ModelView.Names(fields[field]), definition.Fields[field].Items, fields[field].Items);
                var place = shown.FindIndex(i => i.Type == "data" && (uint)i.Index < (uint)names.Length && Same(names[i.Index], name));
                if (place < 0 && captions && name.Length > 0)
                    place = shown.FindIndex(i => i.Type == "data" && (uint)i.Index < (uint)values.Count && Same(PivotText.Label(values[i.Index], table.Workbook), name));
                if (place >= 0)
                    return (field, place);
            }
            return null;
        }
    }
}
