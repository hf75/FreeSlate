namespace FreeSlate.Mashup;

/// <summary>The functions of records.</summary>
static class RecordLibrary
{
    /// <summary>What becomes of a field that is not there (<c>MissingField.Type</c>).</summary>
    internal enum Missing { Error, Ignore, UseNull }

    internal static Missing MissingOf(Call call, int parameter) => call.Whole(parameter, 0) switch
    {
        0 => Missing.Error,
        1 => Missing.Ignore,
        2 => Missing.UseNull,
        _ => throw MException.Expression("The number stands for nothing here: MissingField.Error, MissingField.Ignore and MissingField.UseNull do.", call[parameter]),
    };

    public static void Add(LibraryBuilder to)
    {
        to.Choices("MissingField", "Error", "Ignore", "UseNull");
        to.Function("Record.FieldCount", "(record as record) as Int32.Type", c => MNumber.Of(c.Record(0).Count));
        to.Function("Record.FieldNames", "(record as record) as list", c => MList.OfTexts(c.Record(0).Names).Typed(MType.Text));
        to.Function("Record.FieldValues", "(record as record) as list", c => MList.Of([.. c.Record(0).Fields]));
        to.Function("Record.Field", "(record as record, field as text) as any", c => c.Record(0)[c.Text(1)]);
        to.Function("Record.FieldOrDefault", "(record as nullable record, field as text, optional defaultValue as any) as any",
            c => c[0] is MRecord record && record.Find(c.Text(1)) is { } value ? value : c[2]);
        to.Function("Record.HasFields", "(record as record, fields as any) as logical", c => MLogical.Of(Names(c[1]).All(c.Record(0).Names.Contains)));
        to.Function("Record.AddField", "(record as record, fieldName as text, value as any, optional delayed as nullable logical) as record", c =>
        {
            var record = c.Record(0);
            if (record.Names.Contains(c.Text(1)))
                throw MException.Twice(c.Text(1));
            // The field has the type of its value (measured); that of one worked out later is not known.
            if (!c.Logical(3))
                return Added(record, c.Text(1), c[2], c[2].Type);
            var function = c[2] as MFunction ?? throw MException.NotOfType(c[2], MType.Function);
            return Added(record, c.Text(1), MDelayed.Of(() => function.Invoke()), MType.Any);
        });
        to.Function("Record.Combine", "(records as list) as record",
            c => c.List(0).Values.Aggregate(MRecord.Empty, (all, next) => all.With(next as MRecord ?? throw MException.NotOfType(next, MType.Record))));
        to.Function("Record.SelectFields", "(record as record, fields as any, optional missingField as nullable number) as record", c =>
        {
            var record = c.Record(0);
            var (names, missing) = (Names(c[1]), MissingOf(c, 2));
            Once(names);
            if (missing == Missing.Error)
                return MOperators.Fields(record, MKeys.Unique([.. names]), false);
            if (missing == Missing.Ignore)
                names.RemoveAll(n => !record.Names.Contains(n));
            return MOperators.Fields(record, MKeys.Unique([.. names]), true);
        });
        to.Function("Record.RemoveFields", "(record as record, fields as any, optional missingField as nullable number) as record", c =>
        {
            var record = c.Record(0);
            var (names, missing) = (Names(c[1]), MissingOf(c, 2));
            Once(names);
            if (missing == Missing.Error && names.Find(n => !record.Names.Contains(n)) is { } lacking)
                throw MException.NoField(record, lacking);
            return MOperators.Fields(record, MKeys.Unique([.. record.Names.Where(n => !names.Contains(n))]), false);
        });
        to.Function("Record.RenameFields", "(record as record, renames as list, optional missingField as nullable number) as record", c =>
        {
            var record = c.Record(0);
            var missing = MissingOf(c, 2);
            var names = record.Names.ToArray();
            var changes = Pairs(c.List(1)).ToList();
            Once([.. changes.Select(p => p.From)]);
            var lacking = new List<string>();
            foreach (var (from, to) in changes)
            {
                var at = record.Names.IndexOf(from);
                if (at >= 0)
                    names[at] = to;
                else if (missing == Missing.Error)
                    throw MException.NoField(record, from);
                else if (missing == Missing.UseNull)
                    lacking.Add(to);
            }
            var renamed = Renamed(record, MKeys.Of(names));
            foreach (var name in lacking)
                renamed = renamed.Names.Contains(name) ? throw MException.Twice(name) : Added(renamed, name, MNull.Value, MType.Null);
            return renamed;
        });
        to.Function("Record.ReorderFields", "(record as record, fieldOrder as list, optional missingField as nullable number) as record", c =>
        {
            var record = c.Record(0);
            var (names, missing) = (Names(c[1]), MissingOf(c, 2));
            Once(names);
            if (missing == Missing.Error && names.Find(n => !record.Names.Contains(n)) is { } lacking)
                throw MException.NoField(record, lacking);
            // Where a named field stands comes the next of the names, there or not; the names left over come last
            // (measured: {"x", "a"} makes [x, b, c, a] of [a, b, c]).
            var (ordered, next) = (new List<string>(), 0);
            foreach (var name in record.Names)
                ordered.Add(names.Contains(name) ? names[next++] : name);
            ordered.AddRange(names[next..]);
            if (missing == Missing.Ignore)
                ordered.RemoveAll(n => !record.Names.Contains(n));
            return MOperators.Fields(record, MKeys.Unique([.. ordered]), true);
        });
        to.Function("Record.TransformFields", "(record as record, transformOperations as list, optional missingField as nullable number) as record", Transform);
        to.Function("Record.FromList", "(list as list, fields as any) as record", c =>
        {
            var values = c.List(0).ToArray();
            var type = c[1] as MRecordType;
            var names = type?.Names ?? MKeys.Of([.. Names(c[1])]);
            if (names.Count != values.Length || type != null && type.Fields.Any(f => f.IsOptional))
                throw MException.Expression("There are more fields than values, or fewer.", c[0]);
            return new MRecord(names, values, type == null ? null : MMarks.Of(type, null));
        });
        to.Function("Record.FromTable", "(table as table) as record", c =>
        {
            var table = c.Table(0);
            var (name, value) = (table.Columns.IndexOf("Name"), table.Columns.IndexOf("Value"));
            var rows = table.Rows.ToList();
            if ((name < 0 || value < 0) && rows.Count > 0)
                throw MException.NoField(rows[0], name < 0 ? "Name" : "Value");
            return new MRecord(MKeys.Of([.. rows.Select(r => r[name].Value is MText text ? text.Text : throw MException.NotOfType(r[name].Value, MType.Text))]), [.. rows.Select(r => r[value])], null);
        });
        to.Function("Record.ToList", "(record as record) as list", c => MList.Of([.. c.Record(0).Fields]));
        to.Function("Record.ToTable", "(record as record) as table", c => Table(c.Record(0)));
    }

    /// <summary>A row for each field of a record, with its name and its value.</summary>
    internal static MTable Table(MRecord record)
    {
        var layout = MTableType.Of(MRecordType.Of(MKeys.Of("Name", "Value"), [MType.Text, MType.Any]));
        return MTable.Of(layout, [.. Enumerable.Range(0, record.Count).Select(i => new MRecord(layout.Columns, MText.Of(record.Names[i]), record[i]))]);
    }

    /// <summary>Changes of fields by functions; a field changed has the type the function says it gives.</summary>
    static MRecord Transform(Call call)
    {
        var record = call.Record(0);
        var missing = MissingOf(call, 2);
        var names = record.Names.ToList();
        var values = record.Fields.ToArray().ToList();
        var types = Enumerable.Range(0, record.Count).Select(record.TypeOf).ToList();
        foreach (var operation in Operations(call.List(1)))
        {
            var parts = operation.ToArray();
            if (parts.Length != 2 || parts[0].Value is not MText name)
                throw MException.Expression("A change is a list of a field's name and a function.", operation);
            var function = parts[1].Value as MFunction ?? throw MException.NotOfType(parts[1].Value, MType.Function);
            var at = names.IndexOf(name.Text);
            if (at < 0)
            {
                if (missing == Missing.Error)
                    throw MException.NoField(record, name.Text);
                if (missing == Missing.Ignore)
                    continue;
                at = names.Count;
                names.Add(name.Text);
                values.Add(MNull.Value);
                types.Add(MType.Any);
            }
            var before = values[at];
            values[at] = MDelayed.Of(() => function.Invoke(before.Value));
            types[at] = function.Signature.Result;
        }
        var keys = names.Count == record.Count ? record.Names : MKeys.Unique([.. names]);
        return new MRecord(keys, [.. values], types.All(t => t.Same(MType.Any)) ? null : MMarks.Of(MRecordType.Of(keys, [.. types]), null));
    }

    /// <summary>The record with a field more.</summary>
    static MRecord Added(MRecord record, string name, MReference value, MType type)
    {
        var names = record.Names.And(name);
        var types = record.Types == null && type.Same(MType.Any) ? null : MRecordType.Of(names, [.. Enumerable.Range(0, record.Count).Select(record.TypeOf), type]);
        return new MRecord(names, [.. record.Fields, value], types == null ? null : MMarks.Of(types, null));
    }

    // --- What others use too --------------------------------------------------------------------------------------

    /// <summary>The record under other names of its fields.</summary>
    static MRecord Renamed(MRecord record, MKeys names) =>
        new(names, record.FieldArray, record.Types == null ? null : MMarks.Of(MRecordType.Of(names, [.. Enumerable.Range(0, record.Count).Select(record.TypeOf)]), null));

    /// <summary>Names given as a text or a list of texts.</summary>
    public static List<string> Names(MValue value) => value switch
    {
        MText text => [text.Text],
        MList list => [.. list.Values.Select(n => n is MText text ? text.Text : throw MException.NotOfType(n, MType.Text))],
        _ => throw MException.Expression("Names are given as a text or a list of texts.", value),
    };

    /// <summary>Sees to it that no name comes twice.</summary>
    internal static void Once(List<string> names)
    {
        for (var i = 1; i < names.Count; i++)
        {
            if (names.IndexOf(names[i]) < i)
                throw MException.Twice(names[i]);
        }
    }

    /// <summary>Changes given as a list of lists, or the list of a single one alone.</summary>
    public static IEnumerable<MList> Operations(MList list)
    {
        var first = list.Items.FirstOrDefault()?.Value;
        if (first == null)
            return [];
        return first is MList ? list.Values.Select(v => v as MList ?? throw MException.NotOfType(v, MType.List)) : [list];
    }

    /// <summary>Renames: {"old", "new"}, or a list of such.</summary>
    public static IEnumerable<(string From, string To)> Pairs(MList list)
    {
        foreach (var operation in Operations(list))
        {
            var parts = operation.ToArray();
            if (parts.Length != 2 || parts[0].Value is not MText from || parts[1].Value is not MText to)
                throw MException.Expression("A change of names is a list of the old and the new one.", operation);
            yield return (from.Text, to.Text);
        }
    }
}
