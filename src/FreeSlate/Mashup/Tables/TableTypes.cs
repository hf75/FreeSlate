namespace FreeSlate.Mashup;

/// <summary>The types of columns: given to them, with the cells turned into it, and told.</summary>
static class TableTypes
{
    public static void Add(LibraryBuilder to)
    {
        to.Function("Table.TransformColumnTypes", "(table as table, typeTransformations as list, optional culture as any) as table", Changed);
        to.Function("Table.Schema", "(table as table) as table", c => TypeLibrary.Schema(c.Table(0).Layout));
    }

    /// <summary>Whether a name of a type says how a number is kept.</summary>
    public static bool IsOfNumbers(string name) => name is "Byte.Type" or "Int8.Type" or "Int16.Type" or "Int32.Type" or "Int64.Type" or "Single.Type" or "Double.Type" or "Decimal.Type" or "Currency.Type" or "Percentage.Type";

    /// <summary>
    /// The functions that turn a value into one of a type, by the name of the type or the word for its kind. A type whose name
    /// says something else (Day.Type, Uri.Type) counts as its kind; a type of values that are made of others has none (all
    /// measured).
    /// </summary>
    static string? Converter(MType type, out MType made)
    {
        made = type.Nullable;
        if (type.Name is { } name && (IsOfNumbers(name) || name == "Guid.Type"))
            return string.Concat(type.Name.AsSpan(0, type.Name.IndexOf('.')), ".From");
        made = MType.Plain(type.Base).Nullable;
        return type.Base switch
        {
            MTypeBase.Logical => "Logical.From",
            MTypeBase.Number => "Number.From",
            MTypeBase.Time => "Time.From",
            MTypeBase.Date => "Date.From",
            MTypeBase.DateTime => "DateTime.From",
            MTypeBase.DateTimeZone => "DateTimeZone.From",
            MTypeBase.Duration => "Duration.From",
            MTypeBase.Text => "Text.From",
            MTypeBase.Binary => "Binary.From",
            MTypeBase.AnyNonNull => null,
            _ => throw MException.Expression("There is no way to turn values into those of the type.", MText.Of(type.Base == MTypeBase.None && type.IsNullable ? "Null" : type.Base.ToString())),
        };
    }

    /// <summary>
    /// The columns get the types and their cells become values of these, in the way of a region: that of the run, or one the
    /// last argument names, alone or in a record that may say what to do with columns that are not there.
    /// </summary>
    static MTable Changed(Call call)
    {
        var table = call.Table(0);
        MValue culture = MNull.Value;
        var missing = RecordLibrary.Missing.Error;
        switch (call[2])
        {
            case MNull:
                break;
            case MText region:
                culture = region;
                break;
            case MRecord options:
                foreach (var name in options.Names)
                {
                    if (name is not ("Culture" or "MissingField"))
                        throw MException.Expression($"\"{name}\" is no option of {call.Function}.");
                }
                culture = options.Find("Culture") ?? MNull.Value;
                if (options.Option("MissingField") is { } wanted)
                {
                    missing = wanted is not MNumber ? throw MException.Expression("What is to happen with missing columns is said by a MissingField.") : Call.Whole(wanted) switch
                    {
                        0 => RecordLibrary.Missing.Error,
                        1 => RecordLibrary.Missing.Ignore,
                        2 => RecordLibrary.Missing.UseNull,
                        _ => throw MException.Expression("The number stands for nothing here.", wanted),
                    };
                }
                break;
            default:
                throw MException.Expression("A region is given by its name.");
        }
        // A region nobody knows is as good as none (measured with xx-YY).
        culture = culture switch
        {
            MNull => MNull.Value,
            MText region => MCulture.Find(region.Text) != null ? region : MNull.Value,
            _ => throw MException.Expression("A region is given by its name."),
        };

        var fields = new List<MField>(table.Layout.Row.Fields);
        var names = new List<string>(table.Columns);
        var steps = new List<(int Place, Func<MValue, MValue> Convert)>();
        var changed = new HashSet<string>(StringComparer.Ordinal);
        foreach (var (name, type) in Wanted(call.List(1)))
        {
            var converter = Converter(type, out var made);
            if (!changed.Add(name))
                throw MException.Twice(name);
            var place = table.Columns.IndexOf(name);
            if (place < 0)
            {
                if (missing == RecordLibrary.Missing.Error)
                    throw MException.NoColumn(name);
                if (missing == RecordLibrary.Missing.UseNull)
                {
                    names.Add(name);
                    fields.Add(new MField(MType.Null));
                }
                continue;
            }
            fields[place] = new MField(made);
            if (converter != null)
                steps.Add((place, Converted(call.Engine, converter, culture)));
        }
        if (changed.Count == 0)
            return table;
        var columns = names.Count == table.Columns.Count ? table.Columns : MKeys.Unique([.. names]);
        var layout = table.Layout.Remade(columns, [.. fields], name => changed.Contains(name) ? null : name);
        var origins = new int[names.Count];
        for (var i = 0; i < origins.Length; i++)
            origins[i] = i < table.Columns.Count && !changed.Contains(names[i]) ? i : -1;
        return new MappedTable(table, layout, row =>
        {
            var cells = new MReference[origins.Length];
            row.Fields.CopyTo(cells);
            Array.Fill(cells, MNull.Value, row.Count, cells.Length - row.Count);
            foreach (var (place, convert) in steps)
                cells[place] = new Cell(cells[place], convert);
            return cells;
        }, origins, [.. steps.Select(s => s.Place)], Passing.All);
    }

    /// <summary>A cell made of another one when somebody reads it.</summary>
    sealed class Cell(MReference from, Func<MValue, MValue> convert) : MDelayed
    {
        MReference? from = from;

        protected override MValue Work() => convert(from!.Value);

        protected override void Forget() => from = null;
    }

    /// <summary>A list of pairs of a name and a type, or one of them alone.</summary>
    static IEnumerable<(string Name, MType Type)> Wanted(MList list)
    {
        var parts = list.ToArray();
        if (parts.Length == 0)
            return [];
        return parts[0].Value is MText ? [Pair(list)] : parts.Select(p => Pair(p.Value as MList ?? throw MException.NotOfType(p.Value, MType.List)));

        static (string, MType) Pair(MList pair)
        {
            var parts = pair.ToArray();
            if (parts.Length < 2)
                throw MException.Expression("A new type is given by the name of the column and the type.", pair);
            return (TableTools.Name(parts[0].Value), parts[1].Value as MType ?? throw MException.NotOfType(parts[1].Value, MType.TypeType));
        }
    }

    /// <summary>What turns a value into one of a type: the function of the library for it. A text without a character is null but where texts or bytes are wanted (measured).</summary>
    static Func<MValue, MValue> Converted(MashupEngine engine, string name, MValue culture)
    {
        var function = (MFunction)engine.Named(name)!.Value;
        var takesEmpty = name is "Text.From" or "Binary.From";
        if (name == "Guid.From")
            return value => value is MText or MNull ? function.Invoke(value) : throw MException.NotOfType(value, MType.Text);
        if (function.Signature.Names.Count > 1)
            return value => value is MNull || !takesEmpty && value is MText { Text: "" } ? MNull.Value : function.Invoke(value, culture);
        return value => value is MNull || !takesEmpty && value is MText { Text: "" } ? MNull.Value : function.Invoke(value);
    }
}
