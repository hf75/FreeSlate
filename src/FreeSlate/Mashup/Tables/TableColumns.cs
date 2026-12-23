namespace FreeSlate.Mashup;

/// <summary>
/// The columns of tables: chosen, removed, renamed, put in another order, added, put together, split, and their cells
/// changed, as Excel's answers show it (questions/m/tables-columns.txt).
/// </summary>
static class TableColumns
{
    public static void Add(LibraryBuilder to)
    {
        Names(to);
        Choices(to);
        More(to);
        Together(to);
        to.Function("Table.SplitColumn",
            "(table as table, sourceColumn as text, splitter as function, optional columnNamesOrNumber as any, optional default as any, optional extraColumns as any) as table", Split);
        Changes(to);
        Fills(to);
    }

    // --- What there is --------------------------------------------------------------------------------------------

    static void Names(LibraryBuilder to)
    {
        to.Function("Table.ColumnNames", "(table as table) as list", c => MList.OfTexts(c.Table(0).Columns).Typed(MType.Text));
        to.Function("Table.ColumnCount", "(table as table) as number", c => MNumber.Of(c.Table(0).Columns.Count));
        to.Function("Table.Column", "(table as table, column as text) as list", c => c.Table(0).Column(TableTools.Place(c.Table(0), c.Text(1))));
        to.Function("Table.HasColumns", "(table as table, columns as any) as logical", c =>
        {
            var columns = c.Table(0).Columns;
            return MLogical.Of(c[1] switch
            {
                MText name => columns.Contains(name.Text),
                MList names => names.Values.All(n => n is MText name && columns.Contains(name.Text)),
                _ => throw MException.NotOfType(c[1], MType.List),
            });
        });
        to.Function("Table.ColumnsOfType", "(table as table, listOfTypes as list) as list", c =>
        {
            var row = c.Table(0).Layout.Row;
            MType[] types = [.. c.List(1).Values.Select(t => t as MType ?? throw MException.NotOfType(t, MType.TypeType))];
            return MList.OfTexts(row.Names.Where((_, i) => types.Any(row.Fields[i].Type.Is))).Typed(MType.Text);
        });
    }

    // --- Fewer, others, in another order --------------------------------------------------------------------------

    static void Choices(LibraryBuilder to)
    {
        to.Function("Table.SelectColumns", "(table as table, columns as any, optional missingField as nullable number) as table", c =>
        {
            var table = c.Table(0);
            var (names, missing) = (TableTools.Names(c[1]), RecordLibrary.MissingOf(c, 2));
            RecordLibrary.Once(names);
            if (missing == RecordLibrary.Missing.Ignore)
                names.RemoveAll(n => !table.Columns.Contains(n));
            return Chosen(table, names, missing == RecordLibrary.Missing.UseNull);
        });
        to.Function("Table.RemoveColumns", "(table as table, columns as any, optional missingField as nullable number) as table", c =>
        {
            var table = c.Table(0);
            var (names, missing) = (TableTools.NamesOnce(c[1]), RecordLibrary.MissingOf(c, 2));
            if (missing == RecordLibrary.Missing.Error)
                TableTools.Places(table, names);
            return Chosen(table, [.. table.Columns.Where(n => !names.Contains(n))], false);
        });
        to.Function("Table.ReorderColumns", "(table as table, columnOrder as list, optional missingField as nullable number) as table", c =>
        {
            var table = c.Table(0);
            var (names, missing) = (TableTools.NamesOnce(c[1]), RecordLibrary.MissingOf(c, 2));
            if (missing == RecordLibrary.Missing.Error)
                TableTools.Places(table, names);
            // As with the fields of records: where a named column stands comes the next of the names.
            var (ordered, next) = (new List<string>(), 0);
            foreach (var name in table.Columns)
                ordered.Add(names.Contains(name) ? names[next++] : name);
            ordered.AddRange(names[next..]);
            if (missing == RecordLibrary.Missing.Ignore)
                ordered.RemoveAll(n => !table.Columns.Contains(n));
            return Chosen(table, ordered, true);
        });
        to.Function("Table.RenameColumns", "(table as table, renames as list, optional missingField as nullable number) as table", Rename);
        to.Function("Table.PrefixColumns", "(table as table, prefix as text) as table", c =>
        {
            var table = c.Table(0);
            return Renamed(table, MKeys.Unique([.. table.Columns.Select(n => $"{c.Text(1)}.{n}")]));
        });
        to.Function("Table.TransformColumnNames", "(table as table, nameGenerator as function, optional options as nullable record) as table", Rewrite);
    }

    /// <summary>Some columns of a table; where it may, one that is not there is a column of nulls.</summary>
    static MTable Chosen(MTable table, List<string> names, bool optional) =>
        SortedTable.Under(table, n => names.Contains(n) ? n : null, below => MOperators.Columns(below, MKeys.Unique([.. names]), optional)) ?? MOperators.Columns(table, MKeys.Unique([.. names]), optional);

    /// <summary>The table with other names of its columns, one for each. Its keys go by the new names.</summary>
    static MTable Renamed(MTable table, MKeys names)
    {
        var old = table.Columns;
        return SortedTable.Under(table, n => names[old.IndexOf(n)], Anew) ?? Anew(table);

        MTable Anew(MTable table) => TableTools.Renamed(table, table.Layout.Remade(names, [.. table.Layout.Row.Fields], n => names[old.IndexOf(n)]));
    }

    static MValue Rename(Call call)
    {
        var table = call.Table(0);
        var missing = RecordLibrary.MissingOf(call, 2);
        var names = table.Columns.ToArray();
        var (seen, lacking) = (new HashSet<string>(StringComparer.Ordinal), new List<string>());
        var renames = call.List(1);
        foreach (var operation in renames.Items.FirstOrDefault()?.Value switch { null => [], MList => renames.Values, _ => [renames] })
        {
            // The whole list is shown where one of its changes is none (measured).
            if ((operation as MList)?.ToArray() is not [var one, var other] || one.Value is not MText from || other.Value is not MText to)
                throw MException.Expression("A change of names is a list of the old and the new one.", renames);
            if (!seen.Add(from.Text))
                throw MException.Twice(from.Text);
            var at = table.Columns.IndexOf(from.Text);
            if (at >= 0)
                names[at] = to.Text;
            else if (missing == RecordLibrary.Missing.Error)
                throw MException.NoColumn(from.Text);
            else if (missing == RecordLibrary.Missing.UseNull)
                lacking.Add(to.Text);
        }
        var renamed = Renamed(table, MKeys.Of(names));
        if (lacking.Count == 0)
            return renamed;
        MKeys.Of([.. names, .. lacking]);
        return Chosen(renamed, [.. names, .. lacking], true);
    }

    /// <summary>
    /// Names a function makes. One that comes out as another did gets a number behind it. Names that stay what they were
    /// come first (measured: cut to three characters abcdef, abcdeg and abc are ab1, ab2 and abc).
    /// </summary>
    static MValue Rewrite(Call call)
    {
        var (table, generator) = (call.Table(0), call.Callback(1));
        var options = TableTools.Options(call, 2, "Comparer", "MaxLength");
        int? longest = options.Option("MaxLength") is { } most ? Call.Whole(most) : null;
        if (longest < 0)
            throw MException.Expression("The length of a name must not be negative.", options["MaxLength"]);
        IEqualityComparer<MValue> equality = options.Option("Comparer") is { } comparer ? new ComparerEquality(comparer as MFunction ?? throw MException.NotOfType(comparer, MType.Function)) : ValueEquality.Default;

        string[] names = [.. table.Columns.Select(n => Cut(TableTools.Name(generator.Invoke(MText.Of(n))), longest))];
        var taken = new HashSet<MValue>(equality);
        var tried = new Dictionary<string, int>(StringComparer.Ordinal);
        var settled = new bool[names.Length];
        for (var i = 0; i < names.Length; i++)
            settled[i] = names[i] == table.Columns[i] && taken.Add(MText.Of(names[i]));
        for (var i = 0; i < names.Length; i++)
        {
            if (!settled[i] && !taken.Add(MText.Of(names[i])))
                names[i] = Another(names[i]);
        }
        return Renamed(table, MKeys.Unique(names));

        static string Cut(string name, int? length) => name.Length > length ? name[..length.Value] : name;

        // First the numbers of one digit, then those of two, for which the name is cut one character more.
        string Another(string name)
        {
            for (var digits = 1; digits <= Math.Min(longest ?? 9, 9); digits++)
            {
                var stem = longest is { } length ? Cut(name, length - digits) : name;
                for (var number = tried.GetValueOrDefault(stem) + 1; number < Math.Pow(10, digits); number++)
                {
                    tried[stem] = number;
                    if (stem + number.ToString(System.Globalization.CultureInfo.InvariantCulture) is var other && taken.Add(MText.Of(other)))
                        return other;
                }
            }
            throw MException.Expression("The names cannot be told apart in so few characters.", MText.Of(name));
        }
    }

    // --- More -----------------------------------------------------------------------------------------------------

    static void More(LibraryBuilder to)
    {
        to.Function("Table.AddColumn", "(table as table, newColumnName as text, columnGenerator as function, optional columnType as nullable type) as table", c =>
        {
            var (name, generator) = (c.Text(1), c.Callback(2));
            var type = c[3] as MType ?? generator.Signature.Result;
            return SortedTable.Under(c.Table(0), n => n, Added) ?? Added(c.Table(0));

            MTable Added(MTable table) => new MappedTable(table, table.Layout.And(name, type), row => [.. row.Fields, MDelayed.Of(() => generator.Invoke(row))],
                [.. Enumerable.Range(0, table.Columns.Count), -1], TableTools.Reads(table, generator), Passing.All);
        });
        to.Function("Table.DuplicateColumn", "(table as table, columnName as text, newColumnName as text, optional columnType as nullable type) as table", c =>
        {
            var place = TableTools.Place(c.Table(0), c.Text(1));
            var type = c[3] as MType ?? c.Table(0).Layout.Row.Fields[place].Type;
            return SortedTable.Under(c.Table(0), n => n, Added) ?? Added(c.Table(0));

            MTable Added(MTable table) => new MappedTable(table, table.Layout.And(c.Text(2), type), row => [.. row.Fields, row[place]], [.. Enumerable.Range(0, table.Columns.Count), place], [], Passing.All);
        });
        to.Function("Table.AddIndexColumn",
            "(table as table, newColumnName as text, optional initialValue as nullable number, optional increment as nullable number, optional columnType as nullable type) as table", c =>
        {
            var table = c.Table(0);
            return new Indexed(table, table.Layout.And(c.Text(1), c[4] as MType ?? MType.Number).WithoutPartitionValues, c.Number(2, 0), c.Number(3, 1));
        });
    }

    /// <summary>
    /// A table whose last column counts the rows. The numbers come from adding, not from multiplying (measured: the ninth
    /// from 0 by 0.1 is 0.79999999999999993). A row that is an error has its number too and is none any more (measured).
    /// </summary>
    sealed class Indexed(MTable source, MTableType layout, double first, double step) : MTable(layout)
    {
        public override IEnumerable<MRecord> Rows
        {
            get
            {
                var number = first;
                foreach (var row in source.Rows)
                {
                    yield return Numbered(row, number);
                    number += step;
                }
            }
        }

        MRecord Numbered(MRecord row, double number) => new(Columns, [.. row.Fields, MNumber.Of(number)]);

        public override bool TryCount(out long count) => source.TryCount(out count);

        public override long Count => source.Count;

        // Whole numbers come out the same either way.
        public override MRecord? At(int index) => first != Math.Floor(first) || step != Math.Floor(step) || Math.Abs(first) + Math.Abs(step) * index > 9e15 ? base.At(index)
            : source.At(index) is { } row ? Numbered(row, first + step * index) : null;
    }

    // --- Several into one, one into several -----------------------------------------------------------------------

    static void Together(LibraryBuilder to)
    {
        to.Function("Table.CombineColumns", "(table as table, sourceColumns as list, combiner as function, column as text) as table", c =>
        {
            var (table, combiner) = (c.Table(0), c.Callback(2));
            var places = TableTools.Places(table, TableTools.NamesOnce(c[1]));
            // Without columns the new one comes last and nothing is known of it (measured).
            return United(table, c.Text(3), places, places.Length == 0 ? MType.Any : combiner.Signature.Result, table.Columns.Count,
                cells => MDelayed.Of(() => combiner.Invoke(MList.Of(cells))));
        });
        to.Function("Table.CombineColumnsToRecord", "(table as table, newColumnName as text, sourceColumns as list, optional options as nullable record) as table", c =>
        {
            var table = c.Table(0);
            var names = TableTools.NamesOnce(c[2]);
            var places = TableTools.Places(table, names);
            var options = TableTools.Options(c, 3, "DisplayNameColumn", "TypeName");
            var shown = options.Option("DisplayNameColumn") is { } display ? TableTools.Place(table, TableTools.Name(display)) : -1;
            if (places.Length == 0 && table.Columns.Count == 0)
                throw MException.NotOfType(MNull.Value, MType.Text);
            var keys = MKeys.Unique([.. names]);
            MType type = MRecordType.Of(keys, [.. places.Select(p => table.Layout.Row.Fields[p].Type)]);
            MType? named = null;
            if (options.Option("TypeName") is { } typeName)
            {
                var notes = new MRecord(("Documentation.TypeName", typeName));
                (type, named) = ((MType)type.WithMetadata(notes), (MType)MRecordType.OfAny(keys).WithMetadata(notes));
            }
            // Without columns the new one comes before the last (measured).
            return United(table, c.Text(1), places, type, table.Columns.Count - 1, (cells, row) =>
            {
                var record = named == null ? new MRecord(keys, cells) : new MRecord(keys, cells, MMarks.Of(named, null));
                return shown < 0 ? record : MDelayed.Of(() => record.WithMetadata(new MRecord(("Documentation.DisplayName", MDelayed.Of(() => TextLibrary.From(row[shown].Value, c.Engine.Culture))))));
            });
        });
    }

    static MTable United(MTable table, string name, int[] places, MType type, int other, Func<MReference[], MReference> cell) => United(table, name, places, type, other, (cells, _) => cell(cells));

    /// <summary>A table with one column in the place of several: that of the last that was named (measured: c and a of a, b, c make m, b).</summary>
    static MTable United(MTable table, string name, int[] places, MType type, int other, Func<MReference[], MRecord, MReference> cell)
    {
        var at = places.Length == 0 ? other : places[^1];
        var sources = new List<int>();
        for (var i = 0; i <= table.Columns.Count; i++)
        {
            if (i == at)
                sources.Add(-1);
            if (i < table.Columns.Count && !places.Contains(i))
                sources.Add(i);
        }
        var old = table.Layout.Row.Fields;
        if (sources.Exists(s => s >= 0 && table.Columns[s] == name))
            throw MException.Twice(name);
        var layout = table.Layout.Remade(MKeys.Unique([.. sources.Select(s => s < 0 ? name : table.Columns[s])]), [.. sources.Select(s => s < 0 ? new MField(type) : old[s])],
            n => places.Contains(table.Columns.IndexOf(n)) ? null : n);
        int[] order = [.. sources];
        return TableTools.RowByRow(table, layout, row =>
        {
            var parts = Array.ConvertAll(places, p => row[p]);
            return Array.ConvertAll(order, s => s < 0 ? cell(parts, row) : row[s]);
        });
    }

    /// <summary>
    /// A column split into several. How many there are says the first row where nobody else does. Values without a column are
    /// left out unless they are asked for; an error of the splitter is one in the new cells only.
    /// </summary>
    static MValue Split(Call call)
    {
        var (table, column, splitter) = (call.Table(0), call.Text(1), call.Callback(2));
        var place = table.Columns.IndexOf(column);
        if (place < 0)
            throw MException.Expression($"The table has no column \"{column}\".");
        string[] names = call[3] switch
        {
            MNull => Counted(table.Rows.FirstOrDefault() is { } first ? Parts(first[place].Value).Length : 0),
            MNumber number => number.TryWhole(out var count) && count is >= 0 and < 1 << 20 ? Counted((int)count) : throw NoColumns(),
            MList list => Given(list),
            _ => throw NoColumns(),
        };
        MKeys columns = MKeys.Of([.. table.Columns.Take(place), .. names, .. table.Columns.Skip(place + 1)]);
        var field = new MField(TableMaking.IsOfTexts(splitter) ? MType.Text.Nullable : MType.Any);
        var layout = table.Layout.Remade(columns, [.. table.Layout.Row.Fields.Take(place), .. Enumerable.Repeat(field, names.Length), .. table.Layout.Row.Fields.Skip(place + 1)], n => n == column ? null : n);
        return TableTools.RowByRow(table, layout, row =>
        {
            var cells = new MReference[columns.Count];
            row.Fields[..place].CopyTo(cells);
            row.Fields[(place + 1)..].CopyTo(cells.AsSpan(place + names.Length));
            var parts = new Lazy<MReference[]>(() => Laid(Parts(row[place].Value)), LazyThreadSafetyMode.None);
            for (var i = 0; i < names.Length; i++)
            {
                var part = i;
                cells[place + i] = MDelayed.Of(() => parts.Value[part].Value);
            }
            return cells;
        });

        MReference[] Parts(MValue value) => (splitter.Invoke(value) is var said && said is MList list ? list : throw MException.NotOfType(said, MType.List)).ToArray();

        MReference[] Laid(MReference[] parts)
        {
            var cells = new MReference[names.Length];
            var extra = call.Has(5) ? Call.Whole(call[5]) : (int)TableTools.Extra.Ignore;
            if (extra is < 0 or > 2)
                throw MException.Expression("The number stands for nothing here: ExtraValues.List, ExtraValues.Error and ExtraValues.Ignore do.", call[5]);
            if (extra == (int)TableTools.Extra.Error && parts.Length > names.Length)
                throw MException.Format($"There are more than {names.Length} values.", new MRecord(("Count", MList.Of(MNumber.Of(names.Length))), ("Values", MList.Of(parts))));
            for (var i = 0; i < cells.Length; i++)
                cells[i] = i < parts.Length ? parts[i] : call[4];
            if (extra == (int)TableTools.Extra.List && names.Length > 0)
                cells[^1] = parts.Length < names.Length ? MList.Empty : MList.Of(parts[(names.Length - 1)..]);
            return cells;
        }

        string[] Counted(int count) => [.. Enumerable.Range(1, count).Select(i => column + "." + i.ToString(System.Globalization.CultureInfo.InvariantCulture))];

        static MException NoColumns() => MException.Expression("The new columns are given by a list of their names or their number.");

        // The errors tell how Excel looks for a name that is free: it puts all names in a row behind a line (measured).
        string[] Given(MList list)
        {
            var all = "_" + string.Concat(table.Columns);
            var given = new List<string>();
            foreach (var item in list.Values)
            {
                if (item is not MText name)
                    throw MException.Operator("&", MText.Of(all), item);
                if (given.Contains(name.Text))
                    throw MException.Twice(all + name.Text);
                given.Add(name.Text);
            }
            return [.. given];
        }
    }

    // --- Other cells ----------------------------------------------------------------------------------------------

    static void Changes(LibraryBuilder to)
    {
        to.Function("Table.TransformColumns",
            "(table as table, transformOperations as list, optional defaultTransformation as nullable function, optional missingField as nullable number) as table", Transform);
        to.Function("Table.ReplaceValue", "(table as table, oldValue as any, newValue as any, replacer as function, columnsToSearch as list) as table", Replace);
        to.Function("Table.ReplaceErrorValues", "(table as table, errorReplacement as list) as table", c =>
        {
            var table = c.Table(0);
            var others = new Dictionary<int, MReference>();
            foreach (var operation in Operations(c.List(1)))
            {
                var parts = operation.ToArray();
                if (parts.Length < 2)
                    throw MException.Expression("A replacement is a list of a column's name and a value.", operation);
                var name = TableTools.Name(parts[0].Value);
                if (!others.TryAdd(TableTools.Place(table, name), parts[1]))
                    throw MException.Expression($"The column \"{name}\" comes twice.");
            }
            MField[] fields = [.. table.Layout.Row.Fields.Select((f, i) => others.ContainsKey(i) ? f with { Type = f.Type.Nullable } : f)];
            return TableTools.RowByRow(table, table.Layout.Remade(table.Columns, fields, n => others.ContainsKey(table.Columns.IndexOf(n)) ? null : n), row =>
            {
                var cells = row.Fields.ToArray();
                foreach (var (place, other) in others)
                {
                    var cell = cells[place];
                    if (cell is not MValue)
                        cells[place] = MDelayed.Of(() => TableTools.TryRead(cell, out var value) ? value : other.Value);
                }
                return cells;
            });
        });
    }

    /// <summary>Changes given as a list of lists, or a single one alone.</summary>
    static IEnumerable<MList> Operations(MList list)
    {
        var first = list.Items.FirstOrDefault()?.Value;
        return first == null ? [] : first is not MList && list.Count > 1 ? [list] : list.Values.Select(v => v as MList ?? throw MException.NotOfType(v, MType.List));
    }

    /// <summary>
    /// Changes of cells by functions. A column changed has the type that was given or the one the function says it gives, and
    /// belongs to no key any more; one whose function gives back what it is given stays what it was (measured with each _).
    /// </summary>
    static MValue Transform(Call call)
    {
        var (table, other) = (call.Table(0), call[2] as MFunction);
        var missing = RecordLibrary.MissingOf(call, 3);
        var columns = table.Columns;
        var functions = new MFunction?[columns.Count];
        MField[] fields = [.. table.Layout.Row.Fields];
        var (seen, lacking) = (new HashSet<string>(StringComparer.Ordinal), new List<string>());
        foreach (var operation in Operations(call.List(1)))
        {
            var parts = operation.ToArray();
            if (parts.Length < 2)
                throw MException.Expression("A change is a list of a column's name, a function and, where one likes, a type.", operation);
            var name = TableTools.Name(parts[0].Value);
            var function = parts[1].Value as MFunction ?? throw MException.NotOfType(parts[1].Value, MType.Function);
            // Three make a type, four none (measured).
            var type = parts.Length == 3 ? parts[2].Value as MType ?? throw MException.NotOfType(parts[2].Value, MType.TypeType) : parts.Length == 2 ? null : MType.Any;
            if (!seen.Add(name))
                throw MException.Twice(name);
            var place = columns.IndexOf(name);
            if (place < 0 && missing == RecordLibrary.Missing.Error)
                throw MException.NoColumn(name);
            if (place < 0 && missing == RecordLibrary.Missing.UseNull)
                lacking.Add(name);
            if (place >= 0)
                Set(place, function, type);
        }
        for (var i = 0; i < functions.Length && other != null; i++)
        {
            if (!seen.Contains(columns[i]))
                Set(i, other, null);
        }

        var layout = table.Layout.Remade(columns, fields, n => functions[columns.IndexOf(n)] != null ? null : n);
        int[] changed = [.. Enumerable.Range(0, functions.Length).Where(i => functions[i] != null)];
        MTable made = changed.Length == 0 ? table : new MappedTable(table, layout, row =>
        {
            var cells = row.Fields.ToArray();
            foreach (var i in changed)
            {
                var (cell, function) = (cells[i], functions[i]!);
                // One that gives the same whatever it is given does so for an error too (measured with each 1).
                cells[i] = function.Constant is { } constant && Called(function) ? constant : MDelayed.Of(() => function.Invoke(cell.Value));
            }
            return cells;
        }, [.. functions.Select((f, i) => f == null ? i : -1)], Array.TrueForAll(changed, i => functions[i]!.Reads != null) ? changed : null, Passing.All, columns.Count > 1);
        return lacking.Count == 0 ? made : MOperators.Columns(made, columns.And([.. lacking]), true);

        void Set(int place, MFunction function, MType? type)
        {
            if (type == null && function.IsIdentity && Fits(function.Signature.Types[0], fields[place].Type) && Fits(function.Signature.Result, fields[place].Type))
                return;
            (functions[place], fields[place]) = (function, new MField(type ?? function.Signature.Result));
        }

        static bool Fits(MType asked, MType there) => asked.Same(MType.Any) || there.Is(asked);
    }

    /// <summary>Whether a function can be called with one value, whatever that is.</summary>
    internal static bool Called(MFunction function) => function.Signature is { Required: <= 1, Names.Count: >= 1 } signature && MType.Any.Is(signature.Types[0]);

    /// <summary>
    /// Values replaced in some columns. What is old and new may be worked out from the row by a function. The type goes on to
    /// hold the new value too where values are replaced by the function of the library (measured: a null among numbers makes
    /// nullable number, a text any); for other functions it is what they say they give.
    /// </summary>
    static MValue Replace(Call call)
    {
        var (table, old, other, replacer) = (call.Table(0), call[1], call[2], call.Callback(3));
        var names = TableTools.NamesOnce(call[4]);
        var places = TableTools.Places(table, names);
        var isPlain = replacer is LibraryFunction { Name: "Replacer.ReplaceValue" };
        MField[] fields = [.. table.Layout.Row.Fields];
        foreach (var i in places)
            fields[i] = new MField(!isPlain ? replacer.Signature.Result : other is MFunction ? MType.Any : MType.Union(fields[i].Type, other.Type));
        var constant = replacer.Constant is { } value && replacer.Signature is { Required: <= 3, Names.Count: >= 3 } ? value : null;
        return new MappedTable(table, table.Layout.Remade(table.Columns, fields, n => names.Contains(n) ? null : n), row =>
        {
            var cells = row.Fields.ToArray();
            foreach (var i in places)
            {
                var cell = cells[i];
                cells[i] = constant ?? MDelayed.Of(() => replacer.Invoke(cell.Value, Of(old, row), Of(other, row)));
            }
            return cells;
        }, [.. Enumerable.Range(0, fields.Length).Select(i => places.Contains(i) ? -1 : i)], Read(), Passing.All);

        static MValue Of(MValue given, MRecord row) => given is MFunction function ? function.Invoke(row) : given;

        int[]? Read()
        {
            if (replacer.Reads == null)
                return null;
            var read = places.ToList();
            foreach (var function in new[] { old, other }.OfType<MFunction>())
            {
                if (TableTools.Reads(table, function) is not { } some)
                    return null;
                read.AddRange(some);
            }
            return [.. read];
        }
    }

    // --- Gaps -----------------------------------------------------------------------------------------------------

    static void Fills(LibraryBuilder to)
    {
        to.Function("Table.FillDown", "(table as table, columns as list) as table", c =>
        {
            var table = c.Table(0);
            var places = TableTools.Places(table, TableTools.Names(c[1]));
            return new Filled(table, places, false);
        });
        to.Function("Table.FillUp", "(table as table, columns as list) as table", c =>
        {
            var table = c.Table(0);
            var places = TableTools.Places(table, TableTools.Names(c[1]));
            return new Filled(table, places, true);
        });
        to.Function("Table.ClearDown", "(table as table, columns as list) as table", c =>
        {
            var table = c.Table(0);
            var places = TableTools.Places(table, TableTools.Names(c[1]));
            return places.Length == 0 ? table : MTable.Stream(table.Layout, () => Cleared(table, places));
        });
    }

    /// <summary>A table whose empty cells hold what the cells above them do, or below. An error is no empty cell and goes on like any value (measured).</summary>
    sealed class Filled(MTable source, int[] places, bool upwards) : MTable(source.Layout)
    {
        public override IEnumerable<MRecord> Rows
        {
            get
            {
                var last = new MReference[places.Length];
                Array.Fill(last, MNull.Value);
                if (!upwards)
                {
                    foreach (var row in source.Rows)
                        yield return Whole(row, last);
                    yield break;
                }
                var rows = source.Rows.ToArray();
                for (var i = rows.Length - 1; i >= 0; i--)
                    rows[i] = Whole(rows[i], last);
                foreach (var row in rows)
                    yield return row;
            }
        }

        MRecord Whole(MRecord row, MReference[] last)
        {
            MReference[]? cells = null;
            for (var i = 0; i < places.Length; i++)
            {
                if (TableTools.TryRead(row[places[i]], out var value) && value.IsNull)
                {
                    if (row.Error == null && last[i] is not MNull)
                        (cells ??= row.Fields.ToArray())[places[i]] = last[i];
                }
                else
                {
                    last[i] = row[places[i]];
                }
            }
            return cells == null ? row.Under(Columns) : new MRecord(Columns, cells);
        }

        public override bool TryCount(out long count) => source.TryCount(out count);

        public override long Count => source.Count;
    }

    /// <summary>The counterpart of filling: where all the cells are what they are in the row above, they become null.</summary>
    static IEnumerable<MRecord> Cleared(MTable table, int[] places)
    {
        MRecord? above = null;
        foreach (var given in table.Rows)
        {
            var row = given.TakenOut;
            if (above is not { } before)
            {
                above = row;
                yield return row;
                continue;
            }
            var same = new Lazy<bool>(() => Array.TrueForAll(places, i => MOperators.Equal(before[i].Value, row[i].Value)), LazyThreadSafetyMode.None);
            var cells = row.Fields.ToArray();
            foreach (var i in places)
            {
                var cell = cells[i];
                cells[i] = MDelayed.Of(() => same.Value ? MNull.Value : cell.Value);
            }
            yield return new MRecord(table.Columns, cells);
            above = row;
        }
    }
}
