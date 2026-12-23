namespace FreeSlate.Mashup;

/// <summary>
/// Tables made of records, rows, columns, lists and single values, and taken apart into them again, as Excel's answers
/// show it (questions/m/tables-make.txt).
/// </summary>
static class TableMaking
{
    public static void Add(LibraryBuilder to)
    {
        to.Function("Table.FromRecords", "(records as list, optional columns as any, optional missingField as nullable number) as table", FromRecords);
        to.Function("Table.FromRows", "(rows as list, optional columns as any) as table", FromRows);
        to.Function("Table.FromColumns", "(lists as list, optional columns as any) as table", FromColumns);
        to.Function("Table.FromList", "(list as list, optional splitter as nullable function, optional columns as any, optional default as any, optional extraValues as nullable number) as table", FromList);
        to.Function("Table.FromValue", "(value as any, optional options as nullable record) as table", FromValue);

        // What the rows are is part of the list's type, what the cells are is not (measured: ToRecords gives {[a = number]}, its items are [a = any]).
        to.Function("Table.ToRecords", "(table as table) as list", c =>
        {
            var table = c.Table(0);
            return MList.Stream(() => table.Rows.Select(row => row.Error is { } error ? MDelayed.Failed(error) : row)).Typed(table.Layout.Row);
        });
        to.Function("Table.ToRows", "(table as table) as list", c =>
        {
            var table = c.Table(0);
            return MList.Stream(() => table.Rows.Select(row => row.Error is { } error ? MDelayed.Failed(error) : MList.Of(row.FieldArray)));
        });
        to.Function("Table.ToColumns", "(table as table) as list", c =>
        {
            var table = c.Table(0);
            return MList.Of([.. Enumerable.Range(0, table.Columns.Count).Select(table.Column)]);
        });
        to.Function("Table.ToList", "(table as table, optional combiner as nullable function) as list", ToList);
        to.Function("Table.TransformRows", "(table as table, transform as function) as list", c =>
        {
            var (table, transform) = (c.Table(0), c.Callback(1));
            return MList.Stream(() => table.Rows.Select(row => row.Error is { } error ? MDelayed.Failed(error) : MDelayed.Of(() => transform.Invoke(row))));
        });
    }

    /// <summary>Records as rows. The first says what the columns are where nothing else does; what a record has besides is left out.</summary>
    static MTable FromRecords(Call call)
    {
        var records = call.List(0);
        var missing = RecordLibrary.MissingOf(call, 2);
        if (missing == RecordLibrary.Missing.Ignore)
            throw MException.Expression("A row has all columns: MissingField.Ignore says nothing here.", call[2]);
        MTableType layout;
        if (call.Has(1))
            layout = TableTools.Layout(call[1], () => 0);
        else
            layout = MTableType.OfAny(records.Items.FirstOrDefault() is { } first ? (first.Value as MRecord ?? throw MException.NotOfType(first.Value, MType.Record)).Names : MKeys.Empty);
        if (missing == RecordLibrary.Missing.UseNull && layout.Row.Fields.Any(f => !f.Type.IsNullable))
            throw MException.Expression("Where missing fields are null the type of each column has to take null.");

        var columns = layout.Columns;
        // Records that come one from the other share their names: the places are looked for once.
        var (known, places) = (columns, Enumerable.Range(0, columns.Count).ToArray());
        return TableTools.ItemByItem(layout, records, item =>
        {
            var record = item as MRecord ?? throw MException.NotOfType(item, MType.Record);
            if (!ReferenceEquals(record.Names, known))
                (known, places) = (record.Names, [.. columns.Select(record.Names.IndexOf)]);
            var cells = new MReference[places.Length];
            for (var i = 0; i < cells.Length; i++)
                cells[i] = places[i] >= 0 ? record[places[i]] : missing == RecordLibrary.Missing.UseNull ? MNull.Value : throw MException.NoField(record, columns[i]);
            return cells;
        }, open: true);
    }

    static MTable FromRows(Call call)
    {
        var rows = call.List(0);
        var layout = TableTools.Layout(call[1], () => rows.Items.FirstOrDefault() is { } first ? Cells(first.Value).Length : 0);
        return TableTools.ItemByItem(layout, rows, row =>
        {
            var cells = Cells(row);
            return cells.Length == layout.Columns.Count ? cells : throw MException.Expression($"The row has {cells.Length} cells, the table {layout.Columns.Count} columns.", row);
        });
    }

    static MReference[] Cells(MValue row) => (row as MList ?? throw MException.NotOfType(row, MType.List)).ToArray();

    /// <summary>Lists as columns, short ones filled with null. The columns take what the items of the lists are, and null (measured).</summary>
    static MTable FromColumns(Call call)
    {
        MList[] lists = [.. call.List(0).Values.Select(l => l as MList ?? throw MException.NotOfType(l, MType.List))];
        var layout = TableTools.Layout(call[1], () => lists.Length);
        if (layout.Columns.Count != lists.Length)
            throw MException.Expression($"There are {lists.Length} lists for {layout.Columns.Count} columns.", call[1]);
        if (call[1] is not MType)
            layout = MTableType.Of(MRecordType.Of(layout.Columns, [.. lists.Select(l => l.ItemType.Nullable)]));
        return new Lists(layout, lists);
    }

    /// <summary>A table whose columns are lists.</summary>
    sealed class Lists(MTableType layout, MList[] lists) : MTable(layout)
    {
        public override IEnumerable<MRecord> Rows
        {
            get
            {
                var rest = Array.ConvertAll(lists, l => l.Items.GetEnumerator());
                try
                {
                    var open = rest.Length;
                    var ended = new bool[rest.Length];
                    while (open > 0)
                    {
                        var cells = new MReference[rest.Length];
                        for (var i = 0; i < rest.Length; i++)
                        {
                            if (!ended[i] && !rest[i].MoveNext())
                            {
                                ended[i] = true;
                                open--;
                            }
                            cells[i] = ended[i] ? MNull.Value : rest[i].Current;
                        }
                        if (open > 0)
                            yield return new MRecord(Columns, cells);
                    }
                }
                finally
                {
                    foreach (var items in rest)
                        items.Dispose();
                }
            }
        }

        public override bool TryCount(out long count)
        {
            count = 0;
            foreach (var list in lists)
            {
                if (!list.TryCount(out var length))
                    return false;
                count = Math.Max(count, length);
            }
            return true;
        }

        public override MRecord? At(int index) =>
            Array.ConvertAll(lists, l => l.At(index)) is var cells && cells.Any(c => c != null) ? new MRecord(Columns, Array.ConvertAll(cells, c => c ?? MNull.Value)) : null;

        public override MList Column(int column) =>
            TryCount(out var count) && lists[column].TryCount(out var length) && length == count ? ((MList)lists[column].Bare).Typed(Layout.Row.Fields[column].Type) : base.Column(column);
    }

    /// <summary>
    /// The items of a list, each split into the cells of a row. Without a splitter they are lines of a CSV file, whose
    /// missing cells are empty texts whatever is to stand for them (measured).
    /// </summary>
    static MTable FromList(Call call)
    {
        var (list, splitter) = (call.List(0), call[1] as MFunction);
        var extra = call.Whole(4, (int)TableTools.Extra.Error) is var number and >= 0 and <= 2 ? (TableTools.Extra)number
            : throw MException.Expression("The number stands for nothing here: ExtraValues.List, ExtraValues.Error and ExtraValues.Ignore do.", call[4]);
        MValue missing = splitter == null ? MText.Empty : call[3];
        Func<MValue, MReference[]> split = splitter == null ? item => TextFunctionLibrary.Line(item) : item => Cells(splitter.Invoke(item));

        var layout = TableTools.Layout(call[2], () => list.Items.FirstOrDefault() is { } first ? split(first.Value).Length + (extra == TableTools.Extra.List ? 1 : 0) : 0);
        var columns = layout.Columns;
        var takesRest = extra == TableTools.Extra.List && columns.Count > 0;
        if (call[2] is not MType || takesRest)
        {
            MField[] fields = [.. layout.Row.Fields];
            if (call[2] is not MType && IsOfTexts(splitter))
                Array.Fill(fields, new MField(MType.Text.Nullable));
            if (takesRest)
                fields[^1] = new MField(MType.List, true);
            layout = MTableType.Of(MRecordType.Exactly(columns, fields, false), layout.Keys);
        }
        return TableTools.ItemByItem(layout, list, item =>
        {
            var parts = split(item);
            var single = takesRest ? columns.Count - 1 : columns.Count;
            if (parts.Length == columns.Count && !takesRest)
                return parts;
            if (parts.Length > single && extra == TableTools.Extra.Error)
                throw MException.Format($"The row has more than {columns.Count} cells.", new MRecord(("Count", MNumber.Of(columns.Count))));
            var cells = new MReference[columns.Count];
            for (var i = 0; i < single; i++)
                cells[i] = i < parts.Length ? parts[i] : missing;
            if (takesRest)
                cells[single] = parts.Length > single ? MList.Of(parts[single..]) : MList.Empty;
            return cells;
        });
    }

    /// <summary>Whether a splitter is one of the library that makes texts: the columns are nullable text then (measured).</summary>
    internal static bool IsOfTexts(MFunction? splitter) => splitter?.Metadata.Find("Text.ToText") is MLogical { IsTrue: true };

    static MTable FromValue(Call call)
    {
        var options = TableTools.Options(call, 1, "DefaultColumnName");
        var name = options.Find("DefaultColumnName") is { } given ? TableTools.Name(given) : "Value";
        switch (call[0])
        {
            case MTable table:
                return table;
            case MRecord record:
                return RecordLibrary.Table(record);
            case MList list:
                return new Lists(MTableType.OfAny(MKeys.Of(name)), [list]);
            default:
                var layout = MTableType.Of(MRecordType.Of(MKeys.Of(name), [call[0].Type]));
                return MTable.Of(layout, [new MRecord(layout.Columns, call[0])]);
        }
    }

    /// <summary>A value for each row, made of the list of its cells; without a combiner a line of a CSV file. Once one is an error, all behind it are the same error (measured).</summary>
    static MList ToList(Call call)
    {
        var (table, combiner) = (call.Table(0), call[1] as MFunction);
        return MList.Stream(Items);

        IEnumerable<MReference> Items()
        {
            MException? failed = null;
            foreach (var row in table.Rows)
            {
                MValue? made = null;
                try
                {
                    if (failed == null)
                        made = combiner == null ? TextFunctionLibrary.Line(row.TakenOut.FieldArray) : combiner.Invoke(MList.Of(row.TakenOut.FieldArray));
                }
                catch (MException error) when (!error.EndsRun)
                {
                    failed = error;
                }
                yield return made ?? (MReference)MDelayed.Failed(failed!);
            }
        }
    }
}
