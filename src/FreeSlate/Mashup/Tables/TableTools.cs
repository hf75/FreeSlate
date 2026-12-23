using System.Diagnostics.CodeAnalysis;

namespace FreeSlate.Mashup;

/// <summary>What the functions of tables share: how they are told columns and options, and how rows are made of rows.</summary>
static class TableTools
{
    /// <summary>The most columns a number may ask for: many more than a sheet has, few enough to have a name each.</summary>
    const int MostColumns = 1 << 20;

    // --- What a call says ----------------------------------------------------------------------------------------

    /// <summary>The columns an argument gives: a list of their names, their number, the type of a table, or null, where they are counted.</summary>
    public static MTableType Layout(MValue columns, Func<int> counted)
    {
        switch (columns)
        {
            case MNull:
                return MTableType.OfAny(Numbered(counted()));
            case MNumber number:
                return number.TryWhole(out var count) && count is >= 0 and <= MostColumns ? MTableType.OfAny(Numbered((int)count))
                    : throw MException.Expression("The number of columns is whole and not negative.", columns);
            case MList names:
                return MTableType.OfAny(MKeys.Of([.. names.Values.Select(n => n is MText text ? text.Text : throw MException.Expression("The names of columns are texts.", names))]));
            case MType { Base: MTypeBase.Table } type:
                return type.NonNullable as MTableType ?? MTableType.Unknown;
            default:
                throw MException.Expression("Columns are given by a list of their names, their number or the type of a table.", columns);
        }
    }

    /// <summary>The names columns get that have none: Column1, Column2.</summary>
    public static MKeys Numbered(int count) =>
        count <= MostColumns ? LanguageLibrary.Numbered(count) : throw MException.Expression("There are more columns than a table can have.", MNumber.Of(count));

    /// <summary>The name of a column.</summary>
    public static string Name(MValue value) => value is MText text ? text.Text : throw MException.NotOfType(value, MType.Text);

    /// <summary>Names of columns given as a text or a list of texts.</summary>
    public static List<string> Names(MValue value) => value is MList list ? [.. list.Values.Select(Name)] : [Name(value)];

    /// <summary>The same where none may come twice.</summary>
    public static List<string> NamesOnce(MValue value)
    {
        var names = Names(value);
        RecordLibrary.Once(names);
        return names;
    }

    /// <summary>The place of a column that has to be there.</summary>
    public static int Place(MTable table, string name) => table.Columns.IndexOf(name) is var place && place >= 0 ? place : throw MException.NoColumn(name);

    public static int[] Places(MTable table, IEnumerable<string> names) => [.. names.Select(n => Place(table, n))];

    /// <summary>The options of a call; none where it was given null. A name that is no option of the function is an error.</summary>
    public static MRecord Options(Call call, int parameter, params ReadOnlySpan<string> known)
    {
        if (call[parameter] is not MRecord options)
            return MRecord.Empty;
        foreach (var name in options.Names)
        {
            if (!known.Contains(name))
                throw MException.Expression($"\"{name}\" is no option of {call.Function}; these are: {string.Join(", ", known.ToArray())}.");
        }
        return options;
    }

    /// <summary>The value of an option; null where it was not given or is null.</summary>
    public static MValue? Option(this MRecord options, string name) => options.Find(name) is { IsNull: false } value ? value : null;

    /// <summary>What comes of values for which there is no column (<c>ExtraValues.Type</c>).</summary>
    public enum Extra { List, Error, Ignore }

    // --- Columns made of columns ---------------------------------------------------------------------------------

    /// <summary>The columns of a table and one more, with the keys as they are.</summary>
    public static MTableType And(this MTableType layout, string name, MType type) => layout.Columns.Contains(name) ? throw MException.Twice(name)
        : MTableType.Of(MRecordType.Exactly(layout.Columns.And(name), [.. layout.Row.Fields, new MField(type)], false), layout.Keys).WithPartitionKey(layout.PartitionKey, layout.PartitionValues);

    /// <summary>Columns under names and with types of their own, and those keys of a table all of whose columns are still there.</summary>
    /// <param name="layout">The table.</param>
    /// <param name="names">The names of the new columns.</param>
    /// <param name="fields">Their types.</param>
    /// <param name="stays">What became of a column of the table; null for one that is no key any more.</param>
    public static MTableType Remade(this MTableType layout, MKeys names, MField[] fields, Func<string, string?> stays)
    {
        var keys = new List<MTableKey>();
        foreach (var key in layout.Keys)
        {
            string?[] columns = [.. key.Columns.Select(stays)];
            if (!columns.Contains(null))
                keys.Add(new MTableKey(columns!, key.IsPrimary));
        }
        var made = MTableType.Of(MRecordType.Exactly(names, fields, false), keys);
        string?[]? parts = layout.PartitionKey is MList partitions ? [.. partitions.Values.Select(p => stays(((MText)p).Text))] : null;
        string?[]? values = layout.PartitionValues is { } known ? [.. known.Columns.Select(stays)] : null;
        return parts == null && values == null ? made : made.WithPartitionKey(parts == null || parts.Contains(null) ? null : MList.OfTexts(parts!), values == null || values.Contains(null) ? null
            : new TypedTable(layout.PartitionValues!, MTableType.Of(MRecordType.Exactly(MKeys.Unique(values!), layout.PartitionValues!.Layout.Row.Fields.ToArray(), false))));
    }

    /// <summary>The table without keys.</summary>
    public static MTableType WithoutKeys(this MTableType layout) => layout.Keys.Count == 0 && layout.PartitionKey == null && layout.PartitionValues == null ? layout : MTableType.Of(layout.Row);

    // --- Rows made of rows ---------------------------------------------------------------------------------------

    /// <summary>A table with a row for each row of another; a row that is an error stays one. Of what comes behind it only the choice of the first rows is done before.</summary>
    /// <param name="table">The table.</param>
    /// <param name="layout">The columns of the new one.</param>
    /// <param name="cells">Makes the cells of a row.</param>
    public static MTable RowByRow(MTable table, MTableType layout, Func<MRecord, MReference[]> cells)
    {
        var origins = new int[layout.Columns.Count];
        Array.Fill(origins, -1);
        return new MappedTable(table, layout, cells, origins, null, Passing.Parts);
    }

    /// <summary>A table with some of the columns of another, each named by its place; -1 stands for a column of nulls.</summary>
    /// <param name="table">The table.</param>
    /// <param name="layout">The columns of the new one.</param>
    /// <param name="places">Where they come from.</param>
    /// <param name="raises">Whether a row that is an error ends the table.</param>
    public static MTable Chosen(MTable table, MTableType layout, int[] places, bool raises = false) =>
        ViewedTable.Asked(table) is not { } view ? Picked(table, layout, places, raises)
        : view.Answers("OnSelectColumns") ? view.Choose(layout, places, raises)
        // Where columns go nothing else is asked behind it (measured with OnTake).
        : Picked(places.Count(p => p >= 0) < table.Columns.Count ? view.Plain : table, layout, places, raises);

    /// <summary>The same where no function is asked for it.</summary>
    public static MTable Picked(MTable table, MTableType layout, int[] places, bool raises) => (table as IPicked)?.Pick(layout, places) ?? new MappedTable(table, layout, row =>
    {
        var cells = new MReference[places.Length];
        for (var i = 0; i < cells.Length; i++)
            cells[i] = places[i] < 0 ? MNull.Value : row[places[i]];
        return cells;
    }, places, [], Hides(table, places) ? Passing.All & ~Passing.Parts : Passing.All, raises);

    /// <summary>Whether a choice of columns ends that the first rows are found before all others: where it leaves out what a table is to be sorted by, or some of a join (both measured).</summary>
    static bool Hides(MTable table, int[] places) =>
        (table as MadeTable)?.SortedBy is { } order && !order.All(places.Contains) || table is JoinedTable && places.Count(p => p >= 0) < table.Columns.Count;

    /// <summary>The same cells under other names.</summary>
    public static MTable Renamed(MTable table, MTableType layout) =>
        new MappedTable(table, layout, row => row.FieldArray, [.. Enumerable.Range(0, layout.Columns.Count)], [], Passing.All);

    /// <summary>The columns a function looks at of a row, by their places; null where nobody knows.</summary>
    public static int[]? Reads(MTable table, MFunction function) =>
        function.Reads is { IsWhole: false } reading ? [.. reading.Fields.Select(table.Columns.IndexOf).Where(i => i >= 0)] : null;

    /// <summary>A table with a row for each item of a list; one that raises an error makes a row that is this error.</summary>
    /// <param name="layout">The columns.</param>
    /// <param name="items">The list.</param>
    /// <param name="cells">Makes the cells of a row.</param>
    /// <param name="open">Whether a column is there though one of its rows is an error, which stands in its place then (measured with Table.FromRecords, alone of all).</param>
    public static MTable ItemByItem(MTableType layout, MList items, Func<MValue, MReference[]> cells, bool open = false) => new Listed(layout, items, cells, open);

    sealed class Listed(MTableType layout, MList items, Func<MValue, MReference[]> cells, bool open) : MTable(layout)
    {
        public override IEnumerable<MRecord> Rows => items.Items.Select(Made);

        public override bool TryCount(out long count) => items.TryCount(out count);

        public override long Count => items.Count;

        public override MRecord? At(int index) => items.At(index) is { } item ? Made(item) : null;

        public override MList Column(int column) => open ? MList.Stream(() => Rows.Select(row => row[column])).Typed(Layout.Row.Fields[column].Type) : base.Column(column);

        MRecord Made(MReference item)
        {
            try
            {
                return new MRecord(Columns, cells(item.Value));
            }
            catch (MException error) when (!error.EndsRun)
            {
                return MRecord.Failed(Columns, error);
            }
        }
    }

    /// <summary>A row whose cells are all worked out: what is kept of a table that is read once.</summary>
    public static bool TryRead(MReference cell, [NotNullWhen(true)] out MValue? value)
    {
        try
        {
            value = cell.Value;
            return true;
        }
        catch (MException error) when (!error.EndsRun)
        {
            value = null;
            return false;
        }
    }

    /// <summary>A record as a row of a table: its fields under the columns in their order. One it lacks is an error; those the table lacks are left out.</summary>
    public static MRecord Fitted(MValue row, MKeys columns)
    {
        if (row is not MRecord record)
            return MRecord.Failed(columns, MException.NotOfType(row, MType.Record));
        if (ReferenceEquals(record.Names, columns))
            return record;
        var cells = new MReference[columns.Count];
        for (var i = 0; i < cells.Length; i++)
        {
            var at = record.Names.IndexOf(columns[i]);
            if (at < 0)
                return MRecord.Failed(columns, MException.NoField(record, columns[i]));
            cells[i] = record[at];
        }
        return new MRecord(columns, cells);
    }
}
