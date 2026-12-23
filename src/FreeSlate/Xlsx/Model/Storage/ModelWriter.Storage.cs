namespace FreeSlate.Xlsx.Model.Storage;

sealed partial class ModelWriter
{
    /// <summary>What the numbers of columns that are kept are, read when a relationship or a hierarchy is made anew over them.</summary>
    readonly Dictionary<ModelColumn, ColumnNumbers> kept = [];

    readonly Dictionary<ModelColumn, int[]> sorted = [];

    /// <summary>The order of texts in the model's language.</summary>
    Comparison<string> Order => field ??= ModelTexts.Order(model.Language);

    /// <summary>Finds the columns whose values have to go into new files: new ones, those with other values, those that stand in another order.</summary>
    void Renew(WrittenTable table)
    {
        var rows = table.Table.Rows;
        foreach (var (column, id) in table.Columns)
        {
            if (column.Rows != rows)
                throw new InvalidOperationException($"The column {column} has {column.Rows} values, its table {rows} rows.");
            var before = table.Before(id);
            if (IsRenewed(table, column) || column.SortBy is { } by && (before?.SortBy == null || NumberBefore(table, before.SortBy) != table.Columns.GetValueOrDefault(by) || IsRenewed(table, by))
                || column.SortBy == null && before?.SortBy != null)
                table.Renewed.Add(column, ColumnNumbers.Of(column.Data));
        }
        if (table.Table.DateColumn is not { } dates)
            return;
        if (dates.Table != table.Table || dates.Type != ModelType.Date)
            throw new InvalidOperationException($"The table {table.Table.Name} has its dates in {dates}, which is no column of dates in it.");
        // As in Excel's own dialog a day is there once, and each row has one.
        if ((table.Renewed.ContainsKey(dates) || Before(dates) is not { } was || was.Table.DateColumn != was) && Twice(Numbers(table, dates)) is { } number)
            throw new InvalidOperationException($"The table {table.Table.Name} is none of dates: {dates} has {Told(Numbers(table, dates), number)}.");

        ModelColumn? Before(ModelColumn column) => table.Before(table.Columns[column]);
    }

    /// <summary>The number more than one row has, or that of blanks if one has none; null where each row has a value of its own.</summary>
    static int? Twice(ColumnNumbers numbers)
    {
        var seen = new bool[numbers.Last + 1];
        foreach (var number in numbers.Rows)
        {
            if (number == ColumnNumbers.Blank || seen[number])
                return number;
            seen[number] = true;
        }
        return null;
    }

    static string Told(ColumnNumbers numbers, int twice) => twice == ColumnNumbers.Blank ? "a row without a value" : $"the value {numbers[twice]} twice";

    /// <summary>Whether a column has other values than the file.</summary>
    bool IsRenewed(WrittenTable table, ModelColumn column)
    {
        if (!table.Columns.TryGetValue(column, out var id) || table.Before(id) is not { } before || before.Type != column.Type || before.Rows != column.Rows || (before.Formula == null) != (column.Formula == null)
            || !table.Stored!.HasValues(id))
            return true;
        return column.LoadedData is { } data && !ReferenceEquals(data, Read(table.Table)?.Loaded.GetValueOrDefault(column)) && !Same(data, before.Data);
    }

    /// <summary>Whether two columns have the same values in the same rows.</summary>
    static bool Same(ModelData a, ModelData b)
    {
        // For each distinct value of one the place it has in the other.
        var places = new int[a.Distinct.Length];
        places.AsSpan().Fill(-1);
        ReadOnlySpan<int> codes = a.Codes, others = b.Codes;
        for (var row = 0; row < codes.Length; row++)
        {
            ref var place = ref places[codes[row]];
            if (place == others[row])
                continue;
            if (place >= 0 || a.Distinct[codes[row]] != b.Distinct[others[row]])
                return false;
            place = others[row];
        }
        return true;
    }

    /// <summary>The numbers of a column's values as the file will have them.</summary>
    ColumnNumbers Numbers(WrittenTable table, ModelColumn column)
    {
        if (table.Renewed.TryGetValue(column, out var numbers) || kept.TryGetValue(column, out numbers))
            return numbers;
        var id = table.Columns[column];
        var storage = table.Stored!.Storage.Collection("Columns").First(c => c.Name == id);
        return kept[column] = ColumnNumbers.Read(column.Type, storage, file => stored!.Backup[$"{table.Dimension.Folder}\\{file}"]);
    }

    /// <summary>The numbers of a column's values in their own order.</summary>
    int[] SortedNumbers(WrittenTable table, ModelColumn column) =>
        sorted.TryGetValue(column, out var numbers) ? numbers : sorted[column] = Numbers(table, column).Sorted(Order);

    /// <summary>The numbers of a column's values in the order field lists show them in: their own, or that of the column it is sorted by.</summary>
    int[] ShownNumbers(WrittenTable table, ModelColumn column)
    {
        var own = SortedNumbers(table, column);
        if (column.SortBy is not { } by)
            return own;
        if (ModelCircles.Needs(by, column))
            throw new InvalidOperationException($"The column {column} cannot be sorted by {by}, which is calculated from it.");
        ColumnNumbers numbers = Numbers(table, column), others = Numbers(table, by);
        var places = Places(SortedNumbers(table, by), others.Last);
        var keys = new int[numbers.Last + 1];
        keys.AsSpan().Fill(-1);
        for (var row = 0; row < numbers.Rows.Length; row++)
        {
            ref var key = ref keys[numbers.Rows[row]];
            var place = places[others.Rows[row]];
            if (key >= 0 && key != place)
                throw new InvalidOperationException($"The column {column} cannot be sorted by {by}, which has more than one value for {numbers[numbers.Rows[row]]}.");
            key = place;
        }
        var result = (int[])own.Clone();
        // Values with the same key stay in their own order.
        var order = result.Select((number, place) => ((long)keys[number] << 32) | (uint)place).ToArray();
        Array.Sort(order, result);
        return result;
    }

    /// <summary>For each number the place it has in an order.</summary>
    static int[] Places(int[] order, int last)
    {
        var places = new int[last + 1];
        for (var place = 0; place < order.Length; place++)
            places[order[place]] = place;
        return places;
    }

    /// <summary>Makes sure that the column rows of another table look for has each value once and no blank.</summary>
    void Check(WrittenRelationship relationship)
    {
        ModelColumn one = relationship.Relationship.To, many = relationship.Relationship.From;
        if (!relationship.One.Renewed.TryGetValue(one, out var numbers))
        {
            if (Read(one.Table)?.Relationships.Values.Contains(relationship.Relationship) == true || relationships.Exists(r => r != relationship && r.Relationship.To == one && Read(r.Many.Table)?.Relationships.Values.Contains(r.Relationship) == true))
                return;
            numbers = Numbers(relationship.One, one);
        }
        if (Twice(numbers) is { } number)
            throw new InvalidOperationException($"A relationship leads from {many} to {one}, which has {Told(numbers, number)}.");
    }

    /// <summary>
    /// For each number of a column with keys the row of the other table that has the value, or -1: also for numbers no row has any longer. Tells
    /// too whether a row has a key the other table does not.
    /// </summary>
    internal static int[] Related(ColumnNumbers many, ColumnNumbers one, out bool unmatched)
    {
        // Two columns number their values on their own: the values themselves have to be the same, texts as the engine compares them.
        var rows = new Dictionary<ModelValue, int>(one.Rows.Length);
        for (var row = 0; row < one.Rows.Length; row++)
            rows.TryAdd(ColumnNumbers.Key(one[one.Rows[row]]), row);
        var result = new int[many.Last + 1];
        result.AsSpan().Fill(-1);
        for (var number = ColumnNumbers.Blank; number < result.Length; number++)
        {
            if (rows.TryGetValue(ColumnNumbers.Key(many[number]), out var row))
                result[number] = row;
        }
        unmatched = false;
        foreach (var number in many.Rows)
            unmatched |= result[number] < 0;
        return result;
    }

    /// <summary>The object of a table with the files of its values: new ones for what is new, those of the file for the rest.</summary>
    BackupGroup Store(WrittenTable table)
    {
        var storage = table.Stored?.Storage;
        var before = storage?.ToFile();
        var written = new TableStorage(table.Id, table.Dimension.Folder, table.Query);
        // Of the files of the folder those go that belong to what goes; the description has names for them.
        var gone = new List<string>();
        var known = ByName(storage, "Columns");
        var places = known.Keys.ToList();
        var rows = table.Table.Rows;

        var columns = new List<StorageObject>();
        foreach (var column in table.Table.Columns)
        {
            var id = table.Columns[column];
            var role = Role(table, id);
            if (known.Remove(id, out var column1) && !table.Renewed.ContainsKey(column))
            {
                if (RoleBefore(table, id) != role)
                    TableStorage.Note(column1, role);
                columns.Add(column1);
                continue;
            }
            if (column1 != null)
                Forget(column1);
            columns.Add(written.Values(id, table.Renewed[column], ShownNumbers(table, column), column.SortBy == null ? "" : table.Columns[column.SortBy], column.Formula != null, role, model.Language));
        }
        if (known.Remove(table.RowNumber, out var rowNumbers) && Segments.Rows(rowNumbers.Collection("Segments")) == rows)
            columns.Add(rowNumbers);
        else
        {
            if (rowNumbers != null)
                Forget(rowNumbers);
            columns.Insert(storage == null ? RowNumberPlace(table, null, "") : columns.Count, written.RowNumbers(table.RowNumber, rows, model.Language));
        }
        foreach (var column in known.Values)
            Forget(column);
        // The columns keep the places they have in the file, whatever order the definitions have.
        if (storage != null)
            columns = [.. columns.OrderBy(c => places.IndexOf(c.Name) is >= 0 and var place ? place : int.MaxValue)];

        var relations = StoreRelationships(table, written, gone);
        var hierarchies = StoreHierarchies(table, written, gone);
        var violations = relationships.Count(r => r.One == table && IsBroken(r));

        if (storage == null || rowNumbers == null || Segments.Rows(rowNumbers.Collection("Segments")) != rows)
            storage = written.Table(rows, violations, columns, relations, hierarchies);
        else
        {
            storage.Set("Columns", columns);
            storage.Set("Relationships", relations);
            storage.Set("UserHierarchies", hierarchies);
            if (storage.Number("RIViolationCount", 0) != violations)
                storage.Set("RIViolationCount", violations.ToString(System.Globalization.CultureInfo.InvariantCulture));
        }

        var description = storage.ToFile();
        var group = table.Stored?.DimensionGroup;
        if (before != null && description.AsSpan().SequenceEqual(before) && written.Files.Count == 0 && gone.Count == 0)
            return table.Dimension.ToGroup();
        var files = new List<BackupFile>();
        var folder = table.Dimension.Folder.Length + 1;
        var definition = group?.Files.Find(WrittenDefinition.IsDefinition);
        var info = false;
        foreach (var file in group?.Files ?? [])
        {
            if (file == definition || gone.Exists(g => Belongs(file.Name.AsSpan(folder), g)))
                continue;
            var name = file.Name[folder..];
            if (name.StartsWith("info.", StringComparison.OrdinalIgnoreCase))
            {
                info = true;
                files.Add(table.Stored!.Columns.Count == table.Columns.Count ? file : new BackupFile(file.Name, Definitions.DimensionInfo(columns.Count)));
            }
            else if (!IsStorage(name, table.Id))
                files.Add(file);
            else
                files.Add(new BackupFile(file.Name, description));
        }
        if (!info)
            files.Insert(0, new BackupFile($"{table.Dimension.Folder}\\info.1.xml", Definitions.DimensionInfo(columns.Count)));
        if (group == null)
            files.Add(new BackupFile($"{table.Dimension.Folder}\\{table.Id}.0.tbl.xml", description));
        files.AddRange(written.Files);
        table.Dimension.Object.Put("DataFileList", string.Join(';', files.Select(f => f.Name[folder..]).Where(n => !n.StartsWith("info.", StringComparison.OrdinalIgnoreCase))));
        return table.Dimension.ToGroup(files);

        void Forget(StorageObject column)
        {
            foreach (var data in column.DataObjects)
            {
                if (data.Name.Length > 0)
                    gone.Add(data.Name);
            }
            if (column.Member("IntrinsicHierarchy")?.Text("TableStore") is { Length: > 0 } store)
                gone.Add(store);
        }
    }

    /// <summary>Whether the name of a file is the one given or that of a file of the small table given: "0.H$Sales$Year.POS_TO_ID.0.idf" and "H$Sales$Year.0.tbl.xml" of H$Sales$Year.</summary>
    static bool Belongs(ReadOnlySpan<char> file, string owner)
    {
        if (file.Equals(owner, StringComparison.OrdinalIgnoreCase))
            return true;
        if (owner is not (['H' or 'R' or 'U', '$', ..]))
            return false;
        if (char.IsAsciiDigit(file[0]))
            file = file[(file.IndexOf('.') + 1)..];
        return file.Length > owner.Length && file[owner.Length] == '.' && file.StartsWith(owner, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>Whether a file describes the storage of a table (Sales.1.tbl.xml).</summary>
    static bool IsStorage(string file, string table) => file.EndsWith(".tbl.xml", StringComparison.OrdinalIgnoreCase) && file.StartsWith(table + ".", StringComparison.OrdinalIgnoreCase);

    /// <summary>The objects of a collection by their names; of two with one name, as only a damaged file has them, the first.</summary>
    static Dictionary<string, StorageObject> ByName(StorageObject? storage, string collection)
    {
        var known = new Dictionary<string, StorageObject>(StringComparer.Ordinal);
        foreach (var part in storage?.Collection(collection) ?? [])
            known.TryAdd(part.Name, part);
        return known;
    }

    /// <summary>The indexes of the relationships that lead from a table to others.</summary>
    List<StorageObject> StoreRelationships(WrittenTable table, TableStorage written, List<string> gone)
    {
        var known = ByName(table.Stored?.Storage, "Relationships");
        var result = new List<StorageObject>();
        foreach (var relationship in relationships.Where(r => r.Many == table))
        {
            if (known.Remove(relationship.Id, out var storage))
            {
                if (indexes[relationship].Rows == null)
                {
                    result.Add(storage);
                    continue;
                }
                Forget(storage);
            }
            result.Add(written.Relationship(relationship.Id, relationship.ManyColumn, relationship.One.Id, relationship.OneColumn, indexes[relationship].Rows!, indexes[relationship].Unmatched));
        }
        foreach (var (id, storage) in known)
        {
            // Those the reader left out stay as long as their definition does.
            if (table.Dimension.Object.Items("Relationships").Any(r => r.Text("ID") == id))
                result.Add(storage);
            else
                Forget(storage);
        }
        return result;

        void Forget(StorageObject storage) => gone.AddRange(storage.DataObjects.Select(d => d.Text("TableName")).Where(n => n.Length > 0));
    }

    /// <summary>For each relationship its index, null for one that is kept, and whether rows have keys the other table does not: that table tells it.</summary>
    readonly Dictionary<WrittenRelationship, (int[]? Rows, bool Unmatched)> indexes = new(ReferenceEqualityComparer.Instance);

    /// <summary>
    /// Whether rows belong to no row of the table a relationship leads to, which then has a blank one for them: rows that have a key it does not, or
    /// the blank row the first table has for the same reason (an order of an unknown item belongs to no group of items either). It makes no
    /// difference whether relationships are active.
    /// </summary>
    bool IsBroken(WrittenRelationship relationship, int depth = 0) =>
        indexes[relationship].Unmatched || depth < relationships.Count && relationships.Exists(r => r.One == relationship.Many && IsBroken(r, depth + 1));

    void Follow(WrittenRelationship relationship)
    {
        ModelColumn from = relationship.Relationship.From, to = relationship.Relationship.To;
        if (!relationship.Many.Renewed.ContainsKey(from) && !relationship.One.Renewed.ContainsKey(to)
            && relationship.Many.Stored?.Storage.Collection("Relationships").FirstOrDefault(r => r.Name == relationship.Id) is { } storage)
        {
            indexes.Add(relationship, (null, storage.DataObjects.Exists(d => (d.Number("Flags", 0) & 1) != 0)));
            return;
        }
        var rows = Related(Numbers(relationship.Many, from), Numbers(relationship.One, to), out var unmatched);
        indexes.Add(relationship, (rows, unmatched));
    }

    /// <summary>The members of a table's hierarchies.</summary>
    List<StorageObject> StoreHierarchies(WrittenTable table, TableStorage written, List<string> gone)
    {
        var known = ByName(table.Stored?.Storage, "UserHierarchies");
        var result = new List<StorageObject>();
        foreach (var (hierarchy, id) in table.Hierarchies)
        {
            if (known.Remove(id, out var storage))
            {
                if (table.Stored!.Hierarchies.GetValueOrDefault(id) is { } was && SameLevels(table, was, hierarchy) && !hierarchy.Levels.Exists(l => table.Renewed.ContainsKey(l.Column)))
                {
                    result.Add(storage);
                    continue;
                }
                Forget(storage);
            }
            result.Add(written.Levels(id, [.. hierarchy.Levels.Select(l => (table.Columns[l.Column], Numbers(table, l.Column).Rows, Places(ShownNumbers(table, l.Column), Numbers(table, l.Column).Last)))], out var natural));
            var definition = table.Dimension.Object.Items("Hierarchies").First(h => h.Text("ID") == id);
            definition.Put("ddl300:StructureType", natural ? "Natural" : "Unnatural");
        }
        foreach (var (id, storage) in known)
        {
            if (table.Dimension.Object.Items("Hierarchies").Any(h => h.Text("ID") == id))
                result.Add(storage);
            else
                Forget(storage);
        }
        return result;

        void Forget(StorageObject storage)
        {
            if (storage.Text("TableName") is { Length: > 0 } name)
                gone.Add(name);
        }
    }
}
