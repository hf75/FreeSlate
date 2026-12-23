using System.Text;

namespace FreeSlate.Xlsx.Model.Storage;

/// <summary>What a column is to relationships: neither, one that holds keys of another table, or one that has the keys others look for.</summary>
enum ColumnRole { None, Seeking, Sought }

/// <summary>
/// Writes the storage of a table: the files of its columns' values, and with them small tables of their own ([MS-XLDM] 2.5.2.21 and further) for
/// the order of a column's values (H$), for the rows a relationship leads to (R$) and for the levels of a hierarchy (U$).
/// </summary>
/// <param name="table">The table's number, which names its files.</param>
/// <param name="folder">The folder of its files.</param>
/// <param name="query">Whether a query filled the table, not a range of the workbook; Excel's engine notes some things otherwise then.</param>
sealed class TableStorage(string table, string folder, bool query)
{
    // What a column's Settings say it holds: values as they were loaded, those a formula gave, or one of the lists of the small tables.
    const int Loaded = 0x401, Calculated = Loaded | 0x800, RelatedRow = 3, NumberToPlace = 5, PlaceToNumber = 7, ParentPlace = 8, FirstChildPlace = 9, LevelNumber = 16, ChildCount = 17;

    // What a column's ColumnFlags say: that it is one of a table, that rows of another table look for its values, that it numbers the rows.
    const int OfTable = 8, IsSought = 3, NumbersRows = 0x1F;

    // What a table's Settings say it is.
    const int OfRelationship = 2, OfOrder = 4, OfHierarchy = 5, OfData = 0x1101;

    /// <summary>How long the text in Base64 of a value of bytes may be, as Excel writes it for every column of them.</summary>
    const uint BinaryCharacters = 89_479_512;

    /// <summary>The files written, with their paths.</summary>
    public List<BackupFile> Files { get; } = [];

    /// <summary>The names of the files written, without the folder.</summary>
    void Add(string name, byte[] bytes) => Files.Add(new BackupFile($"{folder}\\{name}", bytes));

    /// <summary>The description of the table with its columns, in the order of its columns.</summary>
    public StorageObject Table(int rows, int violations, IEnumerable<StorageObject> columns, IEnumerable<StorageObject> relationships, IEnumerable<StorageObject> hierarchies) =>
        Describe(table, OfData, violations,
            new StorageObject("XMMultiPartSegmentMap").Long("FirstPartitionRecordCount", 0).Long("FirstPartitionSegmentCount", 0).Add("Partitions", [Map(rows, Segments.MostRows)]),
            [new StorageObject("XMPartition", table).Put("IsProcessed", true).Int("Partition", 0)], columns, relationships, hierarchies);

    static StorageObject Describe(string name, int settings, int violations, StorageObject map, StorageObject[] partitions, IEnumerable<StorageObject> columns,
        IEnumerable<StorageObject> relationships, IEnumerable<StorageObject> hierarchies) =>
        new StorageObject("XMSimpleTable", name).Int("Version", 0).Long("Settings", settings).Long("RIViolationCount", violations)
            .Add("SegmentMap", map)
            .Add("TableStats", new StorageObject("XMTableStats").Long("SegmentSize", 0).Int("Usage", 0))
            .Add("Partitions", partitions).Add("Columns", columns).Add("Relationships", relationships).Add("UserHierarchies", hierarchies);

    /// <summary>How rows are spread over segments: all in one, or in so many of the same size and the rest.</summary>
    static StorageObject Map(int rows, int size) => rows <= size ? new StorageObject("XMSegment1Map").Long("Records", rows) : Map("Fast", rows, size);

    static StorageObject Map(string kind, int rows, int size) => new StorageObject($"XMSegmentEqualMapEx<XMSegmentEqualMap_{kind}Instantiation>")
        .Long("Segments", (rows + size - 1L) / size).Long("Records", rows).Long("RecordsPerSegment", size);

    /// <summary>The column that numbers the rows, which every table has and nobody sees.</summary>
    public StorageObject RowNumbers(string id, int rows, int language)
    {
        var (file, segments, statistics) = Segments.WriteRowNumbers(rows);
        var name = $"0.{table}.{id}.0.idf";
        Add(name, file);
        return Column(id, NumbersRows, "", language, 0, Hierarchy(id, rows == 0 ? 2 : 3, -1, -1, rows, ""),
            Describe(statistics, rows, 3, 3, 0, query ? 1 : 0), segments, [new StorageObject("XMValueDataDictionary<XM_Long>").Int("DataVersion", 0).Long("BaseId", -ColumnNumbers.First).Put("Magnitude", "1.", "double"), Partition(name, segments.Count)]);
    }

    /// <summary>A column of values: its numbers, its dictionary, and the order of its values.</summary>
    /// <param name="sorted">The numbers of the values in their order.</param>
    /// <param name="sortedBy">The number of the column that gives the order; empty for the column itself.</param>
    public StorageObject Values(string id, ColumnNumbers numbers, int[] sorted, string sortedBy, bool calculated, ColumnRole role, int language)
    {
        var (file, segments, statistics) = Segments.Write(numbers.Rows, query ? 1 : 0);
        var name = $"0.{table}.{id}";
        Add(name + ".0.idf", file);
        var (words, dictionary) = Dictionaries.Write(name + ".dictionary", numbers.Type, numbers.Words, statistics.HasBlanks);
        if (words != null)
            Add(dictionary.Name, words);

        var (type, kind) = numbers.Type switch
        {
            ModelType.WholeNumber => (20, 0),
            ModelType.DecimalNumber => (5, 1),
            ModelType.Currency => (6, 0),
            ModelType.Date => (7, 1),
            ModelType.TrueFalse => (11, 0),
            _ => (130, 2),
        };
        var binary = numbers.Type == ModelType.Binary;
        return Column(id, Flags(role), sortedBy, language, binary ? BinaryCharacters : 0, Order(id, sorted, numbers.Last),
            Describe(statistics, 0, binary ? 2 : Usage(role), type, kind, 0), segments, [dictionary, Partition(name + ".0.idf", segments.Count)], calculated ? Calculated : Loaded);
    }

    static int Flags(ColumnRole role) => role == ColumnRole.Sought ? OfTable | IsSought : OfTable;

    /// <summary>What the statistics of a column say it is used for.</summary>
    static int Usage(ColumnRole role) => role switch { ColumnRole.Sought => 0, ColumnRole.Seeking => 1, _ => 3 };

    /// <summary>Notes in the description of a column that is kept what it is to relationships now.</summary>
    public static void Note(StorageObject column, ColumnRole role)
    {
        column.Set("ColumnFlags", Text(Flags(role)));
        column.Member("ColumnStats")?.Set("Usage", Text(Usage(role)));
    }

    static string Text(long number) => number.ToString(System.Globalization.CultureInfo.InvariantCulture);

    static StorageObject Column(string id, int flags, string sortedBy, int language, uint binary, StorageObject hierarchy, StorageObject statistics, List<StorageObject> segments,
        StorageObject[] data, int settings = Loaded)
    {
        var column = new StorageObject("XMRawColumn", id, 1).Long("Settings", settings).Long("ColumnFlags", flags).Put("Collation", "").Put("OrderByColumn", sortedBy)
            .Long("Locale", language).Put("BinaryCharacters", binary.ToString(System.Globalization.CultureInfo.InvariantCulture), "unsignedInt")
            .Add("IntrinsicHierarchy", hierarchy).Add("ColumnStats", statistics).Add("Segments", segments);
        column.DataObjects.AddRange(data);
        return column;
    }

    static StorageObject Partition(string file, int segments) => new StorageObject("XMRawColumnPartitionDataObject", file).Int("DataVersion", 0).Int("Partition", 0).Int("SegmentCount", segments);

    static StorageObject Describe(Segments.Statistics statistics, int distinct, int usage, int type, int kind, int hint) =>
        statistics.Describe(new StorageObject("XMColumnStats").Int("DistinctStates", distinct), kind == 2)
            .Int("Usage", usage).Put("DBType", type.ToString(System.Globalization.CultureInfo.InvariantCulture), "short").Int("XMType", kind).Int("CompressionType", 0)
            .Long("CompressionParam", 0).Int("EncodingHint", hint).Long("AggCounter", 0).Long("WhereCounter", 0).Long("OrderByCounter", 0);

    static StorageObject Hierarchy(string id, int kind, int placeToNumber, int numberToPlace, int distinct, string store) =>
        new StorageObject("XMHierarchy", $"[Hierarchy for column {id}]").Int("SortOrder", 0).Put("IsProcessed", true).Int("TypeMaterialization", kind)
            .Long("ColumnPosition2DataID", placeToNumber).Long("ColumnDataID2Position", numberToPlace).Long("DistinctDataIDs", distinct).Put("TableStore", store);

    /// <summary>
    /// The order of a column's values, in a table of its own: for each place the number of the value, and for each number the place. Both lists
    /// are as long as there are numbers, in segments as long as there are values: the first list fills only its first segment.
    /// </summary>
    public StorageObject Order(string id, int[] sorted, int last)
    {
        if (sorted.Length == 0)
            return Hierarchy(id, 2, -1, -1, 0, "");
        var name = $"H${table}${id}";
        var places = new int[last + 1];
        // What nobody asks for says how many values there are.
        places[1] = sorted.Length;
        for (var place = 0; place < sorted.Length; place++)
            places[sorted[place]] = place;
        var numbers = new int[last + 1];
        sorted.CopyTo(numbers, 0);
        WriteTable(name, OfOrder, Map("Complex", last + 1, sorted.Length), sorted.Length, [("POS_TO_ID", PlaceToNumber, 0, 32, numbers), ("ID_TO_POS", NumberToPlace, 0, 32, places)], 0);
        return Hierarchy(id, 0, 0, 1, sorted.Length, name);
    }

    /// <summary>
    /// A relationship: for each number of the column with the keys the row of the other table that has the key, or -1.
    /// </summary>
    /// <param name="id">The number of the relationship.</param>
    /// <param name="rows">For each number the row, counted from 0.</param>
    /// <param name="unmatched">Whether a row has a key the other table does not.</param>
    public StorageObject Relationship(string id, string column, string otherTable, string otherColumn, int[] rows, bool unmatched)
    {
        var greatest = -1;
        foreach (var row in rows)
            greatest = Math.Max(greatest, row);
        var name = $"R${table}${id}";
        WriteTable(name, OfRelationship, new StorageObject("XMSegment1Map").Long("Records", rows.Length), rows.Length, [("INDEX", RelatedRow, -1, Segments.WidthFor((uint)(greatest + 1)), rows)], 0);
        var relationship = new StorageObject("XMRelationship", id).Put("PrimaryTable", otherTable).Put("PrimaryColumn", otherColumn).Put("ForeignColumn", column);
        relationship.DataObjects.Add(new StorageObject("XMRelationshipIndexDenseDIDs").Long("Records", rows.Length).Put("TableName", name).Long("Flags", unmatched ? 1 : 0));
        return relationship;
    }

    /// <summary>
    /// A hierarchy: all members of the first level, then those of the second and so on, each level in the order of its parents and of its values.
    /// </summary>
    /// <param name="levels">For each level its column, the numbers of its rows, and for each number the place in the order of the column's values.</param>
    /// <param name="natural">Whether each member has one parent only, as days have one month.</param>
    public StorageObject Levels(string id, List<(string Column, int[] Rows, int[] Places)> levels, out bool natural)
    {
        natural = true;
        var numbers = new List<int>();
        var parents = new List<int>();
        var starts = new List<int>();
        var store = new StringBuilder();
        // For each row the member it belongs to on the level before.
        var members = new int[levels.Count == 0 ? 0 : levels[0].Rows.Length];
        members.AsSpan().Fill(-1);
        foreach (var (column, rows, places) in levels)
        {
            var first = numbers.Count;
            store.Append('$').Append(column).Append('$').Append(first);
            starts.Add(first);
            var found = new Dictionary<(int Parent, int Number), int>();
            for (var row = 0; row < rows.Length; row++)
                found.TryAdd((members[row], rows[row]), 0);
            var order = found.Keys.ToArray();
            Array.Sort(order, (a, b) => a.Parent != b.Parent ? a.Parent.CompareTo(b.Parent) : places[a.Number].CompareTo(places[b.Number]));
            natural &= order.DistinctBy(k => k.Number).Count() == order.Length;
            foreach (var key in order)
            {
                found[key] = numbers.Count;
                numbers.Add(key.Number);
                parents.Add(key.Parent);
            }
            for (var row = 0; row < rows.Length; row++)
                members[row] = found[(members[row], rows[row])];
        }
        store.Append('$');

        // The members of the last level have no children, those of the others at least one.
        var children = new int[numbers.Count];
        var counts = new int[numbers.Count];
        children.AsSpan().Fill(-1);
        counts.AsSpan().Fill(-1);
        for (var member = numbers.Count - 1; member >= 0; member--)
        {
            if (parents[member] is >= 0 and var parent)
            {
                children[parent] = member;
                counts[parent] = Math.Max(0, counts[parent]) + 1;
            }
        }
        var name = $"U${table}${id}";
        WriteTable(name, OfHierarchy, new StorageObject("XMSegment1Map").Long("Records", numbers.Count), numbers.Count,
            [("MULTI_LEVEL_ID", LevelNumber, 0, 32, [.. numbers]), ("PARENT_POS", ParentPlace, -1, 32, [.. parents]), ("FIRST_CHILD_POS", FirstChildPlace, -1, 32, children), ("CHILD_COUNT", ChildCount, -1, 32, counts)], 10240);
        return new StorageObject("XMUserHierarchy", id).Put("IsProcessed", true).Put("TableStore", store.ToString()).Put("TableName", name);
    }

    /// <summary>Writes a small table of lists of numbers.</summary>
    /// <param name="segment">How many numbers a segment has.</param>
    void WriteTable(string name, int settings, StorageObject map, int segment, (string Name, int Settings, int Least, int Width, int[] Numbers)[] lists, uint binary)
    {
        var columns = new List<StorageObject>();
        foreach (var (list, kind, least, width, numbers) in lists)
        {
            using var file = new MemoryStream();
            var segments = new List<StorageObject>();
            var rest = numbers.AsSpan();
            do
            {
                var part = rest[..Math.Min(rest.Length, Math.Max(1, segment))];
                rest = rest[part.Length..];
                Segments.WritePlain(file, part, least, width);
                segments.Add(Segments.DescribePlain(part.Length, least, width));
            }
            while (!rest.IsEmpty);
            var path = $"0.{name}.{list}.0.idf";
            Add(path, file.ToArray());
            var column = new StorageObject("XMRawColumn", list, 1).Long("Settings", kind).Long("ColumnFlags", 0).Put("Collation", "").Put("OrderByColumn", "").Long("Locale", 0)
                .Put("BinaryCharacters", binary.ToString(System.Globalization.CultureInfo.InvariantCulture), "unsignedInt")
                .Add("ColumnStats", Describe(Segments.Untold, 0, 3, 0, 0, 0)).Add("Segments", segments);
            column.DataObjects.Add(Partition(path, segments.Count));
            columns.Add(column);
        }
        Add($"{name}.0.tbl.xml", Describe(name, settings, 0, map, [], columns, [], []).ToFile());
    }
}
