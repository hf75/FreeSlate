using System.Xml.Linq;

namespace FreeSlate.Xlsx.Model.Storage;

/// <summary>
/// Writes a data model as the database Excel's engine keeps. A model that was read starts with what its file has, and what the model says
/// otherwise is put into that: so what this engine knows nothing of stays, and so do the files of values nobody gave anew. A new model starts
/// with definitions like those Excel makes for tables of the workbook.
/// </summary>
sealed partial class ModelWriter
{
    /// <summary>What the only cube of a model is called; all tables stand in it.</summary>
    const string CubeId = "Model";

    readonly DataModel model;
    readonly StoredModel? stored; // the file the model was read from, read once more: its definitions are changed for this once
    readonly DateTime now = DateTime.UtcNow;
    readonly string database;
    readonly WrittenDefinition owner, cube, script;
    readonly List<WrittenTable> tables = [];
    readonly List<WrittenRelationship> relationships = [];
    readonly HashSet<string> counts = new(StringComparer.OrdinalIgnoreCase); // the names of the measures that count rows

    /// <summary>A relationship with the numbers of what it joins.</summary>
    sealed record WrittenRelationship(string Id, ModelRelationship Relationship, WrittenTable Many, string ManyColumn, WrittenTable One, string OneColumn);

    /// <summary>The part for a model: the very one it was read from where the model says nothing else.</summary>
    /// <exception cref="InvalidOperationException">The model is none Excel would take: columns of different lengths, a relationship to a column with a value twice …</exception>
    public static byte[] Write(DataModel model) => new ModelWriter(model).Write();

    ModelWriter(DataModel model)
    {
        this.model = model;
        stored = model.Stored == null ? null : ModelReader.Read(model.Stored.Part).Stored;
        if (stored != null)
        {
            database = stored.Backup.DatabaseId;
            owner = new WrittenDefinition(Stored(BackupGroup.Database), stored.Database, "Database");
            cube = new WrittenDefinition(Stored(BackupGroup.Cube), stored.Cube, "Cube");
            script = new WrittenDefinition(Stored(BackupGroup.Script), stored.Script, "MdxScript");
        }
        else
        {
            database = Guid.NewGuid().ToString("D");
            owner = new WrittenDefinition((BackupGroup.Database, "Database"), Definitions.Database(database, model.Language, now), database + ".0.db.xml", database + ".0.db");
            cube = new WrittenDefinition((BackupGroup.Cube, "Cube"), Definitions.Cube(database, model.Language, now), $"{owner.Folder}\\{CubeId}.0.cub.xml", $"{owner.Folder}\\{CubeId}.0.cub");
            script = new WrittenDefinition((BackupGroup.Script, "MdxScript"), Definitions.Script(database, now), $"{cube.Folder}\\MdxScript.0.scr.xml", cube.Folder);
        }

        foreach (var measure in stored?.Tables.Where(t => t.MeasureGroup != null).SelectMany(t => DefinitionText.Object(t.MeasureGroup!, "MeasureGroup").Items("Measures")) ?? [])
            counts.Add(measure.Text("Name"));

        // Which numbers there are. The case of letters does not tell files apart.
        var taken = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var table in model.Tables)
        {
            if (Read(table) is { } read)
                taken.Add(read.Id);
        }
        foreach (var table in model.Tables)
            tables.Add(Begin(table, taken));
        foreach (var relationship in model.Relationships)
        {
            WrittenTable many = Of(relationship.From), one = Of(relationship.To);
            relationships.Add(new WrittenRelationship(Read(many.Table)?.Relationships.FirstOrDefault(r => r.Value == relationship).Key ?? Guid.NewGuid().ToString("D"), relationship,
                many, many.Columns[relationship.From], one, one.Columns[relationship.To]));
        }

        BackupGroup Stored(int kind) => stored.Backup.Groups.First(g => g.Kind == kind);
    }

    /// <summary>What the model itself knows of the file its table was read from; null for a new one, and for one that has another number since because it comes from another query.</summary>
    StoredTable? Read(ModelTable table) => model.Stored?.Tables.Find(t => t.Table == table && (table.Id == null || string.Equals(t.Id, table.Id, StringComparison.OrdinalIgnoreCase)));

    WrittenTable Of(ModelColumn column)
    {
        var table = tables.Find(t => t.Table == column.Table);
        return table != null && table.Columns.ContainsKey(column) ? table : throw new InvalidOperationException($"A relationship names the column {column}, which the model does not have.");
    }

    /// <summary>
    /// What the measure is called that counts the rows of a table. Excel cuts a name of more than 100 characters to 99, and puts numbers behind
    /// those that then are the same (measured with tables whose names begin with the same 90 characters).
    /// </summary>
    string CountName(string table)
    {
        var name = Definitions.Count + table;
        if (name.Length > DataModel.LongestName)
            name = name[..(DataModel.LongestName - 1)];
        var result = name;
        for (var number = 1; !counts.Add(result); number++)
        {
            var end = Text(number);
            result = name[..Math.Min(name.Length, DataModel.LongestName - end.Length)] + end;
        }
        return result;
    }

    /// <summary>Gives a table and its columns their numbers and the definitions they start with.</summary>
    WrittenTable Begin(ModelTable table, HashSet<string> taken)
    {
        var read = Read(table);
        var before = read == null ? null : stored!.Tables.Find(t => t.Id == read.Id);
        var asked = before == null && IsQuery(table);
        // The number of a table a query fills is its name and one of its own: "Sales_0b1f…".
        var id = read?.Id ?? (table.Id is { } known && taken.Add(known) ? known : table.Id = asked ? $"{ModelIds.For(table.Name, [])}_{Guid.NewGuid():D}" : ModelIds.For(table.Name, taken));

        var columns = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var numbers = new Dictionary<ModelColumn, string>();
        if (read != null)
        {
            foreach (var (number, column) in read.Columns)
            {
                if (table.Columns.Contains(column))
                {
                    numbers.Add(column, number);
                    columns.Add(number);
                }
            }
        }
        var rowNumber = before == null ? null : DefinitionText.Object(before.Dimension, "Dimension").Items("Attributes").FirstOrDefault(a => a.Text("Type") == "RowNumber").Text("ID");
        if (string.IsNullOrEmpty(rowNumber))
        {
            // A table with a column of this name has "RowNumber 1".
            var plain = rowNumber = asked ? "__XL_RowNumber" : "RowNumber";
            for (var number = 1; table[rowNumber] != null || columns.Contains(rowNumber); number++)
                rowNumber = $"{plain} {number}";
        }
        columns.Add(rowNumber);

        WrittenDefinition dimension, measureGroup, partition;
        if (before != null)
            dimension = new WrittenDefinition(before.DimensionGroup, before.Dimension, "Dimension");
        else
        {
            var definition = Definitions.Dimension(database, id, table.Name, model.Language, now);
            dimension = new WrittenDefinition((BackupGroup.Dimension, "Dimension"), asked ? definition.OfQuery() : definition, $"{owner.Folder}\\{id}.1.dim.xml", $"{owner.Folder}\\{id}.0.dim");
        }
        if (before is { MeasureGroup: { } countsRows, MeasureGroupGroup: { } group })
            measureGroup = new WrittenDefinition(group, countsRows, "MeasureGroup");
        else
            measureGroup = new WrittenDefinition((BackupGroup.MeasureGroup, "MeasureGroup"), Definitions.MeasureGroup(database, id, table.Name, CountName(table.Name), asked, now), $"{cube.Folder}\\{id}.0.det.xml", $"{cube.Folder}\\{id}.0.det");
        if (before is { Partition: { } source, PartitionGroup: { } part })
        {
            partition = new WrittenDefinition(part, source, "Partition");
            // Another statement; the same one stays as it was written.
            if (table.IsOutside && partition.Object.Child("Source") is { } binding && binding.Text("QueryDefinition").Trim() != table.Command)
                binding.Put("QueryDefinition", table.Command);
        }
        else
        {
            var definition = Definitions.Partition(database, id, table.Name, now);
            partition = new WrittenDefinition((BackupGroup.Partition, "Partition"), asked ? definition.Asking(Reach(table), table.Asked!) : definition, $"{measureGroup.Folder}\\{id}.1.prt.xml", $"{measureGroup.Folder}\\{id}.0.prt");
        }

        var result = new WrittenTable
        {
            Table = table,
            Id = id,
            RowNumber = rowNumber,
            Query = IsQuery(partition),
            Stored = before,
            Dimension = dimension,
            MeasureGroup = measureGroup,
            Partition = partition,
        };
        foreach (var column in table.Columns)
            result.Columns.Add(column, numbers.GetValueOrDefault(column) ?? ModelIds.For(column.Name, columns));
        return result;
    }

    byte[] Write()
    {
        foreach (var table in tables)
            Renew(table);
        foreach (var relationship in relationships)
        {
            Check(relationship);
            Follow(relationship);
        }
        if (stored != null && stored.Backup.Language != model.Language && DefinitionText.Object(stored.Database, "Database").Text("Language") != Text(model.Language))
            owner.Object.Put("Language", Text(model.Language));
        foreach (var table in tables)
        {
            Describe(table);
            Relate(table);
        }
        DescribeCube();
        var view = DescribeView();
        ModelScript.Write(script.Object, model, stored);

        // The order in which Excel lists the objects.
        var groups = new List<BackupGroup> { owner.ToGroup(stored != null ? null : [new BackupFile($"{owner.Folder}\\{ModelKey.FileName}", ModelKey.Create())]), cube.ToGroup() };
        foreach (var table in tables)
        {
            groups.Add(table.MeasureGroup.ToGroup());
            groups.Add(table.Partition.ToGroup(table.Stored?.PartitionGroup != null ? null : [new BackupFile($"{table.Partition.Folder}\\info.1.xml", Definitions.PartitionInfo())]));
        }
        groups.AddRange(Others(BackupGroup.Perspective).Select(Prune));
        groups.Add(script.ToGroup());
        foreach (var table in tables)
            groups.Add(Store(table));
        groups.AddRange(Sources(view));

        if (stored != null && groups.Count == stored.Backup.Groups.Count && stored.Backup.Groups.All(new HashSet<BackupGroup>(groups, ReferenceEqualityComparer.Instance).Contains))
            return stored.Part;
        return Backup.Write(groups, database, owner.Object.Text("Name"), model.Language, now);
    }

    static string Text(int number) => number.ToString(System.Globalization.CultureInfo.InvariantCulture);

    IEnumerable<BackupGroup> Others(int kind) => stored?.Backup.Groups.Where(g => g.Kind == kind) ?? [];

    /// <summary>What a model has besides tables: where rows come from (left out for tables that are gone), and objects this engine does not know.</summary>
    IEnumerable<BackupGroup> Sources(BackupGroup? view)
    {
        foreach (var group in stored?.Backup.Groups ?? [])
        {
            if (group.Kind == BackupGroup.DataSource && IsUsed(group))
                yield return Renewed(group);
        }
        foreach (var source in sources)
            yield return source.ToGroup([]);
        if (view != null)
            yield return view;
        foreach (var group in stored?.Backup.Groups ?? [])
        {
            if (group.Kind is not (BackupGroup.Database or BackupGroup.Cube or BackupGroup.MeasureGroup or BackupGroup.Partition or BackupGroup.Perspective or BackupGroup.Script or BackupGroup.Dimension or BackupGroup.DataSource)
                && !(group.Kind == BackupGroup.DataSourceView && group.Id == Definitions.View))
                yield return group;
        }
    }

    /// <summary>A perspective, a choice of what a model has, without what has gone from the model since it was read.</summary>
    BackupGroup Prune(BackupGroup group)
    {
        var definition = new WrittenDefinition(group, DefinitionText.Read(group.Files.Find(WrittenDefinition.IsDefinition) ?? throw new InvalidDataException($"The data model has no definition of {group.Name}.")), "Perspective");
        foreach (var shown in definition.Object.Items("Dimensions").ToList())
        {
            if (tables.Find(t => t.Id == shown.Text("CubeDimensionID")) is not { } table)
            {
                shown.Remove();
                continue;
            }
            foreach (var attribute in shown.Items("Attributes").ToList())
            {
                if (attribute.Text("AttributeID") is var id && table.Before(id) != null && !table.Columns.ContainsValue(id))
                    attribute.Remove();
            }
            foreach (var hierarchy in shown.Items("Hierarchies").ToList())
            {
                if (hierarchy.Text("HierarchyID") is var id && table.Stored?.Hierarchies.ContainsKey(id) == true && !table.Hierarchies.ContainsValue(id))
                    hierarchy.Remove();
            }
        }
        foreach (var counts in definition.Object.Items("MeasureGroups").ToList())
        {
            if (!tables.Exists(t => t.Id == counts.Text("MeasureGroupID")))
                counts.Remove();
        }
        foreach (var calculation in definition.Object.Items("Calculations").Concat(definition.Object.Items("Kpis")).ToList())
        {
            // "[Measures].[Total]", or the name of a key figure.
            var name = ModelScript.Reference(calculation.Text("Name") is { Length: > 0 } full ? full : calculation.Text("KpiID"));
            if (stored!.Measures.ContainsValue(name) && model.Measure(name) == null)
                calculation.Remove();
        }
        return definition.ToGroup();
    }
}
