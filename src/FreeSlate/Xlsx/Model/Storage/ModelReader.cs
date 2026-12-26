using System.Globalization;
using System.Xml;
using System.Xml.Linq;

namespace FreeSlate.Xlsx.Model.Storage;

/// <summary>
/// Reads a data model from the database it is kept as. The engine behind Excel knows dimensions, cubes and measure groups; a table is a dimension
/// with a measure group of the same number, its columns are attributes, and all of them stand in one cube.
/// </summary>
static class ModelReader
{
    /// <exception cref="InvalidDataException">The part is damaged, or no model of Excel's.</exception>
    public static DataModel Read(byte[] part)
    {
        var backup = Backup.Read(part);
        var groups = backup.Groups.ToLookup(g => g.Kind);
        var database = Definition(One(BackupGroup.Database, "database"));
        var cube = Definition(One(BackupGroup.Cube, "cube"));
        var script = Definition(One(BackupGroup.Script, "script"));
        var stored = new StoredModel { Part = part, Backup = backup, Database = database, Cube = cube, Script = script };

        var language = Number(DefinitionText.Object(database, "Database").Text("Language"));
        var model = new DataModel { Language = language > 0 ? language : backup.Language, Stored = stored };

        var key = groups[BackupGroup.Database].SelectMany(g => g.Files).FirstOrDefault(f => f.Name.EndsWith(ModelKey.FileName, StringComparison.OrdinalIgnoreCase))?.Bytes() ?? [];
        foreach (var source in groups[BackupGroup.DataSource])
        {
            if (source.Files.Exists(WrittenDefinition.IsDefinition) && ModelKey.Open(DefinitionText.Object(Definition(source), "DataSource").Text("ConnectionString"), key) is { Length: > 0 } reached)
                stored.Reached[source.Id] = reached;
        }

        // The cube tells the order of the tables, their names, and what of them field lists show.
        var shown = DefinitionText.Object(cube, "Cube").Items("Dimensions").ToList();
        foreach (var dimension in shown)
            ReadTable(dimension);
        foreach (var table in stored.Tables)
            Relate(table);
        ModelScript.Read(DefinitionText.Object(script, "MdxScript"), model);
        foreach (var measure in model.Measures)
            stored.Measures.Add(measure, measure.Name);
        return model;

        BackupGroup One(int kind, string name) => groups[kind].FirstOrDefault() ?? throw new InvalidDataException($"The data model has no {name}.");

        void ReadTable(XElement shownAs)
        {
            var id = shownAs.Text("DimensionID");
            if (groups[BackupGroup.Dimension].FirstOrDefault(g => g.Id == id) is not { } group)
                throw new InvalidDataException($"The table {id} of the data model has no definition.");
            var definition = Definition(group);
            var dimension = DefinitionText.Object(definition, "Dimension");
            var measures = groups[BackupGroup.MeasureGroup].FirstOrDefault(g => g.Id == id);
            var partition = measures == null ? null : groups[BackupGroup.Partition].FirstOrDefault(g => g.Folder.StartsWith(measures.Folder + "\\", StringComparison.OrdinalIgnoreCase));

            var name = dimension.Text("Name");
            if (name.Length == 0 || model[name] != null)
                throw new InvalidDataException("The data model has a table without a name of its own.");
            var table = model.Add(name);
            table.Id = id;
            table.Description = dimension.Text("Description");
            table.Hidden = shownAs.Text("Visible") == "false";
            table.Formula = dimension.Annotation(Definitions.TableFormula)?.Value is { Length: > 0 } formula ? formula : null;
            var storage = new StoredTable
            {
                Id = id,
                Table = table,
                DimensionGroup = group,
                Dimension = definition,
                MeasureGroupGroup = measures,
                MeasureGroup = measures == null ? null : Definition(measures),
                PartitionGroup = partition,
                Partition = partition == null ? null : Definition(partition),
                Storage = StorageObject.Read(StorageFile(group).Bytes()),
            };
            stored.Tables.Add(storage);
            if (storage.Partition != null && DefinitionText.Object(storage.Partition, "Partition").Child("Source") is { } source && source.TypeOf() == "QueryBinding")
            {
                table.SourceKind = ModelSourceKind.External;
                table.DataSourceId = source.Text("DataSourceID");
                table.Command = source.Text("QueryDefinition").Trim();
                table.Source = Queries.SourceName.Of(table.Command)?.Plain ?? table.Command;
                table.Reached = stored.Reached.GetValueOrDefault(table.DataSourceId);
            }
            ReadColumns(storage, dimension, shownAs);
            ReadHierarchies(storage, dimension, shownAs);
        }

        void ReadColumns(StoredTable of, XElement dimension, XElement shownAs)
        {
            var values = new Dictionary<string, StorageObject>(StringComparer.Ordinal);
            // Each column has a value or a blank for each row (Excel keeps blanks of one whose formula is wrong). One without any has blanks too: as many as
            // the values of another prove that there are, not as many as the description says.
            StorageObject? full = null;
            var rows = 0;
            foreach (var column in of.Storage.Collection("Columns"))
            {
                var count = Segments.Rows(column.Collection("Segments"));
                if (count == 0)
                    continue;
                values.TryAdd(column.Name, column);
                full ??= column;
                if (rows != 0 && rows != count)
                    throw new InvalidDataException($"The columns of the table {of.Table.Name} of the data model have different numbers of rows.");
                rows = count;
            }
            var hidden = shownAs.Items("Attributes").Where(a => a.Text("AttributeHierarchyVisible") == "false").Select(a => a.Text("AttributeID")).ToHashSet(StringComparer.Ordinal);
            // A table of dates says of itself that it is one of time, and of one column that it has the dates.
            var dates = dimension.Text("Type") == "Time";
            foreach (var attribute in dimension.Items("Attributes"))
            {
                // Each table has a column that numbers its rows; nobody sees it.
                if (attribute.Text("Type") == "RowNumber")
                    continue;
                string id = attribute.Text("ID"), name = attribute.Text("Name");
                var key = attribute.Items("KeyColumns").FirstOrDefault();
                if (name.Length == 0 || of.Table[name] != null)
                    throw new InvalidDataException($"The table {of.Table.Name} of the data model has a column without a name of its own.");
                values.TryGetValue(id, out var storage);
                var type = TypeOf(key.Text("DataType"), storage);
                ModelColumn column = null!;
                column = of.Table.AddColumn(name, type, rows, () =>
                {
                    var data = storage != null ? ColumnNumbers.Read(type, storage, FileOf).ToData()
                        : ModelData.From(type, full == null ? [] : new int[ColumnNumbers.Codes(full, FileOf).Length], [ModelValue.Blank]);
                    of.Loaded[column] = data;
                    return data;
                });
                column.Description = attribute.Text("Description");
                column.Format = attribute.Text("FormatString");
                column.Hidden = hidden.Contains(id) || attribute.Text("AttributeHierarchyVisible") == "false";
                if (attribute.Text("Type") == "Date" && dates)
                    of.Table.dateColumn ??= column;
                else
                    column.Category = Category(attribute);
                if (key.Child("Source") is { } source)
                {
                    if (source.TypeOf() == "ExpressionBinding")
                        column.Formula = source.Text("Expression");
                    else if (source.TypeOf() == "ColumnBinding" && XmlConvert.DecodeName(source.Text("ColumnID")) is { Length: > 0 } called && called != name)
                        column.Source = called;
                }
                of.Columns.TryAdd(id, column);
            }
            foreach (var attribute in dimension.Items("Attributes"))
            {
                if (attribute.Text("OrderBy") is "AttributeKey" or "AttributeName" && of.Columns.TryGetValue(attribute.Text("ID"), out var column))
                    column.sortBy = of.Columns.GetValueOrDefault(attribute.Text("OrderByAttributeID"));
            }

            BackupFile? FileOf(string name) => backup[$"{of.DimensionGroup.Folder}\\{name}"];
        }

        void ReadHierarchies(StoredTable of, XElement dimension, XElement shownAs)
        {
            var hidden = shownAs.Items("Hierarchies").Where(h => h.Text("Visible") == "false").Select(h => h.Text("HierarchyID")).ToHashSet(StringComparer.Ordinal);
            foreach (var definition in dimension.Items("Hierarchies"))
            {
                if (definition.Text("Name") is not { Length: > 0 } name)
                    continue;
                var hierarchy = of.Table.AddRead(name);
                of.Hierarchies.TryAdd(definition.Text("ID"), hierarchy);
                hierarchy.Description = definition.Text("Description");
                hierarchy.Hidden = hidden.Contains(definition.Text("ID"));
                foreach (var level in definition.Items("Levels"))
                {
                    if (of.Columns.TryGetValue(level.Text("SourceAttributeID"), out var column))
                        hierarchy.Levels.Add(new ModelLevel(level.Text("Name"), column));
                }
            }
        }

        void Relate(StoredTable from)
        {
            foreach (var relationship in DefinitionText.Object(from.Dimension, "Dimension").Items("Relationships"))
            {
                if (End("FromRelationshipEnd") is not { } many || End("ToRelationshipEnd") is not { } one || many.Table == one.Table)
                    continue;
                // The active ones are those the measure group follows; it names them by their numbers.
                var id = relationship.Text("ID");
                var active = from.MeasureGroup == null || DefinitionText.Object(from.MeasureGroup, "MeasureGroup").Items("Dimensions").Any(d => d.TypeOf() == "ReferenceMeasureGroupDimension" && d.Text("RelationshipID") == id);
                if (many.Type == one.Type)
                    from.Relationships.TryAdd(id, model.Add(many, one, active));

                ModelColumn? End(string name)
                {
                    var end = relationship.Child(name);
                    var table = stored.Tables.Find(t => t.Id == end.Text("DimensionID"));
                    return table?.Columns.GetValueOrDefault(end.Items("Attributes").FirstOrDefault().Text("AttributeID"));
                }
            }
        }
    }

    /// <summary>The document that defines the object of a group: its first file.</summary>
    static XElement Definition(BackupGroup group) => DefinitionText.Read(group.Files.Find(f => f.Name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)) ?? throw new InvalidDataException($"The data model has no definition of {group.Name}."));

    /// <summary>The file that describes a table's storage: Sales.1.tbl.xml next to those of its indexes, whose names begin with H$, R$ or U$.</summary>
    static BackupFile StorageFile(BackupGroup group)
    {
        BackupFile? found = null;
        foreach (var file in group.Files)
        {
            var name = file.Name.AsSpan(file.Name.LastIndexOf('\\') + 1);
            if (!name.EndsWith(".tbl.xml", StringComparison.OrdinalIgnoreCase))
                continue;
            if (name.StartsWith(group.Id + ".", StringComparison.OrdinalIgnoreCase))
                return file;
            if (name is not (['H' or 'R' or 'U', '$', ..]))
                found = file;
        }
        return found ?? throw new InvalidDataException($"The table {group.Name} of the data model has no storage.");
    }

    /// <summary>The type of a column, by the name its definition has for it; for others by what its values are kept as.</summary>
    static ModelType TypeOf(string name, StorageObject? column)
    {
        switch (name)
        {
            case "WChar" or "BSTR" or "Char": return ModelType.Text;
            case "BigInt" or "Integer" or "SmallInt" or "TinyInt" or "UnsignedBigInt" or "UnsignedInt" or "UnsignedSmallInt" or "UnsignedTinyInt": return ModelType.WholeNumber;
            case "Double" or "Single" or "Numeric" or "Decimal": return ModelType.DecimalNumber;
            case "Currency": return ModelType.Currency;
            case "Date" or "DBTimeStamp" or "DBDate" or "DBTime": return ModelType.Date;
            case "Boolean": return ModelType.TrueFalse;
            case "Binary": return ModelType.Binary;
        }
        // The numbers OLE DB has for types.
        return column?.Member("ColumnStats")?.Number("DBType", 0) switch
        {
            20 or 3 or 2 or 16 or 17 or 18 or 19 or 21 => ModelType.WholeNumber,
            5 or 4 or 14 or 131 => ModelType.DecimalNumber,
            6 => ModelType.Currency,
            7 or 133 or 134 or 135 => ModelType.Date,
            11 => ModelType.TrueFalse,
            128 => ModelType.Binary,
            _ => ModelType.Text,
        };
    }

    /// <summary>What a column's values are: one of the names the engine has for that, or any other.</summary>
    static string Category(XElement attribute) => attribute.Text("Type") switch
    {
        "Regular" => "",
        "ExtendedType" => attribute.Text("ExtendedType"),
        var type => type,
    };

    static int Number(string text) => int.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out var number) ? number : 0;
}
