using System.Xml.Linq;

namespace FreeSlate.Xlsx.Model.Storage;

/// <summary>A table as a file has it: its definitions, the description of its storage, and the files of its values.</summary>
sealed class StoredTable
{
    /// <summary>The number its dimension, measure group and folder have in the file: its first name mostly, which stays when it is renamed.</summary>
    public required string Id { get; init; }

    public required ModelTable Table { get; init; }

    /// <summary>The object behind the table and its columns.</summary>
    public required BackupGroup DimensionGroup { get; init; }
    public required XElement Dimension { get; init; }

    /// <summary>The object that counts its rows and says which tables it is related to.</summary>
    public required BackupGroup? MeasureGroupGroup { get; init; }
    public required XElement? MeasureGroup { get; init; }

    /// <summary>The object that says where its rows come from.</summary>
    public required BackupGroup? PartitionGroup { get; init; }
    public required XElement? Partition { get; init; }

    public required StorageObject Storage { get; init; }

    HashSet<string>? columnsKept;

    /// <summary>Whether the file has the values of a column. It may define columns it has none of; they are read as blanks.</summary>
    public bool HasValues(string column) => (columnsKept ??= Storage.Collection("Columns").GroupBy(c => Segments.Rows(c.Collection("Segments"))).MaxBy(g => g.Key)?.Select(c => c.Name)
        .ToHashSet(StringComparer.Ordinal) ?? []).Contains(column);

    /// <summary>The columns, hierarchies and relationships (those that lead from the table to others) of the model by their numbers in the file.</summary>
    public Dictionary<string, ModelColumn> Columns { get; } = new(StringComparer.Ordinal);
    public Dictionary<string, ModelHierarchy> Hierarchies { get; } = new(StringComparer.Ordinal);
    public Dictionary<string, ModelRelationship> Relationships { get; } = new(StringComparer.Ordinal);

    /// <summary>The values the columns had when somebody read them, to tell whether others have been given since.</summary>
    public Dictionary<ModelColumn, ModelData> Loaded { get; } = [];
}

/// <summary>What a model was read from: all that writing it again has to keep.</summary>
sealed class StoredModel
{
    public required byte[] Part { get; init; }
    public required Backup Backup { get; init; }
    public required XElement Database { get; init; }
    public required XElement Cube { get; init; }
    public required XElement Script { get; init; }
    public List<StoredTable> Tables { get; } = [];

    /// <summary>How the sources of tables are reached, by the numbers of the objects that tell it; none for those that cannot be read.</summary>
    public Dictionary<string, string> Reached { get; } = new(StringComparer.Ordinal);

    /// <summary>The measures with what the file calls them.</summary>
    public Dictionary<ModelMeasure, string> Measures { get; } = [];
}
