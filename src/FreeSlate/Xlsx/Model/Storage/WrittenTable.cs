using System.Xml.Linq;

namespace FreeSlate.Xlsx.Model.Storage;

/// <summary>The definition of an object on its way into a file. It knows whether it still is what was read.</summary>
sealed class WrittenDefinition
{
    readonly BackupGroup group;
    readonly XElement document;
    readonly byte[]? before;
    readonly string file;

    /// <summary>A definition that was read.</summary>
    public WrittenDefinition(BackupGroup group, XElement document, string kind)
    {
        (this.group, this.document) = (group, document);
        Object = DefinitionText.Object(document, kind);
        before = DefinitionText.ToFile(document);
        file = group.Files.Find(IsDefinition)!.Name;
    }

    /// <summary>A new one, to be written into a file of its own.</summary>
    /// <param name="kind">The kind of the object, as the log numbers it, and what its definition is called.</param>
    /// <param name="file">The path of its file.</param>
    /// <param name="folder">The folder of what belongs to it.</param>
    public WrittenDefinition((int Kind, string Name) kind, XElement document, string file, string folder)
    {
        (this.document, this.file) = (document, file);
        Object = DefinitionText.Object(document, kind.Name);
        group = new BackupGroup(kind.Kind, Object.Text("ID"), Object.Text("Name"), int.Parse(Object.Text("ObjectVersion"), System.Globalization.CultureInfo.InvariantCulture), 0, folder, Object.Text("ObjectID"), []);
    }

    /// <summary>The object defined, to be changed.</summary>
    public XElement Object { get; }

    /// <summary>The name of the file without its folder, as lists of files have it.</summary>
    public string FileName => file[(file.LastIndexOf('\\') + 1)..];

    /// <summary>The folder of what belongs to the object.</summary>
    public string Folder => group.Folder;

    public static bool IsDefinition(BackupFile file) => file.Name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase);

    /// <summary>The object with its files, the very one that was read where nothing changed.</summary>
    /// <param name="others">Its other files; null for those it had.</param>
    public BackupGroup ToGroup(IReadOnlyList<BackupFile>? others = null)
    {
        var bytes = DefinitionText.ToFile(document);
        var same = before != null && bytes.AsSpan().SequenceEqual(before);
        if (same && others == null)
            return group;
        var definition = same ? group.Files.Find(IsDefinition)! : new BackupFile(file, bytes);
        return group with { Name = Object.Text("Name"), Files = [definition, .. others ?? group.Files.Where(f => f.Name != file)] };
    }
}

/// <summary>A table on its way into a file, with what the file it was read from had of it.</summary>
sealed class WrittenTable
{
    public required ModelTable Table { get; init; }

    /// <summary>Its number, and those of its columns.</summary>
    public required string Id { get; init; }
    public Dictionary<ModelColumn, string> Columns { get; } = [];

    /// <summary>The number of the column that numbers the rows, and whether that stands before the others, as where a query fills the table.</summary>
    public required string RowNumber { get; init; }
    public required bool Query { get; init; }

    /// <summary>What the file has of it; null for a new table. The model there is one of its own, read for this once.</summary>
    public required StoredTable? Stored { get; init; }

    public required WrittenDefinition Dimension { get; init; }
    public required WrittenDefinition MeasureGroup { get; init; }
    public required WrittenDefinition Partition { get; init; }

    /// <summary>The numbers of its hierarchies.</summary>
    public Dictionary<ModelHierarchy, string> Hierarchies { get; } = [];

    /// <summary>The columns whose values go into new files, with their numbers.</summary>
    public Dictionary<ModelColumn, ColumnNumbers> Renewed { get; } = [];

    /// <summary>The column of the stored table that has a number; null for a new one.</summary>
    public ModelColumn? Before(string column) => Stored?.Columns.GetValueOrDefault(column);
}
