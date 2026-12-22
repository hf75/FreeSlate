using FreeSlate.Opc;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate;

// What a file holds and the engine keeps without acting on it: a VBA project, queries, a data model, custom XML. A host
// that runs such things reaches them here; functions it brings are registered (RegisterFunction).
public sealed partial class Workbook
{
    /// <summary>The names of the parts of the file: "/xl/vbaProject.bin" for its macros, "/customXml/item1.xml" and so on.</summary>
    public IReadOnlyList<string> PartNames => [.. Package.PartNames.Where(name => name != OpcPackage.ContentTypesPart).Order(StringComparer.OrdinalIgnoreCase)];

    /// <summary>
    /// The content of a part of the file, null where there is none of the name. Cells, formats and all else the engine has
    /// a model of are in their parts as they were read or saved last: the model tells what they are now.
    /// </summary>
    public byte[]? ReadPart(string name)
    {
        ArgumentNullException.ThrowIfNull(name);
        return Package.Exists(name) ? Package.ReadBytes(name) : null;
    }

    /// <summary>Gives a part the file has, and the engine only keeps, a new content.</summary>
    /// <exception cref="InvalidOperationException">There is no such part, or the engine writes it from its model.</exception>
    public void WritePart(string name, byte[] content)
    {
        ArgumentNullException.ThrowIfNull(name);
        ArgumentNullException.ThrowIfNull(content);
        if (!Package.Exists(name))
            throw new InvalidOperationException($"The workbook has no part {name}.");
        var type = Package.ContentType(name);
        if (name == OpcPackage.ContentTypesPart || Own.Any(own => type.Contains(own, StringComparison.OrdinalIgnoreCase)))
            throw new InvalidOperationException($"The part {name} is written from the workbook's model.");
        Package.Replace(name, content);
    }

    /// <summary>Words in the content types of the parts the engine writes.</summary>
    static readonly string[] Own =
        ["spreadsheetml", "drawing", "relationships+xml", "-properties+xml", "theme+xml", "ms-excel.sheet", "ms-excel.template", "ms-excel.addin", "threadedcomments", "person+xml", "slicer", "timeline", "chart"];

    /// <summary>The name macros call the workbook by, mostly "ThisWorkbook"; null where the file gives none.</summary>
    public string? CodeName =>
        Package.ReadXml(PartName).Root is { } root ? (string?)root.Element(root.Name.Namespace + "workbookPr")?.Attribute("codeName") : null;
}
