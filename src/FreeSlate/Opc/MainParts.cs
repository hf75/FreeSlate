using System.Text;

namespace FreeSlate.Opc;

/// <summary>Which kind of document a package holds, told by the type of its main part.</summary>
static class MainParts
{
    static readonly (string Name, string Markup, string Program)[] Kinds =
    [
        ("Word document", "wordprocessingml", "ms-word"), ("presentation", "presentationml", "ms-powerpoint"), ("workbook", "spreadsheetml", "ms-excel"),
    ];

    /// <summary>The package, if it holds a document of a kind.</summary>
    /// <param name="name">What it has to hold: "Word document", "presentation".</param>
    /// <exception cref="InvalidDataException">It is a document of another kind, or none; the package is closed.</exception>
    public static OpcPackage Holding(this OpcPackage package, string name)
    {
        if (Refusal(package, name) is not { } why)
            return package;
        package.Dispose();
        throw new InvalidDataException($"The file is no {name}{why}");
    }

    static string? Refusal(OpcPackage package, string name)
    {
        if (package.FirstRelationship("/", "officeDocument")?.Target is not { } part)
        {
            return package.Exists("/mimetype") && Odf.OdfPackage.KindOf(Encoding.ASCII.GetString(package.ReadBytes("/mimetype")).Trim()) is not Odf.OdfKind.Unknown and var kind
                ? $" but an OpenDocument {kind.ToString().ToLowerInvariant()}." : ": its package names no main part.";
        }
        // A type nobody knows is no reason to refuse a file: its markup may be right all the same.
        var type = package.ContentType(part) ?? "";
        return Kinds.FirstOrDefault(k => k.Name != name && (type.Contains(k.Markup, StringComparison.OrdinalIgnoreCase) || type.Contains(k.Program, StringComparison.OrdinalIgnoreCase))) is { Name: { } other }
            ? $" but a {other}." : null;
    }
}
