using FreeSlate.Opc;
using FreeSlate.Xlsx;

namespace FreeSlate;

// The kinds of files PowerPoint knows, which the content type of a file's main part tells apart.
public sealed partial class PresentationDocument
{
    /// <summary>The content type of the main part of a file with such an ending, and whether the kind holds macros; null for an ending that names none of PowerPoint's.</summary>
    static (string Type, bool Macros)? KindOfFile(string? ending)
    {
        const string plain = "application/vnd.openxmlformats-officedocument.presentationml.", programmed = "application/vnd.ms-powerpoint.";
        return ending?.ToLowerInvariant() switch
        {
            ".pptx" => (plain + "presentation.main+xml", false),
            ".potx" => (plain + "template.main+xml", false),
            ".ppsx" => (plain + "slideshow.main+xml", false),
            ".pptm" => (programmed + "presentation.macroEnabled.main+xml", true),
            ".potm" => (programmed + "template.macroEnabled.main+xml", true),
            ".ppsm" => (programmed + "slideshow.macroEnabled.main+xml", true),
            _ => null,
        };
    }

    /// <summary>The parts that differ in a file with such an ending: its main part's content type, and no macros where the kind has none; null where none do.</summary>
    Dictionary<string, byte[]?>? OfKind(string? ending)
    {
        if (KindOfFile(ending) is not { } kind)
            return null;
        var main = context.PresentationPart;
        var parts = new Dictionary<string, byte[]?>(StringComparer.OrdinalIgnoreCase);
        if (!kind.Macros && package.FirstRelationship(main, "vbaProject") is { External: false } project)
        {
            // What the project names itself, its signatures, goes with it.
            foreach (var beside in package.Relationships(project.Target).Where(r => !r.External && package.Exists(r.Target)).ToList())
                PackageParts.Remove(package, parts, project.Target, beside);
            if (package.Exists(OpcPackage.RelationshipsPart(project.Target)))
                parts[OpcPackage.RelationshipsPart(project.Target)] = null;
            PackageParts.Remove(package, parts, main, project);
        }
        if (!string.Equals(package.ContentType(main), kind.Type, StringComparison.OrdinalIgnoreCase))
            PackageParts.Retype(package, parts, main, kind.Type);
        return parts.Count == 0 ? null : parts;
    }

    /// <summary>The part of the layout that is called so, by its part or by its name.</summary>
    string LayoutPart(string layout)
    {
        ArgumentNullException.ThrowIfNull(layout);
        var all = Layouts;
        return all.FirstOrDefault(l => string.Equals(l.Part, layout, StringComparison.OrdinalIgnoreCase)).Part ?? all.FirstOrDefault(l => string.Equals(l.Name, layout, StringComparison.CurrentCultureIgnoreCase)).Part
            ?? throw new ArgumentException($"The presentation has no layout {layout}.", nameof(layout));
    }
}
