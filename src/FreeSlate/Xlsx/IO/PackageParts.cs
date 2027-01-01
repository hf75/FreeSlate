using System.Text;
using System.Xml.Linq;
using FreeSlate.Opc;

namespace FreeSlate.Xlsx;

/// <summary>
/// Parts a saved workbook gains or loses: the part's bytes, its content type and the relationship that names it, all
/// as entries of the parts a save writes in place of the package's own (see OpcPackage.Save).
/// </summary>
static class PackageParts
{
    static readonly XNamespace Relationships = "http://schemas.openxmlformats.org/package/2006/relationships";
    static readonly XNamespace ContentTypes = "http://schemas.openxmlformats.org/package/2006/content-types";

    /// <summary>The name of a part beside another: in the same folder.</summary>
    public static string Sibling(string part, string file) => part[..(part.LastIndexOf('/') + 1)] + file;

    static XDocument Read(OpcPackage package, Dictionary<string, byte[]?> parts, string name, Func<XDocument> empty)
    {
        var bytes = parts.TryGetValue(name, out var changed) ? changed : package.Exists(name) ? package.ReadBytes(name) : null;
        if (bytes == null)
            return empty();
        using var stream = new MemoryStream(bytes, false);
        return BoundedXml.Load(stream);
    }

    public static byte[] Bytes(XDocument document)
    {
        using var buffer = new MemoryStream();
        using (var writer = System.Xml.XmlWriter.Create(buffer, new System.Xml.XmlWriterSettings { Encoding = new UTF8Encoding(false) }))
            document.Save(writer);
        return buffer.ToArray();
    }

    /// <summary>
    /// Adds a part a source part names by a relationship of a kind (the last segment of its type) with its content
    /// type; the relationship's type in full where it is none of the format's own. Gives the relationship's id.
    /// </summary>
    public static string Add(OpcPackage package, Dictionary<string, byte[]?> parts, string source, string name, string kind, string contentType, string? type = null)
    {
        var relationshipsPart = OpcPackage.RelationshipsPart(source);
        var relationships = Read(package, parts, relationshipsPart, () => new XDocument(new XElement(Relationships + "Relationships")));
        var existing = relationships.Root!.Elements(Relationships + "Relationship").ToList();
        // The type as the package's other relationships write theirs (Strict names them differently).
        var prefix = existing.Select(r => (string?)r.Attribute("Type")).FirstOrDefault(t => t != null && t.Contains("/officeDocument/", StringComparison.Ordinal)) is { } like
            ? like[..(like.LastIndexOf('/') + 1)]
            : "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
        var ids = existing.Select(r => (string?)r.Attribute("Id")).ToHashSet();
        var number = existing.Count + 1;
        while (ids.Contains("rId" + number))
            number++;
        var folder = source[..(source.LastIndexOf('/') + 1)];
        var target = name.StartsWith(folder, StringComparison.OrdinalIgnoreCase) ? name[folder.Length..] : name;
        relationships.Root.Add(new XElement(Relationships + "Relationship",
            new XAttribute("Id", "rId" + number), new XAttribute("Type", type ?? prefix + kind), new XAttribute("Target", target)));
        parts[relationshipsPart] = Bytes(relationships);

        var types = Read(package, parts, OpcPackage.ContentTypesPart, () => new XDocument(new XElement(ContentTypes + "Types")));
        types.Root!.Elements(ContentTypes + "Override").Where(o => string.Equals((string?)o.Attribute("PartName"), name, StringComparison.OrdinalIgnoreCase)).Remove();
        types.Root.Add(new XElement(ContentTypes + "Override", new XAttribute("PartName", name), new XAttribute("ContentType", contentType)));
        parts[OpcPackage.ContentTypesPart] = Bytes(types);
        return "rId" + number;
    }

    /// <summary>Gives a part another content type.</summary>
    public static void Retype(OpcPackage package, Dictionary<string, byte[]?> parts, string name, string contentType) => Retype(package, parts, [(name, contentType)]);

    /// <summary>Gives parts content types of their own, all at once.</summary>
    public static void Retype(OpcPackage package, Dictionary<string, byte[]?> parts, IReadOnlyCollection<(string Name, string ContentType)> all)
    {
        if (all.Count == 0)
            return;
        var types = Read(package, parts, OpcPackage.ContentTypesPart, () => new XDocument(new XElement(ContentTypes + "Types")));
        var names = all.Select(a => a.Name).ToHashSet(StringComparer.OrdinalIgnoreCase);
        types.Root!.Elements(ContentTypes + "Override").Where(o => names.Contains((string?)o.Attribute("PartName") ?? "")).Remove();
        types.Root.Add(all.Select(a => new XElement(ContentTypes + "Override", new XAttribute("PartName", a.Name), new XAttribute("ContentType", a.ContentType))));
        parts[OpcPackage.ContentTypesPart] = Bytes(types);
    }

    /// <summary>Takes away the content type of all files with an ending, where no part has it any more.</summary>
    public static void Forget(OpcPackage package, Dictionary<string, byte[]?> parts, string ending)
    {
        if (package.PartNames.Any(n => n.EndsWith("." + ending, StringComparison.OrdinalIgnoreCase) && !(parts.TryGetValue(n, out var bytes) && bytes == null)))
            return;
        var types = Read(package, parts, OpcPackage.ContentTypesPart, () => new XDocument(new XElement(ContentTypes + "Types")));
        if (types.Root!.Elements(ContentTypes + "Default").Where(d => string.Equals((string?)d.Attribute("Extension"), ending, StringComparison.OrdinalIgnoreCase)).ToList() is not { Count: > 0 } said)
            return;
        said.Remove();
        parts[OpcPackage.ContentTypesPart] = Bytes(types);
    }

    /// <summary>Gives parts other names: with their content types, the relationships they have and all that lead to them.</summary>
    public static void Rename(OpcPackage package, Dictionary<string, byte[]?> parts, IReadOnlyDictionary<string, string> names)
    {
        foreach (var part in package.PartNames.Where(n => n.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)).ToList())
        {
            var source = OpcPackage.SourcePart(part);
            var (other, links) = (names.GetValueOrDefault(source), package.Relationships(source));
            if (other == null && !links.Any(r => !r.External && names.ContainsKey(r.Target)))
                continue;
            var relationships = Read(package, parts, part, () => new XDocument(new XElement(Relationships + "Relationships")));
            foreach (var (written, link) in relationships.Root!.Elements(Relationships + "Relationship").Zip(links))
            {
                if (!link.External && package.Exists(link.Target) && (other != null || names.ContainsKey(link.Target)))
                    written.SetAttributeValue("Target", OpcPackage.Coded(names.GetValueOrDefault(link.Target) ?? link.Target));
            }
            if (other != null)
                parts[part] = null;
            parts[other == null ? part : OpcPackage.RelationshipsPart(other)] = Bytes(relationships);
        }
        var types = Read(package, parts, OpcPackage.ContentTypesPart, () => new XDocument(new XElement(ContentTypes + "Types")));
        types.Root!.Elements(ContentTypes + "Override").Where(o => names.ContainsKey((string?)o.Attribute("PartName") ?? "")).Remove();
        foreach (var (name, other) in names)
        {
            (parts[name], parts[other]) = (null, package.ReadBytes(name));
            types.Root.Add(new XElement(ContentTypes + "Override", new XAttribute("PartName", other), new XAttribute("ContentType", package.ContentType(name))));
        }
        parts[OpcPackage.ContentTypesPart] = Bytes(types);
    }

    /// <summary>Gives the relationships by which a part names some others another kind (the last segment of the type).</summary>
    public static void Relate(OpcPackage package, Dictionary<string, byte[]?> parts, string source, IReadOnlySet<string> targets, string kind)
    {
        var ids = package.Relationships(source).Where(r => !r.External && targets.Contains(r.Target)).Select(static r => r.Id).ToHashSet();
        if (ids.Count == 0)
            return;
        var relationshipsPart = OpcPackage.RelationshipsPart(source);
        var relationships = Read(package, parts, relationshipsPart, () => new XDocument(new XElement(Relationships + "Relationships")));
        foreach (var relationship in relationships.Root!.Elements(Relationships + "Relationship").Where(r => ids.Contains((string?)r.Attribute("Id") ?? "")))
            relationship.SetAttributeValue("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/" + kind);
        parts[relationshipsPart] = Bytes(relationships);
    }

    /// <summary>Takes a part away that no other names, with its relationships and its content type.</summary>
    public static void Remove(OpcPackage package, Dictionary<string, byte[]?> parts, string part)
    {
        parts[part] = null;
        if (package.Exists(OpcPackage.RelationshipsPart(part)))
            parts[OpcPackage.RelationshipsPart(part)] = null;
        var types = Read(package, parts, OpcPackage.ContentTypesPart, () => new XDocument(new XElement(ContentTypes + "Types")));
        types.Root!.Elements(ContentTypes + "Override").Where(o => string.Equals((string?)o.Attribute("PartName"), part, StringComparison.OrdinalIgnoreCase)).Remove();
        parts[OpcPackage.ContentTypesPart] = Bytes(types);
    }

    /// <summary>Takes a part away with the relationship that names it and its content type.</summary>
    public static void Remove(OpcPackage package, Dictionary<string, byte[]?> parts, string source, Relationship relationship)
    {
        var relationshipsPart = OpcPackage.RelationshipsPart(source);
        var relationships = Read(package, parts, relationshipsPart, () => new XDocument(new XElement(Relationships + "Relationships")));
        relationships.Root!.Elements(Relationships + "Relationship").Where(r => (string?)r.Attribute("Id") == relationship.Id).Remove();
        parts[relationshipsPart] = Bytes(relationships);
        if (package.Exists(relationship.Target))
            parts[relationship.Target] = null;
        var types = Read(package, parts, OpcPackage.ContentTypesPart, () => new XDocument(new XElement(ContentTypes + "Types")));
        types.Root!.Elements(ContentTypes + "Override").Where(o => string.Equals((string?)o.Attribute("PartName"), relationship.Target, StringComparison.OrdinalIgnoreCase)).Remove();
        parts[OpcPackage.ContentTypesPart] = Bytes(types);
    }
}
