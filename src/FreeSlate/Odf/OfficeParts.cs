using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using FreeSlate.Metafiles;
using FreeSlate.Opc;

namespace FreeSlate.Odf;

/// <summary>Puts an Office Open XML package together in memory: its parts, their content types and relationships.</summary>
sealed class OfficeParts
{
    const string Relations = "http://schemas.openxmlformats.org/package/2006/relationships";
    public const string RelationType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";

    readonly Dictionary<string, (string Type, Func<byte[]> Bytes)> parts = new(StringComparer.OrdinalIgnoreCase);
    readonly List<string> order = [];
    readonly Dictionary<string, List<(string Id, string Type, string Target, bool External)>> relations = new(StringComparer.OrdinalIgnoreCase);
    readonly Dictionary<string, string> media = new(StringComparer.Ordinal);
    readonly string folder;
    int pictures;

    /// <param name="folder">The folder of the document's own parts: "/ppt" or "/word".</param>
    public OfficeParts(string folder) => this.folder = folder;

    public bool Has(string name) => parts.ContainsKey(name);

    public void Add(string name, string type, byte[] bytes) => Put(name, type, () => bytes);

    /// <summary>Adds a part of XML, which may still be changed until the package is made.</summary>
    public void Add(string name, string type, XElement root) => Put(name, type, () => Bytes(root));

    void Put(string name, string type, Func<byte[]> bytes)
    {
        if (!parts.ContainsKey(name))
            order.Add(name);
        parts[name] = (type, bytes);
    }

    static byte[] Bytes(XElement root)
    {
        using var buffer = new MemoryStream();
        using (var writer = XmlWriter.Create(buffer, new XmlWriterSettings { Encoding = new UTF8Encoding(false), Indent = false, CheckCharacters = false, NewLineHandling = NewLineHandling.Entitize }))
        {
            writer.WriteStartDocument(standalone: true);
            root.WriteTo(writer);
        }
        return buffer.ToArray();
    }

    /// <summary>Relates a part (or the package, "/") to another one or to an address outside; the same relation is made once.</summary>
    /// <returns>The relationship's id.</returns>
    public string Relate(string from, string type, string target, bool external = false)
    {
        if (!relations.TryGetValue(from, out var list))
            relations[from] = list = [];
        var full = type.Contains(':', StringComparison.Ordinal) ? type : RelationType + type;
        foreach (var known in list)
        {
            if (known.Type == full && known.Target == target && known.External == external)
                return known.Id;
        }
        var id = "rId" + (list.Count + 1).ToString(CultureInfo.InvariantCulture);
        list.Add((id, full, target, external));
        return id;
    }

    /// <summary>What a part names by its relationships.</summary>
    public IReadOnlyList<(string Id, string Type, string Target, bool External)> Related(string from) => relations.TryGetValue(from, out var list) ? list : [];

    /// <summary>The names of the parts, in the order they were added.</summary>
    public IReadOnlyList<string> Names => order;

    /// <summary>The content type and the bytes of a part that was added.</summary>
    public (string Type, byte[] Bytes) Part(string name) => (parts[name].Type, parts[name].Bytes());

    /// <summary>Adds a picture (the same bytes once) and relates the part to it.</summary>
    /// <returns>The relationship's id; null where the bytes are no picture Office shows.</returns>
    public string? Picture(string from, byte[] bytes)
    {
        var key = Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(bytes));
        if (!media.TryGetValue(key, out var name))
        {
            var (ending, type) = Kind(bytes);
            if (ending == null)
                return null;
            name = $"{folder}/media/image{(++pictures).ToString(CultureInfo.InvariantCulture)}.{ending}";
            Add(name, type, bytes);
            media[key] = name;
        }
        return Relate(from, "image", name);
    }

    /// <summary>Adds a file of another kind to the media (a sound, a film, a font), once for the same bytes; its part's name.</summary>
    public string Media(byte[] bytes, string start, string ending, string type)
    {
        var key = ending + Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(bytes));
        if (!media.TryGetValue(key, out var name))
        {
            name = $"{folder}/media/{start}{(media.Count + 1).ToString(CultureInfo.InvariantCulture)}.{ending}";
            Add(name, type, bytes);
            media[key] = name;
        }
        return name;
    }

    /// <summary>Adds a document that lies within this one, named as Office names them and numbered: "Microsoft_Excel_Worksheet.xlsx", "…1.xlsx".</summary>
    public string Embedded(byte[] bytes, string name, string type)
    {
        var dot = name.LastIndexOf('.');
        for (var number = 0; ; number++)
        {
            var part = $"{folder}/embeddings/{name[..dot]}{(number == 0 ? "" : number.ToString(CultureInfo.InvariantCulture))}{name[dot..]}";
            if (Has(part))
                continue;
            Add(part, type, bytes);
            return part;
        }
    }

    /// <summary>What kind of picture bytes hold, by how they begin.</summary>
    public static (string? Ending, string Type) Kind(ReadOnlySpan<byte> bytes)
    {
        if (bytes is [0x89, (byte)'P', (byte)'N', (byte)'G', ..])
            return ("png", "image/png");
        if (bytes is [0xFF, 0xD8, 0xFF, ..])
            return ("jpeg", "image/jpeg");
        if (bytes.StartsWith("GIF8"u8))
            return ("gif", "image/gif");
        if (bytes is [(byte)'B', (byte)'M', ..])
            return ("bmp", "image/bmp");
        if (bytes is [(byte)'I', (byte)'I', 0xBC, 1, ..])
            return ("wdp", "image/vnd.ms-photo");
        if (bytes is [(byte)'I', (byte)'I', 42, 0, ..] or [(byte)'M', (byte)'M', 0, 42, ..])
            return ("tiff", "image/tiff");
        if (bytes is [0xD7, 0xCD, 0xC6, 0x9A, ..] or [1, 0, 9, 0, ..] or [2, 0, 9, 0, ..])
            return ("wmf", "image/x-wmf");
        if (bytes.Length > 44 && bytes is [1, 0, 0, 0, ..] && bytes[40..].StartsWith(" EMF"u8))
            return ("emf", "image/x-emf");
        if (bytes.Length > 12 && bytes.StartsWith("RIFF"u8) && bytes[8..].StartsWith("WEBP"u8))
            return ("webp", "image/webp");
        var head = Encoding.UTF8.GetString(bytes[..Math.Min(bytes.Length, 4096)]).TrimStart('\uFEFF', ' ', '\r', '\n', '\t');
        if (head.StartsWith('<') && (head.Contains("<svg", StringComparison.Ordinal) || head.Contains(":svg", StringComparison.Ordinal)))
            return ("svg", "image/svg+xml");
        return (null, "");
    }

    /// <summary>A part's address as another part's relationships write it.</summary>
    static string Address(string from, string target)
    {
        if (from == "/")
            return target.TrimStart('/');
        var (at, to) = (from.Split('/')[..^1], target.Split('/'));
        var same = 0;
        while (same < at.Length && same < to.Length - 1 && string.Equals(at[same], to[same], StringComparison.OrdinalIgnoreCase))
            same++;
        return string.Concat(Enumerable.Repeat("../", at.Length - same)) + string.Join('/', to[same..]);
    }

    /// <summary>The package's bytes.</summary>
    public byte[] ToArray()
    {
        XNamespace types = "http://schemas.openxmlformats.org/package/2006/content-types", related = Relations;
        var content = new XElement(types + "Types",
            new XElement(types + "Default", new XAttribute("Extension", "rels"), new XAttribute("ContentType", "application/vnd.openxmlformats-package.relationships+xml")),
            new XElement(types + "Default", new XAttribute("Extension", "xml"), new XAttribute("ContentType", "application/xml")));
        var known = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var name in order)
        {
            var (type, ending) = (parts[name].Type, Path.GetExtension(name).TrimStart('.'));
            if (ending is not ("xml" or "") && known.TryAdd(ending, type))
                content.Add(new XElement(types + "Default", new XAttribute("Extension", ending), new XAttribute("ContentType", type)));
            else if (ending is "xml" or "" || known[ending] != type)
                content.Add(new XElement(types + "Override", new XAttribute("PartName", name), new XAttribute("ContentType", type)));
        }
        // The defaults stand before the overrides.
        content.ReplaceNodes(content.Elements().OrderBy(e => e.Name.LocalName == "Default" ? 0 : 1).ToList());
        using var buffer = new MemoryStream();
        using (var zip = new ZipArchive(buffer, ZipArchiveMode.Create, leaveOpen: true))
        {
            void Write(string name, byte[] bytes)
            {
                var entry = zip.CreateEntry(name.TrimStart('/'), CompressionLevel.NoCompression);
                entry.LastWriteTime = new DateTimeOffset(1980, 1, 1, 0, 0, 0, TimeSpan.Zero);
                using var stream = entry.Open();
                stream.Write(bytes);
            }
            Write("[Content_Types].xml", Bytes(content));
            foreach (var (from, list) in relations)
            {
                Write(OpcPackage.RelationshipsPart(from), Bytes(new XElement(related + "Relationships", list.Select(r => new XElement(related + "Relationship",
                    new XAttribute("Id", r.Id), new XAttribute("Type", r.Type), new XAttribute("Target", r.External ? r.Target : Address(from, r.Target)),
                    r.External ? new XAttribute("TargetMode", "External") : null)))));
            }
            foreach (var name in order)
                Write(name, parts[name].Bytes());
        }
        return buffer.ToArray();
    }
}
