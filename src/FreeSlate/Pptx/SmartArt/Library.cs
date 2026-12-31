using System.IO.Compression;
using System.Text;
using System.Xml;
using System.Xml.Linq;

namespace FreeSlate.Pptx.SmartArt;

/// <summary>
/// The SmartArt definitions for diagrams made with FreeSlate, loaded lazily from the embedded pack
/// Resources/smartArtDefs.bin: 159 layouts (dgm:layoutDef), 38 color schemes (dgm:colorsDef) and 14 QuickStyles
/// (dgm:styleDef). They are our own, made by tools/SmartArtForma. Each has the short name of Office's definition of the
/// same meaning, so that an id of Office's finds it too. Diagrams read from a file bring their own definitions.
/// </summary>
public static class Library
{
    /// <summary>One definition: its short name, its uniqueId, the id Office's definition of the same meaning has, its category and its raw UTF-8 XML.</summary>
    public sealed record Definition(string Name, string UniqueId, string OfficeId, string Category, byte[] Xml)
    {
        /// <summary>Parses a fresh <see cref="XElement"/> copy of the XML definition.</summary>
        public XElement Parse() => XElement.Parse(Encoding.UTF8.GetString(Xml).TrimStart('\uFEFF'));

        /// <summary>What it is called in a language (de-DE); in English where it has no name in that one.</summary>
        public string Title(string language) => Said("title", language);

        /// <summary>What it is good for; of colors and QuickStyles their English name.</summary>
        public string Description(string language) => Said("desc", language) is { Length: > 0 } said ? said : Said("title", "en");

        /// <summary>Reads the names at the beginning of the definition, not all of it.</summary>
        string Said(string name, string language)
        {
            string? english = null, first = null;
            using var reader = XmlReader.Create(new MemoryStream(Xml));
            while (reader.Read() && reader is not { NodeType: XmlNodeType.Element, LocalName: "catLst" or "layoutNode" or "styleLbl" })
            {
                if (reader.NodeType != XmlNodeType.Element || reader.LocalName != name)
                    continue;
                var (said, of) = (reader.GetAttribute("val") ?? "", reader.GetAttribute("lang") ?? "");
                if (of.Length >= 2 && language.StartsWith(of[..2], StringComparison.OrdinalIgnoreCase))
                    return said;
                first ??= said;
                if (of.StartsWith("en", StringComparison.OrdinalIgnoreCase))
                    english = said;
            }
            return english ?? first ?? "";
        }
    }

    /// <summary>The definitions of one kind by their short names, and these in the order of Office's list.</summary>
    sealed record Shelf(Dictionary<string, Definition> ByName, IReadOnlyList<string> Names);

    static readonly Lazy<Shelf[]> shelves = new(Load);

    /// <summary>Short names of all 159 layouts, in the order Office's list has them.</summary>
    public static IReadOnlyList<string> LayoutNames => shelves.Value[0].Names;

    /// <summary>Short names of all 38 color schemes, in the order Office's list has them.</summary>
    public static IReadOnlyList<string> ColorNames => shelves.Value[1].Names;

    /// <summary>Short names of all 14 QuickStyles, in the order Office's list has them.</summary>
    public static IReadOnlyList<string> StyleNames => shelves.Value[2].Names;

    /// <summary>Finds a layout by its short name (e.g. "process1", "vList2") or a uniqueId that ends with it, Office's or ours (case-insensitive).</summary>
    public static Definition? Layout(string name) => Lookup(shelves.Value[0], name);

    /// <summary>Finds a color scheme by its short name (e.g. "accent1_2", "colorful2") or a uniqueId that ends with it (case-insensitive).</summary>
    public static Definition? Colors(string name) => Lookup(shelves.Value[1], name);

    /// <summary>Finds a QuickStyle by its short name (e.g. "simple1", "3d1") or a uniqueId that ends with it (case-insensitive).</summary>
    public static Definition? Style(string name) => Lookup(shelves.Value[2], name);

    static Definition? Lookup(Shelf shelf, string name)
    {
        if (string.IsNullOrWhiteSpace(name))
            return null;
        if (shelf.ByName.TryGetValue(name, out var found))
            return found;
        var slash = name.LastIndexOf('/');
        return slash >= 0 && shelf.ByName.TryGetValue(name[(slash + 1)..], out found) ? found : null;
    }

    static Shelf[] Load()
    {
        Shelf[] none = [new([], []), new([], []), new([], [])];
        using var stream = typeof(Library).Assembly.GetManifestResourceStream("smartArtDefs.bin");
        if (stream == null)
            return none;
        using var header = new BinaryReader(stream, Encoding.UTF8, leaveOpen: true);
        if (!header.ReadBytes(4).AsSpan().SequenceEqual("FSSA"u8) || header.ReadUInt16() != 2)
            return none;
        _ = header.ReadUInt32(); // uncompressed length
        using var reader = new BinaryReader(new DeflateStream(stream, CompressionMode.Decompress));
        int[] counts = [reader.ReadUInt16(), reader.ReadUInt16(), reader.ReadUInt16()];
        return [.. counts.Select(count => Read(reader, count))];
    }

    static Shelf Read(BinaryReader reader, int count)
    {
        var shelf = new Dictionary<string, Definition>(StringComparer.OrdinalIgnoreCase);
        var names = new List<string>();
        for (var i = 0; i < count; i++)
        {
            var lengths = reader.ReadBytes(4);
            var fields = lengths.Select(length => Encoding.UTF8.GetString(reader.ReadBytes(length))).ToArray();
            shelf[fields[0]] = new Definition(fields[0], fields[1], fields[2], fields[3], reader.ReadBytes(reader.ReadInt32()));
            names.Add(fields[0]);
        }
        return new Shelf(shelf, names);
    }
}
