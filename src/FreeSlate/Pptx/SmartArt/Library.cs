using System.IO.Compression;
using System.Text;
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
    /// <summary>One definition: its short name, its uniqueId, its category (of a layout) and its raw UTF-8 XML.</summary>
    public sealed record Definition(string Name, string UniqueId, string Category, byte[] Xml)
    {
        /// <summary>Parses a fresh <see cref="XElement"/> copy of the XML definition.</summary>
        public XElement Parse() => XElement.Parse(Encoding.UTF8.GetString(Xml).TrimStart('\uFEFF'));
    }

    sealed class Pack(
        Dictionary<string, Definition> layouts,
        Dictionary<string, Definition> colors,
        Dictionary<string, Definition> styles,
        IReadOnlyList<string> layoutNames,
        IReadOnlyList<string> colorNames,
        IReadOnlyList<string> styleNames)
    {
        public Dictionary<string, Definition> Layouts { get; } = layouts;
        public Dictionary<string, Definition> Colors { get; } = colors;
        public Dictionary<string, Definition> Styles { get; } = styles;
        public IReadOnlyList<string> LayoutNames { get; } = layoutNames;
        public IReadOnlyList<string> ColorNames { get; } = colorNames;
        public IReadOnlyList<string> StyleNames { get; } = styleNames;
    }

    static readonly Lazy<Pack> pack = new(Load);

    /// <summary>Short names of all 159 layouts.</summary>
    public static IReadOnlyList<string> LayoutNames => pack.Value.LayoutNames;

    /// <summary>Short names of all 38 color schemes.</summary>
    public static IReadOnlyList<string> ColorNames => pack.Value.ColorNames;

    /// <summary>Short names of all 14 QuickStyles.</summary>
    public static IReadOnlyList<string> StyleNames => pack.Value.StyleNames;

    /// <summary>Finds a layout by its short name (e.g. "process1", "vList2") or a uniqueId that ends with it, Office's or ours (case-insensitive).</summary>
    public static Definition? Layout(string name) => Lookup(pack.Value.Layouts, name);

    /// <summary>Finds a color scheme by its short name (e.g. "accent1_2", "colorful2") or a uniqueId that ends with it (case-insensitive).</summary>
    public static Definition? Colors(string name) => Lookup(pack.Value.Colors, name);

    /// <summary>Finds a QuickStyle by its short name (e.g. "simple1", "3d1") or a uniqueId that ends with it (case-insensitive).</summary>
    public static Definition? Style(string name) => Lookup(pack.Value.Styles, name);

    static Definition? Lookup(Dictionary<string, Definition> map, string name)
    {
        if (string.IsNullOrWhiteSpace(name))
            return null;
        if (map.TryGetValue(name, out var found))
            return found;
        var slash = name.LastIndexOf('/');
        return slash >= 0 && map.TryGetValue(name[(slash + 1)..], out found) ? found : null;
    }

    static Pack Load()
    {
        var layouts = new Dictionary<string, Definition>(StringComparer.OrdinalIgnoreCase);
        var colors = new Dictionary<string, Definition>(StringComparer.OrdinalIgnoreCase);
        var styles = new Dictionary<string, Definition>(StringComparer.OrdinalIgnoreCase);
        var layoutNames = new List<string>();
        var colorNames = new List<string>();
        var styleNames = new List<string>();

        using var stream = typeof(Library).Assembly.GetManifestResourceStream("smartArtDefs.bin");
        if (stream == null)
            return new Pack(layouts, colors, styles, layoutNames, colorNames, styleNames);

        using var header = new BinaryReader(stream, Encoding.UTF8, leaveOpen: true);
        var magic = header.ReadBytes(4);
        if (magic.Length != 4 || magic[0] != 'F' || magic[1] != 'S' || magic[2] != 'S' || magic[3] != 'A')
            return new Pack(layouts, colors, styles, layoutNames, colorNames, styleNames);
        var version = header.ReadUInt16();
        if (version != 1)
            return new Pack(layouts, colors, styles, layoutNames, colorNames, styleNames);
        _ = header.ReadUInt32(); // uncompressed length

        using var deflate = new DeflateStream(stream, CompressionMode.Decompress, leaveOpen: false);
        using var reader = new BinaryReader(deflate, Encoding.UTF8, leaveOpen: false);
        var layoutCount = reader.ReadUInt16();
        var colorCount = reader.ReadUInt16();
        var styleCount = reader.ReadUInt16();

        static void ReadGroup(BinaryReader r, int count, Dictionary<string, Definition> dict, List<string> names)
        {
            for (var i = 0; i < count; i++)
            {
                var shortLen = r.ReadByte();
                var uidLen = r.ReadByte();
                var catLen = r.ReadByte();
                var shortName = Encoding.UTF8.GetString(r.ReadBytes(shortLen));
                var uid = Encoding.UTF8.GetString(r.ReadBytes(uidLen));
                var cat = Encoding.UTF8.GetString(r.ReadBytes(catLen));
                var xmlLen = r.ReadInt32();
                var xml = r.ReadBytes(xmlLen);
                var def = new Definition(shortName, uid, cat, xml);
                dict[shortName] = def;
                names.Add(shortName);
            }
        }

        ReadGroup(reader, layoutCount, layouts, layoutNames);
        ReadGroup(reader, colorCount, colors, colorNames);
        ReadGroup(reader, styleCount, styles, styleNames);
        return new Pack(layouts, colors, styles, layoutNames, colorNames, styleNames);
    }
}
