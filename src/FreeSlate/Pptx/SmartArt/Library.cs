using System.IO.Compression;
using System.Text;
using System.Xml.Linq;

namespace FreeSlate.Pptx.SmartArt;

/// <summary>
/// Built-in Word/PowerPoint SmartArt definitions loaded lazily from the embedded pack Resources/smartArtDefs.bin:
/// all 159 layout definitions (dgm:layoutDef), 38 theme color definitions (dgm:colorsDef) and 14 QuickStyles
/// (dgm:styleDef) as Office writes them into DOCX/PPTX packages (see Resources/NOTICE.md).
/// </summary>
public static class Library
{
    /// <summary>One embedded SmartArt part definition: short name, Office uniqueId, category and raw UTF-8 XML.</summary>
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

    /// <summary>Short names of all 159 built-in Word SmartArt layouts.</summary>
    public static IReadOnlyList<string> LayoutNames => pack.Value.LayoutNames;

    /// <summary>Short names of all 38 built-in Word SmartArt color definitions.</summary>
    public static IReadOnlyList<string> ColorNames => pack.Value.ColorNames;

    /// <summary>Short names of all 14 built-in Word SmartArt QuickStyles.</summary>
    public static IReadOnlyList<string> StyleNames => pack.Value.StyleNames;

    /// <summary>Finds a layout definition by short name (e.g. "process1", "vList2") or full uniqueId (case-insensitive).</summary>
    public static Definition? Layout(string name) => Lookup(pack.Value.Layouts, name);

    /// <summary>Finds a color definition by short name (e.g. "accent1_2", "colorful2") or full uniqueId (case-insensitive).</summary>
    public static Definition? Colors(string name) => Lookup(pack.Value.Colors, name);

    /// <summary>Finds a QuickStyle definition by short name (e.g. "simple1", "3d1") or full uniqueId (case-insensitive).</summary>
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
