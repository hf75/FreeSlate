using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Rich;

/// <summary>
/// The rich values of a workbook as its parts under xl/richData keep them ([MS-XLSX] 2.1, 2.6.170 on): the values, one
/// after the other, each of a structure that names its type and keys; what they lead to (arrays, property bags, styles,
/// pictures); and where each stands, for the cells that point to it by number. The parts of a workbook whose rich
/// values nobody changes stay as they are; a value the workbook did not have before is added at the end of each list.
/// </summary>
sealed partial class RichParts
{
    const string Data = "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata", Data2 = "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2";
    const string Relations = "http://schemas.microsoft.com/office/2017/06/relationships/";

    readonly OpcPackage package;
    readonly string workbook;

    readonly List<RichStructure> structures = [];
    readonly List<RichValue> values = [];

    /// <summary>The place of every structure in the list, the first of those that say the same.</summary>
    readonly Dictionary<RichStructure, int> shapes = new(RichStructure.Alike);

    /// <summary>The place of every value in the list, by the value itself.</summary>
    readonly Dictionary<RichValue, int> places = new(ReferenceEqualityComparer.Instance);

    /// <summary>The parts of the pictures cells hold, in the order values name them; null for one the file lacks.</summary>
    readonly List<string?> pictures = [];

    readonly List<WebPicture> webPictures = [];

    /// <summary>A picture from the web as the workbook keeps it: its address, that of more pictures like it, and the part with the picture as it was when it was fetched.</summary>
    sealed record WebPicture(string? Address, string? More, string? Part);

    RichParts(OpcPackage package, string workbook) => (this.package, this.workbook) = (package, workbook);

    /// <summary>The picture the file keeps for an address on the web, named in just these letters (measured); null where it keeps none.</summary>
    public CellPicture? WebPictureAt(string address) =>
        webPictures.Find(w => w.Address == address && w.Part != null && package.Exists(w.Part)) is { } kept ? new CellPicture(package, kept.Part, null) { Address = address } : null;

    /// <summary>The value at a place of the list, null for none.</summary>
    public RichValue? this[int index] => (uint)index < (uint)values.Count ? values[index] : null;

    public static RichParts Read(OpcPackage package, string workbook)
    {
        var parts = new RichParts(package, workbook);
        parts.Read();
        parts.Kept();
        return parts;
    }

    XElement? Root(string kind) => package.FirstRelationship(workbook, kind) is { External: false } part && package.Exists(part.Target) ? package.ReadXml(part.Target).Root : null;

    void Read()
    {
        // All parts a save may add to are read, that none turns out to be damaged only then.
        var (data, kinds) = (Root("rdRichValue"), Root("rdRichValueStructure"));
        var arrays = new Arrays(Root("rdArray"), this);
        var bags = new Bags(this, Root("richStyles"));
        ReadPictures();
        foreach (var structure in kinds == null ? [] : Named(kinds, "s"))
        {
            var made = new RichStructure((string?)structure.Attribute("t") ?? "",
                [.. Named(structure, "k").Select(k => new RichKey(XString.Decode((string?)k.Attribute("n") ?? ""), (string?)k.Attribute("t") ?? "d"))]);
            shapes.TryAdd(made, structures.Count);
            structures.Add(made);
        }
        var found = data == null ? [] : Named(data, "rv").ToList();
        foreach (var element in found)
        {
            // A value leads to values before it (2.6.177): one it names behind it, or none, is #VALUE!.
            var structure = Integer(element.Attribute("s"), -1) is var s && (uint)s < (uint)structures.Count ? structures[s] : Unknown;
            var items = new object[structure.Keys.Length];
            var at = 0;
            CellValue? basic = null;
            foreach (var child in element.Elements())
            {
                if (child.Name.LocalName == "fb")
                    basic = Basic(child);
                else if (child.Name.LocalName == "v" && at < items.Length)
                {
                    items[at] = structure.Keys[at].Type switch
                    {
                        "a" => arrays[Integer(child.Value, -1), values.Count] ?? (object)CellError.Unknown,
                        "spb" => (structure.Keys[at].Name == RichStructure.Format ? bags.Formats(Integer(child.Value, -1)) : bags[Integer(child.Value, -1)]) ?? (object)CellError.Unknown,
                        var type => ItemOf(type, child.Value, values.Count),
                    };
                    at++;
                }
            }
            for (; at < items.Length; at++)
                items[at] = CellError.Value;
            Add(Made(structure, items, basic));
        }
    }

    static readonly RichStructure Unknown = new("", []);

    static IEnumerable<XElement> Named(XElement parent, string name) => parent.Elements().Where(e => e.Name.LocalName == name);

    void Add(RichValue value)
    {
        places.TryAdd(value, values.Count);
        values.Add(value);
    }

    /// <summary>A value as it is read; one deeper than any here is #VALUE!, and so is an array without its values.</summary>
    RichValue Made(RichStructure structure, object[] items, CellValue? basic)
    {
        if (items.Any(i => i is RichValue { Depth: >= RichValue.Deepest } or RichArray { Depth: >= RichValue.Deepest })
            || structure.Kind == RichKind.Array && !(structure.Find("array") is >= 0 and var held && items[held] is RichArray))
            return new RichValue(Unknown, []);
        if (structure.Kind == RichKind.Error)
            basic = CellValue.From(structure.Find("errorType") is >= 0 and var type && items[type] is double code && RichMaker.ErrorOf((int)code) is { } error ? error : CellError.Value);
        return new RichValue(structure, items, basic, PictureOf(structure, items));
    }

    /// <summary>What stands for the value where it is not known (fb): a number where nothing else is said.</summary>
    static CellValue? Basic(XElement element) => (string?)element.Attribute("t") switch
    {
        "s" => CellValue.From(XString.Decode(element.Value)),
        "b" => CellValue.From(Flag(element.Value)),
        "e" => CellValue.From(CellErrors.TryParse(element.Value, out var error) ? error : CellError.Value),
        _ => Number(element.Value) is { } number ? CellValue.From(number) : (CellValue?)null,
    };

    /// <summary>An item from the text the file has for it; a rich value is one of the first <paramref name="before"/>.</summary>
    object ItemOf(string type, string text, int before) => type switch
    {
        "s" => XString.Decode(text),
        "b" => Flag(text),
        "e" => CellErrors.TryParse(text, out var error) ? error : CellError.Value,
        "r" => Integer(text, -1) is var at && (uint)at < (uint)Math.Min(before, values.Count) ? values[at] : (object)CellError.Value,
        _ => Number(text) is { } number ? number : (object)CellError.Value,
    };

    // ---------------------------------------------------------------- arrays

    /// <summary>The arrays values lead to, each read when a value first asks for it: its items are values before that one.</summary>
    sealed class Arrays(XElement? root, RichParts parts)
    {
        readonly List<XElement> elements = root == null ? [] : Named(root, "a").ToList();
        readonly Dictionary<int, (RichArray? Array, int Needs)> read = [];

        /// <summary>An array for the value at a place, null for none and for one with values that do not stand before it.</summary>
        public RichArray? this[int index, int before]
        {
            get
            {
                var (array, needs) = Read(index, 0);
                return needs <= before ? array : null;
            }
        }

        (RichArray? Array, int Needs) Read(int index, int depth)
        {
            if ((uint)index >= (uint)elements.Count || depth > RichValue.Deepest)
                return default;
            if (read.TryGetValue(index, out var had))
                return had;
            // An array that leads back to itself finds nothing there.
            read[index] = default;
            var element = elements[index];
            var (rows, columns) = (Integer(element.Attribute("r"), 0), Integer(element.Attribute("c"), 1));
            var found = Named(element, "v").ToList();
            if (rows < 1 || columns < 1 || rows > Grid.Rows || columns > Grid.Columns || (long)rows * columns != found.Count)
                return default;
            var needs = 0;
            var items = new object[found.Count];
            for (var i = 0; i < items.Length; i++)
            {
                var type = (string?)found[i].Attribute("t") ?? "d";
                if (type == "a")
                {
                    var (inner, more) = Read(Integer(found[i].Value, -1), depth + 1);
                    items[i] = inner ?? (object)CellError.Value;
                    needs = Math.Max(needs, more);
                    continue;
                }
                if (type == "r")
                    needs = Math.Max(needs, Integer(found[i].Value, -1) + 1);
                items[i] = parts.ItemOf(type, found[i].Value, int.MaxValue);
            }
            return read[index] = (new RichArray(rows, columns, items), needs);
        }
    }

    // ---------------------------------------------------------------- property bags and styles

    /// <summary>The property bags values lead to, with the styles bags name for the formats of fields.</summary>
    sealed class Bags(RichParts parts, XElement? stylesheet)
    {
        readonly List<string[][]> structures = parts.Root("rdSupportingPropertyBagStructure") is { } shapes
            ? Named(shapes, "s").Select(s => Named(s, "k").Select(k => new[] { XString.Decode((string?)k.Attribute("n") ?? ""), (string?)k.Attribute("t") ?? "d" }).ToArray()).ToList() : [];

        readonly XElement? root = parts.Root("rdSupportingPropertyBag");
        List<XElement>? bags, arrays;
        List<RichStyle>? styles;
        readonly Dictionary<int, PropertyBag?> read = [];

        public PropertyBag? this[int index] => Read(index, 0);

        PropertyBag? Read(int index, int depth)
        {
            bags ??= Lists("spbData", "spb");
            if ((uint)index >= (uint)bags.Count || depth > RichValue.Deepest)
                return null;
            if (read.TryGetValue(index, out var had))
                return had;
            // A bag that leads back to itself finds nothing there.
            read[index] = null;
            var keys = Integer(bags[index].Attribute("s"), -1) is var s && (uint)s < (uint)structures.Count ? structures[s] : [];
            var found = Named(bags[index], "v").Take(keys.Length).ToList();
            var items = new object[found.Count];
            for (var i = 0; i < items.Length; i++)
                items[i] = Part(keys[i][1], found[i].Value, depth);
            return read[index] = new PropertyBag([.. keys.Take(items.Length).Select(k => k[0])], items);
        }

        List<XElement> Lists(string list, string name) => root?.Elements().FirstOrDefault(e => e.Name.LocalName == list) is { } found ? Named(found, name).ToList() : [];

        object Part(string type, string text, int depth)
        {
            switch (type)
            {
                case "s": return XString.Decode(text);
                case "b": return Flag(text);
                case "i": return (long)Integer(text, 0);
                case "spb": return Read(Integer(text, -1), depth + 1) ?? new PropertyBag([], []);
                case "spba":
                    arrays ??= Lists("spbArrays", "a");
                    var at = Integer(text, -1);
                    if ((uint)at >= (uint)arrays.Count)
                        return System.Array.Empty<object>();
                    return Named(arrays[at], "v").Select(v => (string?)v.Attribute("t") is "spba" ? "" : Part((string?)v.Attribute("t") ?? "d", v.Value, depth + 1)).ToArray();
                default: return Number(text) ?? 0;
            }
        }

        readonly Dictionary<int, PropertyBag?> formats = [];

        /// <summary>A bag that names a rich style for each key: the style in place of its number, which counts the styles from one (measured; Excel refuses a file with 0).</summary>
        public PropertyBag? Formats(int index)
        {
            if (formats.TryGetValue(index, out var had))
                return had;
            styles ??= ReadStyles();
            return formats[index] = this[index] is not { } bag ? null
                : new PropertyBag(bag.Keys, [.. bag.Items.Select(i => i is long at && at >= 1 && at <= styles.Count ? styles[(int)at - 1] : i)]);
        }

        /// <summary>
        /// The rich styles: each names properties by their places in the list of them, and a look among those of the part; the
        /// engine acts on the number formats of both.
        /// </summary>
        List<RichStyle> ReadStyles()
        {
            if (stylesheet is not { } sheet)
                return [];
            var properties = sheet.Elements().FirstOrDefault(e => e.Name.LocalName == "richProperties") is { } list
                ? Named(list, "rPr").Select(p => (string?)p.Attribute("n") ?? "").ToList() : [];
            var formats = sheet.Elements().FirstOrDefault(e => e.Name.LocalName == "dxfs") is { } looks
                ? Named(looks, "dxf").Select(d => (string?)Named(d, "numFmt").FirstOrDefault()?.Attribute("formatCode")).ToList() : [];
            return sheet.Elements().FirstOrDefault(e => e.Name.LocalName == "richStyles") is not { } found ? []
                : Named(found, "rSty").Select(style => new RichStyle(Named(style, "rpv")
                    .Where(v => Integer(v.Attribute("i"), -1) is var at && (uint)at < (uint)properties.Count && properties[at] == "NumberFormat")
                    .Select(v => XString.Decode(v.Value)).FirstOrDefault(),
                    Integer(style.Attribute("dxfid"), -1) is var look && (uint)look < (uint)formats.Count ? formats[look] : null)).ToList();
        }
    }

    // ---------------------------------------------------------------- pictures

    const string LocalPictures = "richValueRel", FromWeb = "rdRichValueWebImage";

    void ReadPictures()
    {
        if (package.FirstRelationship(workbook, LocalPictures) is { External: false } local && package.Exists(local.Target))
        {
            _ = package.Relationships(local.Target);
            foreach (var element in Named(package.ReadXml(local.Target).Root!, "rel"))
                pictures.Add(Target(local.Target, element) is { External: false } target ? target.Target : null);
        }
        if (package.FirstRelationship(workbook, FromWeb) is { External: false } web && package.Exists(web.Target))
        {
            _ = package.Relationships(web.Target);
            foreach (var element in Named(package.ReadXml(web.Target).Root!, "webImageSrd"))
            {
                Relationship? Of(string name) => Named(element, name).FirstOrDefault() is { } child ? Target(web.Target, child) : null;
                webPictures.Add(new WebPicture(Of("address")?.Target, Of("moreImagesAddress")?.Target, Of("blip") is { External: false } blip ? blip.Target : null));
            }
        }

        Relationship? Target(string part, XElement element) =>
            element.Attributes().FirstOrDefault(a => a.Name.LocalName == "id" && a.Name.Namespace != XNamespace.None)?.Value is { } id ? package.Relationship(part, id) : null;
    }

    /// <summary>The picture a value of a structure has, null for a value that is none.</summary>
    CellPicture? PictureOf(RichStructure structure, object[] items)
    {
        object? Of(string key) => structure.Find(key) is >= 0 and var at ? items[at] : null;
        switch (structure.Type)
        {
            case RichStructure.LocalImageType:
            {
                var part = Of(RichStructure.LocalImage) is double at && at >= 0 && at < pictures.Count ? pictures[(int)at] : null;
                return new CellPicture(package, part, null) { Description = Of(RichStructure.Description) as string ?? "" };
            }
            case RichStructure.WebImageType:
            {
                var web = Of(RichStructure.WebImage) is double at && at >= 0 && at < webPictures.Count ? webPictures[(int)at] : null;
                return new CellPicture(package, web?.Part, null)
                {
                    Address = web?.Address ?? "", Description = Of(RichStructure.Description) as string ?? "",
                    Sizing = Of(RichStructure.Sizing) is double sizing and >= 0 and <= 3 ? (PictureSizing)(int)sizing : PictureSizing.Fit,
                    Height = Of(RichStructure.ImageHeight) as double?, Width = Of(RichStructure.ImageWidth) as double?,
                };
            }
            case "_imageurl":
                return new CellPicture(null, null, null) { Address = Of("Address") as string ?? "", Description = Of("Text") as string ?? "" };
            default:
                return null;
        }
    }

    // ---------------------------------------------------------------- helpers

    static int Integer(XAttribute? attribute, int otherwise) => attribute == null ? otherwise : Integer(attribute.Value, otherwise);

    static int Integer(string? text, int otherwise) => int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out var value) ? value : otherwise;

    static double? Number(string text) => double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) && double.IsFinite(number) ? number : null;

    static bool Flag(string text) => text.Trim() is "1" or "true";
}
