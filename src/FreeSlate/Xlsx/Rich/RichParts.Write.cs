using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Drawings;
using FreeSlate.Xlsx.Metadata;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Rich;

sealed partial class RichParts
{
    /// <summary>How many structures and values the file has; those beyond were added.</summary>
    int fileStructures, fileValues;

    void Kept() => (fileStructures, fileValues) = (structures.Count, values.Count);

    /// <summary>Whether values were added to those of the file.</summary>
    public bool Changed => values.Count > fileValues;

    /// <summary>Forgets the values added: the sheets written next ask for those they need.</summary>
    public void Begin()
    {
        for (var i = fileValues; i < values.Count; i++)
            places.Remove(values[i]);
        values.RemoveRange(fileValues, values.Count - fileValues);
        for (var i = fileStructures; i < structures.Count; i++)
            shapes.Remove(structures[i]);
        structures.RemoveRange(fileStructures, structures.Count - fileStructures);
        errors.Clear();
    }

    /// <summary>The place of a value in the list, which gets it with all it leads to where it has it not: those come before it.</summary>
    public int Place(RichValue value)
    {
        if (places.TryGetValue(value, out var at))
            return at;
        foreach (var item in value.Items)
            Lead(item);
        if (shapes.TryAdd(value.Structure, structures.Count))
            structures.Add(value.Structure);
        Add(value);
        return places[value];

        void Lead(object item)
        {
            if (item is RichValue inner)
                Place(inner);
            else if (item is RichArray array)
            {
                foreach (var one in array.Items)
                    Lead(one);
            }
        }
    }

    readonly Dictionary<CellError, RichValue> errors = [];

    /// <summary>The value of a plain error older versions do not know: the file's own where it has one, else one for all the cells that show it.</summary>
    public RichValue Error(CellError error)
    {
        if (errors.TryGetValue(error, out var had))
            return had;
        var type = RichMaker.ErrorTypeOf(error);
        var found = values.Find(v => v.Structure is { Kind: RichKind.Error, Keys.Length: <= 2 } && v["errorType"] is double code && code == type && v["subType"] is null or 0.0);
        return errors[error] = found ?? RichMaker.Error(error);
    }

    // ---------------------------------------------------------------- writing

    /// <summary>The parts with the values added, as parts a save writes in place of the package's own; those the workbook did not have are added to it.</summary>
    public void Write(Dictionary<string, byte[]?> parts)
    {
        if (!Changed)
            return;
        new Writer(this, parts).Write();
    }

    /// <summary>Adds what was added to the values to the parts of the file, each opened when something is put into it.</summary>
    sealed class Writer(RichParts rich, Dictionary<string, byte[]?> parts)
    {
        readonly OpcPackage package = rich.package;
        readonly Dictionary<string, (string Name, XDocument Document)> open = new(StringComparer.Ordinal);
        readonly Dictionary<object, int> placed = new(ReferenceEqualityComparer.Instance);
        readonly Dictionary<(string?, string?), int> styles = [];
        readonly Dictionary<string, int> shapes = new(StringComparer.Ordinal);
        readonly CountedLists lists = new();

        static readonly XNamespace First = Data, Second = Data2;
        static readonly XNamespace Links = "http://schemas.openxmlformats.org/officeDocument/2006/relationships", Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        static readonly XNamespace Local = "http://schemas.microsoft.com/office/spreadsheetml/2022/richvaluerel", Web = "http://schemas.microsoft.com/office/spreadsheetml/2020/richdatawebimage";

        /// <summary>A part's root: that of the workbook's own part of a kind, or of a new one.</summary>
        XElement Root(string kind, string file, string contentType, Func<XElement> empty, string? type = null)
        {
            if (!open.TryGetValue(kind, out var part))
            {
                var name = WorkbookMetadata.Part(package, parts, rich.workbook, kind, "richData/" + file, type ?? Relations + kind, contentType, out var document, empty);
                open[kind] = part = (name, document);
            }
            return part.Document.Root!;
        }

        public void Write()
        {
            var data = Root("rdRichValue", "rdrichvalue.xml", "application/vnd.ms-excel.rdrichvalue+xml", () => new XElement(First + "rvData"));
            var structures = Root("rdRichValueStructure", "rdrichvaluestructure.xml", "application/vnd.ms-excel.rdrichvaluestructure+xml", () => new XElement(First + "rvStructures"));
            if (package.FirstRelationship(rich.workbook, "rdRichValueTypes") is null)
                Root("rdRichValueTypes", "rdRichValueTypes.xml", "application/vnd.ms-excel.rdRichValuetypes+xml", Types);
            for (var i = rich.fileStructures; i < rich.structures.Count; i++)
                lists.Add(structures, new XElement(structures.Name.Namespace + "s", new XAttribute("t", rich.structures[i].Type), rich.structures[i].Keys.Select(k => Key(structures.Name.Namespace, k.Name, k.Type))));
            for (var i = rich.fileValues; i < rich.values.Count; i++)
            {
                var value = rich.values[i];
                var space = data.Name.Namespace;
                var element = new XElement(space + "rv", new XAttribute("s", rich.shapes[value.Structure]));
                if (value.Kind is RichKind.FormattedNumber or RichKind.Annotated)
                    element.Add(Basic(space, value.Basic));
                else if (value.Kind == RichKind.Error && value.Older == CellError.Reference && value.Basic.Error != CellError.Reference)
                    element.Add(Basic(space, CellValue.From(value.Older)));
                for (var k = 0; k < value.Items.Length; k++)
                    element.Add(new XElement(space + "v", Item(value, k)));
                lists.Add(data, element);
            }
            foreach (var (name, document) in open.Values)
                parts[name] = PackageParts.Bytes(document);
            foreach (var (source, links) in relations)
                parts[OpcPackage.RelationshipsPart(source)] = PackageParts.Bytes(links.Document);
            PackageParts.Retype(package, parts, types);
        }

        static XElement Key(XNamespace space, string name, string type) => new(space + "k", new XAttribute("n", XString.Encode(name)), type == "d" ? null : new XAttribute("t", type));

        static XElement Basic(XNamespace space, CellValue value)
        {
            var (type, text) = value.Kind switch
            {
                ValueKind.Text => ("s", XString.Encode(value.Text)),
                ValueKind.Logical => ("b", value.Logical ? "1" : "0"),
                ValueKind.Error => ("e", value.Error.Text()),
                _ => (null, Number(value.Number)),
            };
            return new XElement(space + "fb", type == null ? null : new XAttribute("t", type), Preserve(text), text);
        }

        static XAttribute? Preserve(string text) => text.Length > 0 && (char.IsWhiteSpace(text[0]) || char.IsWhiteSpace(text[^1])) ? new XAttribute(XNamespace.Xml + "space", "preserve") : null;

        static string Number(double number) => number.ToString("R", CultureInfo.InvariantCulture);

        object?[] Item(RichValue value, int key)
        {
            var name = value.Structure.Keys[key].Name;
            if (value.Picture is { } picture)
            {
                if (value.TypeName == RichStructure.LocalImageType && name == RichStructure.LocalImage)
                    return [Number(LocalPicture(picture))];
                if (value.TypeName == RichStructure.WebImageType && name == RichStructure.WebImage)
                    return [Number(WebPicture(picture))];
            }
            return Written(value.Items[key]);
        }

        /// <summary>What an item is written as; what it leads to is put into its own part first.</summary>
        object?[] Written(object item) => item switch
        {
            string text => [Preserve(text), XString.Encode(text)],
            bool logical => [logical ? "1" : "0"],
            CellError error => [error.Text()],
            RichValue inner => [Number(rich.places[inner])],
            RichArray array => [Number(Array(array))],
            PropertyBag bag => [Number(Bag(bag))],
            long whole => [whole.ToString(CultureInfo.InvariantCulture)],
            double number => [Number(number)],
            _ => [""],
        };

        int Array(RichArray array)
        {
            if (placed.TryGetValue(array, out var had))
                return had;
            var items = System.Array.ConvertAll(array.Items, i => (Type: RichMaker.TypeOf(i), Content: Written(i)));
            var root = Root("rdArray", "rdarray.xml", "application/vnd.ms-excel.rdArray+xml", () => new XElement(Second + "arrayData"));
            var space = root.Name.Namespace;
            return placed[array] = lists.Add(root, new XElement(space + "a", new XAttribute("r", array.Rows), new XAttribute("c", array.Columns),
                items.Select(i => new XElement(space + "v", i.Type == "d" ? null : new XAttribute("t", i.Type), i.Content))));
        }

        int Bag(PropertyBag bag)
        {
            if (placed.TryGetValue(bag, out var had))
                return had;
            var items = System.Array.ConvertAll(bag.Items, BagItem);
            var shapesRoot = Root("rdSupportingPropertyBagStructure", "rdsupportingpropertybagstructure.xml", "application/vnd.ms-excel.rdSupportingPropertyBagStructure+xml", () => new XElement(Second + "spbStructures"));
            var key = string.Join("\0", bag.Keys.Select((k, i) => k + "\u0001" + items[i].Type));
            if (!shapes.TryGetValue(key, out var shape))
            {
                var space = shapesRoot.Name.Namespace;
                shapes[key] = shape = lists.Add(shapesRoot, new XElement(space + "s", bag.Keys.Select((k, i) => Key(space, k, items[i].Type))));
            }
            var list = Bags("spbData");
            return placed[bag] = lists.Add(list, new XElement(list.Name.Namespace + "spb", new XAttribute("s", shape), items.Select(i => new XElement(list.Name.Namespace + "v", i.Content))));
        }

        (string Type, object?[] Content) BagItem(object item)
        {
            switch (item)
            {
                case RichStyle style: return ("i", [Number(Style(style))]);
                case object[] many:
                {
                    var items = System.Array.ConvertAll(many, BagItem);
                    var list = Bags("spbArrays");
                    return ("spba", [Number(lists.Add(list, new XElement(list.Name.Namespace + "a", new XAttribute("count", items.Length),
                        items.Select(i => new XElement(list.Name.Namespace + "v", i.Type == "d" ? null : new XAttribute("t", i.Type), i.Content)))))]);
                }
                default: return (RichMaker.TypeOf(item), Written(item));
            }
        }

        /// <summary>One of the two lists of the part with the property bags: the arrays bags name stand before the bags.</summary>
        XElement Bags(string list)
        {
            var root = Root("rdSupportingPropertyBag", "rdsupportingpropertybag.xml", "application/vnd.ms-excel.rdSupportingPropertyBag+xml", () => new XElement(Second + "supportingPropertyBags"));
            if (root.Elements().FirstOrDefault(e => e.Name.LocalName == list) is { } found)
                return found;
            found = new XElement(root.Name.Namespace + list);
            if (list == "spbArrays")
                root.AddFirst(found);
            else if (root.Elements().LastOrDefault(e => e.Name.LocalName == "spbArrays") is { } before)
                before.AddAfterSelf(found);
            else
                root.AddFirst(found);
            return found;
        }

        /// <summary>The number of a rich style with its number formats, which counts the styles from one; it is added where no style says just that.</summary>
        int Style(RichStyle wanted)
        {
            var (format, shown) = (wanted.NumberFormat ?? (wanted.ShownFormat == null ? "General" : null), wanted.ShownFormat);
            if (styles.TryGetValue((format, shown), out var had))
                return had;
            var root = Root("richStyles", "richStyles.xml", "application/vnd.ms-excel.richStyles+xml", () => new XElement(Second + "richStyleSheet", new XAttribute(XNamespace.Xmlns + "x", Main.NamespaceName),
                new XElement(Second + "richProperties", new XElement(Second + "rPr", new XAttribute("n", "NumberFormat"), new XAttribute("t", "s"))), new XElement(Second + "richStyles")));
            var space = root.Name.Namespace;
            XElement List(string name)
            {
                if (root.Element(space + name) is { } found)
                    return found;
                found = new XElement(space + name);
                if (name == "richProperties")
                {
                    if (root.Element(space + "dxfs") is { } formats)
                        formats.AddAfterSelf(found);
                    else
                        root.AddFirst(found);
                }
                else
                    List("richProperties").AddAfterSelf(found);
                return found;
            }
            var properties = List("richProperties");
            var names = properties.Elements(space + "rPr").Select(p => (string?)p.Attribute("n")).ToList();
            var property = names.IndexOf("NumberFormat");
            if (property < 0)
            {
                properties.Add(new XElement(space + "rPr", new XAttribute("n", "NumberFormat"), new XAttribute("t", "s")));
                property = names.Count;
            }
            var look = shown == null ? -1 : Look(root, shown);
            var list = List("richStyles");
            var all = list.Elements(space + "rSty").ToList();
            var at = all.FindIndex(s => Integer(s.Attribute("dxfid"), -1) == look && s.Elements().Count() == (format == null ? 0 : 1)
                && (format == null || s.Elements(space + "rpv").FirstOrDefault() is { } only && Integer(only.Attribute("i"), -1) == property && XString.Decode(only.Value) == format));
            if (at < 0)
            {
                list.Add(new XElement(space + "rSty", look < 0 ? null : new XAttribute("dxfid", look),
                    format == null ? null : new XElement(space + "rpv", new XAttribute("i", property), Preserve(format), XString.Encode(format))));
                at = all.Count;
            }
            return styles[(format, shown)] = at + 1;
        }

        /// <summary>The place of a look with nothing but a number format among those of the rich styles; it is added where there is none.</summary>
        int Look(XElement root, string format)
        {
            var looks = root.Element(root.Name.Namespace + "dxfs");
            if (looks == null)
                root.AddFirst(looks = new XElement(root.Name.Namespace + "dxfs"));
            var all = Named(looks, "dxf").ToList();
            var at = all.FindIndex(d => d.Elements().Count() == 1 && (string?)Named(d, "numFmt").FirstOrDefault()?.Attribute("formatCode") == format);
            if (at >= 0)
                return at;
            return lists.Add(looks, new XElement(Main + "dxf", new XElement(Main + "numFmt", new XAttribute("numFmtId", 164 + all.Count), new XAttribute("formatCode", format))));
        }

        // ---------------------------------------------------------------- pictures

        readonly Dictionary<CellPicture, int> pictures = new(ReferenceEqualityComparer.Instance);

        /// <summary>The parts of the files added: by the array that holds one, and by its bytes.</summary>
        readonly Dictionary<byte[], string> held = new(ReferenceEqualityComparer.Instance), media = new(EqualityComparer<byte[]>.Create((a, b) => a.AsSpan().SequenceEqual(b), Digest));
        readonly List<(string Name, string ContentType)> types = [];
        int mediaNumber = 1;

        static int Digest(byte[] data)
        {
            var made = new HashCode();
            made.AddBytes(data);
            return made.ToHashCode();
        }

        /// <summary>The places of the pictures the file has: by their parts, and those from the web by their addresses, too.</summary>
        readonly Dictionary<string, int> known = Places(rich.pictures, p => p);
        readonly Dictionary<(string Address, string? Part), int> webKnown = Places(rich.webPictures, w => (w.Address ?? "", w.Part));

        static Dictionary<TKey, int> Places<TItem, TKey>(List<TItem> all, Func<TItem, TKey?> key) where TKey : notnull
        {
            var places = new Dictionary<TKey, int>();
            for (var i = 0; i < all.Count; i++)
            {
                if (key(all[i]) is { } found)
                    places.TryAdd(found, i);
            }
            return places;
        }

        /// <summary>The place of a picture the workbook keeps among those cells name.</summary>
        int LocalPicture(CellPicture picture)
        {
            if (pictures.TryGetValue(picture, out var had))
                return had;
            if (picture.Part != null && ReferenceEquals(picture.Package, package) && known.TryGetValue(picture.Part, out var at))
                return pictures[picture] = at;
            var root = Root(LocalPictures, "richValueRel.xml", "application/vnd.ms-excel.richvaluerel+xml",
                () => new XElement(Local + "richValueRels", new XAttribute(XNamespace.Xmlns + "r", Links.NamespaceName)), "http://schemas.microsoft.com/office/2022/10/relationships/richValueRel");
            var part = Media(picture);
            return pictures[picture] = lists.Add(root, new XElement(root.Name.Namespace + "rel",
                part == null ? null : new XAttribute(Links + "id", Relate(open[LocalPictures].Name, Links.NamespaceName + "/image", part, false))), told: false);
        }

        /// <summary>The pictures from the web added, by their addresses and files.</summary>
        readonly Dictionary<(string Address, string? Part), int> webAdded = [];

        /// <summary>The place of a picture from the web among those the workbook knows: one for all with the same address and file.</summary>
        int WebPicture(CellPicture picture)
        {
            if (pictures.TryGetValue(picture, out var had))
                return had;
            var (address, blip) = (picture.Address ?? "", Media(picture));
            if (webKnown.TryGetValue((address, blip), out var place) || webAdded.TryGetValue((address, blip), out place))
                return pictures[picture] = place;
            var root = Root(FromWeb, "rdRichValueWebImage.xml", "application/vnd.ms-excel.rdrichvaluewebimage+xml",
                () => new XElement(Web + "webImagesSrd", new XAttribute(XNamespace.Xmlns + "r", Links.NamespaceName)), "http://schemas.microsoft.com/office/2020/07/relationships/rdRichValueWebImage");
            var (space, part) = (root.Name.Namespace, open[FromWeb].Name);
            return pictures[picture] = webAdded[(address, blip)] = lists.Add(root, new XElement(space + "webImageSrd",
                new XElement(space + "address", new XAttribute(Links + "id", Relate(part, Links.NamespaceName + "/hyperlink", address, true))),
                blip == null ? null : new XElement(space + "blip", new XAttribute(Links + "id", Relate(part, Links.NamespaceName + "/image", blip, false)))), told: false);
        }

        /// <summary>The part that holds a picture's file: the one it came from, else a new one for each file.</summary>
        string? Media(CellPicture picture)
        {
            if (picture.Part != null && ReferenceEquals(picture.Package, package) && package.Exists(picture.Part))
                return picture.Part;
            if (picture.Data is not { } data)
                return null;
            if (held.TryGetValue(data, out var name) || media.TryGetValue(data, out name))
                return held[data] = name;
            var (extension, type) = DrawingMarkup.PictureType(data) ?? (IsSvg(data) ? (".svg", "image/svg+xml") : (".bin", "application/octet-stream"));
            do
                name = $"/xl/media/image{mediaNumber++}{extension}";
            while (package.Exists(name) || parts.ContainsKey(name));
            parts[name] = data;
            types.Add((name, type));
            return held[data] = media[data] = name;
        }

        /// <summary>Whether a file is a picture in SVG: markup with that root.</summary>
        static bool IsSvg(byte[] data) => data.Length > 0 && data[0] is (byte)'<' or 0xEF && data.AsSpan(0, Math.Min(data.Length, 4096)).IndexOf("<svg"u8) >= 0;

        /// <summary>The relationships of the parts pictures are named in, each opened once, with the names taken.</summary>
        readonly Dictionary<string, (XDocument Document, HashSet<string> Ids)> relations = new(StringComparer.Ordinal);

        /// <summary>Gives a part a relationship to another part or to an address, and says its name.</summary>
        string Relate(string source, string type, string target, bool external)
        {
            XNamespace space = "http://schemas.openxmlformats.org/package/2006/relationships";
            if (!relations.TryGetValue(source, out var links))
            {
                var name = OpcPackage.RelationshipsPart(source);
                var bytes = parts.TryGetValue(name, out var changed) ? changed : package.Exists(name) ? package.ReadBytes(name) : null;
                var document = bytes == null ? new XDocument(new XElement(space + "Relationships")) : XDocument.Load(new MemoryStream(bytes, false));
                relations[source] = links = (document, document.Root!.Elements().Select(r => (string?)r.Attribute("Id") ?? "").ToHashSet(StringComparer.Ordinal));
            }
            var number = links.Ids.Count + 1;
            while (!links.Ids.Add("rId" + number.ToString(CultureInfo.InvariantCulture)))
                number++;
            var id = "rId" + number.ToString(CultureInfo.InvariantCulture);
            var folder = source[..(source.LastIndexOf('/') + 1)];
            var to = external ? target : target.StartsWith(folder, StringComparison.OrdinalIgnoreCase) ? target[folder.Length..]
                : target.StartsWith("/xl/", StringComparison.OrdinalIgnoreCase) && folder.Equals("/xl/richData/", StringComparison.OrdinalIgnoreCase) ? "../" + target[4..] : target;
            links.Document.Root!.Add(new XElement(space + "Relationship", new XAttribute("Id", id), new XAttribute("Type", type), new XAttribute("Target", to), external ? new XAttribute("TargetMode", "External") : null));
            return id;
        }

        /// <summary>The part Excel writes beside every workbook with rich values: which keys are not saved and which do not count when values are compared.</summary>
        static XElement Types()
        {
            static XElement Flag(string name) => new(Second + "flag", new XAttribute("name", name), new XAttribute("value", "1"));
            var root = new XElement(Second + "rvTypesInfo", new XElement(Second + "global", new XElement(Second + "keyFlags",
                new XElement(Second + "key", new XAttribute("name", "_Self"), Flag("ExcludeFromFile"), Flag("ExcludeFromCalcComparison")),
                new[] { RichStructure.DisplayString, RichStructure.Flags, RichStructure.Format, "_SubLabel", "_Attribution", RichStructure.Icon, RichStructure.Display, "_CanonicalPropertyNames", "_ClassificationId" }
                    .Select(k => new XElement(Second + "key", new XAttribute("name", k), Flag("ExcludeFromCalcComparison"))))));
            return root;
        }
    }
}
