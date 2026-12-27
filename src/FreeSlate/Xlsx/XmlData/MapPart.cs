using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx.XmlData;

/// <summary>
/// The part of a workbook its XML maps stand in with their schemas (/xl/xmlMaps.xml, ECMA-376 Part 1, 18.16). All that is known
/// of the maps is read from it, so that it is undone with the package.
/// </summary>
sealed class MapPart(Workbook book)
{
    const string RelationshipType = RangeEditor.RelationshipsNamespace + "/xmlMaps";
    const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    (byte[] Bytes, XElement Root)? read;

    string? Name => book.Package.Relationships(book.PartName).FirstOrDefault(r => r.Is("xmlMaps") && !r.External && book.Package.Exists(r.Target))?.Target;

    XElement? Root
    {
        get
        {
            if (Name is not { } name)
                return null;
            var bytes = book.Package.ReadBytes(name, keep: true);
            if (read is not { } known || !ReferenceEquals(known.Bytes, bytes))
                read = (bytes, book.Package.ReadXml(name).Root!);
            return read.Value.Root;
        }
    }

    static IEnumerable<XElement> Children(XElement? element, string name) => element?.Elements().Where(e => e.Name.LocalName == name && e.Name.NamespaceName != SchemaSet.Xsd) ?? [];

    public static int IdOf(XElement map) => int.TryParse((string?)map.Attribute("ID"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var id) ? id : -1;

    public IEnumerable<XElement> Maps => Children(Root, "Map");

    public XElement? Find(int id) => Maps.FirstOrDefault(m => IdOf(m) == id);

    public string Namespaces => (string?)Root?.Attribute("SelectionNamespaces") ?? "";

    /// <summary>The schemas of a map: the one it names, then those the schemas so far import.</summary>
    public List<XElement> Schemas(XElement map)
    {
        var all = Children(Root, "Schema").Select(s => (Id: (string?)s.Attribute("ID"), Schema: s.Element(XName.Get("schema", SchemaSet.Xsd)))).Where(s => s.Schema != null).ToList();
        var found = all.Where(s => s.Id == (string?)map.Attribute("SchemaID")).Select(s => s.Schema!).Take(1).ToList();
        for (var i = 0; i < found.Count; i++)
        {
            foreach (var import in found[i].Elements(XName.Get("import", SchemaSet.Xsd)))
            {
                var space = (string?)import.Attribute("namespace") ?? "";
                found.AddRange(all.Select(s => s.Schema!).Where(s => ((string?)s.Attribute("targetNamespace") ?? "") == space && !found.Contains(s)));
            }
        }
        return found;
    }

    public SchemaSet SetOf(XElement map) => new(Schemas(map));

    // ---------------------------------------------------------------- changes

    void Change(Action<XElement> change)
    {
        var package = book.Package;
        XDocument document;
        if (Name is { } name)
            document = package.ReadXml(name);
        else
        {
            name = "/xl/xmlMaps.xml";
            if (package.Exists(name))
                name = SheetParts.Free(package, "/xl/xmlMaps", ".xml");
            document = new XDocument(new XElement(XName.Get("MapInfo", Main), new XAttribute("SelectionNamespaces", "")));
            package.Replace(name, PackageParts.Bytes(document));
            // Its content type is the one of all parts that end in .xml, as Excel leaves it.
            SheetParts.Relate(package, book.PartName, name, RelationshipType);
        }
        change(document.Root!);
        package.Replace(name, PackageParts.Bytes(document));
        book.Edited();
        book.Revision++;
    }

    public void Change(int id, Action<XElement> change) => Change(root =>
    {
        if (Children(root, "Map").FirstOrDefault(m => IdOf(m) == id) is not { } map)
            throw new InvalidOperationException("The XML map is not in the workbook any more.");
        change(map);
    });

    /// <summary>Adds a map with its schemas; gives its number.</summary>
    public int Add(IReadOnlyList<XElement> schemas, XName rootElement)
    {
        var id = Maps.Select(IdOf).DefaultIfEmpty(0).Max() + 1;
        var taken = Maps.Select(m => (string?)m.Attribute("Name") ?? "").ToHashSet(StringComparer.OrdinalIgnoreCase);
        var name = book.Culture.Language.XmlMapName(rootElement.LocalName);
        var free = name;
        for (var n = 1; taken.Contains(free); n++)
            free = name + n.ToString(CultureInfo.InvariantCulture);
        Change(root =>
        {
            var main = root.Name.Namespace;
            var ids = Children(root, "Schema").Select(s => (string?)s.Attribute("ID")).ToHashSet();
            var last = Children(root, "Schema").LastOrDefault();
            string? first = null;
            var number = 1;
            foreach (var schema in schemas)
            {
                while (ids.Contains("Schema" + number.ToString(CultureInfo.InvariantCulture)))
                    number++;
                var own = "Schema" + number.ToString(CultureInfo.InvariantCulture);
                ids.Add(own);
                first ??= own;
                var copy = new XElement(schema);
                // Names without a prefix mean what they meant where the schema came from, not the namespace of the part around it.
                if (copy.Attribute("xmlns") == null)
                    copy.Add(new XAttribute("xmlns", ""));
                var element = new XElement(main + "Schema", new XAttribute("ID", own), (string?)schema.Attribute("targetNamespace") is { Length: > 0 } space ? new XAttribute("Namespace", space) : null, copy);
                if (last == null)
                    root.AddFirst(element);
                else
                    last.AddAfterSelf(element);
                last = element;
            }
            root.Add(new XElement(main + "Map", new XAttribute("ID", id), new XAttribute("Name", free), new XAttribute("RootElement", rootElement.LocalName), new XAttribute("SchemaID", first!),
                new XAttribute("ShowImportExportValidationErrors", "false"), new XAttribute("AutoFit", "true"), new XAttribute("Append", "false"), new XAttribute("PreserveSortAFLayout", "true"), new XAttribute("PreserveFormat", "true")));
        });
        // The namespaces of its schemas have a prefix from then on, whether anything is bound or not (measured).
        foreach (var space in schemas.Select(s => (string?)s.Attribute("targetNamespace")).OfType<string>())
            Path([new Step(XName.Get(rootElement.LocalName, space), false)]);
        Path([new Step(rootElement, false)]);
        return id;
    }

    /// <summary>Takes a map away, and the schemas no other map needs.</summary>
    public void Remove(int id)
    {
        var needed = Maps.Where(m => IdOf(m) != id).SelectMany(Schemas).Select(s => (string?)s.Parent!.Attribute("ID")).ToHashSet();
        Change(root =>
        {
            Children(root, "Map").Where(m => IdOf(m) == id).ToList().ForEach(m => m.Remove());
            Children(root, "Schema").Where(s => !needed.Contains((string?)s.Attribute("ID"))).ToList().ForEach(s => s.Remove());
        });
    }

    // ---------------------------------------------------------------- paths

    /// <summary>The namespaces of the prefixes that paths use, by prefix.</summary>
    Dictionary<string, string> Prefixes => Declared(Namespaces);

    /// <summary>Reads declarations as an XML document has them: xmlns:a='urn:a' xmlns:b="urn:b".</summary>
    public static Dictionary<string, string> Declared(string? text)
    {
        var spaces = new Dictionary<string, string>(StringComparer.Ordinal);
        for (var at = 0; text != null && (at = text.IndexOf("xmlns:", at, StringComparison.Ordinal)) >= 0;)
        {
            var equal = text.IndexOf('=', at);
            var open = equal < 0 ? -1 : text.AsSpan(equal).IndexOfAny('\'', '"');
            if (open < 0)
                break;
            open += equal;
            var close = text.IndexOf(text[open], open + 1);
            if (close < 0)
                break;
            spaces[text[(at + 6)..equal].Trim()] = text[(open + 1)..close];
            at = close + 1;
        }
        return spaces;
    }

    /// <summary>A path as its steps; null where it is none that leads from the root to an element or attribute.</summary>
    public List<Step>? Steps(string path, string? namespaces = null)
    {
        var spaces = namespaces == null ? Prefixes : Declared(namespaces);
        if (path.Length < 2 || path[0] != '/')
            return null;
        var steps = new List<Step>();
        foreach (var part in path[1..].Split('/'))
        {
            var attribute = part.StartsWith('@');
            var name = attribute ? part[1..] : part;
            var colon = name.IndexOf(':');
            var space = "";
            if (colon >= 0 && !spaces.TryGetValue(name[..colon], out space) || steps is [.., { IsAttribute: true }])
                return null;
            var local = name[(colon + 1)..];
            if (local.Length == 0 || !System.Xml.XmlReader.IsName(local) || local.Contains(':'))
                return null;
            steps.Add(new Step(XName.Get(local, space ?? ""), attribute));
        }
        return steps;
    }

    /// <summary>The path of steps as the file has it: with the prefixes the part declares, and new ones for namespaces it has none for.</summary>
    public string Path(IReadOnlyList<Step> steps)
    {
        var spaces = Prefixes;
        var added = false;
        string Prefix(string space)
        {
            if (space.Length == 0)
                return "";
            foreach (var (known, value) in spaces)
            {
                if (value == space)
                    return known + ":";
            }
            var number = 1;
            while (spaces.ContainsKey("ns" + number.ToString(CultureInfo.InvariantCulture)))
                number++;
            var prefix = "ns" + number.ToString(CultureInfo.InvariantCulture);
            spaces[prefix] = space;
            added = true;
            return prefix + ":";
        }
        var path = string.Concat(steps.Select(s => "/" + (s.IsAttribute ? "@" : "") + Prefix(s.Name.NamespaceName) + s.Name.LocalName));
        if (added)
            Change(root => root.SetAttributeValue("SelectionNamespaces", string.Join(' ', spaces.Select(s => $"xmlns:{s.Key}='{s.Value}'"))));
        return path;
    }
}

/// <summary>A step of a path from the root of a document to what is bound: an element, or at the end an attribute.</summary>
readonly record struct Step(XName Name, bool IsAttribute);
