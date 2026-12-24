using System.Collections;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx;

/// <summary>
/// The XML of their own that programs keep in a workbook (Excel's CustomXMLParts): documents nobody sees in the workbook, each with a number it is
/// known by. What Excel itself keeps the same way (its queries, the windows of Power Pivot) is not among them.
/// </summary>
public sealed class CustomXmlParts : IReadOnlyList<CustomXmlPart>
{
    internal const string RelationshipType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml",
        PropertiesType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps",
        PropertiesContent = "application/vnd.openxmlformats-officedocument.customXmlProperties+xml";

    readonly Workbook book;

    /// <summary>The parts met so far by the names of their parts in the file: each stays the same object as long as the workbook has it.</summary>
    readonly Dictionary<string, CustomXmlPart> known = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>Parts without XML: Excel gives a macro such a part, which has nothing to save yet.</summary>
    readonly List<CustomXmlPart> empty = [];

    (object? Changes, CustomXmlPart[] Parts) found = (null, []);

    internal CustomXmlParts(Workbook book) => this.book = book;

    internal Workbook Workbook => book;

    CustomXmlPart[] All
    {
        get
        {
            var package = book.Package;
            if (found.Changes is not { } changes || !ReferenceEquals(changes, package.Changes))
            {
                var parts = new List<CustomXmlPart>();
                foreach (var relationship in package.Relationships(book.PartName))
                {
                    if (!relationship.Is("customXml") || relationship.External || !package.Exists(relationship.Target) || parts.Exists(p => p.IsIn(relationship.Target)))
                        continue;
                    var bytes = package.ReadBytes(relationship.Target, keep: true);
                    if (Queries.Mashup.Is(bytes))
                        continue;
                    var said = CustomXmlPart.PropertiesOf(package, relationship.Target);
                    var id = said == null ? null : ((string?)said.Root?.Attribute(CustomXmlPart.Ds + "itemID"))?.ToUpperInvariant();
                    if (!known.TryGetValue(relationship.Target, out var part) || id != null && part.Id != id)
                        known[relationship.Target] = part = new CustomXmlPart(this, relationship.Target, id is { Length: 38 } ? id : CustomXmlPart.NewId());
                    if (!part.Namespace.StartsWith("http://gemini/pivotcustomization/", StringComparison.Ordinal))
                        parts.Add(part);
                }
                found = (package.Changes, [.. parts]);
            }
            return empty.Count == 0 ? found.Parts : [.. found.Parts, .. empty];
        }
    }

    public int Count => All.Length;

    public CustomXmlPart this[int index] => All[index];

    public IEnumerator<CustomXmlPart> GetEnumerator() => ((IEnumerable<CustomXmlPart>)All).GetEnumerator();

    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();

    /// <summary>The part of a number, which is a GUID in braces; null where the workbook has none.</summary>
    public CustomXmlPart? Find(string id) => Array.Find(All, p => string.Equals(p.Id, id, StringComparison.OrdinalIgnoreCase));

    /// <summary>The parts whose first element is in a namespace; "" for those in none.</summary>
    public IReadOnlyList<CustomXmlPart> FindByNamespace(string uri) => Array.FindAll(All, p => p.Namespace == uri);

    /// <summary>Adds a part.</summary>
    /// <param name="xml">Its XML: one element with all that is in it.</param>
    /// <param name="schemas">The namespaces of the schemas it follows, for whoever reads it; none are needed.</param>
    /// <exception cref="FormatException">The text is no XML, or names a document type.</exception>
    public CustomXmlPart Add(string xml, params string[] schemas)
    {
        ArgumentNullException.ThrowIfNull(xml);
        ArgumentNullException.ThrowIfNull(schemas);
        var tree = new CustomXml.CustomXmlTree(xml);
        return Write(new CustomXmlPart(this, null, CustomXmlPart.NewId()), tree, schemas.Length > 0 ? schemas : null);
    }

    /// <summary>Adds a part.</summary>
    public CustomXmlPart Add(XDocument document, params string[] schemas)
    {
        ArgumentNullException.ThrowIfNull(document);
        return Add(document.ToString(SaveOptions.DisableFormatting), schemas);
    }

    /// <summary>Adds a part that has no XML yet: it is kept in the file once it has.</summary>
    internal CustomXmlPart AddEmpty(string? id = null)
    {
        var part = new CustomXmlPart(this, null, id ?? CustomXmlPart.NewId());
        empty.Add(part);
        book.Revision++;
        return part;
    }

    internal bool Has(CustomXmlPart part) => Array.IndexOf(All, part) >= 0;

    /// <summary>Gives a part that has none in the file yet one there.</summary>
    internal CustomXmlPart Write(CustomXmlPart part, CustomXml.CustomXmlTree tree, IReadOnlyCollection<string>? schemas)
    {
        var package = book.Package;
        var name = SheetParts.Free(package, "/customXml/item", ".xml");
        var properties = SheetParts.Free(package, "/customXml/itemProps", ".xml");
        empty.Remove(part);
        part.Take(name, tree);
        package.Replace(name, part.Bytes(tree));
        // The part is one of XML, which its extension says in most files; the part beside it says its number.
        if (!package.HasContentType(name))
            SheetParts.SetType(package, name, "application/xml");
        SheetParts.Relate(package, book.PartName, name, RelationshipType);
        SheetParts.Add(package, name, properties, part.Properties(schemas ?? [.. tree.Namespaces]), PropertiesType, PropertiesContent);
        known[name] = part;
        book.Revision++;
        return part;
    }

    internal void Delete(CustomXmlPart part, string? name)
    {
        if (name == null)
            empty.Remove(part);
        else if (book.Package.Relationships(book.PartName).FirstOrDefault(r => r.Is("customXml") && !r.External && string.Equals(r.Target, name, StringComparison.OrdinalIgnoreCase)) is { } relationship)
        {
            SheetParts.Remove(book.Package, book.PartName, relationship);
            known.Remove(name);
        }
        book.Revision++;
    }

    /// <summary>Writes what macros changed node by node into the parts.</summary>
    internal void Settle()
    {
        foreach (var part in known.Values)
            part.Settle();
    }

    /// <summary>Forgets what macros changed node by node and no part has yet: the workbook goes back to a state before.</summary>
    internal void Forget()
    {
        foreach (var part in known.Values)
            part.Forget();
    }
}

/// <summary>XML of its own that a program keeps in a workbook.</summary>
public sealed class CustomXmlPart
{
    internal static readonly XNamespace Ds = "http://schemas.openxmlformats.org/officeDocument/2006/customXml";

    readonly CustomXmlParts parts;

    /// <summary>The part's name in the file; null for one that has no XML yet.</summary>
    string? name;

    /// <summary>What the part says, read from these bytes.</summary>
    CustomXml.CustomXmlTree? tree;
    byte[]? read;

    internal CustomXmlPart(CustomXmlParts parts, string? name, string id)
    {
        this.parts = parts;
        this.name = name;
        Id = id;
    }

    internal static string NewId() => Guid.NewGuid().ToString("B").ToUpperInvariant();

    /// <summary>The number the part is known by, a GUID in braces: it stays when the workbook is saved and opened again.</summary>
    public string Id { get; }

    /// <summary>Whether the workbook has the part: false once it was deleted.</summary>
    public bool Exists => parts.Has(this);

    internal bool IsIn(string part) => string.Equals(name, part, StringComparison.OrdinalIgnoreCase);

    /// <summary>The namespace of the first element; "" for none.</summary>
    public string Namespace => Tree.Root?.NamespaceURI ?? "";

    /// <summary>The XML as a text; "" for a part a macro added without any.</summary>
    /// <exception cref="FormatException">The new text is no XML, or names a document type.</exception>
    public string Xml
    {
        get => Tree.ToString();
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            Replace(new CustomXml.CustomXmlTree(value));
        }
    }

    /// <summary>The XML as a document: a copy, which is set again to change the part.</summary>
    /// <exception cref="FormatException">The new document names a document type.</exception>
    public XDocument Document
    {
        get
        {
            var text = Xml;
            return text.Length == 0 ? new XDocument() : XDocument.Parse(text, LoadOptions.PreserveWhitespace);
        }
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            Xml = value.ToString(SaveOptions.DisableFormatting);
        }
    }

    /// <summary>The namespaces of the schemas the part follows, as the file says them.</summary>
    /// <exception cref="InvalidOperationException">The part has no XML yet, or was deleted.</exception>
    public IReadOnlyList<string> Schemas
    {
        get => name == null || PropertiesOf(Package, name) is not { } said ? [] : [.. said.Descendants(Ds + "schemaRef").Select(r => (string?)r.Attribute(Ds + "uri")).OfType<string>()];
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            Check();
            if (Package.FirstRelationship(name!, "customXmlProps") is { External: false } beside && Package.Exists(beside.Target))
                Package.Replace(beside.Target, Properties(value));
            else
                SheetParts.Add(Package, name!, SheetParts.Free(Package, "/customXml/itemProps", ".xml"), Properties(value), CustomXmlParts.PropertiesType, CustomXmlParts.PropertiesContent);
            parts.Workbook.Revision++;
        }
    }

    /// <summary>Takes the part out of the workbook.</summary>
    public void Delete()
    {
        if (!Exists)
            throw new InvalidOperationException("The part is not in the workbook any more.");
        _ = Tree;
        parts.Delete(this, name);
        name = null;
    }

    OpcPackage Package => parts.Workbook.Package;

    void Check()
    {
        if (name == null || !Exists)
            throw new InvalidOperationException("The part is not in the workbook any more, or has no XML yet.");
    }

    /// <summary>What a file says beside a part: its number and the schemas it follows; null where it says nothing that can be read.</summary>
    internal static XDocument? PropertiesOf(OpcPackage package, string name)
    {
        if (package.FirstRelationship(name, "customXmlProps") is not { External: false } beside || !package.Exists(beside.Target))
            return null;
        try
        {
            return package.ReadXml(beside.Target);
        }
        catch (Exception e) when (e is XmlException or InvalidDataException)
        {
            return null;
        }
    }

    internal byte[] Properties(IEnumerable<string> schemas) => PackageParts.Bytes(new XDocument(new XElement(Ds + "datastoreItem", new XAttribute(XNamespace.Xmlns + "ds", Ds.NamespaceName), new XAttribute(Ds + "itemID", Id),
        new XElement(Ds + "schemaRefs", schemas.Select(s => new XElement(Ds + "schemaRef", new XAttribute(Ds + "uri", s)))))));

    /// <summary>What the part says, node by node. A part whose XML is damaged says nothing.</summary>
    internal CustomXml.CustomXmlTree Tree
    {
        get
        {
            if (tree is { Changed: true } || name == null || !Package.Exists(name))
                return tree ??= new CustomXml.CustomXmlTree();
            var bytes = Package.ReadBytes(name, keep: true);
            if (tree != null && ReferenceEquals(bytes, read))
                return tree;
            read = bytes;
            try
            {
                using var reader = new StreamReader(new MemoryStream(bytes), Encoding.UTF8, detectEncodingFromByteOrderMarks: true);
                return tree = new CustomXml.CustomXmlTree(reader.ReadToEnd());
            }
            catch (FormatException)
            {
                return tree = new CustomXml.CustomXmlTree();
            }
        }
    }

    /// <summary>Gives the part, which has nothing in the file yet, its place there.</summary>
    internal void Take(string part, CustomXml.CustomXmlTree says) => (name, tree) = (part, says);

    /// <summary>What the part says as its bytes, which are what was read of it from now on.</summary>
    internal byte[] Bytes(CustomXml.CustomXmlTree says)
    {
        says.Changed = false;
        return read = Encoding.UTF8.GetBytes(says.ToString());
    }

    /// <summary>Gives the part other XML.</summary>
    internal void Replace(CustomXml.CustomXmlTree says)
    {
        if (!Exists)
            throw new InvalidOperationException("The part is not in the workbook any more.");
        if (name == null)
        {
            parts.Write(this, says, null);
            return;
        }
        tree = says;
        Package.Replace(name, Bytes(says));
        parts.Workbook.Revision++;
    }

    /// <summary>Notes that a node of the tree was changed: the part in the file follows when somebody asks for it.</summary>
    internal void Touch()
    {
        if (tree == null || name == null)
            return;
        tree.Changed = true;
        parts.Workbook.Revision++;
    }

    internal void Settle()
    {
        if (tree is { Changed: true } && name != null && Package.Exists(name))
            Package.Replace(name, Bytes(tree));
    }

    internal void Forget()
    {
        if (tree is { Changed: true })
            tree = null;
    }
}
