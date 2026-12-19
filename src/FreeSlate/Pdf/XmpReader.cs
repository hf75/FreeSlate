using System.Xml.Linq;

namespace FreeSlate;

/// <summary>A node in a local XMP graph. Text and URI nodes carry Value. Children hold
/// structure fields or array items in packet order. Language applies to this node only.
/// Names and qualifiers keep their namespace URIs, regardless of prefix spelling.</summary>
public sealed record PdfXmpNode(string Namespace, string Name, string Kind, string? Value, string? Language,
    IReadOnlyList<PdfXmpNode> Children, IReadOnlyList<PdfXmpNode> Qualifiers)
{
    internal bool Is(string ns, string local) => Namespace == ns && Name == local;
    internal bool Array => Kind is "Bag" or "Seq" or "Alt";
    public PdfXmpNode? Field(string namespaceUri, string name) =>
        Children.FirstOrDefault(x => x.Is(namespaceUri, name));
}

/// <summary>One event from the resource history. ChangedParts is an ordered list of XMP part paths.</summary>
public sealed record PdfXmpEvent(string? Action, PdfMetadataDate? When, string? InstanceID,
    string? SoftwareAgent, string? Parameters, IReadOnlyList<string> ChangedParts);

/// <summary>Root RDF subject and properties for one resource. URI values are never fetched.</summary>
public sealed record PdfXmpPacket(string Subject, IReadOnlyList<PdfXmpNode> Properties, IReadOnlyList<PdfXmpEvent> History)
{
    public PdfXmpNode? Find(string namespaceUri, string name) =>
        Properties.FirstOrDefault(p => p.Is(namespaceUri, name));

    internal IReadOnlyList<PdfMetadataProperty> Scalars()
    {
        var result = new List<PdfMetadataProperty>();
        long left = 8 * 1024 * 1024;
        foreach (var p in Properties)
        {
            void Add(PdfXmpNode node, string? array)
            {
                if (node.Value == null) return;
                if ((left -= p.Name.Length + p.Namespace.Length + node.Value.Length + (node.Language?.Length ?? 0)) < 0)
                    throw new InvalidDataException("XMP scalar projection limit.");
                result.Add(new(p.Namespace, p.Name, node.Value, node.Language, array, node.Kind == "URI"));
            }
            if (p.Array)
                foreach (var child in p.Children) Add(child, p.Kind);
            else Add(p, null);
        }
        return result.AsReadOnly();
    }
}

public sealed partial class PdfDocument
{
    const string XmpBasic = "http://ns.adobe.com/xap/1.0/";
    const string XmpMm = "http://ns.adobe.com/xap/1.0/mm/";
    const string XmpPdf = "http://ns.adobe.com/pdf/1.3/";
    const string XmpEvent = "http://ns.adobe.com/xap/1.0/sType/ResourceEvent#";

    // Read the XMP subset of RDF/XML. A nested description belongs to its
    // enclosing property. Only fields of the root subject enter the flat API.
    sealed partial class XmpReader(PdfDiagnostics? report, CancellationToken token)
    {
        static readonly XNamespace Rdf = RdfMetadata;
        static readonly XName Lang = XNamespace.Xml + "lang";
        static readonly XName ParseType = Rdf + "parseType", UriName = Rdf + "resource";
        static readonly XName About = Rdf + "about", Description = Rdf + "Description";
        static readonly XName Item = Rdf + "li", Value = Rdf + "value";
        int budget = PacketLimit * 2;
        void Check(string code, string message, bool advisory = false) =>
            report?.Add("14.3.2", "Metadata" + code, message, advisory ? "Warning" : "Error");

        PdfXmpNode Node(XName name, string kind, string? value, string? language,
            IReadOnlyList<PdfXmpNode>? children = null, IReadOnlyList<PdfXmpNode>? qualifiers = null)
        {
            token.ThrowIfCancellationRequested();
            budget -= name.NamespaceName.Length + name.LocalName.Length + (value?.Length ?? 0) + (language?.Length ?? 0);
            if (budget < 0) throw new InvalidDataException("XMP property limit.");
            if (language != null && (kind != "Text" || !ValidLanguage(language)))
                Check("Language", "Expected a language tag on a simple text value.");
            return new(name.NamespaceName, name.LocalName, kind, value, language, children ?? [], qualifiers ?? []);
        }

        static bool Mixed(XElement e) => e.Nodes().OfType<XText>().Any(t => !string.IsNullOrWhiteSpace(t.Value));
        static bool PropertyAttribute(XAttribute a) =>
            !a.IsNamespaceDeclaration && a.Name.Namespace != XNamespace.Xml && a.Name.Namespace != Rdf;

        void FieldName(XName name, bool qualifier)
        {
            if (name.Namespace == XNamespace.None || name.Namespace == XNamespace.Xml ||
                name.Namespace == Rdf && !(qualifier && name.LocalName == "type"))
                Check("Name", "A field requires a qualified property name outside the reserved RDF vocabulary.");
        }

        void Unique(IEnumerable<PdfXmpNode> fields)
        {
            var names = new HashSet<(string, string)>();
            foreach (var field in fields)
                if (!names.Add((field.Namespace, field.Name)))
                    Check("Duplicate", "Duplicate property, field or qualifier in one XMP scope.");
        }

        List<PdfXmpNode> Fields(XElement body, bool qualified = false, bool top = false)
        {
            List<PdfXmpNode> fields = [];
            foreach (var a in body.Attributes())
            {
                if (PropertyAttribute(a))
                {
                    FieldName(a.Name, qualified);
                    fields.Add(Node(a.Name, "Text", a.Value, null));
                }
                else if (a.Name.Namespace == Rdf && !(top && a.Name == About) &&
                         a.Name != ParseType && a.Name != UriName)
                    Check("Attribute", "Unsupported RDF syntax in a property list.");
            }
            foreach (var e in body.Elements())
            {
                if (qualified && e.Name == Value) continue;
                FieldName(e.Name, qualified);
                fields.Add(Property(e));
            }
            Unique(fields);
            return fields;
        }

        PdfXmpNode Structure(XName name, XElement source, string? language, XElement body)
        {
            if (Mixed(body)) Check("Structure", "A structure cannot mix text with property elements.");
            if (source != body && source.Attributes().Any(PropertyAttribute))
                Check("Structure", "A nested description cannot share fields with its wrapper.");
            if (body.Element(Value) is { } primary)
            {
                if (body.Elements().First() != primary || body.Elements(Value).Skip(1).Any())
                    Check("Qualifier", "A qualified property requires one leading rdf:value.");
                var main = Property(primary);
                var extra = Fields(body, qualified: true);
                if (main.Qualifiers.Count > 0) extra.InsertRange(0, main.Qualifiers);
                Unique(extra);
                if (language != null && main.Language != null)
                    Check("Qualifier", "A language cannot be specified twice on a qualified value.");
                return Node(name, main.Kind, main.Value, main.Language ?? language, main.Children, extra.AsReadOnly());
            }
            return Node(name, "Struct", null, language, Fields(body).AsReadOnly());
        }

        PdfXmpNode Property(XElement e)
        {
            var name = e.Name;
            string? language = (string?)e.Attribute(Lang);
            string? parse = (string?)e.Attribute(ParseType), resource = (string?)e.Attribute(UriName);
            bool attributes = e.Attributes().Any(PropertyAttribute);
            if (e.Attributes().Any(a => a.Name.Namespace == Rdf && a.Name != UriName && a.Name != ParseType))
                Check("Attribute", "An XMP property contains an unsupported RDF attribute.");
            if (parse != null && parse != "Resource")
                Check("ParseType", "XMP only supports rdf:parseType Resource.");
            if (resource != null)
            {
                if (e.HasElements || Mixed(e) || parse != null)
                    Check("Resource", "An RDF resource cannot also carry embedded content.");
                var qualifiers = attributes ? FieldsFromAttributes(e) : null;
                return Node(name, "URI", resource, language, qualifiers: qualifiers);
            }
            if (parse != null) return Structure(name, e, language, e);
            if (!e.HasElements)
            {
                if (attributes)
                {
                    if (Mixed(e)) Check("Structure", "Compact structure fields cannot accompany a literal.");
                    return Node(name, "Struct", null, language, FieldsFromAttributes(e));
                }
                return Node(name, "Text", e.Value, language);
            }
            if (Mixed(e)) Check("Structure", "A complex value cannot also carry a text literal.");
            var container = e.Elements().First();
            if (container.Name == Description)
            {
                if (e.Elements().Skip(1).Any()) Check("Structure", "Expected a single nested description.");
                return Structure(name, e, language, container);
            }
            if (container.Name.Namespace == Rdf && container.Name.LocalName is "Bag" or "Seq" or "Alt")
            {
                if (attributes || e.Elements().Skip(1).Any() || Mixed(container) ||
                    container.Attributes().Any(a => !a.IsNamespaceDeclaration))
                    Check("Array", "Expected one RDF array with only list items.");
                List<PdfXmpNode> children = [];
                foreach (var child in container.Elements())
                {
                    if (child.Name != Item) Check("Array", "An RDF container requires rdf:li elements.");
                    else children.Add(Property(child));
                }
                var array = Node(name, container.Name.LocalName, null, language, children.AsReadOnly());
                CheckArray(array);
                return array;
            }
            Check("Structure", "A structure requires rdf:Description or rdf:parseType Resource.");
            return Structure(name, e, language, e);
        }

        IReadOnlyList<PdfXmpNode> FieldsFromAttributes(XElement body)
        {
            var fields = new List<PdfXmpNode>();
            foreach (var a in body.Attributes().Where(PropertyAttribute))
            {
                FieldName(a.Name, false);
                fields.Add(Node(a.Name, "Text", a.Value, null));
            }
            return fields.AsReadOnly();
        }

        public PdfXmpPacket Read(ReadOnlyMemory<byte> packet)
        {
            var xml = LoadPacket(packet, token);
            if (report?.Effective == "2.0" && xml.Declaration?.Encoding is { Length: > 0 } declared &&
                !declared.Equals("UTF-8", StringComparison.OrdinalIgnoreCase))
                Check("Encoding", "PDF 2.0 requires UTF-8 encoded XMP.");
            if (!PacketWrapper(xml, false)) Rule("Wrapper", "Expected an XMP scan header and trailer around the document.");
            var root = xml.Root!;
            var graph = root.Name == Rdf + "RDF" ? root : root.Element(Rdf + "RDF");
            List<PdfXmpNode> properties = [];
            string subject = "";
            if (graph == null)
            {
                // Older producers also wrote bare XML. Keep its scalar view
                // available while reporting the missing grammar.
                Check("Rdf", "Expected an XMP RDF graph.");
                properties.AddRange(Fields(root, top: true));
            }
            else
            {
                if (root != graph && (root.Elements().Skip(1).Any() || Mixed(root)) || Mixed(graph) ||
                    graph.Elements().Any(e => e.Name != Description))
                    Check("Rdf", "Expected a single RDF graph of resource descriptions.");
                var all = graph.Elements(Description).ToArray();
                if (all.Length == 0) Check("Rdf", "An XMP graph requires a resource description.");
                subject = all.Any(d => string.IsNullOrEmpty((string?)d.Attribute(About))) ? "" :
                    (string?)all.FirstOrDefault()?.Attribute(About) ?? "";
                foreach (var d in all)
                {
                    if (((string?)d.Attribute(About) ?? "") != subject)
                    {
                        Check("Subject", "Descriptions in one XMP packet must refer to the same subject.");
                        continue;
                    }
                    if (Mixed(d) || d.Attribute(ParseType) != null || d.Attribute(UriName) != null)
                        Check("Rdf", "Malformed XMP root description.");
                    properties.AddRange(Fields(d, top: true));
                }
                Unique(properties);
            }
            var history = Schema(properties);
            return new(subject, properties.AsReadOnly(), history);
        }
    }
}
