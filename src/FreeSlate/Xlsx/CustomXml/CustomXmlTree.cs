using System.Globalization;
using System.Text;
using System.Xml;

namespace FreeSlate.Xlsx.CustomXml;

/// <summary>
/// The XML of a part as macros work at it: nodes that can be changed one by one, found with XPath, and written the way Excel says them (measured).
/// Text and CDATA side by side are one text, the line ends within are line feeds and are written as carriage return and line feed, blanks between
/// elements stay, and an element's namespace is written where nothing around it has said it.
/// </summary>
sealed class CustomXmlTree
{
    /// <summary>How deep elements may lie in each other. Whoever writes XML by hand or by a program stays far below; a file made to do harm does not.</summary>
    public const int MaxDepth = 256;

    const string Declarations = "http://www.w3.org/2000/xmlns/", Reserved = "http://www.w3.org/XML/1998/namespace";

    /// <summary>The prefixes the tree gives the namespaces it has, in their order (ns0, ns1 …), and those a program added.</summary>
    readonly List<(string Prefix, string Uri)> own = [], added = [];

    public CustomXmlTree() => Document = new XmlDocument { PreserveWhitespace = true, XmlResolver = null };

    /// <exception cref="FormatException">The text is no XML, names a document type, or is nested too deeply.</exception>
    public CustomXmlTree(string text) : this() => Fill(text);

    public XmlDocument Document { get; }

    public XmlElement? Root => Document.DocumentElement;

    /// <summary>Whether something was changed that the part does not say yet.</summary>
    public bool Changed { get; set; }

    /// <summary>All prefixes in their order: the tree's own, xml, and those added.</summary>
    public IEnumerable<(string Prefix, string Uri)> Prefixes => [.. own, ("xml", Reserved), .. added];

    /// <summary>The namespaces the XML has, in the order it names them.</summary>
    public IEnumerable<string> Namespaces => own.Select(p => p.Uri);

    /// <summary>What a program found wrong in the XML.</summary>
    public List<XmlError> Errors { get; } = [];

    /// <summary>Where the schemas of namespaces are, for those a program said it of.</summary>
    public Dictionary<string, string> Schemas { get; } = [];

    public bool IsOwn(string prefix) => prefix == "xml" || own.Exists(p => p.Prefix == prefix);

    /// <summary>Has a prefix stand for a namespace, whatever it stood for before.</summary>
    public void Add(string prefix, string uri)
    {
        var at = added.FindIndex(p => p.Prefix == prefix);
        if (at >= 0)
            added[at] = (prefix, uri);
        else
            added.Add((prefix, uri));
    }

    /// <summary>The prefix of a namespace: the first that stands for it; "" where none does.</summary>
    public string PrefixOf(string uri) => Prefixes.FirstOrDefault(p => p.Uri == uri).Prefix ?? "";

    /// <summary>The prefix the tree itself has for a namespace, which gets one now where it has none.</summary>
    public string Own(string uri)
    {
        if (uri.Length == 0)
            return "";
        var at = own.FindIndex(p => p.Uri == uri);
        if (at < 0)
        {
            at = own.Count;
            own.Add(($"ns{at.ToString(CultureInfo.InvariantCulture)}", uri));
        }
        return own[at].Prefix;
    }

    /// <summary>Line ends as the tree keeps them.</summary>
    public static string Lines(string text) => text.Contains('\r') ? text.Replace("\r\n", "\n").Replace('\r', '\n') : text;

    /// <summary>Gives a tree without content what a text says.</summary>
    /// <exception cref="FormatException">The text is no XML; the tree is empty then.</exception>
    public void Fill(string text)
    {
        try
        {
            using var reader = XmlReader.Create(new StringReader(text), Settings(ConformanceLevel.Document));
            Read(reader, Document, 0);
        }
        catch (XmlException e)
        {
            Document.RemoveAll();
            throw new FormatException(e.Message, e);
        }
        catch (FormatException)
        {
            Document.RemoveAll();
            throw;
        }
        Remember(Document);
    }

    static XmlReaderSettings Settings(ConformanceLevel level) => new() { ConformanceLevel = level, DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, IgnoreWhitespace = false };

    /// <summary>One element with all it holds, not part of the tree yet; null for a text that is anything else.</summary>
    public XmlElement? Subtree(string text, int depth)
    {
        var holder = Document.CreateElement("holder");
        try
        {
            using var reader = XmlReader.Create(new StringReader(text), Settings(ConformanceLevel.Document));
            Read(reader, holder, depth);
        }
        catch (Exception e) when (e is XmlException or FormatException)
        {
            return null;
        }
        if (holder.ChildNodes.OfType<XmlNode>().Where(n => n is not XmlText).ToList() is not [XmlElement element])
            return null;
        holder.RemoveChild(element);
        return element;
    }

    void Read(XmlReader reader, XmlNode into, int depth)
    {
        var at = into;
        while (reader.Read())
        {
            switch (reader.NodeType)
            {
                case XmlNodeType.Element:
                    if (reader.Depth + depth > MaxDepth)
                        throw new FormatException("The elements of the XML lie too deeply in each other.");
                    var element = Document.CreateElement(reader.Prefix, reader.LocalName, reader.NamespaceURI);
                    var empty = reader.IsEmptyElement;
                    while (reader.MoveToNextAttribute())
                    {
                        var attribute = Document.CreateAttribute(reader.Prefix, reader.LocalName, reader.NamespaceURI);
                        attribute.Value = Lines(reader.Value);
                        element.Attributes.Append(attribute);
                    }
                    at.AppendChild(element);
                    if (!empty)
                    {
                        element.IsEmpty = false;
                        at = element;
                    }
                    break;
                case XmlNodeType.EndElement:
                    at = at.ParentNode!;
                    break;
                case XmlNodeType.Text or XmlNodeType.Whitespace or XmlNodeType.SignificantWhitespace when at != into || into is XmlElement:
                    Text(at, Document.CreateTextNode(Lines(reader.Value)), null);
                    break;
                case XmlNodeType.CDATA:
                    Text(at, Document.CreateCDataSection(Lines(reader.Value)), null);
                    break;
                case XmlNodeType.Comment:
                    at.AppendChild(Document.CreateComment(Lines(reader.Value)));
                    break;
                case XmlNodeType.ProcessingInstruction:
                    at.AppendChild(Document.CreateProcessingInstruction(reader.Name, Lines(reader.Value)));
                    break;
                case XmlNodeType.XmlDeclaration when into is XmlDocument:
                    at.AppendChild(Document.CreateXmlDeclaration("1.0", reader.GetAttribute("encoding") is { } said && said.Equals("utf-16", StringComparison.OrdinalIgnoreCase) ? said : null, reader.GetAttribute("standalone")));
                    break;
            }
        }
    }

    /// <summary>Puts text or CDATA among the nodes of an element: beside other text it becomes one with that.</summary>
    /// <param name="before">The node it comes before; null for the end.</param>
    /// <returns>The node the text is in now.</returns>
    public XmlNode Text(XmlNode parent, XmlCharacterData text, XmlNode? before)
    {
        var (left, right) = (before == null ? parent.LastChild : before.PreviousSibling, before);
        if (left is XmlText or XmlCDataSection || right is XmlText or XmlCDataSection)
        {
            var joined = Document.CreateTextNode((left is XmlText or XmlCDataSection ? left.Value : "") + text.Value + (right is XmlText or XmlCDataSection ? right.Value : ""));
            parent.InsertBefore(joined, right);
            if (left is XmlText or XmlCDataSection)
                parent.RemoveChild(left);
            if (right is XmlText or XmlCDataSection)
                parent.RemoveChild(right);
            return joined;
        }
        return parent.InsertBefore(text, before)!;
    }

    /// <summary>Has the text on both sides of a place where a node was be one.</summary>
    public void Join(XmlNode parent, XmlNode? left, XmlNode? right)
    {
        if (left is XmlText or XmlCDataSection && right is XmlText or XmlCDataSection)
        {
            parent.InsertBefore(Document.CreateTextNode(left.Value + right.Value), left);
            parent.RemoveChild(left);
            parent.RemoveChild(right);
        }
    }

    /// <summary>Gives the namespaces a node and all within name their prefixes, in their order.</summary>
    public void Remember(XmlNode node)
    {
        foreach (var each in All(node))
        {
            if (each is not XmlElement element)
                continue;
            // What an element declares comes in the order it is written, its own namespace where it declares none.
            foreach (XmlAttribute attribute in element.Attributes)
            {
                if (attribute.NamespaceURI == Declarations && attribute.Value is not (Declarations or Reserved))
                    Own(attribute.Value);
            }
            Own(element.NamespaceURI);
            foreach (XmlAttribute attribute in element.Attributes)
            {
                if (attribute.NamespaceURI is not (Declarations or Reserved))
                    Own(attribute.NamespaceURI);
            }
        }
    }

    /// <summary>A node and all within, in the order of the XML.</summary>
    static IEnumerable<XmlNode> All(XmlNode node)
    {
        for (var at = node; ;)
        {
            yield return at;
            if (at.FirstChild is { } child)
            {
                at = child;
                continue;
            }
            while (at != node && at!.NextSibling == null)
                at = at.ParentNode;
            if (at == node)
                yield break;
            at = at!.NextSibling!;
        }
    }

    /// <summary>The attributes of a node, without those that declare namespaces.</summary>
    public static List<XmlNode> Attributes(XmlNode node) => node.Attributes?.Cast<XmlAttribute>().Where(a => a.NamespaceURI != Declarations).ToList<XmlNode>() ?? [];

    /// <summary>The nodes right within one, without the declaration at the beginning of the XML.</summary>
    public static List<XmlNode> Children(XmlNode node) => node is XmlElement or XmlDocument ? node.ChildNodes.Cast<XmlNode>().Where(n => n is not XmlDeclaration).ToList() : [];

    /// <summary>How deep a node lies: 0 for the document.</summary>
    public static int Depth(XmlNode node)
    {
        var depth = 0;
        for (var at = node; at is not (null or XmlDocument); at = at is XmlAttribute attribute ? attribute.OwnerElement : at.ParentNode)
            depth++;
        return depth;
    }

    /// <summary>The nodes an XPath finds from a node on.</summary>
    /// <exception cref="System.Xml.XPath.XPathException">The path is none, names a prefix nobody knows, or gives no nodes.</exception>
    public List<XmlNode> Select(XmlNode from, string path)
    {
        var names = new XmlNamespaceManager(Document.NameTable);
        foreach (var (prefix, uri) in Prefixes)
        {
            if (prefix != "xml")
                names.AddNamespace(prefix, uri);
        }
        return from.SelectNodes(path, names)!.Cast<XmlNode>().Where(n => n is not XmlDeclaration).ToList();
    }

    /// <summary>An XPath that finds the node: /ns0:list[1]/ns0:item[3]/@name.</summary>
    public string PathOf(XmlNode node)
    {
        if (node is XmlDocument)
            return "/";
        var steps = new List<string>();
        for (var at = node; at is not (null or XmlDocument); at = at is XmlAttribute held ? held.OwnerElement : at.ParentNode)
            steps.Add(at switch
            {
                XmlAttribute => "@" + Named(at),
                XmlElement => Named(at) + Place(at, other => other is XmlElement && other.LocalName == at.LocalName && other.NamespaceURI == at.NamespaceURI),
                XmlCDataSection => "child::node()" + Place(at, other => other is not XmlDeclaration),
                XmlComment => "comment()" + Place(at, other => other is XmlComment),
                XmlProcessingInstruction => $"processing-instruction('{at.Name}')" + Place(at, other => other is XmlProcessingInstruction && other.Name == at.Name),
                _ => "text()" + Place(at, other => other is XmlText or XmlCDataSection),
            });
        steps.Reverse();
        return "/" + string.Join('/', steps);
    }

    string Named(XmlNode node) => Own(node.NamespaceURI) is { Length: > 0 } prefix ? $"{prefix}:{node.LocalName}" : node.LocalName;

    static string Place(XmlNode node, Predicate<XmlNode> isAlike)
    {
        var place = 1;
        for (var other = node.PreviousSibling; other != null; other = other.PreviousSibling)
        {
            if (isAlike(other))
                place++;
        }
        return $"[{place.ToString(CultureInfo.InvariantCulture)}]";
    }

    /// <summary>All the text within a node, one behind the other.</summary>
    public static string TextOf(XmlNode node)
    {
        if (node is not (XmlElement or XmlDocument))
            return node.Value ?? "";
        var text = new StringBuilder();
        foreach (var each in All(node))
        {
            if (each is XmlText or XmlCDataSection)
                text.Append(each.Value);
        }
        return text.ToString();
    }

    public override string ToString() => Write(Document);

    /// <summary>A node with all within as XML.</summary>
    public static string Write(XmlNode node)
    {
        var to = new StringBuilder();
        if (node is XmlDocument document)
        {
            foreach (XmlNode child in document.ChildNodes)
                Write(to, child, []);
        }
        else
            Write(to, node, []);
        return to.ToString();
    }

    /// <param name="known">The namespaces said around the node, by their prefixes.</param>
    static void Write(StringBuilder to, XmlNode node, Dictionary<string, string> known)
    {
        switch (node)
        {
            case XmlDeclaration declaration:
                // Of the encodings only that of the text itself stays (measured with utf-8 and utf-16).
                to.Append("<?xml version=\"1.0\"").Append(declaration.Encoding is { Length: > 0 } encoding ? $" encoding=\"{encoding}\"" : "").Append(declaration.Standalone is { Length: > 0 } alone ? $" standalone=\"{alone}\"" : "").Append("?>");
                break;
            case XmlAttribute attribute:
                Attribute(to, attribute);
                break;
            case XmlCDataSection:
                to.Append("<![CDATA[").Append(node.Value!.Replace("]]>", "]]]]><![CDATA[>").Replace("\n", "\r\n")).Append("]]>");
                break;
            case XmlCharacterData and not XmlComment:
                Escape(to, node.Value!, quoted: false);
                break;
            case XmlComment:
                to.Append("<!--").Append(node.Value!.Replace("\n", "\r\n")).Append("-->");
                break;
            case XmlProcessingInstruction:
                to.Append("<?").Append(node.Name).Append(node.Value is { Length: > 0 } said ? " " + said.Replace("\n", "\r\n") : "").Append("?>");
                break;
            case XmlElement element:
                to.Append('<').Append(element.Name);
                var says = element.Attributes.Cast<XmlAttribute>().Where(a => a.NamespaceURI == Declarations).ToDictionary(a => a.Prefix.Length == 0 ? "" : a.LocalName, a => a.Value);
                var within = known;
                if (says.Count > 0)
                {
                    within = new Dictionary<string, string>(known);
                    foreach (var (prefix, uri) in says)
                        within[prefix] = uri;
                }
                Declare(element);
                foreach (XmlAttribute attribute in element.Attributes)
                {
                    if (attribute.NamespaceURI != Declarations && attribute.Prefix.Length > 0)
                        Declare(attribute);
                    to.Append(' ');
                    Attribute(to, attribute);
                }
                if (element.FirstChild == null && element.IsEmpty)
                {
                    to.Append("/>");
                    break;
                }
                to.Append('>');
                for (var child = element.FirstChild; child != null; child = child.NextSibling)
                    Write(to, child, within);
                to.Append("</").Append(element.Name).Append('>');
                break;

                void Declare(XmlNode named)
                {
                    if (named.Prefix == "xml" || within.GetValueOrDefault(named.Prefix, "") == named.NamespaceURI)
                        return;
                    if (ReferenceEquals(within, known))
                        within = new Dictionary<string, string>(known);
                    within[named.Prefix] = named.NamespaceURI;
                    to.Append(named.Prefix.Length == 0 ? " xmlns=\"" : $" xmlns:{named.Prefix}=\"");
                    Escape(to, named.NamespaceURI, quoted: true);
                    to.Append('"');
                }
        }
    }

    static void Attribute(StringBuilder to, XmlAttribute attribute)
    {
        to.Append(attribute.Name).Append("=\"");
        Escape(to, attribute.Value, quoted: true);
        to.Append('"');
    }

    static void Escape(StringBuilder to, string text, bool quoted)
    {
        foreach (var c in text)
        {
            _ = c switch
            {
                '&' => to.Append("&amp;"),
                '<' => to.Append("&lt;"),
                '>' => to.Append("&gt;"),
                '"' when quoted => to.Append("&quot;"),
                '\n' => to.Append(quoted ? "&#xA;" : "\r\n"),
                _ => to.Append(c),
            };
        }
    }
}

/// <summary>Something wrong in a part, as a program noted it.</summary>
sealed class XmlError(XmlNode node, string name, string text, bool isCleared)
{
    public XmlNode Node => node;
    public string Name => name;
    public string Text => text;

    /// <summary>Whether it goes once the node is changed.</summary>
    public bool IsCleared => isCleared;
}
