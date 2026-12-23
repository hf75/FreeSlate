using System.Text;
using System.Xml;

namespace FreeSlate.Opc;

/// <summary>
/// An element of an XML document as signatures need it: with the prefixes, declarations, comments and blanks it is written
/// with, which its canonical form depends on and an <see cref="System.Xml.Linq.XElement"/> does not keep.
/// </summary>
sealed class SignedElement(string prefix, string name, string space, SignedElement? parent)
{
    public readonly string Prefix = prefix, Name = name, Space = space;
    public readonly SignedElement? Parent = parent;

    /// <summary>The attributes without the declarations of namespaces.</summary>
    public readonly List<(string Prefix, string Name, string Space, string Value)> Attributes = [];

    /// <summary>The namespaces declared here; an empty prefix for the default one, an empty namespace where it is taken back.</summary>
    public readonly List<(string Prefix, string Space)> Declarations = [];

    /// <summary>The content in its order: elements, texts (<see cref="string"/>), comments and instructions.</summary>
    public readonly List<object> Content = [];

    public string? this[string attribute]
    {
        get
        {
            foreach (var (_, name, space, value) in Attributes)
            {
                if (name == attribute && space.Length == 0)
                    return value;
            }
            return null;
        }
    }

    public IEnumerable<SignedElement> Elements => Content.OfType<SignedElement>();

    public SignedElement? Child(string name, string? space = null) => Elements.FirstOrDefault(e => e.Name == name && e.Space == (space ?? Space));

    public IEnumerable<SignedElement> Children(string name, string? space = null) => Elements.Where(e => e.Name == name && e.Space == (space ?? Space));

    /// <summary>This element and all in it, in the order of the document.</summary>
    public IEnumerable<SignedElement> All()
    {
        var waiting = new Stack<SignedElement>();
        waiting.Push(this);
        while (waiting.TryPop(out var element))
        {
            yield return element;
            for (var i = element.Content.Count - 1; i >= 0; i--)
            {
                if (element.Content[i] is SignedElement child)
                    waiting.Push(child);
            }
        }
    }

    /// <summary>The text of the element itself, without that of elements in it.</summary>
    public string Text => Content.Count == 1 && Content[0] is string text ? text : string.Concat(Content.OfType<string>());
}

/// <summary>A comment, or an instruction with its target.</summary>
sealed record SignedNote(string? Target, string Text);

/// <summary>An XML document read for a signature: one element, and the comments and instructions before and after it.</summary>
sealed class SignedMarkup
{
    /// <summary>How deep elements may lie in each other, and how many there may be: more is no signature and no part Office signs in this way.</summary>
    const int Deepest = 200, Most = 2_000_000;

    public readonly List<SignedNote> Before = [], After = [];
    public SignedElement Root { get; private set; } = null!;

    /// <summary>Reads a document. A document type, which could name other files or swell, is refused.</summary>
    /// <exception cref="InvalidDataException">The bytes are no XML, or more of it than a signature is.</exception>
    public static SignedMarkup Read(byte[] bytes)
    {
        var made = new SignedMarkup();
        SignedElement? at = null;
        var count = 0;
        var settings = new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null };
        try
        {
            using var reader = XmlReader.Create(new MemoryStream(bytes, false), settings);
            while (reader.Read())
            {
                if (++count > Most)
                    throw new InvalidDataException("The document has too many elements.");
                switch (reader.NodeType)
                {
                    case XmlNodeType.Element:
                        {
                            if (reader.Depth >= Deepest)
                                throw new InvalidDataException("The document's elements lie too deep in each other.");
                            var empty = reader.IsEmptyElement;
                            var element = new SignedElement(reader.Prefix, reader.LocalName, reader.NamespaceURI, at);
                            while (reader.MoveToNextAttribute())
                            {
                                count++;
                                if (reader.NamespaceURI == "http://www.w3.org/2000/xmlns/")
                                    element.Declarations.Add((reader.Prefix.Length == 0 ? "" : reader.LocalName, reader.Value));
                                else
                                    element.Attributes.Add((reader.Prefix, reader.LocalName, reader.NamespaceURI, reader.Value));
                            }
                            if (at == null)
                                made.Root = element;
                            else
                                at.Content.Add(element);
                            if (!empty)
                                at = element;
                            break;
                        }
                    case XmlNodeType.EndElement:
                        at = at!.Parent;
                        break;
                    case XmlNodeType.Text or XmlNodeType.CDATA or XmlNodeType.Whitespace or XmlNodeType.SignificantWhitespace when at != null:
                        at.Content.Add(reader.Value);
                        break;
                    case XmlNodeType.Comment:
                        Note(null);
                        break;
                    case XmlNodeType.ProcessingInstruction:
                        Note(reader.Name);
                        break;

                        void Note(string? target)
                        {
                            var note = new SignedNote(target, reader.Value);
                            if (at != null)
                                at.Content.Add(note);
                            else
                                (made.Root == null ? made.Before : made.After).Add(note);
                        }
                }
            }
        }
        catch (XmlException e)
        {
            throw new InvalidDataException("The document is no well-formed XML.", e);
        }
        return made.Root == null ? throw new InvalidDataException("The document has no element.") : made;
    }
}

/// <summary>
/// The canonical form of XML, the bytes a signature is made of: Canonical XML 1.0 and 1.1 and Exclusive Canonicalization
/// 1.0 (W3C), with and without comments. Attributes and declarations have one order, empty elements two tags, signs that
/// could be written in several ways one, and an element taken out of its document the namespaces it had there: all of
/// them, or in the exclusive form those it uses.
/// </summary>
sealed class CanonicalXml
{
    public const string Inclusive = "http://www.w3.org/TR/2001/REC-xml-c14n-20010315";

    const string XmlSpace = "http://www.w3.org/XML/1998/namespace";

    readonly StringBuilder text = new();
    readonly bool exclusive, comments, later;

    /// <summary>The prefixes the exclusive form treats as the inclusive one does.</summary>
    readonly IReadOnlyList<string> listed;

    /// <summary>What each prefix means at this place of the document, and what it means in what was written so far.</summary>
    readonly Dictionary<string, string> scope = [], written = [];

    CanonicalXml(string method, IReadOnlyList<string>? listed)
    {
        (exclusive, comments) = Method(method) ?? throw new NotSupportedException($"The canonical form '{method}' is not known.");
        later = method.Contains("xml-c14n11", StringComparison.Ordinal);
        this.listed = listed ?? [];
    }

    static (bool Exclusive, bool Comments)? Method(string method) => method switch
    {
        Inclusive or "http://www.w3.org/2006/12/xml-c14n11" => (false, false),
        Inclusive + "#WithComments" or "http://www.w3.org/2006/12/xml-c14n11#WithComments" => (false, true),
        "http://www.w3.org/2001/10/xml-exc-c14n#" => (true, false),
        "http://www.w3.org/2001/10/xml-exc-c14n#WithComments" => (true, true),
        _ => null,
    };

    /// <summary>Whether a method is one of the canonical forms known here.</summary>
    public static bool Knows(string? method) => method != null && Method(method) != null;

    /// <summary>The canonical form of a whole document.</summary>
    public static byte[] Of(SignedMarkup document, string method = Inclusive, IReadOnlyList<string>? listed = null)
    {
        var form = new CanonicalXml(method, listed);
        foreach (var note in document.Before)
        {
            if (form.Note(note))
                form.text.Append('\n');
        }
        form.Element(document.Root, true);
        foreach (var note in document.After)
        {
            var length = form.text.Length;
            form.text.Append('\n');
            if (!form.Note(note))
                form.text.Length = length;
        }
        return Encoding.UTF8.GetBytes(form.text.ToString());
    }

    /// <summary>The canonical form of an element with all in it, taken out of its document.</summary>
    public static byte[] Of(SignedElement element, string method = Inclusive, IReadOnlyList<string>? listed = null)
    {
        var form = new CanonicalXml(method, listed);
        form.Element(element, true);
        return Encoding.UTF8.GetBytes(form.text.ToString());
    }

    void Element(SignedElement element, bool apex)
    {
        // What the element declares, and for the first one what the elements around it did, the nearest first.
        List<(string Prefix, string? Had)> scoped = [], wrote = [];
        List<(string Prefix, string Space)> shown = [];
        if (apex)
        {
            var known = new HashSet<string>(StringComparer.Ordinal);
            for (var at = element; at != null; at = at.Parent)
            {
                foreach (var (prefix, space) in at.Declarations)
                {
                    if (known.Add(prefix))
                        scope[prefix] = space;
                }
            }
            if (!exclusive)
            {
                foreach (var (prefix, space) in scope)
                    Show(prefix, space);
            }
        }
        else
        {
            foreach (var (prefix, space) in element.Declarations)
            {
                scoped.Add((prefix, scope.GetValueOrDefault(prefix)));
                scope[prefix] = space;
                if (!exclusive)
                    Show(prefix, space);
            }
        }
        if (exclusive)
        {
            foreach (var prefix in listed)
            {
                if (scope.TryGetValue(prefix, out var space))
                    Show(prefix, space);
            }
            Show(element.Prefix, element.Space);
            foreach (var (prefix, _, space, _) in element.Attributes)
            {
                if (prefix.Length > 0)
                    Show(prefix, space);
            }
        }

        var tag = element.Prefix.Length == 0 ? element.Name : element.Prefix + ":" + element.Name;
        text.Append('<').Append(tag);
        shown.Sort((a, b) => Compare(a.Prefix, b.Prefix));
        foreach (var (prefix, space) in shown)
        {
            text.Append(prefix.Length == 0 ? " xmlns" : " xmlns:").Append(prefix).Append("=\"");
            Attribute(space);
            text.Append('"');
        }
        var attributes = element.Attributes;
        if (apex && !exclusive)
        {
            // An element taken out of its document keeps what xml:lang, xml:space and xml:base said around it. Version 1.1 leaves
            // xml:id where it was; the addresses of several xml:base, which it joins, are not joined here.
            attributes = [.. attributes];
            for (var at = element.Parent; at != null; at = at.Parent)
            {
                foreach (var attribute in at.Attributes)
                {
                    if (attribute.Space == XmlSpace && !(later && attribute.Name == "id") && !attributes.Exists(a => a.Space == XmlSpace && a.Name == attribute.Name))
                        attributes.Add(attribute);
                }
            }
        }
        if (attributes.Count > 1)
        {
            if (attributes == element.Attributes)
                attributes = [.. attributes];
            attributes.Sort((a, b) => Compare(a.Space, b.Space) is var order and not 0 ? order : Compare(a.Name, b.Name));
        }
        foreach (var (prefix, name, _, value) in attributes)
        {
            text.Append(' ');
            if (prefix.Length > 0)
                text.Append(prefix).Append(':');
            text.Append(name).Append("=\"");
            Attribute(value);
            text.Append('"');
        }
        text.Append('>');
        foreach (var content in element.Content)
        {
            switch (content)
            {
                case SignedElement child:
                    Element(child, false);
                    break;
                case string characters:
                    Characters(characters);
                    break;
                case SignedNote note:
                    Note(note);
                    break;
            }
        }
        text.Append("</").Append(tag).Append('>');

        Back(scope, scoped);
        Back(written, wrote);

        // A declaration is written where what is written around it says something else; no declaration at all says the
        // same as an empty default namespace. The prefix xml needs none.
        void Show(string prefix, string space)
        {
            if (prefix == "xml" || (written.GetValueOrDefault(prefix) ?? "") == space)
                return;
            wrote.Add((prefix, written.GetValueOrDefault(prefix)));
            written[prefix] = space;
            shown.Add((prefix, space));
        }

        static void Back(Dictionary<string, string> spaces, List<(string Prefix, string? Had)> changes)
        {
            for (var i = changes.Count - 1; i >= 0; i--)
            {
                if (changes[i].Had is { } had)
                    spaces[changes[i].Prefix] = had;
                else
                    spaces.Remove(changes[i].Prefix);
            }
        }
    }

    bool Note(SignedNote note)
    {
        if (note.Target != null)
        {
            text.Append("<?").Append(note.Target);
            if (note.Text.Length > 0)
                Break(text.Append(' '), note.Text);
            text.Append("?>");
            return true;
        }
        if (!comments)
            return false;
        Break(text.Append("<!--"), note.Text).Append("-->");
        return true;

        static StringBuilder Break(StringBuilder text, string value) => text.Append(value.Replace("\r", "&#xD;", StringComparison.Ordinal));
    }

    void Characters(string value)
    {
        foreach (var c in value)
        {
            _ = c switch
            {
                '&' => text.Append("&amp;"),
                '<' => text.Append("&lt;"),
                '>' => text.Append("&gt;"),
                '\r' => text.Append("&#xD;"),
                _ => text.Append(c),
            };
        }
    }

    void Attribute(string value)
    {
        foreach (var c in value)
        {
            _ = c switch
            {
                '&' => text.Append("&amp;"),
                '<' => text.Append("&lt;"),
                '"' => text.Append("&quot;"),
                '\t' => text.Append("&#x9;"),
                '\n' => text.Append("&#xA;"),
                '\r' => text.Append("&#xD;"),
                _ => text.Append(c),
            };
        }
    }

    /// <summary>The order of names by their characters' numbers. Characters beyond the first 65,536 come after all others, which their halves alone do not say.</summary>
    static int Compare(string a, string b)
    {
        var length = Math.Min(a.Length, b.Length);
        for (var i = 0; i < length; i++)
        {
            if (a[i] == b[i])
                continue;
            var (first, second) = (char.IsSurrogate(a[i]), char.IsSurrogate(b[i]));
            return first != second ? first ? 1 : -1 : a[i].CompareTo(b[i]);
        }
        return a.Length.CompareTo(b.Length);
    }
}
