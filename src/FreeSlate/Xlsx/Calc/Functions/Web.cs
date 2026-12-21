using System.Text;
using System.Xml;
using System.Xml.XPath;

namespace FreeSlate.Xlsx.Calc;

// Addresses and links: ENCODEURL, the value of HYPERLINK and FILTERXML. Measured from Excel 16 in German
// (tests/corpus/xlsx/questions/text/16-web.txt and 20-web-regex-more.txt). WEBSERVICE asks the network and is the host's.
static partial class Functions
{
    static void RegisterWeb()
    {
        // ENCODEURL(text): the text's UTF-8 bytes, all but letters and digits of ASCII and "-", "_", "." written as
        // %XX with capital hex digits (measured: "~" too, a blank is %20). A result of more than 32,766 characters is
        // #VALUE! (measured: 32,766 are given, 32,767 are not), and so is a half of a pair without its other half,
        // which has no UTF-8.
        Set("ENCODEURL", static (ref Args a) =>
        {
            var text = a.Text(0);
            var result = new StringBuilder(text.Length);
            Span<byte> bytes = stackalloc byte[4];
            for (var i = 0; i < text.Length; i++)
            {
                var c = text[i];
                if (char.IsAsciiLetterOrDigit(c) || c is '-' or '_' or '.')
                {
                    result.Append(c);
                    continue;
                }
                int point = c;
                if (char.IsSurrogate(c))
                {
                    if (!char.IsHighSurrogate(c) || i + 1 >= text.Length || !char.IsLowSurrogate(text[i + 1]))
                        return Value.BadValue;
                    point = char.ConvertToUtf32(c, text[++i]);
                }
                var count = new Rune(point).EncodeToUtf8(bytes);
                for (var k = 0; k < count; k++)
                    result.Append('%').Append("0123456789ABCDEF"[bytes[k] >> 4]).Append("0123456789ABCDEF"[bytes[k] & 15]);
                if (result.Length > LongestEncoded)
                    return Value.BadValue;
            }
            return result.Length > LongestEncoded ? Value.BadValue : result.ToString();
        });
        // HYPERLINK(link_location, friendly_name): the value the cell shows; the link itself is the host's to follow.
        // Measured: the friendly name as it is, a number staying a number, an error the error, an empty cell or one
        // left empty between commas 0; without it the link as a text. A link of more than 255 characters is #VALUE!,
        // whatever the friendly name is. Given several links, each shows the friendly name's first value
        // (HYPERLINK({"a","b"}, {1,2}) is 1 twice), while one link shows all of them (HYPERLINK("x", {1,2}) is 1 and 2):
        // the class of friendly_name (w) gives the function the array itself.
        Set("HYPERLINK", static (ref Args a) =>
        {
            if (a[0].IsError)
                return a[0];
            var link = a.Text(0);
            if (a.Failed)
                return a.Failure;
            if (link.Length > LongestLink)
                return Value.BadValue;
            if (a.Absent(1))
                return link;
            var name = a[1];
            return name.Kind is Kind.Empty or Kind.Missing ? Value.Zero : name;
        }, FunctionFlags.TakesErrors);
        Set("FILTERXML", static (ref Args a) => FilteredXml(ref a));
    }

    /// <summary>The longest text ENCODEURL gives.</summary>
    const int LongestEncoded = 32766;

    /// <summary>The longest link HYPERLINK takes (measured: 255 characters are taken, 256 are #VALUE!).</summary>
    const int LongestLink = 255;

    /// <summary>
    /// FILTERXML(xml, xpath): the values of the nodes an XPath 1.0 expression selects in a document, one or a column
    /// of them in document order. Measured: the value of an element is the text directly within it, its own
    /// elements' left out ("&lt;a&gt;t&lt;b&gt;x&lt;/b&gt;u&lt;/a&gt;" gives "tu"); of an attribute its value; of a
    /// text node, a comment and the document none. A value with nothing in it is #VALUE!; the rest is read as a
    /// formula reads a number, a date or a time, the logical values by their names in the workbook's language ("WAHR"
    /// is TRUE in German, "TRUE" stays a text), an error's name stays a text. A document that is not well-formed, one
    /// with a DOCTYPE, an expression that is no XPath, selects nothing or gives no nodes (count(), a number, a text)
    /// are #VALUE!.
    /// </summary>
    static Value FilteredXml(ref Args a)
    {
        var (xml, path) = (a.Text(0), a.Text(1));
        if (a.Failed)
            return a.Failure;
        if (xml.Length == 0 || path.Length == 0)
            return Value.BadValue;
        var values = new List<Value>();
        try
        {
            var settings = new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null };
            using var reader = XmlReader.Create(new StringReader(xml), settings);
            var document = new XmlDocument { XmlResolver = null, PreserveWhitespace = true };
            document.Load(reader);
            var namespaces = new XmlNamespaceManager(document.NameTable);
            if (!DeclaredNamespaces(document.DocumentElement!, namespaces, out var plain))
                return Value.BadValue;
            var expression = XPathExpression.Compile(plain == null ? path : XPathWithPrefix(path, plain, namespaces), namespaces);
            if (expression.ReturnType != XPathResultType.NodeSet)
                return Value.BadValue;
            var nodes = document.CreateNavigator()!.Select(expression);
            while (nodes.MoveNext())
                values.Add(XmlNodeValue(ref a, nodes.Current!.UnderlyingObject as XmlNode));
        }
        catch (Exception problem) when (problem is XmlException or XPathException or ArgumentException or InvalidOperationException)
        {
            return Value.BadValue;
        }
        if (values.Count == 0)
            return Value.BadValue;
        if (values.Count == 1)
            return values[0];
        if (values.Count > ArrayValue.Largest)
            return Value.BadNumber;
        var result = new ArrayValue(values.Count, 1);
        for (var i = 0; i < values.Count; i++)
            result[i, 0] = values[i];
        return result;
    }

    /// <summary>
    /// The prefixes a document declares anywhere, for the expression to name its namespaces by, and the default
    /// namespace its document element declares, which a name without a prefix in the expression stands in. Measured:
    /// "//b" finds the b of &lt;a xmlns="u"&gt;&lt;b&gt;1&lt;/b&gt;&lt;/a&gt; and of &lt;p:a xmlns:p="w" xmlns="u"&gt;&lt;b&gt;1&lt;/b&gt;&lt;/p:a&gt;,
    /// whose namespace-uri() is "u", but not that of &lt;a&gt;&lt;b xmlns="v"&gt;1&lt;/b&gt;&lt;/a&gt;; a document that gives
    /// the default namespace two meanings selects nothing at all (&lt;a xmlns="u"&gt;&lt;c xmlns="v"&gt;&lt;b
    /// xmlns="u"&gt;1&lt;/b&gt;&lt;/c&gt;&lt;/a&gt; is #VALUE! for "//b"), which is taken to hold for a prefix too. False
    /// for such a document.
    /// </summary>
    static bool DeclaredNamespaces(XmlElement root, XmlNamespaceManager namespaces, out string? plain)
    {
        plain = null;
        var found = new Dictionary<string, string>();
        var pending = new Stack<XmlElement>();
        pending.Push(root);
        while (pending.Count > 0)
        {
            var element = pending.Pop();
            foreach (XmlAttribute attribute in element.Attributes)
            {
                if (attribute.NamespaceURI != "http://www.w3.org/2000/xmlns/")
                    continue;
                var prefix = attribute.Prefix == "xmlns" ? attribute.LocalName : "";
                if (found.TryGetValue(prefix, out var known))
                {
                    if (known != attribute.Value)
                        return false;
                    continue;
                }
                found.Add(prefix, attribute.Value);
                if (prefix.Length > 0)
                    namespaces.AddNamespace(prefix, attribute.Value);
                else if (element == root && attribute.Value.Length > 0)
                    plain = attribute.Value;
            }
            for (var child = element.LastChild; child != null; child = child.PreviousSibling)
            {
                if (child is XmlElement inner)
                    pending.Push(inner);
            }
        }
        return true;
    }

    /// <summary>
    /// An XPath expression with every element name that has no prefix given one that stands for the document's default
    /// namespace: XPath 1.0 itself takes such a name to be in no namespace. Read by the lexical rules of XPath 1.0
    /// (section 3.7): a name is an operator after anything but an operator, "@", "::", "(", "[" or ","; a function or
    /// node type before "("; an axis before "::"; else a name test, which names attributes after "@" or an axis of
    /// attributes or namespaces.
    /// </summary>
    static string XPathWithPrefix(string path, string uri, XmlNamespaceManager namespaces)
    {
        var prefix = "default";
        for (var n = 1; namespaces.LookupNamespace(prefix) != null; n++)
            prefix = "default" + n.ToString(System.Globalization.CultureInfo.InvariantCulture);
        namespaces.AddNamespace(prefix, uri);
        var result = new StringBuilder(path.Length + 16);
        // Whether the token before may stand before an operand (nothing, "@", "::", "(", "[", ",", an operator), and
        // whether a name test now names attributes or namespaces rather than elements.
        var operand = true;
        var attributes = false;
        var i = 0;
        while (i < path.Length)
        {
            var c = path[i];
            if (c is ' ' or '\t' or '\r' or '\n')
            {
                result.Append(c);
                i++;
                continue;
            }
            var start = i;
            if (c is '"' or '\'')
            {
                var end = path.IndexOf(c, i + 1);
                i = end < 0 ? path.Length : end + 1;
                operand = false;
            }
            else if (char.IsAsciiDigit(c) || c == '.' && i + 1 < path.Length && char.IsAsciiDigit(path[i + 1]))
            {
                while (i < path.Length && (char.IsAsciiDigit(path[i]) || path[i] == '.'))
                    i++;
                operand = false;
            }
            else if (c == '$')
            {
                i++;
                while (i < path.Length && (XmlConvert.IsNCNameChar(path[i]) || path[i] == ':'))
                    i++;
                operand = false;
            }
            else if (XmlConvert.IsStartNCNameChar(c))
            {
                while (i < path.Length && XmlConvert.IsNCNameChar(path[i]))
                    i++;
                var name = path[start..i];
                var after = i;
                while (after < path.Length && path[after] is ' ' or '\t' or '\r' or '\n')
                    after++;
                var next = after < path.Length ? path[after] : '\0';
                if (!operand)
                {
                    // and, or, mod, div
                    operand = true;
                }
                else if (next == '(')
                {
                    operand = true;
                }
                else if (next == ':' && after + 1 < path.Length && path[after + 1] == ':')
                {
                    attributes = name is "attribute" or "namespace";
                    result.Append(name).Append("::");
                    i = after + 2;
                    operand = true;
                    continue;
                }
                else if (i < path.Length && path[i] == ':')
                {
                    // A prefixed name or prefix:*, as it is.
                    i++;
                    if (i < path.Length && path[i] == '*')
                        i++;
                    else
                    {
                        while (i < path.Length && XmlConvert.IsNCNameChar(path[i]))
                            i++;
                    }
                    operand = false;
                    attributes = false;
                }
                else
                {
                    if (!attributes)
                        result.Append(prefix).Append(':');
                    operand = false;
                    attributes = false;
                }
            }
            else
            {
                // Punctuation and operators.
                var two = i + 1 < path.Length ? path.Substring(i, 2) : "";
                if (two is "//" or "::" or "!=" or "<=" or ">=" or "..")
                    i += 2;
                else
                    i++;
                var token = path[start..i];
                if (token == "*")
                {
                    // A name test where an operand may stand, else the multiplication.
                    operand = !operand;
                    attributes = false;
                }
                else if (token == "@")
                {
                    attributes = true;
                    operand = true;
                }
                else
                    operand = token is not (")" or "]" or "." or "..");
            }
            result.Append(path, start, i - start);
        }
        return result.ToString();
    }

    /// <summary>
    /// What FILTERXML makes of one node it selected: the text of an element or attribute, without the blanks around
    /// each piece of text (measured: &lt;a&gt;t &lt;b/&gt; u&lt;/a&gt; gives "tu", &lt;a&gt; x &lt;![CDATA[ y ]]&gt; z &lt;/a&gt;
    /// "x y z", a CDATA section keeping its own), unless xml:space="preserve" keeps them, which an attribute's value
    /// does not.
    /// </summary>
    static Value XmlNodeValue(ref Args a, XmlNode? node)
    {
        var text = "";
        if (node is XmlAttribute attribute)
            text = attribute.Value.Trim(XmlBlanks);
        else if (node is XmlElement element)
        {
            var preserved = Preserved(element);
            var within = new StringBuilder();
            for (var child = element.FirstChild; child != null; child = child.NextSibling)
            {
                if (child.NodeType == XmlNodeType.CDATA)
                    within.Append(child.Value);
                else if (child.NodeType is XmlNodeType.Text or XmlNodeType.Whitespace or XmlNodeType.SignificantWhitespace)
                    within.Append(preserved ? child.Value : child.Value!.Trim(XmlBlanks));
            }
            text = within.ToString();
        }
        if (text.Length == 0)
            return Value.BadValue;
        if (a.E.Calc.TryNumber(text, out var number))
            return number;
        var culture = a.E.Culture;
        if (string.Equals(text, culture.TrueText, StringComparison.OrdinalIgnoreCase))
            return true;
        if (string.Equals(text, culture.FalseText, StringComparison.OrdinalIgnoreCase))
            return false;
        return text;
    }

    /// <summary>
    /// Whether the blanks of an element's text are kept: xml:space="preserve" on it or the nearest element around it
    /// that says (measured: &lt;a xml:space="preserve"&gt; x &lt;/a&gt; gives " x ", " 5 " there the number 5).
    /// </summary>
    static bool Preserved(XmlElement element)
    {
        for (XmlNode? up = element; up is XmlElement at; up = up.ParentNode)
        {
            var space = at.GetAttribute("space", "http://www.w3.org/XML/1998/namespace");
            if (space.Length > 0)
                return space == "preserve";
        }
        return false;
    }

    /// <summary>The blanks of XML.</summary>
    static readonly char[] XmlBlanks = [' ', '\t', '\n', '\r'];
}
