using System.Xml;
using System.Xml.Linq;

namespace FreeSlate.Pdf;

// ISO 32000-1 12.7.3.4 and Tables 223-225. ISO 32000-2 Table 228
// delegates the markup to XFA 3.3 chapter 27 (including fragments).
static class PdfRichText
{
    const string Html = "http://www.w3.org/1999/xhtml";
    const string Xfa = "http://www.xfa.org/schema/xfa-data/1.0";
    static XmlReaderSettings Settings(bool fragment) => new()
    {
        DtdProcessing = DtdProcessing.Prohibit,
        XmlResolver = null,
        MaxCharactersInDocument = 2_000_000,
        ConformanceLevel = fragment ? ConformanceLevel.Auto : ConformanceLevel.Document,
        CloseInput = true
    };

    static string Spec(string version) => version switch
    {
        "1.5" => "2.0", "1.6" => "2.2", _ => "2.4"
    };

    // Only check the declaration envelope here. Properties can be supplied
    // by a richer XFA processor. Never resolve a style URL or run a script.
    internal static bool Declarations(string source)
    {
        int depth = 0;
        bool name = false, colon = false, value = false;
        char quote = '\0';
        for (int i = 0; i < source.Length; i++)
        {
            char c = source[i];
            if (c == '\\')
            {
                if (++i == source.Length) return false;
                if (colon) value = true;
                else name = true;
                continue;
            }
            if (quote != '\0') { if (c == quote) quote = '\0'; continue; }
            if (char.IsWhiteSpace(c)) continue;
            if (c == '/' && i+1 < source.Length && source[i+1] == '*')
            {
                i = source.IndexOf("*/", i+2, StringComparison.Ordinal);
                if (i < 0) return false;
                i++;
                continue;
            }
            if (c == ';' && depth == 0)
            {
                if (name && !value) return false;
                name = colon = value = false;
                continue;
            }
            if (!colon)
            {
                if (c == ':' && name) colon = true;
                else if (char.IsLetterOrDigit(c) || c is '-' or '_' or > '\x7f') name = true;
                else return false;
                continue;
            }
            if (c is '\'' or '"') quote = c;
            else if (c == '(') depth++;
            else if (c == ')' && --depth < 0 || c is '{' or '}') return false;
            value = true;
        }
        return depth == 0 && quote == '\0' && (!name || value);
    }

    internal static void Validate(string version, string? text, byte[]? stream, Action step,
        Action<string,string> error, Action<string> unsupported)
    {
        bool legacy = version != "2.0";
        try
        {
            using var reader = stream == null
                ? XmlReader.Create(new StringReader(text!.TrimStart('\ufeff')), Settings(!legacy))
                : XmlReader.Create(new MemoryStream(stream, writable:false), Settings(!legacy));
            bool root = false, extra = false, ignored = false;
            int visits = 100000;
            while (reader.Read())
            {
                step();
                if ((visits -= reader.AttributeCount + 1) < 0 || reader.Depth > 64)
                    throw new InvalidDataException("PDF rich text limit.");
                if (reader.NodeType == XmlNodeType.ProcessingInstruction)
                {
                    if (!ignored) unsupported("Rich text processing instructions are inactive.");
                    ignored = true;
                }
                if (reader.NodeType != XmlNodeType.Element) continue;
                string tag = reader.LocalName;
                if (reader.Depth == 0)
                {
                    root = true;
                    if (legacy && (tag != "body" || reader.NamespaceURI != Html || reader.LookupNamespace("") != Html))
                        error("richBody", "A legacy rich text string requires an XHTML body document.");
                    if (legacy && tag == "body")
                    {
                        var ns = reader.LookupNamespace("xfa");
                        string? Attribute(string key) => reader.GetAttribute(key, ns);
                        if (ns is not (Xfa or Xfa + "/") || Attribute("contentType") != "text/html" ||
                            !PdfRichTextVersion.Valid(Attribute("APIVersion")) || Attribute("spec") is not { } spec ||
                            spec != Spec(version) && spec != "XFA " + Spec(version))
                            error("richMetadata", "Missing or invalid XFA rich text identification attributes.");
                    }
                }
                if (reader.NamespaceURI is not ("" or Html) || tag is not ("html" or "body" or "p" or "span" or
                    "b" or "i" or "br" or "a" or "sub" or "sup" or "div" or "li" or "ol" or "ul" or
                    "strong" or "em" or "u" or "s" or "strike"))
                {
                    if (!extra) unsupported("Extended rich text elements are ignored.");
                    extra = true;
                }
                if (reader.GetAttribute("style") is { } style && !Declarations(style))
                    error("richStyle", "Expected a list of rich text style declarations.");
                if (reader.MoveToFirstAttribute())
                {
                    do
                    {
                        if (reader.LocalName.StartsWith("on",StringComparison.OrdinalIgnoreCase) && !ignored)
                        {
                            unsupported("Rich text event attributes are inactive.");
                            ignored = true;
                        }
                    } while (reader.MoveToNextAttribute());
                    reader.MoveToElement();
                }
            }
            if (!root) error("richBody", "A rich text string requires XHTML markup.");
        }
        catch (XmlException)
        {
            error("richXml", "Expected well-formed rich text without an external document type.");
        }
    }

    // The safe setter has already enforced a passive, bounded vocabulary.
    // Normalize only the outer metadata and unqualified element names.
    internal static string Store(string version, string? markup, string plain)
    {
        XNamespace html = Html;
        XElement body;
        if (markup == null)
        {
            var paragraph = new XElement(html + "p", new XAttribute(XNamespace.Xml + "space", "preserve"));
            bool first = true;
            foreach (string line in plain.ReplaceLineEndings("\n").Split('\n'))
            {
                if (!first) paragraph.Add(new XElement(html + "br"));
                paragraph.Add(line);
                first = false;
            }
            body = new XElement(html + "body", paragraph);
        }
        else
        {
            using var reader = XmlReader.Create(new StringReader(markup.TrimStart('\ufeff')), Settings(false));
            var root = XElement.Load(reader, LoadOptions.PreserveWhitespace);
            if (version == "2.0" && root.Name.NamespaceName == Html) return markup;
            body = root.Name.LocalName == "body" ? root :
                root.Elements().Single(e => e.Name.LocalName == "body");
            foreach (var e in body.DescendantsAndSelf())
            {
                if (e.Name.NamespaceName == "") e.Name = html + e.Name.LocalName;
                e.Attributes().Where(a => a.IsNamespaceDeclaration && a.Name.LocalName == "xmlns").Remove();
            }
        }
        if (version != "2.0")
        {
            body.Attributes().Where(a => a.Name.NamespaceName is Xfa or Xfa + "/" &&
                a.Name.LocalName is "spec" or "contentType" or "APIVersion").Remove();
            XNamespace xfa = Xfa;
            body.SetAttributeValue(XNamespace.Xmlns + "xfa", Xfa);
            body.SetAttributeValue(xfa + "contentType", "text/html");
            body.SetAttributeValue(xfa + "APIVersion", "FreeSlate:" + typeof(PdfRichText).Assembly.GetName().Version);
            body.SetAttributeValue(xfa + "spec", Spec(version));
        }
        body.SetAttributeValue("xmlns", Html);
        return body.ToString(SaveOptions.DisableFormatting);
    }
}
