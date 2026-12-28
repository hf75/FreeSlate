using System.Xml;
using System.Xml.Linq;

namespace FreeSlate.Opc;

/// <summary>
/// XML in which elements lie one within the other only so far: what lies deeper is passed over as if it were not there. Documents are
/// read element by element, one call within the other, and a file made to do harm could nest its elements until the program's stack
/// is used up, which nothing can catch. Of thousands of real documents none goes a hundred deep.
/// </summary>
sealed class BoundedXml(XmlReader inner, int deepest = BoundedXml.Deepest) : XmlReader, IXmlLineInfo
{
    /// <summary>The most elements that may lie one within the other.</summary>
    public const int Deepest = 256;

    /// <summary>A document as XDocument.Load reads it, only so deep.</summary>
    public static XDocument Load(Stream stream, LoadOptions options = LoadOptions.None)
    {
        using var reader = new BoundedXml(XmlReader.Create(stream, Rules(options)));
        return XDocument.Load(reader, options);
    }

    /// <summary>A document as XDocument.Parse reads it, only so deep.</summary>
    public static XDocument Parse(string text, LoadOptions options = LoadOptions.None)
    {
        using var reader = new BoundedXml(XmlReader.Create(new StringReader(text), Rules(options)));
        return XDocument.Load(reader, options);
    }

    /// <summary>What LINQ to XML itself reads with.</summary>
    public static XmlReaderSettings Rules(LoadOptions options) => new()
    {
        DtdProcessing = DtdProcessing.Parse, XmlResolver = null, MaxCharactersFromEntities = 10_000_000,
        IgnoreWhitespace = (options & LoadOptions.PreserveWhitespace) == 0,
    };

    public override bool Read()
    {
        if (!inner.Read())
            return false;
        while (inner.NodeType == XmlNodeType.Element && inner.Depth >= deepest)
            inner.Skip();
        if (inner.NodeType == XmlNodeType.Element)
            Elements++;
        return !inner.EOF;
    }

    /// <summary>How many elements have been read: the place of the one it stands on among all of the document.</summary>
    public int Elements { get; private set; }

    public override int AttributeCount => inner.AttributeCount;
    public override string BaseURI => inner.BaseURI;
    public override int Depth => inner.Depth;
    public override bool EOF => inner.EOF;
    public override bool IsEmptyElement => inner.IsEmptyElement;
    public override string LocalName => inner.LocalName;
    public override string NamespaceURI => inner.NamespaceURI;
    public override XmlNameTable NameTable => inner.NameTable;
    public override XmlNodeType NodeType => inner.NodeType;
    public override string Prefix => inner.Prefix;
    public override ReadState ReadState => inner.ReadState;
    public override string Value => inner.Value;
    public override XmlSpace XmlSpace => inner.XmlSpace;
    public override string XmlLang => inner.XmlLang;
    public override string GetAttribute(int i) => inner.GetAttribute(i);
    public override string? GetAttribute(string name) => inner.GetAttribute(name);
    public override string? GetAttribute(string name, string? namespaceURI) => inner.GetAttribute(name, namespaceURI);
    public override string? LookupNamespace(string prefix) => inner.LookupNamespace(prefix);
    public override bool MoveToAttribute(string name) => inner.MoveToAttribute(name);
    public override bool MoveToAttribute(string name, string? ns) => inner.MoveToAttribute(name, ns);
    public override bool MoveToElement() => inner.MoveToElement();
    public override bool MoveToFirstAttribute() => inner.MoveToFirstAttribute();
    public override bool MoveToNextAttribute() => inner.MoveToNextAttribute();
    public override bool ReadAttributeValue() => inner.ReadAttributeValue();
    public override void ResolveEntity() => inner.ResolveEntity();

    public int LineNumber => (inner as IXmlLineInfo)?.LineNumber ?? 0;
    public int LinePosition => (inner as IXmlLineInfo)?.LinePosition ?? 0;
    public bool HasLineInfo() => (inner as IXmlLineInfo)?.HasLineInfo() == true;

    protected override void Dispose(bool disposing)
    {
        if (disposing)
            inner.Dispose();
        base.Dispose(disposing);
    }
}
