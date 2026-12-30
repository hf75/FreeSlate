using System.Xml.Linq;

namespace FreeSlate.Odf;

/// <summary>The namespaces of OpenDocument markup (ODF 1.3 part 3, 1.4) and of the extensions LibreOffice and Office write.</summary>
static class OdfNs
{
    public static readonly XNamespace
        Office = "urn:oasis:names:tc:opendocument:xmlns:office:1.0",
        Style = "urn:oasis:names:tc:opendocument:xmlns:style:1.0",
        Text = "urn:oasis:names:tc:opendocument:xmlns:text:1.0",
        Table = "urn:oasis:names:tc:opendocument:xmlns:table:1.0",
        Draw = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0",
        Fo = "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0",
        XLink = "http://www.w3.org/1999/xlink",
        Dc = "http://purl.org/dc/elements/1.1/",
        Meta = "urn:oasis:names:tc:opendocument:xmlns:meta:1.0",
        Number = "urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0",
        Presentation = "urn:oasis:names:tc:opendocument:xmlns:presentation:1.0",
        Svg = "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0",
        Chart = "urn:oasis:names:tc:opendocument:xmlns:chart:1.0",
        Dr3d = "urn:oasis:names:tc:opendocument:xmlns:dr3d:1.0",
        Math = "http://www.w3.org/1998/Math/MathML",
        Form = "urn:oasis:names:tc:opendocument:xmlns:form:1.0",
        Script = "urn:oasis:names:tc:opendocument:xmlns:script:1.0",
        Config = "urn:oasis:names:tc:opendocument:xmlns:config:1.0",
        Manifest = "urn:oasis:names:tc:opendocument:xmlns:manifest:1.0",
        Animation = "urn:oasis:names:tc:opendocument:xmlns:animation:1.0",
        Smil = "urn:oasis:names:tc:opendocument:xmlns:smil-compatible:1.0",
        Database = "urn:oasis:names:tc:opendocument:xmlns:database:1.0",
        XForms = "http://www.w3.org/2002/xforms",
        Xhtml = "http://www.w3.org/1999/xhtml",
        Dom = "http://www.w3.org/2001/xml-events",
        Loext = "urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0",
        Calcext = "urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0",
        Field = "urn:openoffice:names:experimental:ooo-ms-interop:xmlns:field:1.0",
        DrawOoo = "http://openoffice.org/2010/draw",
        OfficeOoo = "http://openoffice.org/2009/office",
        ChartOoo = "http://openoffice.org/2010/chart",
        Report = "http://openoffice.org/2005/report",
        Xml = XNamespace.Xml;

    /// <summary>
    /// Whether an element's name belongs neither to OpenDocument nor to the programs that write it. Among letters its content counts as if it were not
    /// there (ODF 1.3 part 3, 3.17; so LibreOffice has it, measured).
    /// </summary>
    public static bool Foreign(XName name) => !Known.Contains(name.Namespace);

    /// <summary>The prefixes all programs use: some files leave their declarations out.</summary>
    public static readonly (string Prefix, XNamespace Name)[] Usual =
    [
        ("office", Office), ("style", Style), ("text", Text), ("table", Table), ("draw", Draw), ("fo", Fo), ("xlink", XLink), ("dc", Dc), ("meta", Meta), ("number", Number), ("presentation", Presentation), ("svg", Svg),
        ("chart", Chart), ("dr3d", Dr3d), ("math", Math), ("form", Form), ("script", Script), ("config", Config), ("anim", Animation), ("smil", Smil), ("db", Database), ("xforms", XForms), ("xhtml", Xhtml), ("dom", Dom),
        ("loext", Loext), ("field", Field), ("drawooo", DrawOoo), ("officeooo", OfficeOoo), ("calcext", Calcext), ("ooo", "http://openoffice.org/2004/office"),
        ("ooow", "http://openoffice.org/2004/writer"), ("oooc", "http://openoffice.org/2004/calc"), ("rpt", Report), ("of", "urn:oasis:names:tc:opendocument:xmlns:of:1.2"), ("tableooo", "http://openoffice.org/2009/table"),
        ("css3t", "http://www.w3.org/TR/css3-text/"), ("grddl", "http://www.w3.org/2003/g/data-view#"), ("formx", "urn:openoffice:names:experimental:ooxml-odf-interop:xmlns:form:1.0"), ("chartooo", "http://openoffice.org/2010/chart"),
    ];

    static readonly HashSet<XNamespace> Known = [.. Usual.Select(u => u.Name), Manifest, XForms, Xhtml, Dom, OfficeOoo, ChartOoo, Xml];
}
