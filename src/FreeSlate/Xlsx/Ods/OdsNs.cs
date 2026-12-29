using System.Xml.Linq;

namespace FreeSlate.Xlsx.Ods;

/// <summary>The namespaces of OpenDocument markup (ODF 1.3 part 3, 1.4) and the extensions spreadsheets carry.</summary>
static class OdsNs
{
    public const string Office = "urn:oasis:names:tc:opendocument:xmlns:office:1.0";
    public const string Style = "urn:oasis:names:tc:opendocument:xmlns:style:1.0";
    public const string Text = "urn:oasis:names:tc:opendocument:xmlns:text:1.0";
    public const string Table = "urn:oasis:names:tc:opendocument:xmlns:table:1.0";
    public const string Draw = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0";
    public const string Fo = "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0";
    public const string XLink = "http://www.w3.org/1999/xlink";
    public const string Dc = "http://purl.org/dc/elements/1.1/";
    public const string Meta = "urn:oasis:names:tc:opendocument:xmlns:meta:1.0";
    public const string Number = "urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0";
    public const string Svg = "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0";
    public const string Chart = "urn:oasis:names:tc:opendocument:xmlns:chart:1.0";
    public const string Config = "urn:oasis:names:tc:opendocument:xmlns:config:1.0";
    public const string Manifest = "urn:oasis:names:tc:opendocument:xmlns:manifest:1.0";
    public const string Of = "urn:oasis:names:tc:opendocument:xmlns:of:1.2";
    public const string Calcext = "urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0";
    public const string Loext = "urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0";
    public const string TableOoo = "http://openoffice.org/2009/table";
    public const string Css3Text = "http://www.w3.org/TR/css3-text/";

    public static readonly XNamespace XOffice = Office, XStyle = Style, XText = Text, XTable = Table, XDraw = Draw, XFo = Fo, XLinkNs = XLink,
        XDc = Dc, XMeta = Meta, XNumber = Number, XSvg = Svg, XConfig = Config, XCalcext = Calcext, XLoext = Loext, XTableOoo = TableOoo;

    /// <summary>A short name for a namespace, as the attributes of styles are kept by: "fo:color", "style:font-name".</summary>
    public static string Prefix(string uri) => uri switch
    {
        Fo => "fo",
        Style => "style",
        Table => "table",
        Svg => "svg",
        Text => "text",
        Number => "number",
        Draw => "draw",
        Office => "office",
        Calcext => "calcext",
        Loext => "loext",
        TableOoo => "tableooo",
        Css3Text => "css3t",
        XLink => "xlink",
        _ => uri,
    };
}
