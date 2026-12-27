using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.IO;

namespace FreeSlate.Xlsx.Drawings;

/// <summary>The markup of new objects on a sheet as Excel writes them (measured, questions/make/14-drawings).</summary>
static class DrawingMarkup
{
    public const string DrawingNamespace = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
    const string DrawingML = "http://schemas.openxmlformats.org/drawingml/2006/main";
    internal const string OfficeRelationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    static readonly XNamespace A = DrawingML;
    static readonly XNamespace Xdr = DrawingNamespace;

    public static XDocument Empty() => XDocument.Parse($"<xdr:wsDr xmlns:xdr=\"{DrawingNamespace}\" xmlns:a=\"{DrawingML}\"/>");

    static XElement Parse(string markup) => XElement.Parse($"<r xmlns:xdr=\"{DrawingNamespace}\" xmlns:a=\"{DrawingML}\" xmlns:r=\"{OfficeRelationships}\">{markup}</r>", LoadOptions.PreserveWhitespace).Elements().First();

    static string Int(long value) => value.ToString(CultureInfo.InvariantCulture);

    static string Named(int id, string name) => $"<xdr:cNvPr id=\"{Int(id)}\" name=\"{Charts.ChartMarkup.Escape(name)}\"/>";

    static string Box((long X, long Y, long Width, long Height) box, string more = "") => $"<a:xfrm{more}><a:off x=\"{Int(box.X)}\" y=\"{Int(box.Y)}\"/><a:ext cx=\"{Int(box.Width)}\" cy=\"{Int(box.Height)}\"/></a:xfrm>";

    public static XElement Picture(int id, string name, string relationship, (long X, long Y, long Width, long Height) box) => Parse(
        $"<xdr:pic><xdr:nvPicPr>{Named(id, name)}<xdr:cNvPicPr><a:picLocks noChangeAspect=\"1\"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip r:embed=\"{relationship}\"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>"
        + $"<xdr:spPr>{Box(box)}<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>");

    public static XElement Chart(int id, string name, string relationship) => Parse(
        $"<xdr:graphicFrame macro=\"\"><xdr:nvGraphicFramePr>{Named(id, name)}<xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></xdr:xfrm><a:graphic>"
        + $"<a:graphicData uri=\"{Charts.ChartMarkup.C}\"><c:chart xmlns:c=\"{Charts.ChartMarkup.C}\" xmlns:r=\"{OfficeRelationships}\" r:id=\"{relationship}\"/></a:graphicData></a:graphic></xdr:graphicFrame>");

    static string Reference(string name, string index, string color) => $"<a:{name} idx=\"{index}\">{color}</a:{name}>";

    /// <summary>Whether shapes of a kind, by its number for macros, look like lines at first: arcs, brackets and braces.</summary>
    static bool IsLine(int number) => number is 25 or 26 or 27 or 29 or 30 or 31 or 32 or 183;

    public static bool IsLine(string preset) => IsLine(Shapes.ShapeKinds.Of(preset)?.Number ?? 0);

    /// <summary>A shape in the style Excel gives new ones, or a text box: white with a thin grey line.</summary>
    public static XElement Shape(int id, string name, string preset, (long X, long Y, long Width, long Height) box, bool textBox)
    {
        const string Accent = "<a:schemeClr val=\"accent1\"/>", Black = "<a:scrgbClr r=\"0\" g=\"0\" b=\"0\"/>", Dark = "<a:schemeClr val=\"tx1\"/>";
        // Arcs, brackets and braces begin as lines, and shapes with no room for a text within them write in the color of the sheet's letters (measured for every kind).
        var number = textBox ? 0 : Shapes.ShapeKinds.Of(preset)?.Number ?? 0;
        var isLine = IsLine(number);
        var isHollow = number is 18 or 19 or 20 or 41 or 42 or 45 or 46 or 47 or 48 or 52 or 60 or 79 or 141 or 142 or 158 or 159 or 167 or 168 or 169 or 170 or 171 or 176 or 177 or 178;
        var style = isLine ? Reference("lnRef", "2", Accent) + Reference("fillRef", "0", Accent) + Reference("effectRef", "1", Accent) + Reference("fontRef", "minor", Dark) : textBox
            ? Reference("lnRef", "0", Black) + Reference("fillRef", "0", Black) + Reference("effectRef", "0", Black) + Reference("fontRef", "minor", "<a:schemeClr val=\"dk1\"/>")
            : Reference("lnRef", "2", "<a:schemeClr val=\"accent1\"><a:shade val=\"15000\"/></a:schemeClr>") + Reference("fillRef", "1", Accent) + Reference("effectRef", "0", Accent) + Reference("fontRef", "minor", "<a:schemeClr val=\"lt1\"/>");
        var look = textBox ? "<a:solidFill><a:schemeClr val=\"lt1\"/></a:solidFill><a:ln w=\"9525\" cmpd=\"sng\"><a:solidFill><a:schemeClr val=\"lt1\"><a:shade val=\"50000\"/></a:schemeClr></a:solidFill></a:ln>" : "";
        var shape = Parse($"<xdr:sp macro=\"\" textlink=\"\"><xdr:nvSpPr>{Named(id, name)}<xdr:cNvSpPr{(textBox ? " txBox=\"1\"" : "")}/></xdr:nvSpPr><xdr:spPr>{Box(box)}<a:prstGeom prst=\"{preset}\"><a:avLst/></a:prstGeom>{look}</xdr:spPr>"
            + $"<xdr:style>{style}</xdr:style><xdr:txBody><a:bodyPr vertOverflow=\"clip\" horzOverflow=\"clip\"{(textBox ? " vert=\"horz\"" : "")} rtlCol=\"0\" anchor=\"t\"/><a:lstStyle/><a:p>{(textBox ? "" : "<a:pPr algn=\"l\"/>")}<a:endParaRPr lang=\"en-US\" sz=\"1100\">{(isHollow ? $"<a:solidFill>{Dark}</a:solidFill>" : "")}</a:endParaRPr></a:p></xdr:txBody></xdr:sp>");
        return shape;
    }

    public static XElement Line(int id, string name, (long X, long Y, long Width, long Height) box, bool flipX, bool flipY)
    {
        const string Accent = "<a:schemeClr val=\"accent1\"/>";
        return Parse($"<xdr:cxnSp macro=\"\"><xdr:nvCxnSpPr>{Named(id, name)}<xdr:cNvCxnSpPr/></xdr:nvCxnSpPr><xdr:spPr>{Box(box, (flipX ? " flipH=\"1\"" : "") + (flipY ? " flipV=\"1\"" : ""))}<a:prstGeom prst=\"straightConnector1\"><a:avLst/></a:prstGeom></xdr:spPr>"
            + $"<xdr:style>{Reference("lnRef", "1", Accent)}{Reference("fillRef", "0", Accent)}{Reference("effectRef", "0", Accent)}{Reference("fontRef", "minor", "<a:schemeClr val=\"tx1\"/>")}</xdr:style></xdr:cxnSp>");
    }

    /// <summary>Gives a shape a text, a paragraph for each line, in the look its first paragraph and first letters had.</summary>
    public static void Write(XElement shape, string text)
    {
        var body = shape.Element(Xdr + "txBody");
        if (body == null)
        {
            body = Parse("<xdr:txBody><a:bodyPr vertOverflow=\"clip\" horzOverflow=\"clip\" rtlCol=\"0\" anchor=\"t\"/><a:lstStyle/><a:p><a:endParaRPr lang=\"en-US\" sz=\"1100\"/></a:p></xdr:txBody>");
            if (shape.Element(Xdr + "style") is { } style)
                style.AddAfterSelf(body);
            else
                shape.Add(body);
        }
        var first = body.Element(A + "p");
        var paragraph = first?.Element(A + "pPr");
        var letters = first?.Elements().Where(e => e.Name.LocalName is "r" or "fld").Select(r => r.Element(A + "rPr")).FirstOrDefault(r => r != null) ?? first?.Element(A + "endParaRPr");
        body.Elements(A + "p").Remove();
        foreach (var line in text.Replace("\r\n", "\n", StringComparison.Ordinal).Split('\n'))
        {
            var look = letters == null ? null : new XElement(A + (line.Length > 0 ? "rPr" : "endParaRPr"), letters.Attributes(), letters.Elements());
            body.Add(new XElement(A + "p", paragraph, line.Length > 0 ? new XElement(A + "r", look, new XElement(A + "t", line)) : look));
        }
    }

    /// <summary>The kinds of pictures a sheet takes, by what their files begin with; null for a file that is none.</summary>
    public static (string Extension, string ContentType)? PictureType(byte[] data) => data switch
    {
        [0x89, 0x50, 0x4E, 0x47, ..] => (".png", "image/png"),
        [0xFF, 0xD8, 0xFF, ..] => (".jpeg", "image/jpeg"),
        [0x47, 0x49, 0x46, 0x38, ..] => (".gif", "image/gif"),
        [0x42, 0x4D, ..] => (".bmp", "image/bmp"),
        [0x49, 0x49, 0x2A, 0x00, ..] or [0x4D, 0x4D, 0x00, 0x2A, ..] => (".tiff", "image/tiff"),
        [0x01, 0x00, 0x00, 0x00, ..] when data.Length > 44 && data.AsSpan(40, 4).SequenceEqual(" EMF"u8) => (".emf", "image/x-emf"),
        [0xD7, 0xCD, 0xC6, 0x9A, ..] => (".wmf", "image/x-wmf"),
        _ => null,
    };

    /// <summary>A picture's part in a package, one the package has already where its bytes are the same, named by a relationship of a drawing: the relationship's id.</summary>
    /// <param name="own">Whether the picture gets a part of its own even so.</param>
    public static string AddPicture(OpcPackage package, string drawing, byte[] data, bool own = false)
    {
        var (extension, type) = PictureType(data) ?? throw new ArgumentException("The bytes are no picture a workbook takes: PNG, JPEG, GIF, BMP, TIFF, EMF or WMF.", nameof(data));
        const string Kind = OfficeRelationships + "/image";
        var part = own ? null : package.PartNames.FirstOrDefault(n => n.StartsWith("/xl/media/", StringComparison.OrdinalIgnoreCase) && Path.GetExtension(n).Equals(extension, StringComparison.OrdinalIgnoreCase) && package.ReadBytes(n).AsSpan().SequenceEqual(data));
        if (part == null)
        {
            part = SheetParts.Free(package, "/xl/media/image", extension);
            package.Replace(part, data);
            // The type of pictures is said once for all files of an extension.
            var types = package.ReadXml(OpcPackage.ContentTypesPart);
            var ns = types.Root!.Name.Namespace;
            if (!types.Root.Elements(ns + "Default").Any(d => string.Equals((string?)d.Attribute("Extension"), extension[1..], StringComparison.OrdinalIgnoreCase)))
            {
                types.Root.AddFirst(new XElement(ns + "Default", new XAttribute("Extension", extension[1..]), new XAttribute("ContentType", type)));
                package.Replace(OpcPackage.ContentTypesPart, PackageParts.Bytes(types));
            }
        }
        return package.Relationships(drawing).FirstOrDefault(r => !r.External && r.Is("image") && string.Equals(r.Target, part, StringComparison.OrdinalIgnoreCase))?.Id
            ?? RangeEditor.AddRelationship(package, drawing, Kind, SheetParts.Relative(drawing, part), false);
    }
}
