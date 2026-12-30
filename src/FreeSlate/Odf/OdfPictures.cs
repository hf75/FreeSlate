using System.Buffers.Binary;
using System.Globalization;
using System.Runtime.CompilerServices;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Html;
using FreeSlate.Metafiles;
using FreeSlate.Rendering;

namespace FreeSlate.Odf;

/// <summary>What the readers need to know of pictures.</summary>
static class OdfPictures
{
    static readonly ConditionalWeakTable<byte[], byte[]> pages = [];

    /// <summary>
    /// A picture's bytes as a kind Office shows: the metafiles of StarOffice are none, and become Windows' own, and its masked bitmaps PNG; of a PDF file the first page is shown,
    /// as a drawing.
    /// </summary>
    public static byte[] Shown(byte[] bytes) => bytes.AsSpan().StartsWith("%PDF-"u8) ? pages.GetValue(bytes, Page) : (SvmConverter.Is(bytes) ? SvmConverter.ToEmf(bytes) : SvmConverter.ToPng(bytes)) ?? bytes;

    static byte[] Page(byte[] bytes)
    {
        try
        {
            using var pdf = PdfDocument.Open(new MemoryStream(bytes));
            var scene = pdf.PagePicture(1);
            string width = scene.Width.ToString("0.####", CultureInfo.InvariantCulture), height = scene.Height.ToString("0.####", CultureInfo.InvariantCulture);
            return Encoding.UTF8.GetBytes($"<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"{width}pt\" height=\"{height}pt\" viewBox=\"0 0 {width} {height}\">{string.Concat(scene.Items.OfType<VectorCanvas>().Select(HtmlScene.Markup))}</svg>");
        }
        catch (Exception e) when (e is InvalidDataException or IOException or FormatException or NotSupportedException or InvalidOperationException or ArgumentException or KeyNotFoundException or UnauthorizedAccessException)
        {
            return bytes;
        }
    }

    /// <summary>A picture as DrawingML's blip in a part; a drawing (SVG) stands in the extension Office has for it. Null for no picture.</summary>
    public static XElement? Blip(OfficeParts parts, string part, byte[] bytes)
    {
        bytes = Shown(bytes);
        if (parts.Picture(part, bytes) is not { } id)
            return null;
        return OfficeParts.Kind(bytes).Ending == "svg" ? new XElement(Ns.A + "blip", Vector(id)) : new XElement(Ns.A + "blip", new XAttribute(Ns.R + "embed", id));
    }

    /// <summary>The extension of a blip that shows a drawing (asvg:svgBlip).</summary>
    public static XElement Vector(string id) => new(Ns.A + "extLst", new XElement(Ns.A + "ext", new XAttribute("uri", "{96DAC541-7B7A-43D3-8B79-37D633B846F1}"),
        new XElement(Ns.Asvg + "svgBlip", new XAttribute(XNamespace.Xmlns + "asvg", Ns.Asvg.NamespaceName), new XAttribute(Ns.R + "embed", id))));

    /// <summary>Whether bytes are those of a picture: a drawing, or one of dots whose size can be read.</summary>
    public static bool Readable(byte[] bytes) => Shown(bytes) is var shown && (OfficeParts.Kind(shown).Ending is "emf" or "wmf" or "svg" || ImageInfo.Size(shown) is ( > 0, > 0));

    /// <summary>A picture's own size in points, by its dots an inch or by the size a drawing names; null where it cannot be read.</summary>
    public static (double Width, double Height)? Size(byte[] bytes)
    {
        var (width, height) = ImageInfo.Size(bytes);
        if (width > 0 && height > 0)
            return (width * 0.75, height * 0.75);
        switch (OfficeParts.Kind(bytes).Ending)
        {
            case "emf":
                // The frame in hundredths of a millimeter.
                double Frame(int at) => BinaryPrimitives.ReadInt32LittleEndian(bytes.AsSpan(at)) * 72 / 2540.0;
                (width, height) = (Frame(32) - Frame(24), Frame(36) - Frame(28));
                break;
            case "wmf" when bytes.Length > 22 && bytes[0] == 0xD7:
                short Bound(int at) => BinaryPrimitives.ReadInt16LittleEndian(bytes.AsSpan(at));
                var inch = BinaryPrimitives.ReadUInt16LittleEndian(bytes.AsSpan(14));
                if (inch > 0)
                    (width, height) = ((Bound(10) - Bound(6)) * 72.0 / inch, (Bound(12) - Bound(8)) * 72.0 / inch);
                break;
            case "svg":
                try
                {
                    var root = OdfPackage.Xml(bytes).Root!;
                    var box = ((string?)root.Attribute("viewBox") ?? "").Split([' ', ','], StringSplitOptions.RemoveEmptyEntries).Select(b => OdfUnits.Number(b) ?? 0).ToArray();
                    double Length(string name, int side)
                    {
                        var text = (string?)root.Attribute(name);
                        return OdfUnits.Points(text) is { } points and > 0 ? points : OdfUnits.Number(text) is { } pixels and > 0 ? pixels * 0.75 : box.Length == 4 ? box[side] * 0.75 : 0;
                    }
                    (width, height) = (Length("width", 2), Length("height", 3));
                }
                catch (System.Xml.XmlException)
                {
                    return null;
                }
                break;
        }
        return width > 0 && height > 0 ? (width, height) : null;
    }
}
