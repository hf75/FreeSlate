using System.Buffers.Binary;
using System.Xml.Linq;
using FreeSlate.Html;
using FreeSlate.Rendering;
using static FreeSlate.Pdf.Xfa;

namespace FreeSlate.Pdf;

// Embedded raster values only. Neither href nor a string that happens to contain
// a URL is ever opened, resolved or copied into the scene as a link.
sealed record XfaPicture(byte[] Data, bool Jpeg, int Width, int Height, double W, double H)
{
    public static bool Applies(XElement node) => Value(node)?.Name.LocalName == "image"
        || Child(Child(node, "ui"), "imageEdit") != null;

    // Check chunk boundaries before consulting the shared header reader. Do not
    // pass animated PNGs or non-raster payloads on to the rendering backend.
    static bool Png(ReadOnlySpan<byte> bytes)
    {
        if (bytes.Length < 45 || bytes[0] != 0x89 || !bytes[1..16].SequenceEqual("PNG\r\n\x1a\n\0\0\0\rIHDR"u8))
            return false;
        bool pixels = false;
        for (int p = 8; p <= bytes.Length - 12;)
        {
            int length = BinaryPrimitives.ReadInt32BigEndian(bytes[p..]);
            if (length < 0 || length > bytes.Length - p - 12) return false;
            var name = bytes.Slice(p + 4, 4);
            if (name.SequenceEqual("acTL"u8) || p != 8 && name.SequenceEqual("IHDR"u8)) return false;
            if (name.SequenceEqual("IDAT"u8) && length > 0) pixels = true;
            if (name.SequenceEqual("IEND"u8)) return pixels && length == 0 && p + 12 == bytes.Length;
            p += 12 + length;
        }
        return false;
    }

    public static XfaPicture? Read(XElement node, string? bound)
    {
        var image = Value(node);
        if (Child(Child(node, "ui"), "passwordEdit") != null ||
            image?.Attributes().Any(a => a.Name.LocalName == "href" && a.Value.Length != 0) == true ||
            Attr(image, "transferEncoding") is not ("" or "base64") || image?.HasElements == true) return null;
        string? text = bound ?? image?.Value;
        if (text == null || text.Length is 0 or > 6 * 1024 * 1024) return null;
        byte[] bytes;
        try { bytes = Convert.FromBase64String(text); }
        catch (FormatException) { return null; }
        bool jpeg = bytes is [0xff, 0xd8, 0xff, .., 0xff, 0xd9];
        string type = Attr(image, "contentType");
        if (jpeg ? type is not ("" or "image/jpeg" or "image/jpg") : type is not ("" or "image/png") || !Png(bytes))
            return null;
        var (w, h, dx, dy) = ImageInfo.Read(bytes);
        if (w is <= 0 or > 100000 || h is <= 0 or > 100000 || (long)w * h > 40_000_000) return null;
        static double Points(int pixels, double dpi) => pixels * 72.0 / (dpi is >= 1 and <= 9600 ? dpi : 96);
        return new(bytes, jpeg, w, h, Points(w, dx), Points(h, dy));
    }
}

sealed partial class Interpreter
{
    void DrawXfaImage(State s, XElement node, XfaPicture picture, double x, double y, double w, double h)
    {
        if (w <= 0 || h <= 0) return;
        try { Validate(picture.Width, picture.Height); }
        catch (InvalidDataException) { file.Warnings.Add("Skipped XFA image exceeding page pixel limit"); return; }
        double sx = w / picture.W, sy = h / picture.H;
        double scale = Attr(Value(node), "aspect") switch
        {
            "actual" => 1, "width" => sx, "height" => sy, "none" => 0, _ => Math.Min(sx, sy)
        };
        double width = scale == 0 ? w : scale * picture.W;
        double height = scale == 0 ? h : scale * picture.H;
        var para = Child(node, "para");
        double dx = Attr(para, "hAlign") switch { "center" => (w - width) / 2, "right" => w - width, _ => 0 };
        double dy = Attr(para, "vAlign") switch { "middle" => (h - height) / 2, "bottom" => h - height, _ => 0 };
        s = Clip(s, [new(Rect(x, y, w, h), s.Ctm)]);
        var m = s.Ctm.Then(new Matrix(width, 0, 0, -height, x + dx, y + h - dy));
        Emit(s, new VectorImage(m, picture.Data, picture.Jpeg, true, 1));
    }
}
