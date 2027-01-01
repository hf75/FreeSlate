using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Metafiles;
using FreeSlate.Opc;
using FreeSlate.Rendering;
using FreeSlate.Xlsx.Drawings;
using FreeSlate.Xlsx.Printing;

namespace FreeSlate.Xlsx.Painting;

/// <summary>
/// What a line for a signature looks like, as Word and Excel draw it whatever picture the file has of it: 256 by 128 pixels of
/// white, a line two pixels thick across it, a large X on it where the signature begins, and beneath who is to sign and what that
/// person is (measured from the metafile Excel keeps). On one that was signed stands the name the signer typed, or the picture
/// chosen in its place as large as there is room; beneath is the name on the certificate, and above in red what speaks against the
/// signature (measured from Word 365 and Excel 365 printing lines signed here). What is there while nothing does could not be
/// measured, since no certificate made for a test is trusted: the day it was signed, which the dialog for the line promises.
/// </summary>
static class SignaturePicture
{
    public const double Width = Wide * Pt, Height = High * Pt;

    const double Pt = PictureText.Point;
    const int Wide = 256, High = 128;

    /// <summary>Where the signer's picture stands: from the left and the bottom of this.</summary>
    const int Left = 41, Top = 25, Right = 247, Bottom = 72;

    /// <summary>The picture of a line that nobody has signed yet.</summary>
    public static byte[] Draw(Workbook book, string signer, string title) => Draw(book.TextMeasurer, book.Faces, SheetDrawings.Language(book.Culture), signer, title).Image;

    /// <param name="culture">Whose words it says, and how the day is written.</param>
    /// <param name="signature">The signature made on the line; null for none.</param>
    /// <param name="dated">Whether the line shows the day it was signed.</param>
    /// <param name="whole">Whether the signer's picture is drawn with the rest, not given beside it.</param>
    public static LineLook Draw(TextMeasurer measurer, BookFonts faces, CultureInfo culture, string? signer, string? title, PackageSignature? signature = null, bool dated = true, bool whole = false)
    {
        var letters = new PictureText(measurer, faces, "Segoe UI", 11);
        var german = culture.TwoLetterISOLanguageName == "de";
        // The name on the certificate is not cut: the picture gets wider, and all of it narrower in the line's frame.
        var by = signature == null ? "" : letters.Fitted((german ? "Signiert von: " : "Signed by: ") + Plain(signature.Signer), 4 * Wide);
        var wide = Math.Max(Wide, (int)Math.Ceiling(letters.Width(by)) + 20);
        List<SceneItem> items =
        [
            new RectItem(0, 0, wide * Pt, Height, new RgbColor(1, 1, 1)),
            new RectItem(0, 75 * Pt, Width, 2 * Pt, RgbColor.Black),
            new PictureText(measurer, faces, "Arial", 32).Line("X", 10, 68, RgbColor.Black),
            letters.Line(letters.Fitted(Plain(signer), 236), 10, 91, RgbColor.Black),
            letters.Line(letters.Fitted(Plain(title), 236), 10, 107, RgbColor.Black),
        ];
        (byte[], (double, double, double, double))? hand = null;
        if (signature != null)
        {
            items.Add(letters.Line(by, 10, 123, RgbColor.Black));
            if (signature.State != SignatureState.Valid)
            {
                var changed = signature.State is SignatureState.Changed or SignatureState.Unreadable;
                items.Add(Sign(changed));
                items.Add(letters.Line((changed, german) switch { (true, true) => "Ung\u00FCltige Signatur", (true, false) => "Invalid Signature", (false, true) => "Wiederherstellbare Signatur", _ => "Recoverable Signature" }, 35, 15, new RgbColor(1, 0, 0)));
            }
            else if (dated && signature.Time is { } time)
            {
                var day = time.ToLocalTime().ToString("d", culture);
                items.Add(letters.Line(day, 246 - letters.Width(day), 15, RgbColor.Black));
            }
            if (!signature.Picture.IsEmpty)
            {
                var picture = signature.Picture.ToArray();
                if (Placed(picture) is var (x, y, width, height))
                {
                    if (!whole)
                        hand = (picture, (x / wide, y / High, width / wide, height / High));
                    else if (PicturePixels.Decode(picture) is var (across, down, rgba))
                        items.Add(new BitmapItem(x * Pt, y * Pt, width * Pt, height * Pt, across, down, rgba));
                }
            }
            else if (!string.IsNullOrEmpty(signature.Text))
            {
                var name = new PictureText(measurer, faces, "Segoe UI", 16);
                items.Add(name.Line(name.Fitted(Plain(signature.Text), 205), 42, 68, RgbColor.Black));
            }
        }
        return new LineLook(MetafileWriter.Write(items, wide * Pt, Height), hand?.Item1, hand?.Item2 ?? default);
    }

    /// <summary>A text on one line.</summary>
    static string Plain(string? text) => string.Concat((text ?? "").Select(c => char.IsControl(c) ? ' ' : c));

    /// <summary>A picture as large as its place lets it be, in whole pixels, at the left and on the line (measured with pictures of 1 by 1 to 400 by 20 pixels).</summary>
    static (double X, double Y, double Width, double Height)? Placed(byte[] picture)
    {
        if (DrawingMarkup.PictureType(picture) == null)
            return null;
        var (width, height) = Worksheet.PictureSize(picture);
        var scale = Math.Min((Right - Left) / width, (Bottom - Top) / height);
        var (wide, high) = (Math.Max(1, Math.Floor(width * scale + 1e-6)), Math.Max(1, Math.Floor(height * scale + 1e-6)));
        return (Left, Bottom - high, wide, high);
    }

    /// <summary>A sign of our own before the words: a cross in red where the signature is broken, else a yellow triangle with an exclamation mark.</summary>
    static PathsItem Sign(bool changed)
    {
        static string At(params ReadOnlySpan<double> places)
        {
            var path = new System.Text.StringBuilder();
            for (var i = 0; i < places.Length; i += 2)
                path.Append(i == 0 ? 'M' : 'L').Append(CultureInfo.InvariantCulture, $"{(10 + places[i]) * Pt:0.###} {(3 + places[i + 1]) * Pt:0.###}");
            return path.ToString();
        }
        return changed
            ? new PathsItem([new PathItem(At(2, 2, 12, 12), null, new RgbColor(0.8, 0.1, 0.1), 2.5 * Pt), new PathItem(At(12, 2, 2, 12), null, new RgbColor(0.8, 0.1, 0.1), 2.5 * Pt)])
            : new PathsItem([new PathItem(At(7, 1, 13.5, 13, 0.5, 13) + "Z", new RgbColor(1, 0.8, 0.2), new RgbColor(0.55, 0.4, 0), Pt), new PathItem(At(7, 5, 7, 9), null, RgbColor.Black, 1.5 * Pt), new PathItem(At(7, 10.2, 7, 11.7), null, RgbColor.Black, 1.5 * Pt)]);
    }
}

/// <summary>A line as it looks: a metafile of it, and the picture the signer put on it, which lies over that, with its place in parts of the whole.</summary>
readonly record struct LineLook(byte[] Image, byte[]? Hand, (double X, double Y, double Width, double Height) Place)
{
    static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main", R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    /// <summary>As a picture of a sheet's drawing, or a group of two.</summary>
    public XElement OnSheet(int id)
    {
        XNamespace xdr = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
        var named = new XElement(xdr + "cNvPr", new XAttribute("id", id), new XAttribute("name", ""));
        return Hand == null ? Picture(xdr, named, Image, (0, 0, 1, 1))
            : Group(xdr + "grpSp", xdr + "grpSpPr", new XElement(xdr + "nvGrpSpPr", named, new XElement(xdr + "cNvGrpSpPr")), Picture(xdr, named, Image, (0, 0, 1, 1)), Picture(xdr, named, Hand, Place));
    }

    /// <summary>As a picture in the text of a document, or a group of two.</summary>
    public XElement InText()
    {
        XNamespace pic = "http://schemas.openxmlformats.org/drawingml/2006/picture", wpg = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup";
        var named = new XElement(pic + "cNvPr", new XAttribute("id", 0), new XAttribute("name", ""));
        return Hand == null ? Picture(pic, named, Image, (0, 0, 1, 1))
            : Group(wpg + "wgp", wpg + "grpSpPr", new XElement(wpg + "cNvGrpSpPr"), Picture(pic, named, Image, (0, 0, 1, 1)), Picture(pic, named, Hand, Place));
    }

    static XElement Group(XName name, XName properties, XElement said, params XElement[] pictures) => new(name, said,
        new XElement(properties, new XElement(A + "xfrm", Point("off", 0, 0), Point("ext", 1, 1), Point("chOff", 0, 0), Point("chExt", 1, 1))), pictures);

    static XElement Picture(XNamespace x, XElement named, byte[] bytes, (double X, double Y, double Width, double Height) at) => new(x + "pic",
        new XElement(x + "nvPicPr", named, new XElement(x + "cNvPicPr")),
        new XElement(x + "blipFill", new XElement(A + "blip", new XAttribute(R + "embed", $"data:{DrawingMarkup.PictureType(bytes)?.ContentType};base64,{Convert.ToBase64String(bytes)}")), new XElement(A + "stretch", new XElement(A + "fillRect"))),
        new XElement(x + "spPr", new XElement(A + "xfrm", Point("off", at.X, at.Y), Point("ext", at.Width, at.Height)), new XElement(A + "prstGeom", new XAttribute("prst", "rect"), new XElement(A + "avLst"))));

    /// <summary>A place or a size in EMU, of a line as large as Office makes one.</summary>
    static XElement Point(string name, double x, double y) => new(A + name, new XAttribute(name.EndsWith("xt", StringComparison.Ordinal) ? "cx" : "x", (long)Math.Round(x * SignaturePicture.Width * 12700)),
        new XAttribute(name.EndsWith("xt", StringComparison.Ordinal) ? "cy" : "y", (long)Math.Round(y * SignaturePicture.Height * 12700)));
}
