using FreeSlate.Text;

namespace FreeSlate.Metafiles;

/// <summary>
/// Where a picture lies on the output, in output pixels (a slide's CSS pixels). GDI lays pattern and hatch brushes on
/// the device's pixels, one bit a pixel whatever the picture's scale, from the device's origin; PowerPoint draws a
/// metafile with that origin 4 pixels above and left of the picture's rounded corner (measured, see BrushGrid).
/// </summary>
/// <param name="Shown">Whether the metafile is drawn as PowerPoint's own picture of the slide shows it (see Seen), to compare with it.</param>
public readonly record struct PixelBox(double X, double Y, double Width, double Height, bool Shown = false)
{
    /// <summary>
    /// The view box under which a metafile's frame lies as in PowerPoint's own picture of a slide: on the box's whole pixels (both edges rounded), an EMF on
    /// <paramref name="less"/> = 1 fewer across and down (measured with combs of rectangles and bitmaps in 24 boxes of uneven places and sizes, EMF drawn by GDI+
    /// and by GDI, and WMF: starts and widths within 0.1 pixels). A matter of that picture's pixels alone: everywhere else the frame fills its box.
    /// </summary>
    internal (double X, double Y, double W, double H) Seen((double X, double Y, double W, double H) frame, int less)
    {
        var (left, top) = (Math.Floor(X + 0.5), Math.Floor(Y + 0.5));
        var (across, down) = (Math.Floor(X + Width + 0.5) - left - less, Math.Floor(Y + Height + 0.5) - top - less);
        if (!Shown || across <= 0 || down <= 0)
            return frame;
        var (w, h) = (frame.W * Width / across, frame.H * Height / down);
        return (frame.X - (left - X) * w / Width, frame.Y - (top - Y) * h / Height, w, h);
    }

    /// <summary>The device units of a view box shown in this box to the output's pixels (see GdiContext.Pixels); null where the picture is not Shown.</summary>
    internal Xform? Pixels((double X, double Y, double W, double H) viewBox) =>
        Shown && viewBox is { W: > 0, H: > 0 } ? new Xform(Width / viewBox.W, 0, 0, Height / viewBox.H, X - viewBox.X * Width / viewBox.W, Y - viewBox.Y * Height / viewBox.H) : null;

    /// <summary>
    /// Brush pixels to the device units of a view box shown in this box: bit (0, 0) of a brush at the output pixel
    /// (round(X) − 4, round(Y) − 4). Measured in PowerPoint's rendering: generated/metafiles' 8 × 8 DIB pattern brush at
    /// x 666.67 has its origin at 663 (mod 8), its EMF+ hatch at 53.33 at 49, both at y 173.33 at 169; the 1-pixel
    /// dithers of libreoffice/sd/activex_scrollbar and activex_togglebutton and the 4-pixel pattern of generated/
    /// metafiles' WMF star (0.16 pixels a logical unit) lie as that predicts, on whole pixels at every scale. A brush
    /// pixel is a hundred-thousandth under an output pixel: Chrome draws a pattern through a bitmap of its tile's size in
    /// device pixels rounded up, and a tile a hair over its 8 pixels comes out as 9, resampled (poi/45541_Footer's
    /// checkered shadows in grey waves, 2938 units on 960 pixels written as 3.06042 units a pixel); the last brush pixel
    /// of a picture 1000 pixels wide moves by a hundredth of a pixel so. The view box and the picture's size count as they are written, in
    /// thousandths of a unit and hundredths of a pixel: for a small picture that is more than such a hair.
    /// </summary>
    public Xform BrushGrid((double X, double Y, double W, double H) viewBox)
    {
        const double under = 1 - 1e-5;
        var (ux, uy) = (Written(viewBox.W, 3, Width) / Written(Width, 2, Width) * under, Written(viewBox.H, 3, Height) / Written(Height, 2, Height) * under);
        static double Written(double v, int digits, double size) => size > 1 ? Math.Round(v, digits) : v;
        var (ox, oy) = (Math.Floor(X + 0.5) - 4 - X, Math.Floor(Y + 0.5) - 4 - Y);
        return new Xform(ux, 0, 0, uy, viewBox.X + ox * ux, viewBox.Y + oy * uy);
    }
}

/// <summary>Converts EMF, EMF+ and WMF pictures to SVG (catalog: picture.metafiles).</summary>
public static class MetafileConverter
{
    /// <summary>The picture as an SVG document, or null when the data is not a metafile we can read.</summary>
    /// <param name="displayWidth">Display width in pixels; hatch patterns are sized in output pixels.</param>
    /// <param name="word">Whether the picture is a Word document's, whose EMF frames map as Word maps them (see EmfPlayer).</param>
    /// <param name="fonts">The fonts its text is measured with; the installed ones when null.</param>
    public static string? ToSvg(byte[] data, string idPrefix = "m", double? displayWidth = null, bool word = false, FontResolver? fonts = null) =>
        ToSvg(data, idPrefix, displayWidth, word, null, out _, fonts);

    /// <summary>
    /// The picture as an SVG document whose pattern and hatch brushes lie on the pixels of <paramref name="box"/> (see
    /// PixelBox); <paramref name="placed"/> tells whether the document has such brushes, which depend on the box.
    /// </summary>
    public static string? ToSvg(byte[] data, string idPrefix, double? displayWidth, bool word, PixelBox? box, out bool placed, FontResolver? fonts = null)
    {
        placed = false;
        try
        {
            if (EmfPlayer.IsEmf(data))
                return EmfPlayer.ToSvg(data, idPrefix, displayWidth, word, box, out placed, fonts);
            if (WmfPlayer.IsWmf(data))
                return WmfPlayer.ToSvg(data, idPrefix, displayWidth, box, out placed, fonts);
        }
        catch (Exception e) when (e is IndexOutOfRangeException or ArgumentException or InvalidOperationException or OverflowException)
        {
            placed = false;
        }
        return null;
    }

    public static string? ToDataUri(byte[] data, string idPrefix = "m", double? displayWidth = null, bool word = false) =>
        DataUri(ToSvg(data, idPrefix, displayWidth, word));

    public static string? DataUri(string? svg) =>
        svg != null ? "data:image/svg+xml;base64," + Convert.ToBase64String(System.Text.Encoding.UTF8.GetBytes(svg)) : null;
}
