using System.Globalization;
using System.Text;
using FreeSlate.Drawing;
using FreeSlate.Rendering;
using FreeSlate.Xlsx.Slicers;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Painting;

using DrawingGradient = Drawing.GradientFill;
using DrawingStop = Drawing.GradientStop;

/// <summary>
/// The signs of the buttons in the headers of slicers and timelines: drawings of their own, as large and as strong as those
/// in pictures of Excel's window at 50 to 400 percent. Up to 100 percent all of a sign lies in its square of 16 pixels, with
/// lines of one; above that a margin is left, and the lines stay thin: one pixel up to 200 percent.
/// </summary>
abstract partial class SheetPainter
{
    /// <summary>The colors of a slicer's signs: of the lines, of the funnel's inside (null for the ground's) and of its cross; and those of the funnel while nothing is filtered, with how much of the ground they hide.</summary>
    readonly record struct SignColors(uint Line, uint? Inside, uint Cross, (uint Color, double Share) PaleLine, (uint Color, double Share)? PaleInside, (uint Color, double Share) PaleCross);

    static readonly SignColors
        OnLight = new(0x3A3A38, 0xFAFAFA, 0xED3D3B, (0x868686, 0.845), (0xECECEC, 0.7), (0x989898, 0.7)),
        OnGray = new(0x4D4D4D, 0xE0E0E0, 0x9F282B, (0x707070, 0.845), (0xECECEC, 0.7), (0x838383, 0.7)),
        OnDark = new(0xD4D4D4, null, 0xE94C4F, (0xD4D4D4, 0.7), null, (0xA0A0A0, 0.7));

    /// <summary>
    /// The colors of the signs of a slicer, and the ground they stand on. There are three kinds of them, by the luminance of
    /// the header's ground (measured with 52 colors and grays: 7B7B7B, 0000FF, 008000, C00000 and 4472C4 are dark, 7C7C7C,
    /// 808000, FF0000, FFC000, FFCC99 and D4D4D4 are gray, D6D6D6, 00FF00, FFFF00 and FFF2CC are light). Where the header has
    /// no ground of its own that of the whole counts, but only if the style has a format for the header at all. A ground of
    /// several colors counts as light.
    /// </summary>
    (SignColors Colors, RgbColor Ground) SignsOf(SlicerStyle style, CellFormat header)
    {
        if (header.Fill is not { Gradient: null, Pattern: FillPattern.Solid } fill)
            return (OnLight, White);
        var ground = Color(fill.Foreground, White);
        var luminance = 0.2126 * Linear(ground.R) + 0.7152 * Linear(ground.G) + 0.0722 * Linear(ground.B);
        return (style[SlicerStylePart.Header] == null || luminance >= 0.67 ? OnLight : luminance >= 0.2 ? OnGray : OnDark, ground);

        // The light of a part of an sRGB color (IEC 61966-2-1).
        static double Linear(double part) => part <= 0.04045 ? part / 12.92 : Math.Pow((part + 0.055) / 1.055, 2.4);
    }

    /// <summary>A color that hides a share of the ground below it.</summary>
    static RgbColor Over((uint Color, double Share) color, RgbColor ground)
    {
        var over = Rgb(color.Color);
        double Mixed(double own, double below) => own * color.Share + below * (1 - color.Share);
        return new RgbColor(Mixed(over.R, ground.R), Mixed(over.G, ground.G), Mixed(over.B, ground.B));
    }

    /// <summary>The path of a line through points of a sign's own square, which begins at a pixel of the device and is so many times as large.</summary>
    string Path(double x, double y, double scale, bool closed, params ReadOnlySpan<(double X, double Y)> points)
    {
        var path = new StringBuilder();
        foreach (var (px, py) in points)
        {
            path.Append(path.Length == 0 ? "M" : " L").Append(' ').Append(((x + px * scale) * Pt).ToString("0.####", CultureInfo.InvariantCulture))
                .Append(' ').Append(((y + py * scale) * Pt).ToString("0.####", CultureInfo.InvariantCulture));
        }
        return closed ? path.Append(" Z").ToString() : path.ToString();
    }

    /// <summary>
    /// The sign of the button that lets clicks choose several items: a list with a check mark before each of its three lines.
    /// While the button is pressed it has a ground of its own, through which a quarter of the header's shows, and dark lines.
    /// </summary>
    void SeveralSign((double Left, double Top, double Size) at, bool pressed, (SignColors Colors, RgbColor Ground) of)
    {
        var (x, y, scale) = (flow.X(at.Left, at.Size), at.Top, at.Size / 16);
        var paths = new List<PathItem>();
        if (pressed)
        {
            var (left, top, wide, high) = (Math.Round(x - 2.5 * scale), Math.Round(y - 5 * scale), Math.Round(21 * scale), Math.Round(23 * scale));
            DrawingStop Stop(double place, uint color) => new(place, Over((color, 0.75), of.Ground));
            // Read from its 23 rows at 100 percent: three light ones at the top, then evenly paler down to the last.
            Shape(new DrawingGradient([Stop(0.065, 0xFBEDB1), Stop(0.11, 0xF9E581), Stop(0.152, 0xF8E167), Stop(0.94, 0xFCF5EC)], 90, true, null, (0, 0, 0, 0), (0, 0, 0, 0), true), flow.X(left, wide), top, wide, high);
            paths.Add(new PathItem(Path(left, top, 1, true, (1, 0.5), (wide - 1, 0.5), (wide - 0.5, 1), (wide - 0.5, high - 1), (wide - 1, high - 0.5), (1, high - 0.5), (0.5, high - 1), (0.5, 1)), null, Rgb(0x999999), Pt));
        }
        var ink = Rgb(pressed ? OnLight.Line : of.Colors.Line);
        if (scale <= 1)
        {
            for (var row = 0; row < 15; row += 5)
            {
                paths.Add(new PathItem(Path(x, y, scale, false, (0.2, row + 2.2), (2.5, row + 4.5), (6.8, row + 0.2)), null, ink, Math.Max(1.1, 1.35 * scale) * Pt));
                var line = y + Math.Floor((row + 3) * scale);
                paths.Add(new PathItem(Path(0, 0, 1, true, (x + 8 * scale, line), (x + 16 * scale, line), (x + 16 * scale, line + 1), (x + 8 * scale, line + 1)), ink, null, 0));
            }
        }
        else
        {
            // In parts of a sign of 64 pixels.
            var part = scale / 4;
            var pen = Math.Max(1, 3 * part) * Pt;
            for (var row = 0.0; row < 40; row += 19.2)
            {
                paths.Add(new PathItem(Path(x, y, part, false, (4.4, row + 14.4), (11.4, row + 21), (27, row + 5)), null, ink, pen));
                paths.Add(new PathItem(Path(x, y, part, false, (32, row + 17.6), (61, row + 17.6)), null, ink, pen));
            }
        }
        items.Add(new PathsItem(paths));
    }

    /// <summary>The sign of the button that clears a slicer's filter: a funnel with a red cross; pale where nothing is filtered.</summary>
    void ClearSign((double Left, double Top, double Size) at, bool filtered, (SignColors Colors, RgbColor Ground) of)
    {
        var (x, y, scale) = (flow.X(at.Left, at.Size), at.Top, at.Size / 16);
        var (colors, ground) = of;
        var (line, cross) = filtered ? (Rgb(colors.Line), Rgb(colors.Cross)) : (Over(colors.PaleLine, ground), Over(colors.PaleCross, ground));
        RgbColor? inside = filtered ? colors.Inside is { } own ? Rgb(own) : null : colors.PaleInside is { } pale ? Over(pale, ground) : null;
        var paths = new List<PathItem>();
        if (scale <= 1)
        {
            if (inside != null)
                paths.Add(new PathItem(Path(x, y, scale, true, (0.5, 0.5), (15.5, 0.5), (15.5, 3.2), (9.8, 8.7), (6.5, 12), (6.5, 8.9), (0.5, 3.2)), inside, null, 0));
            // Lines of a pixel, also in a smaller sign.
            var pixel = 1 / scale;
            paths.AddRange(
            [
                new PathItem(Path(x, y, scale, true, (0, 0), (16, 0), (16, 3), (16 - pixel, 3), (16 - pixel, pixel), (pixel, pixel), (pixel, 3), (0, 3)), line, null, 0),
                new PathItem(Path(x, y, scale, false, (0.4, 3.1), (6.3, 8.7)), null, line, 1.3 * scale * Pt),
                new PathItem(Path(x, y, scale, false, (15.6, 3.1), (10.2, 8.2)), null, line, 1.3 * scale * Pt),
                new PathItem(Path(x, y, scale, true, (6, 8.6), (6 + pixel, 8.6), (6 + pixel, 16), (6, 16)), line, null, 0),
                new PathItem(Path(x, y, scale, false, (9.1, 9.1), (15.9, 15.9)), null, cross, 1.35 * scale * Pt),
                new PathItem(Path(x, y, scale, false, (15.9, 9.1), (9.1, 15.9)), null, cross, 1.35 * scale * Pt),
            ]);
        }
        else
        {
            // In parts of a sign of 64 pixels; the spout is closed only where there is room for it.
            var part = scale / 4;
            var pen = Math.Max(1, 2 * part) * Pt;
            if (inside != null)
                paths.Add(new PathItem(Path(x, y, part, true, (5, 5), (57, 5), (57, 15.5), (39.5, 33), (37, 43), (37, 59), (25, 59), (25, 35.5), (5, 15.5)), inside, null, 0));
            paths.Add(new PathItem(at.Size >= 28
                ? Path(x, y, part, false, (39.5, 33), (57, 15.5), (57, 5), (5, 5), (5, 15.5), (25, 35.5), (25, 59), (37, 59), (37, 43))
                : Path(x, y, part, false, (39.5, 33), (57, 15.5), (57, 5), (5, 5), (5, 15.5), (25, 35.5), (25, 59), (31, 59)), null, line, pen));
            var bars = Math.Max(1.25, 2 * part) * Pt;
            paths.Add(new PathItem(Path(x, y, part, false, (39, 39), (63, 63)), null, cross, bars));
            paths.Add(new PathItem(Path(x, y, part, false, (63, 39), (39, 63)), null, cross, bars));
        }
        items.Add(new PathsItem(paths));
    }

    /// <summary>The sign of the button that clears a timeline's filter: a small filled funnel with a cross, in the same colors on every ground.</summary>
    void ClearFunnel((double Left, double Top, double Size) at, bool filtered)
    {
        var (x, y, scale) = (flow.X(at.Left, at.Size), at.Top, at.Size / 15);
        var (funnel, cross) = filtered ? (Rgb(0x727272), Rgb(0xD65532)) : (Rgb(0xB8B8B8), Rgb(0xB7B7B7));
        items.Add(new PathsItem(
        [
            new PathItem(Path(x, y, scale, true, (0, 0), (11, 0), (11, 1.4), (7, 5.6), (7, 11), (4, 11), (4, 5.6), (0, 1.4)), funnel, null, 0),
            new PathItem(Path(x, y, scale, true, (5, 6), (6.3, 6), (6.3, 10), (5, 10)), White, null, 0),
            new PathItem(Path(x, y, scale, false, (7, 7.5), (14.5, 14.5)), null, cross, 1.5 * scale * Pt),
            new PathItem(Path(x, y, scale, false, (14.5, 7.5), (7, 14.5)), null, cross, 1.5 * scale * Pt),
        ]));
    }
}
