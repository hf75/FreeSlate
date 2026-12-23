using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Xls;

/// <summary>
/// The palette of the versions before Excel 97 and how Excel finds the entry of a palette for a color given in full.
/// </summary>
static class XlsColors
{
    /// <summary>
    /// The colors 8 to 63 of a workbook of Excel 5.0 or older that has no palette of its own: those of today's but for
    /// nineteen, as Excel 16 writes them out when it opens such a file (measured).
    /// </summary>
    public static readonly uint[] Older = Changed(
        (24, 0x8080FF), (25, 0x802060), (26, 0xFFFFC0), (27, 0xA0E0E0), (28, 0x600080), (30, 0x0080C0), (31, 0xC0C0FF),
        (41, 0x69FFFF), (44, 0xA6CAF0), (45, 0xCC9CCC), (47, 0xE3E3E3), (50, 0x339933), (51, 0x999933), (52, 0x996633),
        (53, 0x996666), (56, 0x3333CC), (57, 0x336666), (60, 0x663300), (63, 0x424242));

    static uint[] Changed(params (int Index, uint Color)[] changes)
    {
        var colors = new uint[56];
        for (var i = 0; i < colors.Length; i++)
            colors[i] = Palette.Default[i + 8];
        foreach (var (index, color) in changes)
            colors[index - 8] = color;
        return colors;
    }

    /// <summary>
    /// The number (8 to 63) of the palette's color nearest to one given in full. Excel measures the distance by hue,
    /// luminance and saturation; grays have no hue. The weights are fitted: with them 145 of 149 colors get the number
    /// Excel 16 gives them (FA7D00 is 53, not 52; F2F2F2 is 47 where that is a light gray).
    /// </summary>
    public static int Nearest(uint color, uint[] palette)
    {
        var (hue, luminance, saturation) = Hls(color);
        var (best, distance) = (8, double.MaxValue);
        for (var i = 0; i < 56; i++)
        {
            var (h, l, s) = Hls(i < palette.Length ? palette[i] : Older[i]);
            var turn = Math.Abs(hue - h);
            turn = saturation == 0 || s == 0 ? 0 : Math.Min(turn, 1 - turn);
            var far = 2.25 * turn * turn + 0.45 * (saturation - s) * (saturation - s) + (luminance - l) * (luminance - l);
            if (far < distance - 1e-12)
                (best, distance) = (i + 8, far);
        }
        return best;
    }

    /// <summary>Hue, luminance and saturation of a color, each from 0 to 1.</summary>
    static (double Hue, double Luminance, double Saturation) Hls(uint color)
    {
        var (r, g, b) = ((color >> 16 & 0xFF) / 255.0, (color >> 8 & 0xFF) / 255.0, (color & 0xFF) / 255.0);
        var (most, least) = (Math.Max(r, Math.Max(g, b)), Math.Min(r, Math.Min(g, b)));
        var (sum, range) = (most + least, most - least);
        if (range == 0)
            return (0, sum / 2, 0);
        var hue = most == r ? (g - b) / range : most == g ? 2 + (b - r) / range : 4 + (r - g) / range;
        return ((hue + 6) % 6 / 6, sum / 2, sum <= 1 ? range / sum : range / (2 - sum));
    }
}
