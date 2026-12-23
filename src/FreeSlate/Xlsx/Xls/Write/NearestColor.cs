using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Xls;

/// <summary>
/// The colors of a palette of 56 that Excel takes for colors the palette does not have: what programs before Excel 2007
/// show. Later ones read the color itself from a record beside.
/// </summary>
/// <remarks>
/// Excel compares hue, lightness and saturation as Windows counts them, in 240 steps each, a grey with the hue 160, and
/// takes the color for which 6 dH² + 3 dL² + dS² is the least, the first of several; the hue does not close to a circle.
/// A grey (red, green and blue at most 10 apart) goes to the grey nearest by red, green and blue. Measured with 5,900
/// colors on Excel's palette and on one of random colors. Excel has neighbors of its own for some colors it offered in
/// 2007 and later (<see cref="Offered"/>); they are not nearer by any measure.
/// </remarks>
sealed class NearestColor
{
    readonly uint[] palette;
    readonly (int Hue, int Lightness, int Saturation)[] parts;
    readonly bool own;
    readonly Dictionary<uint, int> known = [];

    /// <param name="palette">The 64 colors by their index; those from 8 on are the palette.</param>
    public NearestColor(IReadOnlyList<uint> palette)
    {
        this.palette = [.. palette.Take(64)];
        parts = Array.ConvertAll(this.palette, Shade.Parts);
        own = !this.palette.AsSpan(8).SequenceEqual(Palette.Default.Skip(8).ToArray());
    }

    /// <summary>Whether the palette is another than Excel's own, so that the file has to say it.</summary>
    public bool IsOwn => own;

    /// <summary>The index, from 8 to 63, of the color nearest to one of red, green and blue.</summary>
    public int this[uint rgb]
    {
        get
        {
            rgb &= 0xFFFFFF;
            if (!known.TryGetValue(rgb, out var index))
                known[rgb] = index = Find(rgb);
            return index;
        }
    }

    /// <summary>How many of the colors asked for so far the palette does not have.</summary>
    public int Inexact => known.Count(c => palette[c.Value] != c.Key);

    int Find(uint rgb)
    {
        var same = Array.IndexOf(palette, rgb, 8);
        if (same >= 8)
            return same;
        if (!own && Offered.TryGetValue(rgb, out var neighbor))
            return neighbor;
        if (IsGrey(rgb) && Plain(rgb, true) is > 0 and var grey)
            return grey;
        var (best, least) = (0, long.MaxValue);
        var (hue, lightness, saturation) = Shade.Parts(rgb);
        for (var i = 8; i < palette.Length; i++)
        {
            var (h, l, s) = parts[i];
            long distance = 6 * (hue - h) * (hue - h) + 3 * (lightness - l) * (lightness - l) + (saturation - s) * (saturation - s);
            if (distance < least)
                (best, least) = (i, distance);
        }
        return best;
    }

    /// <summary>
    /// Colors of the picker with the places in Excel's palette it writes for them: of Excel 2007, and those later versions
    /// make of the same theme (all of them were asked for).
    /// </summary>
    static readonly Dictionary<uint, int> Offered = new()
    {
        [0xF2F2F2] = 22, [0xBFBFBF] = 55, [0x948A54] = 19, [0x1F497D] = 56, [0x4F81BD] = 62, [0x95B3D7] = 30, [0xF2DCDB] = 45, [0xEBF1DE] = 42, [0x4F6228] = 17,
        [0x8064A2] = 36, [0x92D050] = 50, [0x7030A0] = 36,
        [0xC5D9F1] = 31, [0x538DD5] = 62, [0x16365C] = 18, [0xDCE6F1] = 31, [0xB8CCE4] = 44, [0x244062] = 18, [0x963634] = 60, [0xD8E4BC] = 11, [0xC4D79B] = 11,
        [0xE4DFEC] = 46, [0xCCC0DA] = 46, [0xB1A0C7] = 36, [0x60497A] = 36, [0x403151] = 28, [0x215967] = 21, [0xFCD5B4] = 51, [0xFABF8F] = 52,
    };

    /// <summary>
    /// The index of the color a tab gets: the one with the least difference in red, green and blue together, of a grey the
    /// nearest grey (92D050 goes to 99CC00, 1F4E78 to 003366). So for all of 341 colors.
    /// </summary>
    public int Plain(uint rgb) => IsGrey(rgb) && Plain(rgb, true) is > 0 and var grey ? grey : Plain(rgb, false);

    int Plain(uint rgb, bool grey)
    {
        var (best, least) = (0, int.MaxValue);
        for (var i = 8; i < palette.Length; i++)
        {
            if (grey && !IsGrey(palette[i]))
                continue;
            var distance = Apart(rgb, palette[i]);
            if (distance < least)
                (best, least) = (i, distance);
        }
        return best;
    }

    /// <summary>The differences in red, green and blue together.</summary>
    public static int Apart(uint a, uint b) => Apart(a, b, 16) + Apart(a, b, 8) + Apart(a, b, 0);

    static int Apart(uint a, uint b, int shift) => Math.Abs((int)(a >> shift & 0xFF) - (int)(b >> shift & 0xFF));

    static (int Largest, int Smallest) Ends(uint rgb)
    {
        int r = (int)(rgb >> 16 & 0xFF), g = (int)(rgb >> 8 & 0xFF), b = (int)(rgb & 0xFF);
        return (Math.Max(r, Math.Max(g, b)), Math.Min(r, Math.Min(g, b)));
    }

    /// <summary>Whether red, green and blue are as good as the same.</summary>
    public static bool IsGrey(uint rgb) => Ends(rgb) is var (largest, smallest) && largest - smallest <= 10;
}
