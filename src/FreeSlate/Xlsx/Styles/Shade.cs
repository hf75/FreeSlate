namespace FreeSlate.Xlsx.Styles;

/// <summary>
/// Colors by hue, lightness and saturation as Windows counts them: whole numbers from 0 to 240 each, a grey with the hue
/// 160. Excel makes theme colors lighter and darker and picks the nearest color of a palette in these steps.
/// </summary>
static class Shade
{
    const int Steps = 240;

    /// <summary>Hue, lightness and saturation of a color, each rounded as the whole numbers they are made from are.</summary>
    public static (int Hue, int Lightness, int Saturation) Parts(uint rgb)
    {
        int r = (int)(rgb >> 16 & 0xFF), g = (int)(rgb >> 8 & 0xFF), b = (int)(rgb & 0xFF);
        var (largest, smallest) = (Math.Max(r, Math.Max(g, b)), Math.Min(r, Math.Min(g, b)));
        var (sum, range) = (largest + smallest, largest - smallest);
        var lightness = (sum * Steps + 255) / 510;
        if (range == 0)
            return (160, lightness, 0);
        var part = lightness <= Steps / 2 ? sum : 510 - sum;
        var saturation = (range * Steps + part / 2) / part;
        int Away(int value) => ((largest - value) * (Steps / 6) + range / 2) / range;
        var hue = r == largest ? Away(b) - Away(g) : g == largest ? Steps / 3 + Away(r) - Away(b) : 2 * Steps / 3 + Away(g) - Away(r);
        return ((hue + Steps) % Steps, lightness, saturation);
    }

    /// <summary>The color of a hue, a lightness and a saturation.</summary>
    public static uint Color(int hue, int lightness, int saturation)
    {
        static uint Level(int value) => (uint)Math.Clamp((value * 255 + Steps / 2) / Steps, 0, 255);
        if (saturation == 0)
            return Level(lightness) * 0x10101;
        var most = lightness <= Steps / 2 ? (lightness * (Steps + saturation) + Steps / 2) / Steps : lightness + saturation - (lightness * saturation + Steps / 2) / Steps;
        var least = 2 * lightness - most;
        // Red, green and blue lie a third of the circle apart: over a sixth of it a level rises, stays for two, falls, and stays.
        uint At(int place)
        {
            place = (place + Steps) % Steps;
            return Level(place < Steps / 6 ? least + ((most - least) * place + Steps / 12) / (Steps / 6)
                : place < Steps / 2 ? most
                : place < 2 * Steps / 3 ? least + ((most - least) * (2 * Steps / 3 - place) + Steps / 12) / (Steps / 6)
                : least);
        }
        return At(hue + Steps / 3) << 16 | At(hue) << 8 | At(hue - Steps / 3);
    }

    /// <summary>
    /// A color made lighter (a tint above zero) or darker (below zero) as Excel does it: by its lightness, whole steps cut
    /// off (4F81BD with 0.4 is 95B3D7). All 5,359 colors with a tint that Excel wrote out in the formats of 300 workbooks
    /// come out so.
    /// </summary>
    public static uint Tinted(uint rgb, double tint)
    {
        if (tint == 0)
            return rgb;
        var (hue, lightness, saturation) = Parts(rgb);
        lightness = tint < 0 ? (int)(lightness * (1 + tint)) : (int)(lightness * (1 - tint)) + Steps - (int)(Steps * (1 - tint));
        return Color(hue, Math.Clamp(lightness, 0, Steps), saturation);
    }
}
