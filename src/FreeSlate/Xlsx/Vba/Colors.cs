using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Vba;

/// <summary>
/// Colors as macros know them: a number with red in its lowest byte (what RGB gives), or an index from 1 to 56 into the palette of the workbook, whose first colors stand behind the eight the file
/// format begins with.
/// </summary>
static class Colors
{
    /// <summary>xlColorIndexAutomatic and xlColorIndexNone.</summary>
    public const int Automatic = -4105, None = -4142;

    /// <summary>How many colors the palette has.</summary>
    public const int Count = 56;

    /// <summary>The number of a color given as red, green and blue (0xRRGGBB), and the other way round.</summary>
    public static int Turned(uint color) => (int)((color & 0xFF) << 16 | color & 0xFF00 | color >> 16 & 0xFF);

    /// <summary>The number of a color a format or a sheet has, whatever it names: the palette, the theme.</summary>
    public static int Of(Workbook book, StyleColor color) => Turned(book.Styles.Resolve(color) ?? 0);

    /// <summary>A color of a macro as a format has it.</summary>
    public static StyleColor From(int number) => StyleColor.FromRgb((uint)Turned((uint)number));

    /// <summary>The number of a color of the palette.</summary>
    /// <param name="book">The workbook.</param>
    /// <param name="index">1 to 56.</param>
    public static int OfIndex(Workbook book, int index) => Turned(book.Styles.IndexedColors[index + 7]);

    /// <summary>The index of the palette's color next to another: the first of those as near.</summary>
    /// <param name="book">The workbook.</param>
    /// <param name="color">The color as macros number it.</param>
    public static int Nearest(Workbook book, int color)
    {
        var (best, least) = (1, int.MaxValue);
        var (red, green, blue) = (color & 0xFF, color >> 8 & 0xFF, color >> 16 & 0xFF);
        for (var index = 1; index <= Count; index++)
        {
            var other = OfIndex(book, index);
            var (r, g, b) = ((other & 0xFF) - red, (other >> 8 & 0xFF) - green, (other >> 16 & 0xFF) - blue);
            var distance = r * r + g * g + b * b;
            if (distance < least)
                (best, least) = (index, distance);
        }
        return best;
    }
}
