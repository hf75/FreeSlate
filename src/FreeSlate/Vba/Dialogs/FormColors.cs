using FreeSlate.Drawing;

namespace FreeSlate.Vba.Dialogs;

/// <summary>The colors controls are drawn in.</summary>
static class FormColors
{
    internal const uint White = 0xFFFFFF, Black = 0, Face = 0xF0F0F0, Light = 0xE3E3E3, Shadow = 0xA0A0A0, Dark = 0x696969, Frame = 0x646464, Chosen = 0x0078D4;

    /// <summary>The ground of a text that is selected, behind letters that stay as they are (measured).</summary>
    internal const uint Selected = 0x9BCAEE;

    /// <summary>The colors of the system by their numbers, as Windows 11 has them in its light appearance, 0xRRGGBB: a dialog looks the same wherever the engine runs.</summary>
    static readonly uint[] system =
    [
        0xC8C8C8, 0x000000, 0x99B4D1, 0xBFCDDB, Face, White, Frame, Black, Black, Black, 0xB4B4B4, 0xF4F7FC, 0xABABAB, Chosen, White, Face,
        Shadow, 0x6D6D6D, Black, Black, White, Dark, Light, Black, 0xFFFFE1, Face, 0x0066CC, 0xB9D1EA, 0xD7E4F2, Chosen, Face,
    ];

    /// <summary>A color as programs give it, as 0xRRGGBB: one of the system, else red in the lowest byte.</summary>
    internal static uint Of(int color)
    {
        if (color < 0)
            return (color & 0xFF) is var number && number < system.Length ? system[number] : Black;
        return (uint)((color & 0xFF) << 16 | color & 0xFF00 | color >> 16 & 0xFF);
    }

    internal static RgbColor Rgb(uint color) => new((color >> 16 & 0xFF) / 255.0, (color >> 8 & 0xFF) / 255.0, (color & 0xFF) / 255.0);
}
