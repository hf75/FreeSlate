using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Drawing;

namespace FreeSlate.Xlsx.Shapes;

/// <summary>What the colors of drawings say (ECMA-376 Part 1, 20.1.2.3), read and written as Excel does for macros.</summary>
static class DrawingColors
{
    static readonly XNamespace A = Dml.A;

    /// <summary>The theme's colors by the numbers macros have for them (MsoThemeColorIndex), from 1 on.</summary>
    static readonly string[] Names = ["dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink", "tx1", "bg1", "tx2", "bg2"];

    public static XElement Rgb(int color) => new(A + "srgbClr", new XAttribute("val", Hex(color)));

    static string Hex(int color) => (((color & 0xFF) << 16) | (color & 0xFF00) | ((color >> 16) & 0xFF)).ToString("X6", CultureInfo.InvariantCulture);

    /// <summary>A color of the theme by its number; null for a number that has none.</summary>
    public static XElement? Theme(int number) => number >= 1 && number <= Names.Length ? new XElement(A + "schemeClr", new XAttribute("val", Names[number - 1])) : null;

    /// <summary>The number of the theme's color, 0 for one that is none of the theme's.</summary>
    public static int ThemeNumber(XElement? color) => color?.Name.LocalName == "schemeClr" ? Array.IndexOf(Names, (string?)color.Attribute("val")) + 1 : 0;

    /// <summary>The colors Windows gives what it draws itself, from 67 on, as the boxes of notes may name them (measured on Windows 11).</summary>
    static readonly int[] OfWindows = [0xF0F0F0, 0, 0xFFFFFF, 0xA0A0A0, 0xD47800, 0, 0xC8C8C8, 0x373737, 0xFFFFFF, 0x646464, 0, 0xFFFFFF, 0, 0xE1FFFF];

    /// <summary>A color of the workbook's palette by its number as shapes count them, which the file keeps beside the color.</summary>
    /// <param name="ofNote">For the box of a note, which knows more colors of Windows.</param>
    public static XElement? Scheme(Workbook book, int number, bool ofNote = false)
    {
        // 0 to 7 are 8 to 15 once more, then the palette, black and white of the window and a dark grey (measured).
        int? color = number switch { >= 0 and < 8 => Of(number), >= 8 and < 64 => Of(number - 8), 64 => 0, 65 => 0xFFFFFF, 66 => 0x646464, >= 67 and <= 80 when ofNote => OfWindows[number - 67], _ => null };
        if (color is not { } rgb)
            return null;
        var made = Rgb(rgb);
        made.Add(new XAttribute(XNamespace.Xmlns + "mc", Dml.Mc.NamespaceName), new XAttribute(XNamespace.Xmlns + "a14", Dml.A14.NamespaceName), new XAttribute(Dml.Mc + "Ignorable", "a14"),
            new XAttribute(Dml.A14 + "legacySpreadsheetColorIndex", number.ToString(CultureInfo.InvariantCulture)));
        return made;
        int Of(int place) => FreeSlate.Xlsx.Vba.Colors.OfIndex(book, place + 1);
    }

    /// <summary>The number of the palette's color the file keeps with a color; null where it keeps none.</summary>
    public static int? SchemeNumber(XElement? color) => 
        (string?)color?.Attribute(Dml.A14 + "legacySpreadsheetColorIndex") is { } text && int.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out var number) ? number : null;

    /// <summary>
    /// The color as a number as RGB makes it. Tints and shades go through the exact curve of sRGB (IEC 61966-2-1) here: measured, accent1 156082 with a tint of 80, 60, 40 and 20 percent is
    /// 3D94A5, 6AB6C1, 8CD1D8 and so on, a unit away from what the plain power gives that renders them.
    /// </summary>
    public static int Value(ColorContext colors, XElement color)
    {
        var plain = new XElement(color.Name, color.Attributes());
        var value = colors.Resolve(plain);
        foreach (var part in color.Elements())
        {
            var amount = Dml.Number(part, "val", 100000) / 100000;
            value = part.Name.LocalName switch
            {
                "tint" => Curved(value, c => c * amount + 1 - amount),
                "shade" => Curved(value, c => c * amount),
                _ => ColorContext.ApplyTransforms(value, [part]),
            };
        }
        static int Byte(double part) => (int)Math.Round(Math.Clamp(part, 0, 1) * 255);
        return Byte(value.R) | Byte(value.G) << 8 | Byte(value.B) << 16;
    }

    static RgbColor Curved(RgbColor color, Func<double, double> change)
    {
        static double In(double c) => c <= 0.04045 ? c / 12.92 : Math.Pow((c + 0.055) / 1.055, 2.4);
        static double Out(double c) => c <= 0.0031308 ? c * 12.92 : 1.055 * Math.Pow(c, 1 / 2.4) - 0.055;
        double Through(double c) => Out(Math.Clamp(change(In(c)), 0, 1));
        return new RgbColor(Through(color.R), Through(color.G), Through(color.B), color.A);
    }

    static double Part(XElement? color, string name, double usual) => Dml.Number(color?.Element(A + name), "val", usual * 100000) / 100000;

    /// <summary>How much of a color is seen, 1 for all.</summary>
    public static double Alpha(XElement? color) => Part(color, "alpha", 1);

    /// <summary>The same color, seen in another part; the part is said last.</summary>
    public static void SetAlpha(XElement color, double alpha)
    {
        color.Elements(A + "alpha").Remove();
        if (alpha < 1)
            color.Add(Said("alpha", alpha));
    }

    static XElement Said(string name, double value) => new(A + name, new XAttribute("val", Dml.Text(value * 100000)));

    /// <summary>How much lighter (above 0) or darker (below) a color is made, by a tint or a shade.</summary>
    public static double Tint(XElement? color) => color?.Element(A + "tint") != null ? 1 - Part(color, "tint", 1) : Part(color, "shade", 1) - 1;

    /// <summary>How much brighter or darker the color is made, by its luminance.</summary>
    public static double Brightness(XElement? color) => Part(color, "lumOff", 0) is > 0 and var more ? more : Part(color, "lumMod", 1) - 1;

    /// <summary>The color with another tint: it stands before the brightness, whichever is set first (measured).</summary>
    public static void SetTint(XElement color, double tint)
    {
        color.Elements().Where(e => e.Name.LocalName is "tint" or "shade").Remove();
        if (tint != 0)
            color.AddFirst(Said(tint > 0 ? "tint" : "shade", 1 - Math.Abs(tint)));
    }

    public static void SetBrightness(XElement color, double brightness)
    {
        color.Elements().Where(e => e.Name.LocalName is "lumMod" or "lumOff").Remove();
        if (brightness == 0)
            return;
        XElement[] parts = brightness > 0 ? [Said("lumMod", 1 - brightness), Said("lumOff", brightness)] : [Said("lumMod", 1 + brightness)];
        if (color.Element(A + "alpha") is { } alpha)
            alpha.AddBeforeSelf(parts);
        else
            color.Add(parts);
    }
}

/// <summary>A color where something drawn says one, or would: a fill's, a line's, a shadow's.</summary>
/// <param name="place">Whose color it is.</param>
/// <param name="read">The color as it is said, or as the style gives it; null for none.</param>
/// <param name="write">Puts a color in its place; called within a change.</param>
/// <param name="otherwise">What the color is told to be where none is said; null for one that is of several sorts.</param>
sealed class ColorSlot(FormatPlace place, Func<XElement?> read, Action<XElement> write, int? otherwise = 0xFFFFFF)
{
    public FormatPlace Place => place;

    /// <summary>The color's element; null where there is none.</summary>
    public XElement? Element => read();

    /// <summary>The color as RGB makes it; null where there is none and nothing is told in its place.</summary>
    public int? Value => Element is { } color ? DrawingColors.Value(place.Colors, color) : otherwise;

    /// <summary>Gives the color anew; how much of it is seen stays.</summary>
    public void Set(XElement color) => place.Change(() =>
    {
        if (Element is { } old)
            DrawingColors.SetAlpha(color, DrawingColors.Alpha(old));
        write(color);
    });

    /// <summary>Changes what is said of the color.</summary>
    public void Alter(Action<XElement> change) => place.Change(() =>
    {
        var color = Element is { } old ? new XElement(old) : DrawingColors.Rgb(otherwise ?? 0);
        change(color);
        write(color);
    });
}
