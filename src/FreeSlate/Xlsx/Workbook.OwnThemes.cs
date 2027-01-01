using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate;

public sealed partial class Workbook
{
    /// <summary>
    /// Excel's own themes by the number a workbook names one with (defaultThemeVersion): that of Excel 2007, of 2013 and of 2023, with the colors from the second
    /// dark one on. A workbook that names one of them is shown in it whatever its theme part says, and without a part too; other numbers leave the theme to the
    /// part (measured: 0, 150000, 153222, 164011 and 202301), and so does a workbook that names none.
    /// </summary>
    static (string Heading, string Body, uint[] Colors)? OwnTheme(int? version) => version switch
    {
        123_820 or 124_226 => ("Cambria", "Calibri", [0x1F497D, 0xEEECE1, 0x4F81BD, 0xC0504D, 0x9BBB59, 0x8064A2, 0x4BACC6, 0xF79646, 0x0000FF, 0x800080]),
        166_925 => ("Calibri Light", "Calibri", [0x44546A, 0xE7E6E6, 0x4472C4, 0xED7D31, 0xA5A5A5, 0xFFC000, 0x5B9BD5, 0x70AD47, 0x0563C1, 0x954F72]),
        202_300 => ("Aptos Display", "Aptos Narrow", [0x0E2841, 0xE8E8E8, 0x156082, 0xE97132, 0x196B24, 0x0F9ED5, 0xA02B93, 0x4EA72E, 0x467886, 0x96607D]),
        _ => null,
    };

    (byte[]? Part, int Version, byte[] Shown)? themeShown;

    /// <summary>
    /// The markup of the theme Excel shows the workbook in: its part's, or, where the workbook names one of Excel's own themes and the part has other colors or fonts,
    /// the part's with those of that theme; null where the workbook neither has a part nor names one.
    /// </summary>
    internal byte[]? ThemeShown
    {
        get
        {
            var bytes = ThemePart is { } name ? Package.ReadBytes(name, keep: true) : null;
            if (DefaultThemeVersion is not { } version || OwnTheme(version) is not { } own)
                return bytes;
            if (themeShown is { } known && known.Part == bytes && known.Version == version)
                return known.Shown;
            var shown = bytes;
            try
            {
                var document = bytes == null ? XDocument.Parse(BlankTheme) : XDocument.Load(new MemoryStream(bytes, false));
                uint[] colors = [0xFFFFFF, 0, own.Colors[1], own.Colors[0], .. own.Colors[2..]];
                if (document.Root is { } theme && ThemeMarkup.Put(theme, colors, own.Heading, own.Body) || bytes == null)
                    shown = PackageParts.Bytes(document);
            }
            catch (System.Xml.XmlException)
            {
            }
            themeShown = (bytes, version, shown!);
            return shown;
        }
    }

    /// <summary>The theme's markup to change: as it is shown, and from now on the workbook's own, which names none of Excel's any more (Excel drops the number with the first change too).</summary>
    (string Part, XDocument Document) ThemeToChange()
    {
        var shown = ThemeShown;
        var name = ThemePart ?? MadeTheme();
        var document = shown == null ? Package.ReadXml(name) : XDocument.Load(new MemoryStream(shown, false));
        SetSetting("defaultThemeVersion", null);
        return (name, document);
    }
}
