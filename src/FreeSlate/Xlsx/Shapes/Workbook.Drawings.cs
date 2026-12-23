using System.Xml.Linq;
using FreeSlate.Drawing;

namespace FreeSlate;

public sealed partial class Workbook
{
    static readonly XNamespace ThemeNamespace = "http://schemas.openxmlformats.org/drawingml/2006/main";

    /// <summary>The theme of a workbook without a part for it: that of Excel's own new ones, whose body font is narrower than that of Word's (measured).</summary>
    static Theme UnnamedTheme()
    {
        XElement Font(string name, string typeface) => new(ThemeNamespace + name, new XElement(ThemeNamespace + "latin", new XAttribute("typeface", typeface)));
        return Drawing.Theme.WordDefault().WithOverride(new XElement(ThemeNamespace + "themeOverride",
            new XElement(ThemeNamespace + "fontScheme", new XAttribute("name", "Office"), Font("majorFont", "Aptos Display"), Font("minorFont", "Aptos Narrow"))));
    }

    (byte[]? Bytes, ColorContext Colors)? drawingColors;

    /// <summary>The colors, fonts and lists of looks of the workbook's theme, as drawings name them; read anew when the theme's part is another.</summary>
    internal ColorContext DrawingColors
    {
        get
        {
            var name = ThemePart;
            var bytes = name == null ? null : Package.ReadBytes(name, keep: true);
            if (drawingColors is not { } known || known.Bytes != bytes)
            {
                var theme = name == null ? UnnamedTheme() : Drawing.Theme.Load(Package.ReadXml(name), name);
                drawingColors = known = (bytes, new ColorContext(theme, new Dictionary<string, string>()));
            }
            return known.Colors;
        }
    }
}
