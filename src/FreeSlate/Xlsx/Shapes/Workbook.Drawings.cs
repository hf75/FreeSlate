using System.Xml.Linq;
using FreeSlate.Drawing;

namespace FreeSlate;

public sealed partial class Workbook
{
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
                var theme = name == null ? Drawing.Theme.WordDefault() : Drawing.Theme.Load(Package.ReadXml(name), name);
                drawingColors = known = (bytes, new ColorContext(theme, new Dictionary<string, string>()));
            }
            return known.Colors;
        }
    }
}
