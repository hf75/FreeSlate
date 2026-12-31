using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Xlsx.Shapes;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate;

public sealed partial class Workbook : IDrawingHome
{
    static readonly XNamespace ThemeNamespace = "http://schemas.openxmlformats.org/drawingml/2006/main";

    /// <summary>The theme of a workbook without a part for it: that of Excel's own new ones, whose body font is narrower than that of Word's (measured).</summary>
    static Theme UnnamedTheme()
    {
        XElement Font(string name, string typeface) => new(ThemeNamespace + name, new XElement(ThemeNamespace + "latin", new XAttribute("typeface", typeface)));
        return Drawing.Theme.WordDefault().WithOverride(new XElement(ThemeNamespace + "themeOverride",
            new XElement(ThemeNamespace + "fontScheme", new XAttribute("name", "Office"), Font("majorFont", "Aptos Display"), Font("minorFont", "Aptos Narrow"))));
    }

    /// <summary>What the shapes in charts stand on, by the chart's part and how far in places are counted from (see <see cref="Xlsx.Shapes.ChartCanvas.Of"/>).</summary>
    internal Dictionary<(string Chart, long Inset), Xlsx.Shapes.ChartCanvas> Canvases { get; } = [];

    /// <summary>The number that was given last to a new object, of each sheet and of each chart on one by its number; none has 0.</summary>
    internal Dictionary<(Xlsx.Worksheet Sheet, int Chart), int> GivenNumbers { get; } = [];

    (byte[]? Bytes, ColorContext Colors)? drawingColors;

    /// <summary>What the workbook is told where it works on a chart of a slide; null for a workbook of its own.</summary>
    internal Xlsx.Charts.ChartHost? Host { get; set; }

    /// <summary>The colors, fonts and lists of looks of the workbook's theme, as drawings name them; read anew when the theme's part is another.</summary>
    internal ColorContext DrawingColors
    {
        get
        {
            if (Host is { } host)
                return host.Colors;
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

    ColorContext IDrawingHome.DrawingColors => DrawingColors;

    uint? IDrawingHome.Seen(StyleColor color) => Host != null ? Host.Seen(color) : Styles.Resolve(color);

    byte[]? IDrawingHome.PictureOf(string part, string relationship) =>
        Package.Relationship(part, relationship) is { External: false } link && Package.Exists(link.Target) ? Package.ReadBytes(link.Target) : null;

    string IDrawingHome.AddPicture(string part, byte[] picture) => Xlsx.Drawings.DrawingMarkup.AddPicture(Package, part, picture);
}
