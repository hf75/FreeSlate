using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate;

public sealed partial class Workbook
{
    string? ThemePart => Package.FirstRelationship(part, "theme") is { External: false } relationship && Package.Exists(relationship.Target) ? relationship.Target : null;

    /// <summary>The colors, fonts and effects of the workbook's theme as a chart keeps them that is to look the same in other workbooks; null where it has none.</summary>
    internal XElement? ThemeOverride()
    {
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        return ThemePart is { } name && Package.ReadXml(name).Root?.Element(a + "themeElements") is { } elements
            ? new XElement(a + "themeOverride", new XAttribute(XNamespace.Xmlns + "a", a.NamespaceName), elements.Elements().Where(e => e.Name.LocalName is "clrScheme" or "fontScheme" or "fmtScheme")) : null;
    }

    /// <summary>
    /// The workbook's theme. Another one changes every color and font of cells, charts and shapes that names the theme;
    /// columns count in digits of the body font, and rows are fitted anew.
    /// </summary>
    public WorkbookTheme Theme
    {
        get => new()
        {
            Name = ThemePart is { } name ? (string?)Package.ReadXml(name).Root?.Attribute("name") ?? "" : "", Colors = [.. Styles.ThemeColors],
            HeadingFont = Styles.MajorFont, BodyFont = Styles.MinorFont,
        };
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            if (value.Colors.Count != 12)
                throw new ArgumentException("A theme has twelve colors.", nameof(value));
            var (heading, body) = (value.HeadingFont, value.BodyFont);
            if (heading is { Length: 0 } || body is { Length: 0 })
                throw new ArgumentException("A theme names its fonts.", nameof(value));
            var (had, colors) = (Theme, value.Colors.Select(c => c & 0xFFFFFF).ToArray());
            var fonts = (heading ?? had.HeadingFont) != had.HeadingFont || (body ?? had.BodyFont) != had.BodyFont;
            if (!fonts && value.Name == had.Name && colors.AsSpan().SequenceEqual([.. had.Colors]))
                return;
            if (ThemePart is not { } name)
            {
                name = MadeTheme();
                // Without a theme part the fonts are those Excel begins with: the ones not given are written as such.
                (heading, body) = (heading ?? "Aptos Display", body ?? "Aptos Narrow");
                fonts = true;
            }
            var document = Package.ReadXml(name);
            if (document.Root is { } theme)
                ThemeMarkup.Write(theme, value.Name, colors, heading, body);
            Package.Replace(name, PackageParts.Bytes(document));
            var digit = DefaultDigit;
            if (fonts)
                Hold();
            Styles.SetTheme(colors, heading ?? had.HeadingFont, body ?? had.BodyFont);
            if (fonts)
                Refont(digit);
            Touched();
        }
    }

    /// <summary>
    /// Gives the workbook the theme of a file (Page Layout, Themes, Browse for Themes): a theme file (.thmx), or a workbook, document or presentation that has one. Colors and fonts change with it as
    /// with <see cref="Theme"/>, and the lines, fills and effects shapes take from the theme. Pictures in the theme's backgrounds, which nothing in a workbook shows, are left out.
    /// </summary>
    /// <param name="file">The bytes of the file.</param>
    /// <exception cref="InvalidDataException">The file is no such file, or has no theme.</exception>
    public void ApplyTheme(byte[] file)
    {
        ArgumentNullException.ThrowIfNull(file);
        var package = Opc.OpcPackage.Open(file);
        var given = ThemeMarkup.Of(package) ?? throw new InvalidDataException("The file has no theme.");
        var (scheme, fonts, looks) = (ThemeMarkup.Piece(given, "clrScheme")!, ThemeMarkup.Piece(given, "fontScheme")!, ThemeMarkup.Piece(given, "fmtScheme")!);
        // The colors, fonts and heights of everything that names the theme; then the theme's own part, as the file has it.
        Theme = new WorkbookTheme
        {
            Name = (string?)given.Attribute("name") ?? "", Colors = ThemeMarkup.Colors(scheme, Theme.Colors), HeadingFont = ThemeMarkup.Font(fonts, "majorFont"), BodyFont = ThemeMarkup.Font(fonts, "minorFont"),
        };
        if (ThemePart is not { } name)
            return;
        ThemeMarkup.Unpictured(looks);
        var document = Package.ReadXml(name);
        ThemeMarkup.Take(document.Root!, scheme, fonts, looks);
        Package.Replace(name, PackageParts.Bytes(document));
        Touched();
    }

    /// <summary>Adds the theme new workbooks begin with.</summary>
    string MadeTheme()
    {
        var name = PackageParts.Sibling(part, "theme/theme1.xml");
        SheetParts.Add(Package, part, name, Encoding.UTF8.GetBytes(BlankTheme), OfficeProperties + "relationships/theme", "application/vnd.openxmlformats-officedocument.theme+xml");
        return name;
    }

    // ---- Colors, fonts and effects in files of their own

    /// <summary>The colors, the fonts or the effects of the workbook's theme as a file of their own, such as Excel keeps in the folder of its themes (Page Layout, Colors, Customize Colors).</summary>
    /// <param name="scheme">What of the theme.</param>
    /// <param name="name">What Excel's lists call it.</param>
    public byte[] SaveThemeScheme(ThemeScheme scheme, string name)
    {
        ArgumentException.ThrowIfNullOrEmpty(name);
        return ThemeMarkup.Scheme((ThemePart is { } part ? Package.ReadXml(part) : XDocument.Parse(BlankTheme)).Root!, scheme, name);
    }

    /// <summary>Gives the workbook's theme the colors, the fonts or the effects of such a file; cells, charts and shapes that name the theme follow.</summary>
    /// <exception cref="InvalidDataException">The file holds none.</exception>
    public void ApplyThemeScheme(ThemeScheme scheme, byte[] file)
    {
        ArgumentNullException.ThrowIfNull(file);
        var given = ThemeMarkup.ReadScheme(scheme, file);
        var theme = Theme;
        if (scheme == ThemeScheme.Colors)
            Theme = theme with { Colors = ThemeMarkup.Colors(given, theme.Colors) };
        else if (scheme == ThemeScheme.Fonts)
            Theme = theme with { HeadingFont = ThemeMarkup.Font(given, "majorFont") ?? theme.HeadingFont, BodyFont = ThemeMarkup.Font(given, "minorFont") ?? theme.BodyFont };
        var part = ThemePart ?? MadeTheme();
        var document = Package.ReadXml(part);
        document.Descendants().FirstOrDefault(e => e.Name == given.Name)?.ReplaceWith(new XElement(given));
        Package.Replace(part, PackageParts.Bytes(document));
        Touched();
    }

    // ---- What new shapes look like

    /// <summary>What the theme says new shapes ("spDef"), lines ("lnDef") or text boxes ("txDef") look like; null where it leaves that to Excel.</summary>
    internal XElement? ObjectDefault(string kind) =>
        ThemePart is { } name ? Package.ReadXml(name).Root?.Elements().FirstOrDefault(e => e.Name.LocalName == "objectDefaults")?.Elements().FirstOrDefault(e => e.Name.LocalName == kind) : null;

    internal void SetObjectDefault(XElement look)
    {
        var name = ThemePart ?? MadeTheme();
        var document = Package.ReadXml(name);
        var a = document.Root!.Name.Namespace;
        if (document.Root.Element(a + "objectDefaults") is not { } defaults)
            document.Root.Element(a + "themeElements")!.AddAfterSelf(defaults = new XElement(a + "objectDefaults"));
        defaults.Element(look.Name)?.Remove();
        string[] order = ["spDef", "lnDef", "txDef"];
        var place = Array.IndexOf(order, look.Name.LocalName);
        if (defaults.Elements().LastOrDefault(e => Array.IndexOf(order, e.Name.LocalName) is >= 0 and var other && other < place) is { } before)
            before.AddAfterSelf(look);
        else
            defaults.AddFirst(look);
        Package.Replace(name, PackageParts.Bytes(document));
        Touched();
    }
}
