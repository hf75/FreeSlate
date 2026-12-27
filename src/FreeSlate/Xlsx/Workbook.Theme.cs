using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate;

public sealed partial class Workbook
{
    /// <summary>The colors of a theme part in the order it lists them, by their places among the workbook's.</summary>
    static readonly (string Name, int Place)[] SchemeColors =
        [("dk1", 1), ("lt1", 0), ("dk2", 3), ("lt2", 2), ("accent1", 4), ("accent2", 5), ("accent3", 6), ("accent4", 7), ("accent5", 8), ("accent6", 9), ("hlink", 10), ("folHlink", 11)];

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
            document.Root?.SetAttributeValue("name", value.Name);
            if (document.Root?.Descendants().FirstOrDefault(e => e.Name.LocalName == "clrScheme") is { } scheme)
            {
                foreach (var (entry, place) in SchemeColors)
                {
                    var hex = colors[place].ToString("X6", CultureInfo.InvariantCulture);
                    // The window's own colors stay what they are where they are those already.
                    if (Named(scheme, entry) is { } color && (string?)(color.Elements().FirstOrDefault() is { } given ? given.Attribute("lastClr") ?? given.Attribute("val") : null) != hex)
                        color.ReplaceNodes(new XElement(color.Name.Namespace + "srgbClr", new XAttribute("val", hex)));
                }
            }
            if (document.Root?.Descendants().FirstOrDefault(e => e.Name.LocalName == "fontScheme") is { } list)
            {
                foreach (var (entry, font) in new[] { ("majorFont", heading), ("minorFont", body) })
                {
                    if (font != null && Named(Named(list, entry), "latin") is { } latin && (string?)latin.Attribute("typeface") != font)
                    {
                        latin.SetAttributeValue("typeface", font);
                        latin.SetAttributeValue("panose", null);
                    }
                }
            }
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
        if (package.FirstRelationship("/", "officeDocument") is not { External: false } main || package.FirstRelationship(main.Target, "theme") is not { External: false } link || !package.Exists(link.Target)
            || package.ReadXml(link.Target).Root is not { } given || Part("clrScheme") is not { } scheme || Part("fontScheme") is not { } fonts || Part("fmtScheme") is not { } looks)
            throw new InvalidDataException("The file has no theme.");
        XElement? Part(string name) => given.Descendants().FirstOrDefault(e => e.Name.LocalName == name);
        string? Font(string name) => Named(Named(fonts, name) ?? fonts, "latin") is { } latin && (string?)latin.Attribute("typeface") is { Length: > 0 } font ? font : null;
        var colors = Theme.Colors.Count == 12 ? Theme.Colors.ToArray() : new uint[12];
        foreach (var (entry, place) in SchemeColors)
        {
            if (Named(scheme, entry)?.Elements().FirstOrDefault() is { } color && uint.TryParse((string?)color.Attribute("lastClr") ?? (string?)color.Attribute("val"), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var value))
                colors[place] = value & 0xFFFFFF;
        }
        // The colors, fonts and heights of everything that names the theme; then the theme's own part, as the file has it.
        Theme = new WorkbookTheme { Name = (string?)given.Attribute("name") ?? "", Colors = colors, HeadingFont = Font("majorFont"), BodyFont = Font("minorFont") };
        if (ThemePart is not { } name)
            return;
        foreach (var picture in looks.Descendants().Where(e => e.Name.LocalName == "blipFill").ToList())
            picture.ReplaceWith(new XElement(picture.Name.Namespace + "solidFill", new XElement(picture.Name.Namespace + "schemeClr", new XAttribute("val", "phClr"))));
        var document = Package.ReadXml(name);
        foreach (var piece in new[] { scheme, fonts, looks })
            document.Root!.Descendants().FirstOrDefault(e => e.Name.LocalName == piece.Name.LocalName)?.ReplaceWith(new XElement(piece));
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

    static string SchemeName(ThemeScheme scheme) => scheme switch
    {
        ThemeScheme.Colors => "clrScheme",
        ThemeScheme.Fonts => "fontScheme",
        ThemeScheme.Effects => "fmtScheme",
        _ => throw new ArgumentOutOfRangeException(nameof(scheme), scheme, "A theme has colors, fonts and effects."),
    };

    /// <summary>The colors, the fonts or the effects of the workbook's theme as a file of their own, such as Excel keeps in the folder of its themes (Page Layout, Colors, Customize Colors).</summary>
    /// <param name="scheme">What of the theme.</param>
    /// <param name="name">What Excel's lists call it.</param>
    public byte[] SaveThemeScheme(ThemeScheme scheme, string name)
    {
        ArgumentException.ThrowIfNullOrEmpty(name);
        var kind = SchemeName(scheme);
        var document = ThemePart is { } part ? Package.ReadXml(part) : XDocument.Parse(BlankTheme);
        var found = document.Descendants().FirstOrDefault(e => e.Name.LocalName == kind) ?? throw new InvalidDataException("The theme lacks a part.");
        var made = new XElement(found.Name, new XAttribute(XNamespace.Xmlns + "a", found.Name.NamespaceName), new XAttribute("name", name), found.Elements());
        return PackageParts.Bytes(new XDocument(made));
    }

    /// <summary>Gives the workbook's theme the colors, the fonts or the effects of such a file; cells, charts and shapes that name the theme follow.</summary>
    /// <exception cref="InvalidDataException">The file holds none.</exception>
    public void ApplyThemeScheme(ThemeScheme scheme, byte[] file)
    {
        ArgumentNullException.ThrowIfNull(file);
        XElement given;
        try
        {
            given = Xlsx.XmlData.XmlText.Read(file);
        }
        catch (FormatException e)
        {
            throw new InvalidDataException("The file is no XML.", e);
        }
        if (given.Name.LocalName != SchemeName(scheme))
            throw new InvalidDataException("The file holds no such part of a theme.");
        var theme = Theme;
        if (scheme == ThemeScheme.Colors)
        {
            var colors = theme.Colors.Count == 12 ? theme.Colors.ToArray() : new uint[12];
            foreach (var (entry, place) in SchemeColors)
            {
                if (Named(given, entry)?.Elements().FirstOrDefault() is { } color && uint.TryParse((string?)color.Attribute("lastClr") ?? (string?)color.Attribute("val"), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var value))
                    colors[place] = value & 0xFFFFFF;
            }
            Theme = theme with { Colors = colors };
        }
        else if (scheme == ThemeScheme.Fonts)
        {
            string? Font(string name) => Named(Named(given, name) ?? given, "latin") is { } latin && (string?)latin.Attribute("typeface") is { Length: > 0 } font ? font : null;
            Theme = theme with { HeadingFont = Font("majorFont") ?? theme.HeadingFont, BodyFont = Font("minorFont") ?? theme.BodyFont };
        }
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
