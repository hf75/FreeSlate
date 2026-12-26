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
                name = PackageParts.Sibling(part, "theme/theme1.xml");
                SheetParts.Add(Package, part, name, Encoding.UTF8.GetBytes(BlankTheme), OfficeProperties + "relationships/theme", "application/vnd.openxmlformats-officedocument.theme+xml");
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
}
