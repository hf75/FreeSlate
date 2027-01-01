using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx;

namespace FreeSlate.Drawing;

/// <summary>What workbooks and presentations read and change of the XML of a theme (a:theme): its name, its colors, its fonts and the files of their own these stand in.</summary>
static class ThemeMarkup
{
    /// <summary>The colors of a theme part in the order it lists them, by their places among those cells and shapes number (see Xlsx.Styles.StyleColor.FromTheme).</summary>
    public static readonly (string Name, int Place)[] SchemeColors =
        [("dk1", 1), ("lt1", 0), ("dk2", 3), ("lt2", 2), ("accent1", 4), ("accent2", 5), ("accent3", 6), ("accent4", 7), ("accent5", 8), ("accent6", 9), ("hlink", 10), ("folHlink", 11)];

    static XElement? Named(XElement parent, string name) => parent.Elements().FirstOrDefault(e => e.Name.LocalName == name);

    /// <summary>A piece of a theme: its colors (clrScheme), its fonts (fontScheme) or its effects (fmtScheme).</summary>
    public static XElement? Piece(XElement theme, string name) => theme.DescendantsAndSelf().FirstOrDefault(e => e.Name.LocalName == name);

    /// <summary>The theme a file has in its main part; null where it has none, or one without colors, fonts or effects.</summary>
    public static XElement? Of(OpcPackage package) =>
        package.FirstRelationship("/", "officeDocument") is { External: false } main && package.FirstRelationship(main.Target, "theme") is { External: false } link && package.Exists(link.Target)
        && package.ReadXml(link.Target).Root is { } theme && Piece(theme, "clrScheme") != null && Piece(theme, "fontScheme") != null && Piece(theme, "fmtScheme") != null ? theme : null;

    /// <summary>The colors of a scheme by their places (0xRRGGBB); those it does not say as they were.</summary>
    public static uint[] Colors(XElement scheme, IReadOnlyList<uint> had)
    {
        var colors = had.Count == 12 ? had.ToArray() : new uint[12];
        foreach (var (entry, place) in SchemeColors)
        {
            if (Named(scheme, entry)?.Elements().FirstOrDefault() is { } color && uint.TryParse((string?)color.Attribute("lastClr") ?? (string?)color.Attribute("val"), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var value))
                colors[place] = value & 0xFFFFFF;
        }
        return colors;
    }

    /// <summary>The font of headings (majorFont) or of all else (minorFont) a scheme names; null where it names none.</summary>
    public static string? Font(XElement fonts, string name) => Named(Named(fonts, name) ?? fonts, "latin") is { } latin && (string?)latin.Attribute("typeface") is { Length: > 0 } font ? font : null;

    /// <summary>Writes a name, twelve colors by their places and fonts, null for one that stays, into a theme.</summary>
    public static void Write(XElement theme, string name, IReadOnlyList<uint> colors, string? heading, string? body)
    {
        theme.SetAttributeValue("name", name);
        Put(theme, colors, heading, body);
    }

    /// <summary>Gives a theme twelve colors by their places and fonts, null for one that stays; whether that changed any.</summary>
    public static bool Put(XElement theme, IReadOnlyList<uint> colors, string? heading, string? body)
    {
        var changed = false;
        if (Piece(theme, "clrScheme") is { } scheme)
        {
            foreach (var (entry, place) in SchemeColors)
            {
                var hex = (colors[place] & 0xFFFFFF).ToString("X6", CultureInfo.InvariantCulture);
                // The window's own colors stay what they are where they are those already.
                if (Named(scheme, entry) is { } color && !hex.Equals((string?)(color.Elements().FirstOrDefault() is { } given ? given.Attribute("lastClr") ?? given.Attribute("val") : null), StringComparison.OrdinalIgnoreCase))
                {
                    color.ReplaceNodes(new XElement(color.Name.Namespace + "srgbClr", new XAttribute("val", hex)));
                    changed = true;
                }
            }
        }
        if (Piece(theme, "fontScheme") is { } list)
        {
            foreach (var (entry, font) in new[] { ("majorFont", heading), ("minorFont", body) })
            {
                if (font != null && Named(list, entry) is { } kind && Named(kind, "latin") is { } latin && (string?)latin.Attribute("typeface") != font)
                {
                    latin.SetAttributeValue("typeface", font);
                    latin.SetAttributeValue("panose", null);
                    changed = true;
                }
            }
        }
        return changed;
    }

    /// <summary>Takes a color in place of the pictures of a theme's fills, which the part that is to hold them has not.</summary>
    public static void Unpictured(XElement looks)
    {
        foreach (var picture in looks.Descendants().Where(e => e.Name.LocalName == "blipFill").ToList())
            picture.ReplaceWith(new XElement(picture.Name.Namespace + "solidFill", new XElement(picture.Name.Namespace + "schemeClr", new XAttribute("val", "phClr"))));
    }

    /// <summary>Puts pieces in the places of those a theme has.</summary>
    public static void Take(XElement theme, params IEnumerable<XElement> pieces)
    {
        foreach (var piece in pieces)
            Piece(theme, piece.Name.LocalName)?.ReplaceWith(new XElement(piece));
    }

    // ---- Colors, fonts and effects in files of their own

    public static string NameOf(ThemeScheme scheme) => scheme switch
    {
        ThemeScheme.Colors => "clrScheme",
        ThemeScheme.Fonts => "fontScheme",
        ThemeScheme.Effects => "fmtScheme",
        _ => throw new ArgumentOutOfRangeException(nameof(scheme), scheme, "A theme has colors, fonts and effects."),
    };

    /// <summary>A piece of a theme as a file of its own, under a name.</summary>
    public static byte[] Scheme(XElement theme, ThemeScheme scheme, string name)
    {
        var found = Piece(theme, NameOf(scheme)) ?? throw new InvalidDataException("The theme lacks a part.");
        return PackageParts.Bytes(new XDocument(new XElement(found.Name, new XAttribute(XNamespace.Xmlns + "a", found.Name.NamespaceName), new XAttribute("name", name), found.Elements())));
    }

    /// <summary>The piece of a theme such a file holds.</summary>
    /// <exception cref="InvalidDataException">The file holds none.</exception>
    public static XElement ReadScheme(ThemeScheme scheme, byte[] file)
    {
        XElement given;
        try
        {
            given = Xlsx.XmlData.XmlText.Read(file);
        }
        catch (FormatException e)
        {
            throw new InvalidDataException("The file is no XML.", e);
        }
        return given.Name.LocalName == NameOf(scheme) ? given : throw new InvalidDataException("The file holds no such part of a theme.");
    }
}
