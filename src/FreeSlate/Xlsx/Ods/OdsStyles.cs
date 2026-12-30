using System.Xml.Linq;

namespace FreeSlate.Xlsx.Ods;

/// <summary>A condition of a style that applies another style where it holds (style:map).</summary>
sealed record OdsMap(string Condition, string ApplyStyle, string? BaseCell);

/// <summary>
/// A style of an OpenDocument file: its family (table-cell, table-column, table-row, table, text, graphic …), the
/// style it is built on, the data style a cell style formats numbers with, and its properties by kind
/// ("cell", "paragraph", "text", "column", "row", "table", "graphic"), each keyed by its qualified name ("fo:color").
/// </summary>
sealed class OdsStyle(string name, string family)
{
    public string Name { get; } = name;
    public string Family { get; } = family;
    public string? Parent { get; init; }
    public string? DataStyle { get; init; }
    public string? DisplayName { get; init; }

    /// <summary>The master page a table style prints its table on.</summary>
    public string? MasterPage { get; init; }

    /// <summary>Whether the style is one of the document's named styles (office:styles), not an automatic one.</summary>
    public bool Common { get; init; }

    public Dictionary<string, Dictionary<string, string>> Properties { get; } = new(StringComparer.Ordinal);
    public List<OdsMap> Maps { get; } = [];

    public string? Get(string kind, string name) => Properties.TryGetValue(kind, out var set) && set.TryGetValue(name, out var value) ? value : null;
}

/// <summary>A data style: how a cell shows numbers, dates, times, logical values or texts (number:*-style).</summary>
sealed class OdsDataStyle(string name, string kind, XElement element)
{
    public string Name { get; } = name;

    /// <summary>number, currency, percentage, date, time, boolean, text.</summary>
    public string Kind { get; } = kind;

    public XElement Element { get; } = element;
    public List<OdsMap> Maps { get; } = [];
}

/// <summary>
/// The styles of a document: those of styles.xml (named and automatic) and the automatic styles of content.xml, the
/// default style of each family, the data styles and the fonts the document declares. Automatic styles of
/// content.xml and of styles.xml live apart (the same name may mean different styles in both); cells use content's.
/// </summary>
sealed class OdsStyles
{
    /// <summary>Whether the file is neither Excel's nor this engine's: then its formats are what LibreOffice takes them for.</summary>
    public bool ByOthers { get; set; }

    /// <summary>The codes made of dates that stand in the order of the reader's language (see <see cref="OdsNumberFormats"/>).</summary>
    public HashSet<string> Dates { get; } = new(StringComparer.Ordinal);

    readonly Dictionary<string, OdsStyle> common = new(StringComparer.Ordinal);
    readonly Dictionary<string, OdsStyle> automatic = new(StringComparer.Ordinal);

    readonly Dictionary<string, OdsStyle> defaults = new(StringComparer.Ordinal);

    /// <summary>The automatic text styles of styles.xml, which its master pages' headers and footers use.</summary>
    readonly Dictionary<string, OdsStyle> pages = new(StringComparer.Ordinal);
    readonly Dictionary<string, OdsDataStyle> dataStyles = new(StringComparer.Ordinal);
    readonly Dictionary<string, OdsDataStyle> commonDataStyles = new(StringComparer.Ordinal);

    /// <summary>The fonts declared by name: the family they stand for and its kind (roman, swiss, modern, script, decorative, system).</summary>
    public Dictionary<string, (string Family, string? Generic, string? Pitch)> Fonts { get; } = new(StringComparer.Ordinal);

    /// <summary>The page layouts and master pages of styles.xml, by name.</summary>
    public Dictionary<string, XElement> PageLayouts { get; } = new(StringComparer.Ordinal);
    public Dictionary<string, XElement> MasterPages { get; } = new(StringComparer.Ordinal);

    public IEnumerable<OdsStyle> CommonStyles => common.Values;

    /// <summary>The style of a family by name: an automatic style of content.xml before a named one.</summary>
    public OdsStyle? Find(string? name, string family)
    {
        if (name == null)
            return null;
        if (automatic.TryGetValue(Key(name, family), out var style))
            return style;
        return Named(name, family);
    }

    /// <summary>A text style of a header or footer by name.</summary>
    public OdsStyle? Page(string? name) => name == null ? null : pages.TryGetValue(name, out var style) ? style : Named(name, "text");

    public OdsStyle? Named(string name, string family) => common.TryGetValue(Key(name, family), out var style) ? style : null;

    public OdsStyle? Default(string family) => defaults.TryGetValue(family, out var style) ? style : null;

    public OdsDataStyle? DataStyle(string? name) =>
        name == null ? null : dataStyles.TryGetValue(name, out var style) ? style : commonDataStyles.TryGetValue(name, out style) ? style : null;

    static string Key(string name, string family) => family + "\n" + name;

    /// <summary>Reads the font declarations and styles of a part: office:font-face-decls, office:styles, office:automatic-styles, office:master-styles.</summary>
    public void Read(XElement root, bool content)
    {
        foreach (var section in root.Elements())
        {
            if (section.Name.Namespace != OdsNs.XOffice)
                continue;
            switch (section.Name.LocalName)
            {
                case "font-face-decls":
                    ReadFonts(section);
                    break;
                case "styles":
                    ReadStyles(section, common: true, content);
                    break;
                case "automatic-styles":
                    ReadStyles(section, common: false, content);
                    break;
                case "master-styles":
                    foreach (var master in section.Elements(OdsNs.XStyle + "master-page"))
                    {
                        if ((string?)master.Attribute(OdsNs.XStyle + "name") is { } name)
                            MasterPages.TryAdd(name, master);
                    }
                    break;
            }
        }
    }

    /// <summary>The families to take one after the other for a declared one a computer lacks.</summary>
    public Dictionary<string, List<string>> StandIns { get; } = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>
    /// Whether a font is the family its declaration names, or the family a style names itself, as the standard has it: LibreOffice
    /// declares Arial a second time as "Arial1". Excel takes the declaration's own name and no family (measured), and so its own files say it.
    /// </summary>
    public bool ByFamily { get; init; }

    void ReadFonts(XElement decls)
    {
        foreach (var face in decls.Elements(OdsNs.XStyle + "font-face"))
        {
            if ((string?)face.Attribute(OdsNs.XStyle + "name") is not { } name)
                continue;
            var family = (string?)face.Attribute(OdsNs.XSvg + "font-family") ?? name;
            Fonts[name] = (Unquote(family), (string?)face.Attribute(OdsNs.XStyle + "font-family-generic"), (string?)face.Attribute(OdsNs.XStyle + "font-pitch"));
            if (ByFamily)
                StandIns[Unquote(family)] = Odf.OdfFonts.StandIns(Odf.OdfStyles.Font(face, name));
        }
    }

    /// <summary>The first of the families a style names itself, whose others stand in for it as those of a declared one do.</summary>
    string Undeclared(string families, Dictionary<string, string> text)
    {
        var name = Unquote(families);
        if (!StandIns.ContainsKey(name))
            StandIns[name] = Odf.OdfFonts.StandIns(new Odf.OdfFont(name, text.GetValueOrDefault("style:font-family-generic"), null, null, null, new XElement(OdsNs.XStyle + "font-face"))
                { Others = [.. Odf.OdfStyles.Families(families).Skip(1)] });
        return name;
    }

    /// <summary>A font family as CSS writes it, the first of a list, without its quotes: 'Liberation Sans' is Liberation Sans.</summary>
    public static string Unquote(string family)
    {
        var text = family.Trim();
        if (text.Length >= 2 && (text[0] == '\'' || text[0] == '"'))
        {
            var end = text.IndexOf(text[0], 1);
            return end > 0 ? text[1..end] : text[1..];
        }
        var comma = text.IndexOf(',');
        return (comma >= 0 ? text[..comma] : text).Trim();
    }

    void ReadStyles(XElement section, bool common, bool content)
    {
        foreach (var element in section.Elements())
        {
            var local = element.Name.LocalName;
            if (element.Name.Namespace == OdsNs.XNumber && local.EndsWith("-style", StringComparison.Ordinal))
            {
                if ((string?)element.Attribute(OdsNs.XStyle + "name") is not { } dataName)
                    continue;
                var data = new OdsDataStyle(dataName, local[..^"-style".Length], element);
                data.Maps.AddRange(Maps(element));
                // The data styles of content.xml before the named ones of styles.xml; the automatic ones of styles.xml
                // serve its own styles, and cells do not see them (measured: a cell style of content.xml naming one is General).
                if (content)
                    dataStyles.TryAdd(dataName, data);
                else if (common)
                    commonDataStyles.TryAdd(dataName, data);
                continue;
            }
            if (element.Name.Namespace != OdsNs.XStyle)
                continue;
            switch (local)
            {
                case "style":
                    {
                        var name = (string?)element.Attribute(OdsNs.XStyle + "name");
                        var family = (string?)element.Attribute(OdsNs.XStyle + "family");
                        if (name == null || family == null)
                            continue;
                        var style = new OdsStyle(name, family)
                        {
                            Parent = (string?)element.Attribute(OdsNs.XStyle + "parent-style-name"),
                            DataStyle = (string?)element.Attribute(OdsNs.XStyle + "data-style-name"),
                            DisplayName = (string?)element.Attribute(OdsNs.XStyle + "display-name"),
                            MasterPage = (string?)element.Attribute(OdsNs.XStyle + "master-page-name"),
                            Common = common,
                        };
                        ReadProperties(element, style.Properties);
                        style.Maps.AddRange(Maps(element));
                        // Automatic styles of styles.xml serve its master pages and headers, not cells.
                        if (common)
                            this.common.TryAdd(Key(name, family), style);
                        else if (content)
                            automatic.TryAdd(Key(name, family), style);
                        else if (family == "text")
                            pages.TryAdd(name, style);
                        break;
                    }
                case "default-style":
                    {
                        if ((string?)element.Attribute(OdsNs.XStyle + "family") is not { } family)
                            continue;
                        var style = new OdsStyle("", family) { Common = true };
                        ReadProperties(element, style.Properties);
                        defaults.TryAdd(family, style);
                        break;
                    }
                case "page-layout":
                    if ((string?)element.Attribute(OdsNs.XStyle + "name") is { } layout && !content)
                        PageLayouts.TryAdd(layout, element);
                    break;
            }
        }
    }

    static IEnumerable<OdsMap> Maps(XElement element)
    {
        foreach (var map in element.Elements(OdsNs.XStyle + "map"))
        {
            var condition = (string?)map.Attribute(OdsNs.XStyle + "condition");
            var apply = (string?)map.Attribute(OdsNs.XStyle + "apply-style-name");
            if (condition != null && apply != null)
                yield return new OdsMap(condition, apply, (string?)map.Attribute(OdsNs.XStyle + "base-cell-address"));
        }
    }

    /// <summary>The properties of a style by kind: table-cell-properties are "cell", text-properties "text" and so on.</summary>
    void ReadProperties(XElement element, Dictionary<string, Dictionary<string, string>> properties)
    {
        foreach (var child in element.Elements())
        {
            if (child.Name.Namespace != OdsNs.XStyle || !child.Name.LocalName.EndsWith("-properties", StringComparison.Ordinal))
                continue;
            var kind = child.Name.LocalName[..^"-properties".Length] switch
            {
                "table-cell" => "cell",
                "table-column" => "column",
                "table-row" => "row",
                "table" => "table",
                var other => other,
            };
            if (!properties.TryGetValue(kind, out var set))
                properties[kind] = set = new Dictionary<string, string>(StringComparer.Ordinal);
            foreach (var attribute in child.Attributes())
            {
                if (attribute.IsNamespaceDeclaration)
                    continue;
                set[OdsNs.Prefix(attribute.Name.NamespaceName) + ":" + attribute.Name.LocalName] = attribute.Value;
            }
            if (ByFamily && kind == "text")
            {
                if (!set.TryGetValue("style:font-name", out var declared))
                    declared = null;
                if (declared == null && set.TryGetValue("fo:font-family", out var family))
                    set["style:font-name"] = Undeclared(family, set);
                else if (declared != null && Fonts.TryGetValue(declared, out var face))
                {
                    set["style:font-name"] = face.Family;
                    // What kind a font is mostly stands with its declaration alone.
                    set.TryAdd("style:font-family-generic", face.Generic ?? "system");
                }
                // A name that is declared nowhere names no font to LibreOffice (measured).
                else if (declared != null && ByOthers)
                {
                    set.Remove("style:font-name");
                    if (set.TryGetValue("fo:font-family", out var described))
                        set["style:font-name"] = Undeclared(described, set);
                }
            }
            // Lines of a border given apart (style:background-image and the like are not read).
            foreach (var inner in child.Elements())
            {
                if (inner.Name.LocalName == "background-image")
                    set["style:background-image"] = "1";
            }
        }
    }

    /// <summary>
    /// A cell style's properties of a kind with what it takes from the styles it is built on, from the cell style named
    /// Default and from the family's default style: the nearest says it. Excel builds every cell style on the one named
    /// Default (its Normal style), whatever style the file says it is built on (measured: a style built on none takes
    /// the font of Default).
    /// </summary>
    public Dictionary<string, string> Resolved(OdsStyle? style, string kind)
    {
        var chain = new List<OdsStyle>();
        var seen = new HashSet<string>(StringComparer.Ordinal);
        for (var current = style; current != null && seen.Add(current.Name) && chain.Count < 64;)
        {
            chain.Add(current);
            current = current.Parent is { } parent
                ? Named(parent, current.Family) ?? Find(parent, current.Family) : null;
        }
        var family = style?.Family ?? "table-cell";
        if (family == "table-cell" && Named("Default", family) is { } normal && !chain.Contains(normal))
            chain.Add(normal);
        var result = new Dictionary<string, string>(StringComparer.Ordinal);
        if (Default(family)?.Properties.TryGetValue(kind, out var fallback) == true)
        {
            foreach (var (key, value) in fallback)
                result[key] = value;
        }
        for (var i = chain.Count - 1; i >= 0; i--)
        {
            if (chain[i].Properties.TryGetValue(kind, out var set))
                Lay(result, set);
        }
        return result;
    }

    /// <summary>Lays the properties of a style over those of what it is built on or applied to.</summary>
    public static void Lay(Dictionary<string, string> over, Dictionary<string, string> set)
    {
        // What a style says of all four sides is nearer than what one it is built on says of each.
        foreach (var all in new[] { "fo:border", "fo:padding" })
        {
            if (set.ContainsKey(all))
            {
                foreach (var side in new[] { "-left", "-right", "-top", "-bottom" })
                    over.Remove(all + side);
            }
        }
        // A color ends the automatic one of the styles before.
        if (set.ContainsKey("fo:color"))
            over.Remove("style:use-window-font-color");
        foreach (var (key, value) in set)
            over[key] = value;
    }

    /// <summary>
    /// The color text properties give the letters; null for the automatic one, that of the window's text, and where nothing is
    /// said. The nearest style that says one or the other decides, and one that says both is automatic (measured with
    /// LibreOffice 26.8; to Excel the color stands, whose own files never leave it to the program).
    /// </summary>
    public static string? Letters(Dictionary<string, string> text) => text.GetValueOrDefault("style:use-window-font-color") == "true" ? null : text.GetValueOrDefault("fo:color");

    /// <summary>
    /// What a style says of a kind itself and by the styles it is built on, without the family's default style: what it
    /// changes where it is applied to something that has a look already. In a file of another program the cells' style Default
    /// counts among them (measured with LibreOffice 26.8), elsewhere it does not (measured with Excel).
    /// </summary>
    public Dictionary<string, string> Said(OdsStyle? style, string kind)
    {
        var result = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var each in Chain(style).Reverse())
        {
            if (each.Properties.TryGetValue(kind, out var set))
                Lay(result, set);
        }
        return result;
    }

    /// <summary>The data style a style or one it is built on names, with or without Default as above.</summary>
    public string? Said(OdsStyle? style) => Chain(style).Select(s => s.DataStyle).FirstOrDefault(d => d != null);

    IEnumerable<OdsStyle> Chain(OdsStyle? style)
    {
        var seen = new HashSet<string>(StringComparer.Ordinal);
        for (var current = style; current != null && (ByOthers && current.Family == "table-cell" || current.Name != "Default") && seen.Add(current.Name) && seen.Count < 64;)
        {
            yield return current;
            current = current.Parent is { } parent ? Named(parent, current.Family) ?? Find(parent, current.Family) : null;
        }
    }

    /// <summary>The data style a cell style formats numbers with: its own, or that of the style it is built on, or Default's.</summary>
    public string? DataStyleOf(OdsStyle? style)
    {
        var seen = new HashSet<string>(StringComparer.Ordinal);
        for (var current = style; current != null && seen.Add(current.Name) && seen.Count < 64;)
        {
            if (current.DataStyle != null)
                return current.DataStyle;
            current = current.Parent is { } parent ? Named(parent, current.Family) ?? Find(parent, current.Family) : null;
        }
        return style != null && style.Family == "table-cell" && Named("Default", style.Family) is { } normal && !seen.Contains(normal.Name) ? normal.DataStyle : null;
    }
}
