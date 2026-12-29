using System.Text;
using System.Xml.Linq;

namespace FreeSlate.Odf;

/// <summary>A style of a document: its family ("paragraph", "text", "graphic", "presentation", "table-cell" …) and the element that says it.</summary>
sealed class OdfStyle(string name, string family, XElement element, bool automatic, bool master)
{
    public string Name { get; } = name;
    public string Family { get; } = family;
    public XElement Element { get; } = element;

    /// <summary>Whether it is one of the styles a program makes for single objects, not one people see.</summary>
    public bool Automatic { get; } = automatic;

    /// <summary>Whether it stands in the part of the master pages, whose automatic styles are others than the content's.</summary>
    public bool Master { get; } = master;

    public string? Parent => (string?)Element.Attribute(OdfNs.Style + "parent-style-name") is { Length: > 0 } parent ? parent : null;

    /// <summary>The name people see: the display name, or the name with its "_20_" read as the characters they stand for.</summary>
    public string Display => (string?)Element.Attribute(OdfNs.Style + "display-name") ?? OdfStyles.Decode(Name);

    public string? Attribute(XName name) => (string?)Element.Attribute(name);
}

/// <summary>The properties of one kind a style has with all it inherits: attributes by name, and elements within ("style:tab-stops").</summary>
sealed class OdfLook
{
    public static readonly OdfLook Empty = new();

    readonly Dictionary<XName, string> values = [];
    readonly Dictionary<XName, XElement> children = [];

    public string? this[XName name] => values.GetValueOrDefault(name);

    public XElement? Child(XName name) => children.GetValueOrDefault(name);

    public IEnumerable<XElement> Children => children.Values;

    public IReadOnlyDictionary<XName, string> Values => values;

    static readonly XName[] Sides = [OdfNs.Fo + "margin", OdfNs.Fo + "padding", OdfNs.Fo + "border", OdfNs.Style + "border-line-width"];
    static readonly string[] Edges = ["-left", "-right", "-top", "-bottom"];
    static readonly XName[] Heights = [OdfNs.Fo + "line-height", OdfNs.Style + "line-height-at-least", OdfNs.Style + "line-spacing"];
    static readonly string[] Scripts = ["", "-asian", "-complex"];

    static readonly HashSet<XName> Relative =
    [
        OdfNs.Fo + "font-size", OdfNs.Style + "font-size-asian", OdfNs.Style + "font-size-complex",
        OdfNs.Fo + "margin-left", OdfNs.Fo + "margin-right", OdfNs.Fo + "margin-top", OdfNs.Fo + "margin-bottom", OdfNs.Fo + "text-indent",
    ];

    /// <summary>The look with the properties of an element laid over it.</summary>
    public OdfLook With(params ReadOnlySpan<XElement?> properties)
    {
        OdfLook? result = null;
        foreach (var element in properties)
        {
            if (element == null)
                continue;
            result ??= Copy();
            // A color said later puts an end to the automatic one, whose opacity of nothing is no more than its sign, and a family to a declared
            // font, as the other way round.
            if (element.Attribute(OdfNs.Fo + "color") != null && result.values.Remove(OdfNs.Style + "use-window-font-color", out var automatic) && automatic == "true")
                result.values.Remove(OdfNs.Loext + "opacity");
            // The three ways to say how high lines are put an end to one another.
            if (Array.Exists(Heights, h => element.Attribute(h) != null))
            {
                foreach (var height in Heights)
                    result.values.Remove(height);
            }
            foreach (var script in Scripts)
            {
                var (named, family) = (OdfNs.Style + ("font-name" + script), script.Length == 0 ? OdfNs.Fo + "font-family" : OdfNs.Style + ("font-family" + script));
                if (element.Attribute(family) != null)
                    result.values.Remove(named);
                if (element.Attribute(named) != null)
                    result.values.Remove(family);
            }
            foreach (var attribute in element.Attributes())
            {
                if (attribute.IsNamespaceDeclaration)
                    continue;
                if (Array.IndexOf(Sides, attribute.Name) >= 0)
                {
                    foreach (var edge in Edges)
                        result.Set(attribute.Name.Namespace + (attribute.Name.LocalName + edge), attribute.Value);
                }
                else
                    result.Set(attribute.Name, attribute.Value);
            }
            // The single sides stand over the shorthand of the same element, whatever their order.
            foreach (var attribute in element.Attributes())
            {
                if (!attribute.IsNamespaceDeclaration && Sides.Any(s => attribute.Name.Namespace == s.Namespace && attribute.Name.LocalName.StartsWith(s.LocalName + "-", StringComparison.Ordinal)))
                    result.values[attribute.Name] = Resolved(attribute.Name, attribute.Value);
            }
            foreach (var child in element.Elements())
                result.children[child.Name] = child;
        }
        return result ?? this;
    }

    /// <summary>The look without some of its properties.</summary>
    public OdfLook Without(params ReadOnlySpan<XName> names)
    {
        var result = Copy();
        foreach (var name in names)
            result.values.Remove(name);
        return result;
    }

    OdfLook Copy()
    {
        var copy = new OdfLook();
        foreach (var (name, value) in values)
            copy.values[name] = value;
        foreach (var (name, child) in children)
            copy.children[name] = child;
        return copy;
    }

    void Set(XName name, string value) => values[name] = Resolved(name, value);

    /// <summary>A size or margin in percent is one of the style's below.</summary>
    string Resolved(XName name, string value)
    {
        if (!Relative.Contains(name) || OdfUnits.Percent(value) is not { } share)
            return value;
        return OdfUnits.Points(values.GetValueOrDefault(name)) is { } points ? OdfUnits.PointText(points * share)
            : name.LocalName.StartsWith("font-size", StringComparison.Ordinal) ? OdfUnits.PointText(12 * share) : "0pt";
    }
}

/// <summary>A font a document declares: the family it stands for, its kind and pitch, and where the file has it embedded.</summary>
sealed record OdfFont(string Family, string? Generic, string? Pitch, string? Style, string? Charset, XElement Element)
{
    /// <summary>The families the file names after the first, to be taken in its place.</summary>
    public List<string> Others { get; init; } = [];
}

/// <summary>
/// The styles of a document: the named ones and the automatic ones of its two parts, which are kept apart (the same name may
/// mean two styles), the default style of each family, lists, data styles, page layouts and master pages, and what shapes
/// are painted with (gradients, hatches, pictures, dashes, line ends, transparency).
/// </summary>
sealed class OdfStyles
{
    readonly Dictionary<(string, string), OdfStyle> common = [], content = [], master = [];
    readonly Dictionary<string, OdfStyle> defaults = new(StringComparer.Ordinal);
    readonly HashSet<string> presumed = new(StringComparer.Ordinal);
    readonly Dictionary<string, XElement> commonLists = new(StringComparer.Ordinal), contentLists = new(StringComparer.Ordinal), masterLists = new(StringComparer.Ordinal);
    readonly Dictionary<string, XElement> commonData = new(StringComparer.Ordinal), contentData = new(StringComparer.Ordinal), masterData = new(StringComparer.Ordinal);
    readonly Dictionary<(XName, string), XElement> paints = [];
    readonly Dictionary<(OdfStyle, string), OdfLook> looks = [];

    public Dictionary<string, OdfFont> Fonts { get; } = new(StringComparer.Ordinal);

    /// <summary>The fonts the styles name themselves instead of a declared one (fo:font-family), by family.</summary>
    readonly Dictionary<string, OdfFont> undeclared = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>All fonts of the document, declared or not; a family may come more than once.</summary>
    public IEnumerable<OdfFont> Named => Fonts.Values.Concat(undeclared.Values);
    public Dictionary<string, XElement> PageLayouts { get; } = new(StringComparer.Ordinal);

    /// <summary>The master pages in their order.</summary>
    public List<XElement> MasterPages { get; } = [];

    public XElement? Handout { get; private set; }

    /// <summary>The outline's numbering, the settings of footnotes, line numbers and the like, by element.</summary>
    public Dictionary<XName, List<XElement>> Settings { get; } = [];

    /// <summary>The page layouts of presentations: which placeholders stand where.</summary>
    public Dictionary<string, XElement> SlideLayouts { get; } = new(StringComparer.Ordinal);

    public Dictionary<string, XElement> TableTemplates { get; } = new(StringComparer.Ordinal);

    public IEnumerable<OdfStyle> Common => common.Values;

    /// <summary>Reads a part's font declarations and styles.</summary>
    /// <param name="ofMaster">Whether it is the part of the named styles and master pages (styles.xml).</param>
    public void Read(XElement root, bool ofMaster)
    {
        foreach (var section in root.Elements())
        {
            if (section.Name.Namespace != OdfNs.Office)
                continue;
            switch (section.Name.LocalName)
            {
                case "font-face-decls":
                    ReadFonts(section);
                    break;
                case "styles":
                    ReadUndeclared(section);
                    ReadStyles(section, common, commonLists, commonData, automatic: false, ofMaster);
                    break;
                case "automatic-styles":
                    ReadUndeclared(section);
                    if (ofMaster)
                        ReadStyles(section, master, masterLists, masterData, automatic: true, ofMaster);
                    else
                        ReadStyles(section, content, contentLists, contentData, automatic: true, ofMaster);
                    break;
                case "master-styles":
                    foreach (var element in section.Elements())
                    {
                        if (element.Name == OdfNs.Style + "master-page")
                            MasterPages.Add(element);
                        else if (element.Name == OdfNs.Style + "handout-master")
                            Handout = element;
                        else
                            Setting(element);
                    }
                    break;
            }
        }
    }

    /// <summary>In a flat document the automatic styles serve the content and the master pages alike.</summary>
    public void ShareAutomatic()
    {
        foreach (var (key, style) in content)
            master.TryAdd(key, style);
        foreach (var (key, list) in contentLists)
            masterLists.TryAdd(key, list);
        foreach (var (key, data) in contentData)
            masterData.TryAdd(key, data);
    }

    void ReadUndeclared(XElement section)
    {
        foreach (var letters in section.Descendants(OdfNs.Style + "text-properties"))
        {
            foreach (var script in new[] { "", "-asian", "-complex" })
            {
                var said = (string?)letters.Attribute(script.Length == 0 ? OdfNs.Fo + "font-family" : OdfNs.Style + ("font-family" + script));
                if (said is not { Length: > 0 } || Unquote(said) is not { Length: > 0 } family || undeclared.ContainsKey(family))
                    continue;
                string? Said(string name) => (string?)letters.Attribute(OdfNs.Style + (name + script));
                undeclared[family] = new OdfFont(family, Said("font-family-generic"), Said("font-pitch"), Said("font-style-name"), Said("font-charset"), letters) { Others = [.. Families(said).Skip(1)] };
            }
        }
    }

    void ReadFonts(XElement declarations)
    {
        foreach (var face in declarations.Elements(OdfNs.Style + "font-face"))
        {
            if ((string?)face.Attribute(OdfNs.Style + "name") is { } name)
                Fonts[name] = Font(face, name);
        }
    }

    /// <summary>What a declaration says of a font.</summary>
    public static OdfFont Font(XElement face, string name)
    {
        var family = (string?)face.Attribute(OdfNs.Svg + "font-family") ?? name;
        return new OdfFont(Unquote(family), (string?)face.Attribute(OdfNs.Style + "font-family-generic"), (string?)face.Attribute(OdfNs.Style + "font-pitch"),
            (string?)face.Attribute(OdfNs.Style + "font-adornments"), (string?)face.Attribute(OdfNs.Style + "font-charset"), face) { Others = [.. Families(family).Skip(1)] };
    }

    void ReadStyles(XElement section, Dictionary<(string, string), OdfStyle> styles, Dictionary<string, XElement> lists, Dictionary<string, XElement> data, bool automatic, bool ofMaster)
    {
        foreach (var element in section.Elements())
        {
            var name = (string?)element.Attribute(OdfNs.Style + "name");
            if (element.Name.Namespace == OdfNs.Style)
            {
                switch (element.Name.LocalName)
                {
                    case "style":
                        var family = (string?)element.Attribute(OdfNs.Style + "family") ?? "";
                        styles[(family, name ?? "")] = new OdfStyle(name ?? "", family, element, automatic, ofMaster);
                        break;
                    case "default-style":
                        family = (string?)element.Attribute(OdfNs.Style + "family") ?? "";
                        defaults[family] = new OdfStyle("", family, element, automatic: false, ofMaster);
                        break;
                    case "page-layout":
                        // Of a flat file both parts have them: those of the pages are theirs.
                        if (name != null && (ofMaster || !PageLayouts.ContainsKey(name)))
                            PageLayouts[name] = element;
                        break;
                    case "presentation-page-layout":
                        if (name != null)
                            SlideLayouts[name] = element;
                        break;
                    default:
                        Setting(element);
                        break;
                }
            }
            else if (element.Name == OdfNs.Text + "list-style")
            {
                if (name != null)
                    lists[name] = element;
            }
            else if (element.Name == OdfNs.Table + "table-template")
            {
                if ((name ?? (string?)element.Attribute(OdfNs.Table + "name") ?? (string?)element.Attribute(OdfNs.Text + "style-name")) is { } template)
                    TableTemplates[template] = element;
            }
            else if (element.Name.Namespace == OdfNs.Number)
            {
                if (name != null)
                    data[name] = element;
            }
            else if (element.Name.Namespace == OdfNs.Draw || element.Name.Namespace == OdfNs.Svg)
            {
                if ((string?)element.Attribute(OdfNs.Draw + "name") is { } paint)
                    paints[(element.Name, paint)] = element;
            }
            else
                Setting(element);
        }
    }

    void Setting(XElement element)
    {
        if (!Settings.TryGetValue(element.Name, out var list))
            Settings[element.Name] = list = [];
        list.Add(element);
    }

    public XElement? Setting(XName name) => Settings.TryGetValue(name, out var list) ? list[0] : null;

    /// <summary>A style by its family and name: an automatic one of the part it is asked for in before a named one.</summary>
    public OdfStyle? Find(string family, string? name, bool ofMaster = false)
    {
        if (string.IsNullOrEmpty(name))
            return null;
        var key = (family, name);
        return (ofMaster ? master : content).TryGetValue(key, out var style) || common.TryGetValue(key, out style) ? style : null;
    }

    public OdfStyle? Default(string family) => defaults.GetValueOrDefault(family);

    /// <summary>What a family of styles is by default in a document that does not say it.</summary>
    public void Presume(string family, XElement element)
    {
        if (defaults.TryAdd(family, new OdfStyle("", family, element, automatic: false, master: false)))
            presumed.Add(family);
    }

    /// <summary>Whether the document itself says what a family of styles is by default.</summary>
    public bool Says(string family) => defaults.ContainsKey(family) && !presumed.Contains(family);

    /// <summary>The style and those it is built on, itself first; the default style of its family is not among them.</summary>
    public IEnumerable<OdfStyle> Chain(OdfStyle? style)
    {
        var seen = new HashSet<OdfStyle>();
        while (style != null && seen.Add(style) && seen.Count < 100)
        {
            yield return style;
            // An automatic style's parent is a named one.
            style = style.Parent is { } parent && common.TryGetValue((style.Family, parent), out var next) ? next : style is { Automatic: true, Parent: null, Family: "graphic" or "presentation" } ? Below : null;
        }
    }

    /// <summary>What a style says of a kind ("text", "paragraph", "graphic" …) with all it inherits, the default style of its family below.</summary>
    public OdfLook Look(OdfStyle style, string kind)
    {
        if (looks.TryGetValue((style, kind), out var look))
            return look;
        look = DefaultLook(style.Family, kind);
        foreach (var step in Chain(style).Reverse())
            look = Over(look, step, kind);
        return looks[(style, kind)] = look;
    }

    public OdfLook Look(string family, string? name, string kind, bool ofMaster = false) =>
        Find(family, name, ofMaster) is { } style ? Look(style, kind) : DefaultLook(family, kind);

    public OdfLook DefaultLook(string family, string kind)
    {
        var below = family == "paragraph" && kind == "text" ? Usual : OdfLook.Empty;
        return Default(family) is { } style ? Over(below, style, kind) : below;
    }

    /// <summary>
    /// The style below the automatic one of a shape that names none it is built on: "standard" in the drawings and presentations of
    /// LibreOffice (measured).
    /// </summary>
    public OdfStyle? Below { get; set; }

    /// <summary>What letters look like where not even the default style says it.</summary>
    public OdfLook Usual { get; set; } = OdfLook.Empty;

    /// <summary>
    /// Letters of Asia and of complex scripts that no style gives a size: 10.5 and 12 points, neither bold nor slanted, whatever the
    /// Latin ones beside them are (measured with LibreOffice).
    /// </summary>
    public static readonly OdfLook OtherScripts = OdfLook.Empty.With(new XElement(OdfNs.Style + "text-properties", new XAttribute(OdfNs.Style + "font-size-asian", "10.5pt"),
        new XAttribute(OdfNs.Style + "font-size-complex", "12pt"), new[] { "font-weight-asian", "font-weight-complex", "font-style-asian", "font-style-complex" }.Select(n => new XAttribute(OdfNs.Style + n, "normal"))));

    /// <summary>A look with what one style itself says of a kind laid over it.</summary>
    public static OdfLook Over(OdfLook look, OdfStyle style, string kind)
    {
        var said = style.Element.Element(OdfNs.Style + (kind + "-properties"));
        // A shape whose text runs in lines says so with the same word a paragraph has that runs from left to right: of the paragraphs it says nothing.
        if (kind == "paragraph" && style.Family is "graphic" or "presentation" && (string?)said?.Attribute(OdfNs.Style + "writing-mode") == "lr-tb")
        {
            said = new XElement(said!);
            said.Attribute(OdfNs.Style + "writing-mode")!.Remove();
        }
        return look.With(said, kind == "graphic" ? style.Element.Element(OdfNs.Loext + "graphic-properties") : null);
    }

    /// <summary>A style and its parents laid over another look, the default style of the family left out: how a span lies over its paragraph.</summary>
    public OdfLook Over(OdfLook look, OdfStyle? style, string kind, bool withParents)
    {
        if (style == null)
            return look;
        if (!withParents)
            return Over(look, style, kind);
        foreach (var step in Chain(style).Reverse())
            look = Over(look, step, kind);
        return look;
    }

    public XElement? List(string? name, bool ofMaster = false) =>
        name == null ? null : (ofMaster ? masterLists : contentLists).TryGetValue(name, out var list) || commonLists.TryGetValue(name, out list) ? list : null;

    public IEnumerable<XElement> CommonLists => commonLists.Values;

    public XElement? Data(string? name, bool ofMaster = false) =>
        name == null ? null : (ofMaster ? masterData : contentData).TryGetValue(name, out var data) || commonData.TryGetValue(name, out data) ? data : null;

    /// <summary>A gradient, hatch, picture, dash, line end or transparency by its name.</summary>
    public XElement? Paint(string kind, string? name) => name == null ? null : paints.GetValueOrDefault((OdfNs.Draw + kind, name));

    public XElement? MasterPage(string? name) => name == null ? null : MasterPages.FirstOrDefault(m => (string?)m.Attribute(OdfNs.Style + "name") == name);

    /// <summary>The family a text look names: the declared font, or the family written out; "Liberation Sans" and not what stands behind the comma.</summary>
    public string? Family(OdfLook text, string script = "")
    {
        var name = text[OdfNs.Style + ("font-name" + script)];
        if (name != null && Fonts.TryGetValue(name, out var font))
            return font.Family;
        var family = script.Length == 0 ? text[OdfNs.Fo + "font-family"] : text[OdfNs.Style + ("font-family" + script)];
        return family is { Length: > 0 } ? Unquote(family) : name;
    }

    /// <summary>A font family as CSS writes it, the first of a list, without its quotes.</summary>
    public static string Unquote(string family)
    {
        var text = family.Trim();
        if (text.Length >= 2 && (text[0] == '\'' || text[0] == '"'))
        {
            var end = text.IndexOf(text[0], 1);
            return end > 0 ? text[1..end] : text[1..];
        }
        // OpenOffice names several faces after each other with semicolons; the first is the one asked for.
        var comma = text.IndexOfAny([',', ';']);
        return comma > 0 ? text[..comma].Trim().Trim('\'', '"') : text;
    }

    /// <summary>The font families of a list as CSS writes it, without their quotes.</summary>
    public static List<string> Families(string said)
    {
        List<string> result = [];
        for (var at = 0; at < said.Length;)
        {
            while (at < said.Length && said[at] is ' ' or ',' or ';')
                at++;
            if (at == said.Length)
                break;
            var end = said[at] is '\'' or '"' ? said.IndexOf(said[at], at + 1) + 1 : 0;
            if (end <= 0)
                end = said.IndexOfAny([',', ';'], at) is > 0 and var comma ? comma : said.Length;
            if (Unquote(said[at..end]) is { Length: > 0 } name)
                result.Add(name);
            at = end;
        }
        return result;
    }

    /// <summary>A style's name with "_20_" and the like as the characters they stand for.</summary>
    public static string Decode(string name)
    {
        if (!name.Contains('_', StringComparison.Ordinal))
            return name;
        var result = new StringBuilder();
        for (var i = 0; i < name.Length; i++)
        {
            if (name[i] == '_' && name.IndexOf('_', i + 1) is var end && end > i + 1 && end - i <= 7
                && int.TryParse(name.AsSpan(i + 1, end - i - 1), System.Globalization.NumberStyles.HexNumber, null, out var code) && code is >= 0x20 and < 0x110000 and not (>= 0xD800 and < 0xE000))
            {
                result.Append(char.ConvertFromUtf32(code));
                i = end;
            }
            else
                result.Append(name[i]);
        }
        return result.ToString();
    }

    /// <summary>A name as a style's may be: letters, digits, hyphens and points stay, all else is written as "_20_".</summary>
    public static string Encode(string name)
    {
        var result = new StringBuilder();
        foreach (var rune in name.EnumerateRunes())
        {
            if (Rune.IsLetter(rune) || result.Length > 0 && (Rune.IsDigit(rune) || rune.Value is '-' or '.'))
                result.Append(rune);
            else
                result.Append('_').Append(rune.Value.ToString("x", System.Globalization.CultureInfo.InvariantCulture)).Append('_');
        }
        return result.ToString();
    }
}
