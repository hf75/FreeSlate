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

    /// <summary>The common style it stands on where the file has none of the name it says.</summary>
    public string? Instead { get; set; }

    /// <summary>Whether it is one of the program's own that the file only names (see <see cref="OdfBuiltInStyles"/>).</summary>
    public bool BuiltIn { get; init; }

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

    static readonly XName[] Sides =
    [
        OdfNs.Fo + "margin", OdfNs.Fo + "padding", OdfNs.Fo + "border", OdfNs.Style + "border-line-width",
        // (Around letters newer files of LibreOffice say them with its own names.)
        OdfNs.Loext + "padding", OdfNs.Loext + "border", OdfNs.Loext + "border-line-width",
    ];
    static readonly string[] Edges = ["-left", "-right", "-top", "-bottom"];
    static readonly XName[] Heights = [OdfNs.Fo + "line-height", OdfNs.Style + "line-height-at-least", OdfNs.Style + "line-spacing"];
    static readonly string[] Scripts = ["", "-asian", "-complex"];
    static readonly (XName Share, XName Distance)[] Shares = [(Ns.A + "spcBef", OdfNs.Fo + "margin-top"), (Ns.A + "spcAft", OdfNs.Fo + "margin-bottom")];

    /// <summary>The indents that newer files of LibreOffice say in letters, by names of its own (see <see cref="InLetters"/>).</summary>
    internal static readonly string[] Lettered = ["margin-left", "margin-right", "text-indent"];

    /// <summary>What may be said as a share of what the style below has.</summary>
    internal static readonly HashSet<XName> Relative =
    [
        OdfNs.Fo + "font-size", OdfNs.Style + "font-size-asian", OdfNs.Style + "font-size-complex",
        OdfNs.Fo + "margin-left", OdfNs.Fo + "margin-right", OdfNs.Fo + "margin-top", OdfNs.Fo + "margin-bottom", OdfNs.Fo + "text-indent",
    ];

    /// <summary>Whether a property of a shape tells what it is filled with.</summary>
    internal static bool OfFilling(XName name) => name == OdfNs.Style + "repeat" || name.Namespace == OdfNs.Draw
        && (name.LocalName.StartsWith("fill", StringComparison.Ordinal) || name.LocalName.StartsWith("opacity", StringComparison.Ordinal) || name.LocalName == "tile-repeat-offset");

    /// <summary>The look without one of its properties.</summary>
    public OdfLook Without(XName name)
    {
        if (!values.ContainsKey(name))
            return this;
        var result = Copy();
        result.values.Remove(name);
        return result;
    }

    /// <summary>The look with the properties of an element laid over it.</summary>
    public OdfLook With(params ReadOnlySpan<XElement?> properties)
    {
        OdfLook? result = null;
        foreach (var element in properties)
        {
            if (element == null)
                continue;
            result ??= Copy();
            // A color said later puts an end to the automatic one, and a family to a declared font, as the other way round.
            if (element.Attribute(OdfNs.Fo + "color") != null)
            {
                result.values.Remove(OdfNs.Style + "use-window-font-color");
                // How far letters are seen through belongs to their color: the automatic one of LibreOffice says that it is not seen at all.
                result.values.Remove(OdfNs.Loext + "opacity");
            }
            // The three ways to say how high lines are put an end to one another.
            if (Array.Exists(Heights, h => element.Attribute(h) != null))
            {
                foreach (var height in Heights)
                    result.values.Remove(height);
            }
            // So does a distance to one that is said as a share of the letters' size.
            foreach (var (share, distance) in Shares)
            {
                if (element.Attribute(distance) != null || element.Attribute(Sides[0]) != null)
                    result.values.Remove(share);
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
            // An indent said in letters and one said as a length put an end to each other; of both in one element the length counts (measured).
            foreach (var indent in Lettered)
            {
                if (element.Attribute(OdfNs.Fo + indent) != null || element.Attribute(Sides[0]) != null && indent != "text-indent")
                    result.values.Remove(OdfNs.Loext + indent);
                else if (element.Attribute(OdfNs.Loext + indent) != null)
                    result.values.Remove(OdfNs.Fo + indent);
            }
            foreach (var child in element.Elements())
                result.children[child.Name] = child;
        }
        return result ?? this;
    }

    /// <summary>
    /// The look of a paragraph with the indents it says in letters as lengths: an "em" is the size of the paragraph's own letters, an "ic" that
    /// of its East Asian ones (measured with LibreOffice, which counts with a span's letters where it covers the whole paragraph, and in drawn
    /// shapes with the height of the font instead of its size; neither is followed here).
    /// </summary>
    public OdfLook InLetters(OdfLook text)
    {
        OdfLook? result = null;
        foreach (var indent in Lettered)
        {
            if (this[OdfNs.Loext + indent] is not { } said)
                continue;
            double? Letters(string unit, XName size, double usual) =>
                said.EndsWith(unit, StringComparison.Ordinal) && OdfUnits.Number(said[..^unit.Length]) is { } count ? count * (OdfUnits.Points(text[size]) ?? usual) : null;
            result ??= Copy();
            result.values.Remove(OdfNs.Loext + indent);
            if ((Letters("em", OdfNs.Fo + "font-size", 12) ?? Letters("ic", OdfNs.Style + "font-size-asian", 10.5) ?? OdfUnits.Points(said)) is { } length)
                result.values[OdfNs.Fo + indent] = OdfUnits.PointText(length);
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

    /// <summary>A size or margin in percent is one of the style's below; one of letters is cut to whole twips (measured with LibreOffice).</summary>
    string Resolved(XName name, string value)
    {
        if (!Relative.Contains(name) || OdfUnits.Percent(value) is not { } share)
            return value;
        var below = OdfUnits.Points(values.GetValueOrDefault(name));
        return name.LocalName.StartsWith("font-size", StringComparison.Ordinal) ? OdfUnits.PointText(Math.Floor((below ?? 12) * share * 20 + 1e-6) / 20)
            : below is { } points ? OdfUnits.PointText(points * share) : "0pt";
    }
}

/// <summary>Of which styles sizes and margins in percent are shares of what the styles below them have.</summary>
enum OdfShares
{
    /// <summary>Of all: in the files of Office and of this engine.</summary>
    All,

    /// <summary>
    /// Of named ones, in the texts of other programs. Letters of a style of their own have a share of the document's usual size, whatever
    /// stands around them; a hundred percent is no share and leaves the usual size and no margin, but for all four margins at once, which
    /// stay as they are below (measured with LibreOffice).
    /// </summary>
    OfNamed,

    /// <summary>Of none, in their drawings and presentations; there styles of paragraphs and letters have no names either (measured with LibreOffice).</summary>
    None,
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

    /// <summary>Adds a named style the document does not define.</summary>
    public void Include(OdfStyle style) => common.TryAdd((style.Family, style.Name), style);

    /// <summary>Adds something shapes are painted with, by its name (draw:marker …).</summary>
    public void Include(XElement paint) => paints.TryAdd((paint.Name, (string)paint.Attribute(OdfNs.Draw + "name")!), paint);

    /// <summary>
    /// Whether the common styles stand on those they name. In a text of another program without master pages each stands alone on the
    /// default one (measured with LibreOffice, whose own files always have some: paragraphs and letters, in packages and in files of one piece).
    /// </summary>
    public bool Linked { get; set; } = true;

    /// <summary>Which sizes and margins in percent count.</summary>
    public OdfShares Shares { get; set; }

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
            if (Shares == OdfShares.None && style is { Automatic: false, Family: "paragraph" or "text" })
                yield break;
            yield return style;
            if (!Linked && !style.Automatic && !style.BuiltIn)
                yield break;
            // An automatic style's parent is a named one; where that is not there, shapes stand on what those stand on that name none.
            style = common.TryGetValue((style.Family, style.Parent ?? ""), out var next) || common.TryGetValue((style.Family, style.Instead ?? ""), out next) ? next : style is { Automatic: true, Family: "graphic" or "presentation" } ? Below : null;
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
        var below = kind != "text" ? OdfLook.Empty : family == "paragraph" ? Usual : family is "graphic" or "presentation" && Below != null ? Drawn : OdfLook.Empty;
        return Default(family) is { } style ? Over(below, style, kind) : below;
    }

    /// <summary>
    /// The style below the automatic one of a shape that names none it is built on, or one that is not there: "standard" in the drawings and
    /// presentations of LibreOffice (measured).
    /// </summary>
    public OdfStyle? Below { get; set; }

    /// <summary>What the letters of shapes look like in drawings and presentations where neither "standard" nor the default style says it (measured with LibreOffice).</summary>
    static readonly OdfLook Drawn = OdfLook.Empty.With(new XElement(OdfNs.Style + "text-properties", new XAttribute(OdfNs.Fo + "font-family", "Liberation Serif"), new XAttribute(OdfNs.Fo + "font-size", "24pt")));

    /// <summary>What letters look like where not even the default style says it.</summary>
    public OdfLook Usual { get; set; } = OdfLook.Empty;

    /// <summary>
    /// Letters of Asia and of complex scripts that no style gives a size: 10.5 and 12 points, neither bold nor slanted, whatever the
    /// Latin ones beside them are (measured with LibreOffice).
    /// </summary>
    public static readonly OdfLook OtherScripts = OdfLook.Empty.With(new XElement(OdfNs.Style + "text-properties", new XAttribute(OdfNs.Style + "font-size-asian", "10.5pt"),
        new XAttribute(OdfNs.Style + "font-size-complex", "12pt"), new[] { "font-weight-asian", "font-weight-complex", "font-style-asian", "font-style-complex" }.Select(n => new XAttribute(OdfNs.Style + n, "normal"))));

    /// <summary>What a style itself says of a kind, its sizes and margins in percent as the program means them that wrote the file.</summary>
    XElement? Said(OdfStyle style, string kind)
    {
        static bool Share(XAttribute a) => (a.Name == OdfNs.Fo + "margin" || OdfLook.Relative.Contains(a.Name)) && OdfUnits.IsPercent(a.Value);
        var said = style.Element.Element(OdfNs.Style + (kind + "-properties"));
        if (Shares == OdfShares.All || said == null || kind is not ("text" or "paragraph") || !said.Attributes().Any(Share))
            return said;
        said = new XElement(said);
        foreach (var share in said.Attributes().Where(Share).ToList())
        {
            var part = OdfUnits.Percent(share.Value) ?? 1;
            if (style.Automatic || Shares == OdfShares.None || share.Name == OdfNs.Fo + "margin" && Math.Abs(part - 1) < 0.0005)
                share.Remove();
            else if (style.Family == "text" || Math.Abs(part - 1) < 0.0005)
                share.Value = kind == "text" ? OdfUnits.PointText(Math.Floor((OdfUnits.Points(DefaultLook("paragraph", "text")[share.Name]) ?? 12) * part * 20 + 1e-6) / 20) : "0pt";
        }
        return said;
    }

    /// <summary>A look with what one style itself says of a kind laid over it.</summary>
    public OdfLook Over(OdfLook look, OdfStyle style, string kind)
    {
        var said = Said(style, kind);
        // A shape whose text runs in lines says so with the same word a paragraph has that runs from left to right: of the paragraphs it says nothing.
        // A common style means both (measured with LibreOffice).
        if (kind == "paragraph" && style.Family is "graphic" or "presentation" && (style.Automatic || Shares == OdfShares.All) && (string?)said?.Attribute(OdfNs.Style + "writing-mode") == "lr-tb")
        {
            said = new XElement(said!);
            said.Attribute(OdfNs.Style + "writing-mode")!.Remove();
        }
        var result = look.With(said, kind == "graphic" ? style.Element.Element(OdfNs.Loext + "graphic-properties") : null);
        if (kind != "paragraph" || style.Family != "paragraph")
            return result;
        // What newer files fill a paragraph with is said as that of a shape, beside the color older programs show instead. A color or a picture alone
        // puts an end to it, also beside the word that there is no filling; "transparent" does not (measured with LibreOffice).
        var filling = style.Element.Element(OdfNs.Loext + "graphic-properties") ?? style.Element.Element(OdfNs.Style + "graphic-properties");
        var plain = OdfUnits.Color((string?)said?.Attribute(OdfNs.Fo + "background-color")) != null || said?.Element(OdfNs.Style + "background-image")?.HasAttributes == true;
        if ((string?)filling?.Attribute(OdfNs.Draw + "fill") is { } filled && !(filled == "none" && plain))
            return result.With(new XElement(filling.Name, filling.Attributes().Where(a => OdfLook.OfFilling(a.Name))));
        return !plain || result[OdfNs.Draw + "fill"] == null ? result : result.Without(OdfNs.Draw + "fill");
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

    /// <summary>
    /// Whether the paragraph around a link or the spans around it say a color in styles of their own. In shapes a link keeps it then and is blue
    /// else, whatever its own style or the common ones say (measured with LibreOffice).
    /// </summary>
    public bool Colored(XElement link, bool ofMaster)
    {
        foreach (var holder in link.Ancestors())
        {
            var paragraph = holder.Name == OdfNs.Text + "p" || holder.Name == OdfNs.Text + "h";
            foreach (var style in Chain(Find(paragraph ? "paragraph" : "text", (string?)holder.Attribute(OdfNs.Text + "style-name"), ofMaster)).TakeWhile(s => s.Automatic))
            {
                var said = style.Element.Element(OdfNs.Style + "text-properties");
                if (said?.Attribute(OdfNs.Fo + "color") != null || (string?)said?.Attribute(OdfNs.Style + "use-window-font-color") == "true")
                    return true;
            }
            if (paragraph)
                return false;
        }
        return false;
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
            return Named(end > 0 ? text[1..end] : text[1..]);
        }
        // OpenOffice names several faces after each other with semicolons; the first is the one asked for.
        var comma = text.IndexOfAny([',', ';']);
        return Named(comma > 0 ? text[..comma].Trim().Trim('\'', '"') : text);

        // What LibreOffice wants of a font's features stands behind its name ("Linux Libertine G:pnum=1").
        static string Named(string name) => name.IndexOf(':') is > 0 and var features ? name[..features].TrimEnd() : name;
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
