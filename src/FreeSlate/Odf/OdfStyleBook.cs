using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Fonts;

namespace FreeSlate.Odf;

/// <summary>
/// The automatic styles of a part that is written: each look once, under a name of its own, as the programs that write these files
/// name them ("P1" for a paragraph's, "T1" for that of letters, "gr1" for a shape's).
/// </summary>
/// <param name="prefix">What stands before the names: the styles of the master pages must not be called like those of the pages.</param>
/// <param name="telling">Whether the names are made of what the styles say, for two writings to be held against each other by them.</param>
sealed class OdfStyleBook(string prefix, bool telling = false)
{
    readonly Dictionary<string, string> known = new(StringComparer.Ordinal);
    readonly Dictionary<string, int> counts = new(StringComparer.Ordinal);

    readonly Dictionary<string, XElement> named = new(StringComparer.Ordinal);

    /// <summary>The styles made so far.</summary>
    public List<XElement> Made { get; } = [];

    /// <summary>The style of a name; null where none of these is called so.</summary>
    public XElement? Find(string name) => named.GetValueOrDefault(name);

    static string Letters(string family) => family switch
    {
        "paragraph" => "P", "text" => "T", "graphic" => "gr", "presentation" => "pr", "drawing-page" => "dp", "table" => "ta", "table-column" => "co", "table-row" => "ro", "table-cell" => "ce", "section" => "Sect",
        "ruby" => "Ru", "chart" => "ch", _ => "s",
    };

    string Named(string letters, string key, Func<string, XElement> make)
    {
        if (known.TryGetValue(key, out var name))
            return name;
        if (telling)
            name = Xlsx.Ods.OdsTold.Called(prefix + letters, key);
        else
        {
            var number = counts[letters] = counts.GetValueOrDefault(letters) + 1;
            name = prefix + letters + number.ToString(CultureInfo.InvariantCulture);
        }
        Made.Add(named[name] = make(name));
        return known[key] = name;
    }

    /// <summary>The name of the automatic style of a family that says all this: attributes of the style itself, and its groups of properties, those that say nothing left out.</summary>
    public string Style(string family, params IEnumerable<XObject?> said)
    {
        var content = said.Where(s => s is not null and not XElement { HasAttributes: false, HasElements: false }).ToList();
        var key = family + "\n" + string.Join('\n', content.Select(c => c is XElement e ? e.ToString(SaveOptions.DisableFormatting) : c!.ToString()));
        return Named(Letters(family), key, name => new XElement(OdfNs.Style + "style", new XAttribute(OdfNs.Style + "name", name), new XAttribute(OdfNs.Style + "family", family),
            content.OfType<XAttribute>(), content.OfType<XElement>()));
    }

    /// <summary>The name of the list style with these levels.</summary>
    public string List(IReadOnlyCollection<XElement> levels) =>
        Named("L", "list\n" + string.Concat(levels.Select(l => l.ToString(SaveOptions.DisableFormatting))), name => new XElement(OdfNs.Text + "list-style", new XAttribute(OdfNs.Style + "name", name), levels));

    /// <summary>The name of a style for dates, times or numbers (number:date-style …), which is given without one.</summary>
    public string Data(XElement style) => Named("N", style.ToString(SaveOptions.DisableFormatting), name =>
    {
        var named = new XElement(style);
        named.SetAttributeValue(OdfNs.Style + "name", name);
        return named;
    });

    /// <summary>The name of a layout of pages with this content.</summary>
    public string Page(params object?[] content) =>
        Named("PM", new XElement("page", content).ToString(SaveOptions.DisableFormatting), name => new XElement(OdfNs.Style + "page-layout", new XAttribute(OdfNs.Style + "name", name), content));
}

/// <summary>
/// A document of OpenDocument while it is written: its package with the pictures and the documents within it, the styles of its pages
/// and of its master pages, and the definitions they name (gradients, dashes, pictures that fill), which stand among the common styles.
/// </summary>
/// <param name="depth">How many documents it stands within.</param>
/// <param name="prefix">What the names of its pages' styles begin with, where others stand beside them.</param>
/// <param name="telling">Whether the names of its pages' styles are made of what these say.</param>
sealed class OdfOutput(string mediaType, int depth = 0, string prefix = "", bool telling = false)
{
    public int Depth => depth;

    /// <summary>What says that this engine wrote a file; its reader takes such a file at its word where programs differ.</summary>
    public const string Generator = "FreeSlate";

    public OdfPackageWriter Package { get; } = new(mediaType);

    public OdfStyleBook Pages { get; } = new(prefix, telling);
    public OdfStyleBook MasterPages { get; } = new("M");

    /// <summary>Whether what is written now stands on a master page.</summary>
    public bool OnMaster { get; set; }

    /// <summary>Whether what is written says what it was read from, for <see cref="OdfMerge"/>.</summary>
    public bool Marking { get; init; }

    /// <summary>What is written of something, with what tells what that was read from.</summary>
    public XElement Told(XElement made, params XElement[] of)
    {
        if (Marking)
            OdfMarks.Tell(made, of);
        return made;
    }

    /// <summary>The automatic styles of the part that is written now.</summary>
    public OdfStyleBook Styles => OnMaster ? MasterPages : Pages;

    /// <summary>The common styles, the definitions first.</summary>
    public List<XElement> Definitions { get; } = [];
    public List<XElement> Common { get; } = [];

    /// <summary>The names of the common styles others may stand on.</summary>
    public HashSet<string> Known { get; } = new(StringComparer.Ordinal);

    readonly Dictionary<string, string> defined = new(StringComparer.Ordinal), pictures = new(StringComparer.Ordinal);
    readonly HashSet<string> named = new(StringComparer.Ordinal);
    readonly Dictionary<string, int> counts = new(StringComparer.Ordinal);
    int objects;

    int Next(string kind) => counts[kind] = counts.GetValueOrDefault(kind) + 1;

    /// <summary>The name of a definition of a kind ("gradient", "stroke-dash", "marker" …) with this content.</summary>
    /// <param name="label">What it is called for people, before its number; or its whole name where that says what it is.</param>
    public string Define(string kind, string label, bool whole, params object?[] content)
    {
        var name = OdfNs.Draw + kind;
        var key = new XElement(name, whole ? new XAttribute("label", label) : null, content).ToString(SaveOptions.DisableFormatting);
        if (defined.TryGetValue(key, out var known))
            return known;
        var shown = whole ? label : null;
        // Two of them that say something else never share a name.
        while (shown == null || !named.Add(kind + " " + shown))
            shown = label + " " + Next(kind).ToString(CultureInfo.InvariantCulture);
        var encoded = OdfStyles.Encode(shown);
        Definitions.Add(new XElement(name, new XAttribute(OdfNs.Draw + "name", encoded), encoded != shown ? new XAttribute(OdfNs.Draw + "display-name", shown) : null, content));
        return defined[key] = encoded;
    }

    /// <summary>Where a picture stands in the package; each is kept once.</summary>
    public string Picture(byte[] bytes)
    {
        var key = Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(bytes));
        if (pictures.TryGetValue(key, out var known))
            return known;
        var (ending, type) = OfficeParts.Kind(bytes);
        var name = $"Pictures/image{Next("picture").ToString(CultureInfo.InvariantCulture)}.{ending}";
        Package.Add(name, type, bytes);
        return pictures[key] = name;
    }

    readonly List<XElement> faces = [];

    /// <summary>The fonts declared so far.</summary>
    public IReadOnlyList<XElement> Faces => faces;

    /// <summary>Declares a font by its family, with what is known of it.</summary>
    /// <param name="instead">The families to take one after the other where a computer lacks it.</param>
    public void Face(string family, IEnumerable<XObject?> said, params IEnumerable<string> instead)
    {
        static string Quoted(string name) => name.AsSpan().ContainsAny(" ,;") ? $"'{name}'" : name;
        var face = faces.Find(f => string.Equals((string?)f.Attribute(OdfNs.Style + "name"), family, StringComparison.OrdinalIgnoreCase));
        if (face == null)
            faces.Add(face = new XElement(OdfNs.Style + "font-face", new XAttribute(OdfNs.Style + "name", family),
                new XAttribute(OdfNs.Svg + "font-family", string.Join(", ", instead.Where(n => !string.Equals(n, family, StringComparison.OrdinalIgnoreCase)).Prepend(family).Select(Quoted)))));
        face.Add(said);
    }

    /// <summary>Puts fonts into the package that a document of Office carried with it, but those that say nobody may.</summary>
    public void Carry(IEnumerable<FontFace> carried)
    {
        var number = 0;
        foreach (var family in carried.GroupBy(f => f.Family, StringComparer.OrdinalIgnoreCase))
        {
            var sources = new List<XElement>();
            foreach (var face in family)
            {
                if (face.Embedded?.Value is not { Length: > 12 } bytes || Kept(bytes) is not { } kind)
                    continue;
                var name = $"Fonts/font{(++number).ToString(CultureInfo.InvariantCulture)}.{(kind == "opentype" ? "otf" : "ttf")}";
                Package.Add(name, "application/x-font-" + (kind == "opentype" ? "otf" : "ttf"), bytes);
                sources.Add(new XElement(OdfNs.Svg + "font-face-uri", new XAttribute(OdfNs.Loext + "font-style", face.Italic ? "italic" : "normal"), new XAttribute(OdfNs.Loext + "font-weight", face.Bold ? "bold" : "normal"),
                    new XAttribute(OdfNs.XLink + "href", name), new XAttribute(OdfNs.XLink + "type", "simple"), new XElement(OdfNs.Svg + "font-face-format", new XAttribute(OdfNs.Svg + "string", kind))));
            }
            if (sources.Count > 0)
                Face(family.Key, [new XElement(OdfNs.Svg + "font-face-src", sources)]);
        }
    }

    /// <summary>What kind of font this is, where its own word on being embedded lets it be kept; null for one that forbids it or is no font.</summary>
    static string? Kept(byte[] font)
    {
        int Two(int at) => at + 2 <= font.Length ? font[at] << 8 | font[at + 1] : 0;
        for (var i = 0; i < Two(4) && 28 + 16 * i <= font.Length; i++)
        {
            var entry = 12 + 16 * i;
            if (!font.AsSpan(entry, 4).SequenceEqual("OS/2"u8))
                continue;
            if ((Two((Two(entry + 8) << 16 | Two(entry + 10)) + 8) & 0xF) == 2)
                return null;
        }
        return font is [(byte)'O', (byte)'T', (byte)'T', (byte)'O', ..] ? "opentype" : font is [0, 1, 0, 0, ..] or [(byte)'t', (byte)'r', (byte)'u', (byte)'e', ..] ? "truetype" : null;
    }

    /// <summary>Where a film or a sound stands in the package.</summary>
    public string Media(byte[] bytes, string ending, string type)
    {
        var name = $"Media/media{Next("media").ToString(CultureInfo.InvariantCulture)}.{ending}";
        Package.Add(name, type, bytes);
        return name;
    }

    /// <summary>The name of the next object in the package, "Object 1".</summary>
    public string NextObject() => "Object " + (++objects).ToString(CultureInfo.InvariantCulture);

    /// <summary>Puts a document into this one as a folder of its own; its parts by their names.</summary>
    public string Object(string mediaType, params IEnumerable<(string Name, XElement Root)> parts)
    {
        var folder = NextObject();
        Package.Folder(folder + "/", mediaType);
        foreach (var (name, root) in parts)
            Package.Add(folder + "/" + name, root);
        return "./" + folder;
    }

    /// <summary>Puts another package of OpenDocument into this one as a folder of its own.</summary>
    public string Document(byte[] bytes)
    {
        using var inner = OdfPackage.Open(bytes);
        var folder = NextObject();
        Package.Folder(folder + "/", inner.MediaType ?? "", inner.Version());
        foreach (var name in inner.Folders)
            Package.Folder(folder + "/" + name, inner.TypeOf(name), inner.Version(name));
        foreach (var name in inner.Names.Where(n => !n.EndsWith('/') && n != "mimetype" && !n.StartsWith("META-INF/", StringComparison.Ordinal) && !n.StartsWith("Thumbnails/", StringComparison.Ordinal)))
            Package.Add(folder + "/" + name, inner.TypeOf(name), inner.Read(name));
        return "./" + folder;
    }

    /// <summary>Puts an object of another program (a compound file) into the package.</summary>
    public string Foreign(byte[] bytes)
    {
        var name = NextObject();
        Package.Add(name, "application/vnd.sun.star.oleobject", bytes);
        return "./" + name;
    }

    /// <summary>Puts Office's equations into the package as one formula.</summary>
    /// <param name="size">The size of its letters in points.</param>
    /// <param name="inline">Whether it stands among the letters of a line: its sums and limits are set closer then.</param>
    /// <param name="color">The color of a run ("RRGGBB") that is not black.</param>
    public string Formula(IReadOnlyList<XElement> equations, double size, bool inline, Func<XElement, string?>? color)
    {
        static XElement Item(string name, string type, string value) => new(OdfNs.Config + "config-item", new XAttribute(OdfNs.Config + "name", name), new XAttribute(OdfNs.Config + "type", type), value);
        return Object("application/vnd.oasis.opendocument.formula", ("content.xml", OdfMath.Write(equations, color)), ("settings.xml", Root("document-settings", new XElement(OdfNs.Office + "settings",
            new XElement(OdfNs.Config + "config-item-set", new XAttribute(OdfNs.Config + "name", "ooo:configuration-settings"),
                Item("BaseFontHeight", "short", Math.Round(size).ToString(CultureInfo.InvariantCulture)), Item("IsTextMode", "boolean", inline ? "true" : "false"))))));
    }

    /// <summary>The attributes of a link within the package or out of it.</summary>
    public static IEnumerable<XAttribute> Link(string href, bool embedded = true) =>
        [new(OdfNs.XLink + "href", href), new(OdfNs.XLink + "type", "simple"), .. embedded ? new XAttribute[] { new(OdfNs.XLink + "show", "embed"), new(OdfNs.XLink + "actuate", "onLoad") } : []];

    /// <summary>The attributes whose words begin with the prefix of a namespace.</summary>
    static readonly HashSet<XName> Qualified =
    [
        OdfNs.Config + "name", OdfNs.Form + "control-implementation", OdfNs.Script + "language", OdfNs.Script + "event-name", OdfNs.Text + "formula", OdfNs.Text + "condition", OdfNs.Table + "formula", OdfNs.Table + "condition",
    ];

    /// <summary>The root of a part with the prefixes all programs use.</summary>
    public static XElement Root(string name, params object?[] content)
    {
        var root = new XElement(OdfNs.Office + name, content);
        // Only the prefixes that are in use are declared: each part is read by itself.
        var used = root.DescendantsAndSelf().Select(e => e.Name.Namespace).Concat(root.DescendantsAndSelf().Attributes().Select(a => a.Name.Namespace)).ToHashSet();
        // Some words begin with a prefix too, and mean nothing to LibreOffice where it is not declared: the names of settings, controls and languages, formulas.
        var spoken = root.DescendantsAndSelf().Attributes().Where(a => Qualified.Contains(a.Name)).Select(a => a.Value.IndexOf(':') is > 0 and < 9 and var colon ? a.Value[..colon] : "").ToHashSet(StringComparer.Ordinal);
        root.Add(OdfNs.Usual.Where(u => used.Contains(u.Name) || spoken.Contains(u.Prefix)).Select(u => new XAttribute(XNamespace.Xmlns + u.Prefix, u.Name.NamespaceName)));
        // What OpenDocument has no words for stands in those of Office and in this engine's own.
        foreach (var (prefix, space) in new (string, XNamespace)[] { ("drawingml", Ns.A), ("c", Ns.C), ("w", Docx.Wml.W), ("fs", Docx.Wml.Own) })
        {
            if (used.Contains(space))
                root.Add(new XAttribute(XNamespace.Xmlns + prefix, space.NamespaceName));
        }
        root.SetAttributeValue(OdfNs.Office + "version", OdfPackageWriter.Version);
        return root;
    }

    /// <summary>The automatic styles others were put in place of by <see cref="Whole"/>.</summary>
    readonly HashSet<string> replaced = new(StringComparer.Ordinal);

    /// <summary>
    /// The automatic style that says itself all that one of paragraphs or letters looks like with the styles it stands on: the words of a shape that are its own
    /// know nothing of common styles in LibreOffice, nor do its paragraphs know the distances that go for all of them (measured).
    /// </summary>
    public string Whole(string family, string name)
    {
        var own = Styles.Find(name);
        var chain = new List<XElement>();
        XElement? Known(string kind, string? at) => Common.Find(e => e.Name.LocalName == kind && (string?)e.Attribute(OdfNs.Style + "family") == family && (string?)e.Attribute(OdfNs.Style + "name") == at);
        for (var next = own ?? Known("style", name); next != null && chain.Count < 64; next = Known("style", (string?)next.Attribute(OdfNs.Style + "parent-style-name")))
            chain.Insert(0, next);
        if (chain.Count == 0 || chain.Count == 1 && own != null && family == "text")
            return name;
        if (family == "paragraph" && Known("default-style", null) is { } usual)
            chain.Insert(0, usual);
        XElement? Said(string group)
        {
            var look = chain.Aggregate(OdfLook.Empty, (l, style) => l.With(style.Element(OdfNs.Style + group)));
            var automatic = look[OdfNs.Style + "use-window-font-color"] == "true";
            var values = look.Values.Where(v => v.Key != OdfNs.Style + "tab-stop-distance" && !(automatic && v.Key == OdfNs.Fo + "color")).Select(v => new XAttribute(v.Key, v.Value)).ToList();
            var parts = look.Children.Select(c => new XElement(c)).ToList();
            return values.Count + parts.Count > 0 ? new XElement(OdfNs.Style + group, values, parts) : null;
        }
        if (own != null)
            replaced.Add(name);
        return Styles.Style(family, [own == null ? new XAttribute(OdfNs.Style + "parent-style-name", name) : null,
            .. (own?.Attributes() ?? []).Where(a => a.Name != OdfNs.Style + "name" && a.Name != OdfNs.Style + "family").Select(a => new XAttribute(a)), Said("paragraph-properties"), Said("text-properties")]);
    }

    /// <summary>Leaves out the automatic styles that others were put in place of, where nothing names them.</summary>
    void Forget(OdfStyleBook book, IEnumerable<XElement> content)
    {
        var used = content.SelectMany(c => c.DescendantsAndSelf().Attributes()).Where(a => a.Name.LocalName.EndsWith("style-name", StringComparison.Ordinal)).Select(a => a.Value).ToHashSet(StringComparer.Ordinal);
        book.Made.RemoveAll(style => (string?)style.Attribute(OdfNs.Style + "name") is { } name && replaced.Contains(name) && !used.Contains(name));
    }

    /// <summary>The document whose body, master pages, properties and settings are given.</summary>
    public byte[] Finish(XElement body, IEnumerable<XElement> masters, XElement meta, XElement settings, string? password)
    {
        if (replaced.Count > 0)
        {
            masters = [.. masters];
            Forget(Pages, [body, .. Pages.Made]);
            Forget(MasterPages, [.. masters, .. MasterPages.Made]);
        }
        static XElement? Holder(string name, IEnumerable<XElement> content) => content.ToList() is { Count: > 0 } list ? new XElement(OdfNs.Office + name, list) : null;
        Package.Add("content.xml", Root("document-content", Holder("font-face-decls", faces), Holder("automatic-styles", Pages.Made), new XElement(OdfNs.Office + "body", body)));
        Package.Add("styles.xml", Root("document-styles", Holder("font-face-decls", faces.Select(f => new XElement(f))), new XElement(OdfNs.Office + "styles", Definitions, Common), Holder("automatic-styles", MasterPages.Made), Holder("master-styles", masters)));
        Package.Add("meta.xml", Root("document-meta", meta));
        if (settings.HasElements)
            Package.Add("settings.xml", Root("document-settings", settings));
        return Package.ToArray(password);
    }
}
