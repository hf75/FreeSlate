using System.Globalization;
using System.Xml;
using System.Xml.Linq;

namespace FreeSlate.Odf;

/// <summary>
/// A document of an OpenDocument file as its readers see it: its content, its styles, what it says of itself and how it was
/// looked at last, whether the file is a package or one flat XML document; an object within it (a chart, a formula, a text) is a
/// document of its own.
/// </summary>
sealed class OdfDocument
{
    readonly OdfPackage? package;

    /// <summary>The folder of the package an object lies in, "Object 1/"; empty for the document itself.</summary>
    public string Folder { get; }

    public OdfKind Kind { get; private set; }

    /// <summary>What the document holds: office:text, office:presentation, office:chart …; for a formula the MathML itself.</summary>
    public XElement Body { get; }

    public OdfStyles Styles { get; } = new();
    public XElement? Meta { get; }
    public XElement? Settings { get; }
    public XElement? Scripts { get; }

    /// <summary>The program that wrote the file.</summary>
    public string Generator
    {
        get;
        private set => (field, release) = (value, Release.Of(value));
    }

    /// <summary>The parts of the document that hold styles: styles.xml before content.xml.</summary>
    public IReadOnlyList<XElement> Roots { get; }

    /// <summary>Whether PowerPoint, Word or Excel wrote the file: some things they write otherwise than the standard means them.</summary>
    public bool ByOffice => Generator.StartsWith("MicrosoftOffice", StringComparison.Ordinal);

    /// <summary>
    /// Whether the alignments "start" and "end" are the left and the right also where the lines run from the right: so StarOffice,
    /// OpenOffice before its version 4.1 and LibreOffice before its version 26.2 wrote them, and so LibreOffice reads the files of these.
    /// Else they are the beginning and the end of the lines, as the standard says.
    /// </summary>
    public bool StartIsLeft => release is { Open: var open } known && known.Before(open ? 4 : 26, open ? 1 : 2);

    /// <summary>
    /// Whether the ground of a text's pages ends at their margins where the file does not say how far it reaches: so it was before LibreOffice 6.3, and with pictures before its version 7.
    /// </summary>
    public bool GroundsEndAtMargins(bool pictured) => release is { Open: var open } known && (open || known.Before(6, 3) || pictured && known.Before(7, 0));

    /// <summary>
    /// Whether the words of a custom shape break at its sides where no style says anything of it: only where the file has a default style of shapes, and not in files of OpenOffice and LibreOffice
    /// before their versions 3.4; but always in drawings and slides without the common style "standard" (measured with files that name 28 programs, with eighteen sorts of common styles).
    /// </summary>
    public bool ShapesBreakLines => breaks ??= Kind is OdfKind.Drawing or OdfKind.Presentation && Styles.Find("graphic", "standard") == null
        || Styles.Default("graphic") != null && !(release is { } known && known.Before(3, 4));

    bool? breaks;

    /// <summary>A version of OpenOffice or of LibreOffice.</summary>
    readonly record struct Release(bool Open, int Major, int Minor)
    {
        public bool Before(int major, int minor) => (Major, Minor).CompareTo((major, minor)) < 0;

        /// <summary>
        /// The version a program's name tells, as LibreOffice 26.8 takes it for one (measured with files that name 117 programs): of OpenOffice, StarOffice and their like by the number of the build,
        /// of LibreOffice and those made of it by the number behind the name where a build of it is named too. Any other, among them OpenOffice.org 3.4.1, StarOffice 9 and some versions of
        /// Collabora Office, is null and counts for the newest.
        /// </summary>
        public static Release? Of(string generator)
        {
            if (generator.StartsWith("OpenOffice.org 1", StringComparison.Ordinal) || generator.StartsWith("StarOffice 6", StringComparison.Ordinal) || generator.StartsWith("StarOffice 7", StringComparison.Ordinal)
                || generator.StartsWith("StarSuite 6", StringComparison.Ordinal) || generator.StartsWith("StarSuite 7", StringComparison.Ordinal))
                return new Release(true, 1, 0);
            if (generator.StartsWith("NeoOffice/2", StringComparison.Ordinal))
                return new Release(true, 2, 0);
            if (generator.IndexOf('/') is not (> 0 and var slash) || generator[..slash].Contains(' '))
                return null;
            const string Build = " OpenOffice.org_project/";
            if (generator.IndexOf(Build, StringComparison.Ordinal) is > 0 and var project)
            {
                var number = generator[(project + Build.Length)..];
                var build = number.IndexOf("$Build-", StringComparison.Ordinal) is > 0 and var at ? Number(number[(at + 7)..]) : null;
                return Number(number) switch
                {
                    >= 640 and <= 645 => new Release(true, 1, 0), 680 => new Release(true, 2, 0), 300 when build is <= 9379 => new Release(true, 3, 0), 310 or 320 or 330 => new Release(true, 3, 1), 340 => new Release(true, 3, 4),
                    >= 400 and < 410 => new Release(true, 4, 0), >= 410 and < 640 => new Release(true, 4, 1), _ => null,
                };
            }
            if (!generator.Contains(" LibreOffice_project/", StringComparison.Ordinal))
                return null;
            var version = generator[(slash + 1)..].Split('.', '$', ' ');
            return version is [var major, var minor, ..] && Number(major) is { } first && Number(minor) is { } second
                && (first, second) is (3 or 5 or 6 or 7, _) or (4, < 5) or (24 or 25, 2 or 8) or ( >= 26, _) && !(minor.Length > 1 && minor[0] == '0') ? new Release(false, first, second) : null;
        }

        static int? Number(string text)
        {
            var digits = text.TakeWhile(char.IsAsciiDigit).Take(6).Count();
            return digits == 0 ? null : int.Parse(text.AsSpan(0, digits), NumberStyles.None, CultureInfo.InvariantCulture);
        }
    }

    Release? release;

    /// <summary>
    /// How many degrees a number without a unit is worth as the angle of a gradient: tenths of one as Office writes it, else whole ones since version 1.2 of the standard, but tenths in older
    /// files and in those of version 1.2 that StarOffice, OpenOffice and LibreOffice before its version 7 wrote. A hatch turns by tenths in all of them.
    /// </summary>
    public double BareAngle => ByOffice || Ours || Version.CompareTo((1, 2)) < 0 || Version == (1, 2) && release is { Open: var open, Major: var major } && (open || major < 7) ? 0.1 : 1;

    /// <summary>The version of the standard the file says it follows; the first one where it says none.</summary>
    (int Major, int Minor) Version =>
        Roots.Select(root => (string?)root.AncestorsAndSelf().Last().Attribute(OdfNs.Office + "version")).FirstOrDefault(v => v != null)?.Split('.') is [var major, var minor, ..]
        && int.TryParse(major, NumberStyles.None, CultureInfo.InvariantCulture, out var first) && int.TryParse(minor, NumberStyles.None, CultureInfo.InvariantCulture, out var second) ? (first, second) : (1, 0);

    /// <summary>
    /// The colors of the fillings and the lines of drawings where a file says none. A program leaves out what is usual in it: that was another blue before LibreOffice 4.2, with black lines, and
    /// is one more in Apache's OpenOffice 4. LibreOffice takes the colors of the program that wrote the file where that has a default style of drawings.
    /// </summary>
    public (string Fill, string Line) Usual => ByOffice ? ("729FCF", "000000") : Kind == OdfKind.Chart || !Styles.Says("graphic") || release is not { } known ? ("729FCF", "3465A4")
        : known is { Open: true, Major: >= 4 } ? ("CFE7F5", "808080") : known.Open || known.Before(4, 2) ? ("99CCFF", "000000") : ("729FCF", "3465A4");

    /// <summary>
    /// Whether this engine wrote it. What such a file says means the same as in any other; only what other programs leave open
    /// is known here: that the numbers are Office's own, and how it mixes the colors of a gradient.
    /// </summary>
    public bool Ours => Generator.StartsWith(OdfOutput.Generator, StringComparison.Ordinal);

    /// <summary>
    /// Whether a program of the time before OpenOffice.org 3 wrote it, whose files LibreOffice knows by their build and reads a little
    /// otherwise (measured).
    /// </summary>
    public bool Elder => elder ??= Generator.IndexOf("_project/680m", StringComparison.Ordinal) is >= 0 and var at && Generator.IndexOf("$Build-", at, StringComparison.Ordinal) > 0
        || Generator.StartsWith("NeoOffice/2", StringComparison.Ordinal);

    bool? elder;

    /// <summary>
    /// Whether OpenOffice before its version 4.1 or LibreOffice before 26.8 wrote it: a text of theirs may mean by what it does not say what those programs did
    /// (measured with files that name 21 programs).
    /// </summary>
    public bool Former => release is { Open: var open } known && known.Before(open ? 4 : 26, open ? 1 : 8);

    public OdfPackage? Package => package;

    OdfDocument(OdfPackage? package, string folder, XElement content, XElement? styles, XElement? meta, XElement? settings, OdfKind kind)
    {
        (this.package, Folder) = (package, folder);
        var office = OdfNs.Office;
        Settle(content);
        if (styles != null)
            Settle(styles);
        Meta = (meta ?? content).Element(office + "meta");
        Settings = (settings ?? content).Element(office + "settings");
        Scripts = content.Element(office + "scripts");
        Generator = (string?)Meta?.Element(OdfNs.Meta + "generator") ?? "";
        Roots = styles != null ? [styles, content] : [content];
        if (content.Name.Namespace == OdfNs.Math || content.Name.LocalName == "math")
        {
            (Body, Kind) = (content, OdfKind.Formula);
            return;
        }
        if (styles != null)
            Styles.Read(styles, ofMaster: true);
        Styles.Read(content, ofMaster: false);
        if (content.Name == office + "document")
            Styles.ShareAutomatic();
        Body = content.Element(office + "body")?.Elements().FirstOrDefault(e => e.Name.Namespace == office)
            ?? throw new InvalidDataException("The OpenDocument file has no content.");
        Kind = kind is not OdfKind.Unknown ? kind : Body.Name.LocalName switch
        {
            "text" => (string?)Body.Attribute(OdfNs.Text + "global") == "true" ? OdfKind.Master : OdfKind.Text,
            "spreadsheet" => OdfKind.Spreadsheet,
            "presentation" => OdfKind.Presentation,
            "drawing" => OdfKind.Drawing,
            "chart" => OdfKind.Chart,
            "image" => OdfKind.Image,
            "database" => OdfKind.Database,
            _ => OdfKind.Unknown,
        };
        Styles.Shares = SharesOf(Generator, Body);
        // A package whose element for master pages is empty has none, a file of one piece has them with the element alone (measured with LibreOffice).
        if (Kind is OdfKind.Text or OdfKind.Master && !ByOffice && !Ours && package != null && folder.Length == 0)
            Styles.Linked = LinkedBy(Roots, package.Flat);
    }

    /// <summary>Whether the common styles of a text of another program stand on each other: they do in one that has page styles.</summary>
    /// <param name="flat">Whether the file is of one piece.</param>
    public static bool LinkedBy(IEnumerable<XElement> roots, bool flat) => roots.Any(r => r.Element(OdfNs.Office + "master-styles") is { } masters && (flat || masters.HasElements));

    /// <summary>Which sizes and margins in percent count in a file, by the program that wrote it and by what it holds.</summary>
    public static OdfShares SharesOf(string generator, XElement body) =>
        generator.StartsWith("MicrosoftOffice", StringComparison.Ordinal) || generator.StartsWith(OdfOutput.Generator, StringComparison.Ordinal) ? OdfShares.All
        : body.Name.LocalName switch { "text" => OdfShares.OfNamed, "presentation" or "drawing" => OdfShares.None, _ => OdfShares.All };

    /// <summary>LibreOffice has names of its own for what the standard has at other places only: a table within a shape, the header of a first page.</summary>
    static void Settle(XElement root)
    {
        foreach (var element in root.Descendants().Where(e => e.Name.Namespace == OdfNs.Loext).ToList())
        {
            var name = element.Name.LocalName;
            if (name.StartsWith("table", StringComparison.Ordinal) || name == "covered-table-cell")
                element.Name = OdfNs.Table + name;
            else if (name is "header-first" or "footer-first")
                element.Name = OdfNs.Style + name;
        }
    }

    /// <summary>The document of a file, or of a folder within it.</summary>
    /// <exception cref="InvalidDataException">The document's markup cannot be read.</exception>
    public static OdfDocument Open(OdfPackage package, string folder = "")
    {
        try
        {
            if (package.Flat)
                return Flat(OdfFlat.Inward(OdfPackage.Xml(package.Whole).Root!), package);
            XElement? Part(string name)
            {
                if (package.TryRead(folder + name) is not { Length: > 0 } bytes)
                    return null;
                try
                {
                    return OdfPackage.Xml(bytes).Root;
                }
                catch (XmlException) when (name != "content.xml")
                {
                    // What a document says of itself or how it was looked at may be damaged: its text is not.
                    return null;
                }
            }
            var content = Part("content.xml") ?? throw new InvalidDataException("The OpenDocument file has no content.");
            var type = folder.Length == 0 ? package.MediaType : package.TypeOf(folder);
            return new OdfDocument(package, folder, content, Part("styles.xml"), Part("meta.xml"), Part("settings.xml"), OdfPackage.KindOf(type));
        }
        catch (XmlException e)
        {
            throw new InvalidDataException("The OpenDocument file's markup cannot be read: " + e.Message, e);
        }
    }

    /// <summary>
    /// What a reader of its own has read of a package: the declarations and automatic styles of its content, and the elements of
    /// its body that others are to read (the shapes of a spreadsheet).
    /// </summary>
    public static OdfDocument Around(OdfPackage package, IEnumerable<XElement> head, XElement? styles, XElement? meta, IEnumerable<XElement> body)
    {
        var office = OdfNs.Office;
        return new OdfDocument(package, "", new XElement(office + "document-content", head, new XElement(office + "body", new XElement(office + "spreadsheet", body))), styles, meta, null, OdfKind.Spreadsheet);
    }

    /// <summary>The document of one XML element with everything in it: a flat file, or an object within one.</summary>
    static OdfDocument Flat(XElement root, OdfPackage? package) =>
        new(package, "", root, null, null, null, OdfPackage.KindOf((string?)root.Attribute(OdfNs.Office + "mimetype")));

    /// <summary>
    /// An object a frame holds (draw:object): a folder of the package, or the document written within the element; null where it
    /// is neither, as a link to another file.
    /// </summary>
    public OdfDocument? Object(XElement element)
    {
        if (alone != null && (string?)element.Attribute(OdfNs.XLink + "href") == Itself)
            return alone;
        try
        {
            if (element.Elements().FirstOrDefault(e => e.Name == OdfNs.Office + "document" || e.Name.LocalName == "math") is { } within)
                return Within(Flat(within, package));
            if (Entry((string?)element.Attribute(OdfNs.XLink + "href")) is not { } name || package == null)
                return null;
            name = name.TrimEnd('/');
            return package.Exists(name + "/content.xml") ? Within(Open(package, name + "/")) : null;
        }
        catch (Exception e) when (e is InvalidDataException or XmlException)
        {
            return null;
        }
    }

    /// <summary>The object of a file that holds nothing else, which this document was made to show.</summary>
    OdfDocument? alone;

    /// <summary>The address such an object has in it.</summary>
    const string Itself = ".";

    /// <summary>
    /// A document that shows an object which is a file by itself: a drawing of one page, as large as the chart or the picture, or a text
    /// in which the formula stands alone.
    /// </summary>
    public OdfDocument Shown()
    {
        var (office, draw, style) = (OdfNs.Office, OdfNs.Draw, OdfNs.Style);
        XElement Paper(string width, string height) => new(office + "automatic-styles",
            new XElement(style + "page-layout", new XAttribute(style + "name", "Sheet"), new XElement(style + "page-layout-properties", new XAttribute(OdfNs.Fo + "page-width", width), new XAttribute(OdfNs.Fo + "page-height", height),
                new XAttribute(OdfNs.Fo + "margin", Kind == OdfKind.Formula ? "56.7pt" : "0pt"))));
        XElement Master() => new(office + "master-styles", new XElement(style + "master-page", new XAttribute(style + "name", "Sheet"), new XAttribute(style + "page-layout-name", "Sheet")));
        XElement Held() => new(draw + "object", new XAttribute(OdfNs.XLink + "href", Itself));
        XElement content;
        if (Kind == OdfKind.Formula)
        {
            content = new XElement(office + "document-content", Paper("595.3pt", "841.9pt"), Master(), new XElement(office + "body", new XElement(office + "text",
                new XElement(OdfNs.Text + "p", new XAttribute(OdfNs.Text + "style-name", "Alone"), new XElement(draw + "frame", new XAttribute(OdfNs.Text + "anchor-type", "as-char"), Held())))));
            content.Element(office + "automatic-styles")!.Add(new XElement(style + "style", new XAttribute(style + "name", "Alone"), new XAttribute(style + "family", "paragraph"), new XAttribute(style + "master-page-name", "Sheet"),
                new XElement(style + "paragraph-properties", new XAttribute(OdfNs.Fo + "text-align", "center"))));
        }
        else
        {
            var frame = Kind == OdfKind.Image && Body.Element(draw + "frame") is { } own ? new XElement(own) : new XElement(draw + "frame", Held());
            string Side(string name, double usual) => OdfUnits.Points((string?)(Kind == OdfKind.Chart ? Body.Element(OdfNs.Chart + "chart") : frame)?.Attribute(OdfNs.Svg + name)) is > 1 and var points ? OdfUnits.PointText(points) : OdfUnits.PointText(usual);
            var (width, height) = (Side("width", 453.6), Side("height", 255.15));
            foreach (var (name, value) in new[] { ("x", "0pt"), ("y", "0pt"), ("width", width), ("height", height) })
                frame.SetAttributeValue(OdfNs.Svg + name, value);
            frame.SetAttributeValue(OdfNs.Text + "anchor-type", null);
            content = new XElement(office + "document-content", Kind == OdfKind.Image ? Roots[^1].Elements().Where(e => e.Name != office + "body" && e.Name != office + "master-styles" && e.Name != office + "automatic-styles") : null, Paper(width, height), Master(),
                new XElement(office + "body", new XElement(office + "drawing", new XElement(draw + "page", new XAttribute(draw + "name", (string?)frame.Attribute(draw + "name") ?? ""), new XAttribute(draw + "master-page-name", "Sheet"), frame))));
            if (Kind == OdfKind.Image && Roots[^1].Element(office + "automatic-styles") is { } looks)
                content.Element(office + "automatic-styles")!.Add(looks.Elements());
        }
        return new OdfDocument(package, Folder, content, Kind == OdfKind.Image && Roots.Count > 1 ? Roots[0] : null, Meta?.Parent, Settings?.Parent, Kind == OdfKind.Formula ? OdfKind.Text : OdfKind.Drawing) { alone = Kind == OdfKind.Image ? null : this };
    }

    /// <summary>An object that does not say which program wrote it is of the one that wrote the document.</summary>
    OdfDocument Within(OdfDocument held)
    {
        if (held.Generator.Length == 0)
            held.Generator = Generator;
        return held;
    }

    /// <summary>The name of the package's entry an address within the document means; null for one outside.</summary>
    public string? Entry(string? href)
    {
        if (string.IsNullOrEmpty(href) || package == null || package.Flat)
            return null;
        var name = href.StartsWith("./", StringComparison.Ordinal) ? href[2..] : href.StartsWith("vnd.sun.star.Package:", StringComparison.Ordinal) ? href["vnd.sun.star.Package:".Length..] : href;
        if (name.Contains(':', StringComparison.Ordinal) || name.StartsWith("../", StringComparison.Ordinal) || name.StartsWith('/'))
            return null;
        name = Folder + name;
        if (package.Exists(name) || package.Names.Any(n => n.StartsWith(name.TrimEnd('/') + "/", StringComparison.Ordinal)))
            return name;
        var plain = Uri.UnescapeDataString(name);
        return package.Exists(plain) ? plain : null;
    }

    /// <summary>Where a picture stands that the file only names: an address, or a path from the file's folder; null for one that should be in the file.</summary>
    public string? Outside(string? href)
    {
        if (href is not { Length: > 0 } || href.StartsWith('#') || href.StartsWith("vnd.sun.star", StringComparison.OrdinalIgnoreCase) || href.StartsWith("data:", StringComparison.OrdinalIgnoreCase))
            return null;
        if (Uri.TryCreate(href, UriKind.Absolute, out var whole) && whole.Scheme is "http" or "https" or "file" or "ftp")
            return href;
        // What leads out of the package begins with a step out of it.
        var path = Package is null ? href : href.StartsWith("../", StringComparison.Ordinal) ? href[3..] : null;
        return path is { Length: > 0 } && Uri.TryCreate(path, UriKind.Relative, out _) ? path : null;
    }

    /// <summary>The bytes a picture, object or sound element holds: an entry of the package, or written within it in base 64; null where it is elsewhere.</summary>
    public byte[]? Bytes(XElement element)
    {
        if (element.Element(OdfNs.Office + "binary-data") is { } data)
            return OdfFlat.Decoded(data.Value);
        var href = (string?)element.Attribute(OdfNs.XLink + "href");
        if (href?.StartsWith("data:", StringComparison.Ordinal) == true && href.IndexOf(";base64,", StringComparison.Ordinal) is > 0 and var comma)
            return OdfFlat.Decoded(href[(comma + 8)..]);
        if (Entry(href) is not { } name)
            return null;
        try
        {
            return package!.TryRead(name);
        }
        catch (InvalidDataException)
        {
            return null;
        }
    }

    /// <summary>
    /// A setting the program that wrote the file kept with it ("ShowChanges"), of its view or its configuration. The names of such sets
    /// begin with a prefix whose namespace the file must declare: LibreOffice passes over sets of programs that leave it out.
    /// </summary>
    public string? Setting(string name) =>
        Sets.SelectMany(s => s.Descendants(OdfNs.Config + "config-item")).FirstOrDefault(i => (string?)i.Attribute(OdfNs.Config + "name") == name)?.Value;

    IEnumerable<XElement> Sets => Settings?.Elements(OdfNs.Config + "config-item-set").Where(s => ((string?)s.Attribute(OdfNs.Config + "name"))?.IndexOf(':') is > 0 and var colon
        && s.GetNamespaceOfPrefix(((string)s.Attribute(OdfNs.Config + "name")!)[..colon]) != null) ?? [];

    /// <summary>
    /// Whether the file says how it is laid out at all: a file that does and leaves a setting out is as old as that, and goes by
    /// how it was before there was the setting; one that says nothing goes by how texts are laid out today (measured with LibreOffice).
    /// </summary>
    public bool Configured => configured ??= Sets.Any(s => ((string)s.Attribute(OdfNs.Config + "name")!).EndsWith("configuration-settings", StringComparison.Ordinal));
    bool? configured;

    /// <summary>A piece of what the document says of itself (dc:title, meta:keyword …).</summary>
    public string? Property(XName name) => (string?)Meta?.Element(name) is { Length: > 0 } text ? text : null;
}
