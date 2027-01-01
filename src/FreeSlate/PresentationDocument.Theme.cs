using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Fonts;
using FreeSlate.Opc;
using FreeSlate.Pptx;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Objects;

namespace FreeSlate;

// The theme of a presentation: its colors and fonts, the whole design of another file, and files of its own (catalog: theme.colors, theme.fonts). What PowerPoint does was measured with its object model.
public sealed partial class PresentationDocument
{
    const string OfficeType = "application/vnd.openxmlformats-officedocument.";

    /// <summary>
    /// The colors and the two fonts of the presentation's theme. Given others, whatever names the theme changes with it on all slides, as with another choice of colors or fonts in PowerPoint:
    /// deck.Theme = deck.Theme.WithColor(4, 0x00AA66) with { HeadingFont = "Georgia" }. The colors stand in the order <see cref="Xlsx.Styles.StyleColor.FromTheme"/> numbers them: light 1, dark 1, light 2, dark 2,
    /// the six accents, links and followed links. Of several masters it is the first's that is read, and all are changed (see <see cref="SetTheme"/> for one).
    /// </summary>
    /// <exception cref="ArgumentException">The theme given has not twelve colors, or a font without a name.</exception>
    public WorkbookTheme Theme
    {
        get => ThemeOf(Masters is [var first, ..] ? first : throw new InvalidOperationException("The presentation has no master."));
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            // Masters have names of their own, by which PowerPoint calls them.
            var renamed = value.Name != Theme.Name;
            Edited(_ =>
            {
                foreach (var master in Masters)
                    SetTheme(master, renamed ? value : value with { Name = master.Name });
            });
        }
    }

    /// <summary>The colors and fonts the theme has on a slide, a layout or a master.</summary>
    public WorkbookTheme ThemeOf(uint slide)
    {
        var at = Seen(AnyOf(slide));
        var colors = new uint[12];
        foreach (var (name, place) in ThemeMarkup.SchemeColors)
            colors[place] = at.Theme.Colors.TryGetValue(name, out var color) ? uint.Parse(color.ToHex()[1..], NumberStyles.HexNumber, CultureInfo.InvariantCulture) : 0;
        return new WorkbookTheme { Name = at.MasterPart is { } master && ThemePart(master) is { } part ? context.Load(part).Root.Str("name") ?? "" : "", Colors = colors, HeadingFont = at.Theme.MajorLatin, BodyFont = at.Theme.MinorLatin };
    }

    /// <summary>Gives one master, and with it the slides of its layouts, another theme (see <see cref="Theme"/>).</summary>
    public void SetTheme(uint master, WorkbookTheme theme)
    {
        ArgumentNullException.ThrowIfNull(theme);
        if (theme.Colors.Count != 12)
            throw new ArgumentException("A theme has twelve colors.", nameof(theme));
        if (theme.HeadingFont is { Length: 0 } || theme.BodyFont is { Length: 0 })
            throw new ArgumentException("A theme names its fonts.", nameof(theme));
        var part = MasterOf(master).Part;
        Edited(edit =>
        {
            var had = ThemeOf(master);
            ThemeMarkup.Write(edit.Root(ThemePart(edit, part)), theme.Name, theme.Colors, theme.HeadingFont, theme.BodyFont);
            if ((theme.HeadingFont ?? had.HeadingFont, theme.BodyFont ?? had.BodyFont) != (had.HeadingFont, had.BodyFont))
                FitAll(edit, slides.Where(s => StandsOn(s, part)));
        });
    }

    string? ThemePart(string master) => package.FirstRelationship(master, "theme") is { External: false } link && package.Exists(link.Target) ? link.Target : null;

    /// <summary>The part of a master's theme, made where it has none.</summary>
    string ThemePart(Edit edit, string master)
    {
        if (edit.Relationships(master).FirstOrDefault(r => r is { External: false } && r.Is("theme") && edit.Exists(r.Target)) is { } known)
            return known.Target;
        var look = context.ThemeOf(master);
        var made = edit.Add(Folder + "theme/theme1.xml", OfficeType + "theme+xml", Drawing.Theme.Part("Office", look.MajorLatin, look.MinorLatin));
        edit.Relate(master, "theme", made);
        return made;
    }

    /// <summary>Whether a slide stands on a layout or a master.</summary>
    bool StandsOn(Slide slide, string part) => Seen(slide) is var at && (string.Equals(at.LayoutPart, part, StringComparison.OrdinalIgnoreCase) || string.Equals(at.MasterPart, part, StringComparison.OrdinalIgnoreCase));

    /// <summary>Has the texts of slides fitted anew that shrink, or whose shapes grow: their letters or their places are others now.</summary>
    void FitAll(Edit edit, IEnumerable<Slide> changed, bool places = false)
    {
        foreach (var slide in changed)
        {
            foreach (var shape in MarkupCompatibility.Shown(TreeOf(RootOf(slide.Part)) ?? new XElement("none")).Where(e => e.Name.LocalName == "sp" && e.Element(Ns.P + "txBody") != null && (!places || Placeholders.Ph(e) != null)))
                edit.Fits.Add((slide.Part, ShapeId(shape)));
        }
    }

    // ---- The design of a file

    /// <summary>
    /// Gives slides the design of a file, as PowerPoint's Design tab does: a theme file (.thmx), a template or any other presentation, one of OpenDocument too. Its first master comes with its layouts, its theme and
    /// all it shows, and stands for the slides' own (measured): each slide gets the layout of its kind there, one that is missing there comes along from here, and what stood where its layout had it stands where
    /// the new one has it; all else stays, backgrounds of the slides' own too. Masters no slide is made after any more go, but for those marked to stay. A file of another size is stretched to the size here.
    /// Of a document or a workbook the colors, fonts and effects are taken, for the whole presentation.
    /// </summary>
    /// <param name="file">The bytes of the file.</param>
    /// <param name="slides">The slides that get it; all of them where left out.</param>
    /// <exception cref="InvalidDataException">The file is no such file, or has neither masters nor a theme.</exception>
    public void ApplyTheme(byte[] file, IReadOnlyList<uint>? slides = null)
    {
        ArgumentNullException.ThrowIfNull(file);
        List<Slide> chosen = slides == null ? [.. this.slides] : [.. slides.Distinct().Select(SlideOf)];
        var given = Presented(OpcPackage.Open(file));
        if (given.FirstRelationship("/", "officeDocument") is not { External: false } main || !given.Exists(main.Target))
            throw new InvalidDataException("The file has no theme.");
        if (given.ReadXml(main.Target).Root?.Name.LocalName != "presentation")
        {
            using (given)
                Looked(given, slides);
            return;
        }
        var design = new PresentationDocument(given, fonts, context.Culture, carriedFirst);
        try
        {
            if (design.package.Foreign != null)
            {
                var written = design.ToArray();
                design.Dispose();
                design = Open(written, null, fonts, context.Culture, carriedFirst);
            }
            if (design.Masters.Count == 0)
                throw new InvalidDataException("The file has no slide master.");
            if ((design.context.SlideWidth, design.context.SlideHeight) != (context.SlideWidth, context.SlideHeight))
                design.SetSlideSize(SlideSize.Width, SlideSize.Height);
            Together(() => Designed(design, chosen));
        }
        finally
        {
            design.Dispose();
        }
    }

    /// <summary>A package whose main part is the presentation, also that of a theme file, whose main part leads to one.</summary>
    static OpcPackage Presented(OpcPackage package)
    {
        if (IsTheme(package) && package.FirstRelationship(package.FirstRelationship("/", "officeDocument")!.Target, "officeDocument") is { External: false } own && package.Exists(own.Target))
            package.Replace(OpcPackage.RelationshipsPart("/"), Encoding.UTF8.GetBytes($"<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"{new XText(own.Target)}\"/></Relationships>"));
        return package;
    }

    /// <summary>Whether a package is a theme file (.thmx).</summary>
    static bool IsTheme(OpcPackage package) => package.FirstRelationship("/", "officeDocument") is { External: false } main && package.Exists(main.Target) && package.ContentType(main.Target).EndsWith("themeManager+xml", StringComparison.OrdinalIgnoreCase);

    /// <summary>A theme file opened as a new presentation in its design, as PowerPoint opens one.</summary>
    static PresentationDocument OfTheme(byte[] file, FontLocator? fonts, CultureInfo culture, bool embeddedFontsFirst)
    {
        (double Width, double Height) size;
        using (var design = new PresentationDocument(Presented(OpcPackage.Open(file)), fonts, culture, embeddedFontsFirst))
            size = design.SlideSize;
        using var made = New(size.Width, size.Height, fonts: fonts, culture: culture);
        made.ApplyTheme(file);
        return Open(made.ToArray(), null, fonts, culture, embeddedFontsFirst);
    }

    static bool IsKept(XElement? master) => master.Bool("preserve") == true;

    /// <summary>Has slides stand on the first master of another presentation.</summary>
    void Designed(PresentationDocument design, List<Slide> chosen)
    {
        var ground = "";
        var stays = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var layouts = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        // First what comes along, so that the slides find it here.
        Edited(edit =>
        {
            var all = new Insertion(this, edit, design, keepsDesign: true);
            foreach (var (i, master) in design.Masters.Index())
            {
                if (i == 0 || IsKept(design.context.Load(master.Part).Root))
                    stays.Add(all.Design(master.Part));
                if (i == 0)
                    ground = stays.First();
            }
            var here = new Insertion(this, edit, ground);
            foreach (var layout in chosen.Select(s => Seen(s).LayoutPart).OfType<string>().Distinct(StringComparer.OrdinalIgnoreCase))
                layouts[layout] = here.LayoutFor(layout);
        });
        Edited(edit =>
        {
            foreach (var slide in chosen)
            {
                if (Seen(slide).LayoutPart is { } had && !string.Equals(layouts[had], had, StringComparison.OrdinalIgnoreCase))
                    Grounded(edit, slide.Id, layouts[had]);
            }
            foreach (var master in Masters.Where(m => !stays.Contains(m.Part) && !IsKept(context.Load(m.Part).Root)).ToList())
            {
                if (slides.All(s => chosen.Contains(s) && Seen(s).LayoutPart is { } had && !string.Equals(layouts[had], had, StringComparison.OrdinalIgnoreCase) || !StandsOn(s, master.Part)))
                    Ungrounded(edit, master);
            }
            FitAll(edit, chosen);
        });
    }

    /// <summary>
    /// Has a slide stand on a layout of another master. What its placeholders hold keeps the place it was given; what stands where its layout has it goes where the new one has it (measured: also pictures, tables
    /// and charts, which always say where they stand). No place comes or comes back, and only an empty one goes that the layout has not.
    /// </summary>
    void Grounded(Edit edit, uint slide, string part)
    {
        var at = At(slide);
        var root = edit.Root(PartOf(slide));
        var layout = context.Load(part);
        var master = package.FirstRelationship(part, "slideMaster") is { External: false } link && package.Exists(link.Target) ? context.Load(link.Target) : null;
        var held = PlacesOf(root).Select(p => (p.Shape, Type: Placeholders.Type(p.Ph), Holds: Held(p.Shape), Empty: IsEmpty(p.Shape), Frame: FrameOf(slide, p.Shape), Own: HasPlace(p.Shape),
            Box: Placeholders.InLayout(at.Layout, p.Ph) is { } place ? PlaceIn(place, at.Master) : null)).ToList();
        var places = PlacesOf(layout.Root);
        var takes = Taken([.. places.Select(p => Placeholders.Type(p.Ph))], [.. held.Select(h => (h.Type, h.Holds, h.Empty))]);
        Lay(edit, slide, part);
        for (var i = 0; i < held.Count; i++)
        {
            var (shape, _, _, empty, frame, own, box) = held[i];
            if (Array.IndexOf(takes, i) is >= 0 and var p)
            {
                var (place, ph) = places[p];
                foreach (var twin in Twins(shape))
                    Placeholders.Ph(twin)?.ReplaceAttributes(ph.Attributes().Where(a => PlaceAttributes.Contains(a.Name.LocalName)));
                if (!empty && own && box is { } was && PlaceIn(place, master) is { } now && KindOf(shape) is not (SlideShapeKind.Shape or SlideShapeKind.Connector or SlideShapeKind.Group) && InPlace(slide, shape, frame, was))
                    Placed(edit, slide, shape, frame, now, Placeholders.Type(ph) == "pic");
            }
            else if (empty)
                Take(edit, slide, shape);
            else if (!own)
            {
                foreach (var twin in Twins(shape))
                    Write(twin, frame);
            }
        }
    }

    /// <summary>Whether a picture, a table or a chart stands where a place has it: at its edges, a picture or a film in its middle, a table as wide as it is.</summary>
    bool InPlace(uint slide, XElement shape, ObjectFrame frame, ObjectFrame box)
    {
        // Columns of whole points and the like leave a little over.
        static bool Near(double a, double b) => Math.Abs(a - b) <= Units.EmuPerPoint / 2;
        if (frame.Turn != 0 || frame.Across || frame.Down)
            return false;
        switch (KindOf(shape))
        {
            case SlideShapeKind.Table:
                return Near(frame.X, box.X) && Near(frame.Y, box.Y) && Near(frame.Width, box.Width);
            case SlideShapeKind.Picture or SlideShapeKind.Video or SlideShapeKind.Audio:
                var size = (KindOf(shape) == SlideShapeKind.Picture ? new SlideShape(this, slide, ShapeId(shape)).OriginalSize : null) ?? (frame.Width / Units.EmuPerPoint, frame.Height / Units.EmuPerPoint);
                var usual = SlideShape.Within(box, size);
                return Near(frame.X, usual.X) && Near(frame.Y, usual.Y) && Near(frame.Width, usual.Width) && Near(frame.Height, usual.Height);
            default:
                return Near(frame.X, box.X) && Near(frame.Y, box.Y) && Near(frame.Width, box.Width) && Near(frame.Height, box.Height);
        }
    }

    /// <summary>Takes the colors, fonts and effects of a document that is no presentation.</summary>
    void Looked(OpcPackage given, IReadOnlyList<uint>? slides)
    {
        var theme = ThemeMarkup.Of(given) ?? throw new InvalidDataException("The file has no theme.");
        if (slides != null)
            throw new InvalidOperationException("The file has no slide masters, which slides of their own design need; its colors and fonts are for the whole presentation.");
        List<XElement> pieces = [ThemeMarkup.Piece(theme, "clrScheme")!, ThemeMarkup.Piece(theme, "fontScheme")!, ThemeMarkup.Piece(theme, "fmtScheme")!];
        ThemeMarkup.Unpictured(pieces[2]);
        Edited(edit =>
        {
            foreach (var master in Masters)
            {
                var root = edit.Root(ThemePart(edit, master.Part));
                root.SetAttributeValue("name", theme.Str("name") ?? "");
                ThemeMarkup.Take(root, pieces);
            }
            FitAll(edit, this.slides);
        });
    }

    // ---- Theme files

    /// <summary>
    /// The design of the presentation as a theme file (.thmx), which PowerPoint offers to other presentations and Word and Excel take colors, fonts and effects from: its masters with their layouts and themes, and
    /// no slides. <see cref="Save(string)"/> writes one too where the name ends in .thmx.
    /// </summary>
    public byte[] SaveTheme()
    {
        using var bare = New(SlideSize.Width, SlideSize.Height, fonts: fonts, culture: context.Culture);
        using var from = package.Foreign != null ? Open(ToArray(), null, fonts, context.Culture, carriedFirst) : null;
        var design = from ?? this;
        bare.Edited(edit =>
        {
            var all = new Insertion(bare, edit, design, keepsDesign: true);
            foreach (var master in design.Masters)
                all.Design(master.Part);
            if (design.context.Presentation.Root?.Element(Ns.P + "defaultTextStyle") is { } letters && edit.Root(bare.context.PresentationPart) is var root)
            {
                root.Elements(Ns.P + "defaultTextStyle").Remove();
                root.Elements().Last(e => e.Name.LocalName is not "extLst").AddAfterSelf(new XElement(letters));
            }
        });
        bare.DeleteSlide(bare.Slides[0]);
        if (bare.Masters.Count > design.Masters.Count)
            bare.DeleteMaster(bare.Masters[0]);

        // The masters and all they lead to, in the folder theme files have them in.
        var (source, folder) = (bare.package, bare.Folder);
        var presentation = bare.context.PresentationPart;
        var names = new List<string>();
        var open = new Stack<string>(source.Relationships(presentation).Where(r => r is { External: false } && r.Is("slideMaster")).Select(r => r.Target).Reverse());
        while (open.TryPop(out var part))
        {
            if (names.Contains(part, StringComparer.OrdinalIgnoreCase) || !source.Exists(part))
                continue;
            names.Add(part);
            foreach (var link in source.Relationships(part).Where(r => !r.External))
                open.Push(link.Target);
        }
        const string manager = "/theme/theme/themeManager.xml", main = "/theme/presentation.xml", relation = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
        string Moved(string part) => part.StartsWith(folder, StringComparison.OrdinalIgnoreCase) ? "/theme/" + part[folder.Length..] : "/theme" + part;
        XNamespace packages = "http://schemas.openxmlformats.org/package/2006/relationships", types = "http://schemas.openxmlformats.org/package/2006/content-types";
        static XElement Linked(XNamespace packages, IEnumerable<(string Id, string Type, string Target, bool External)> links) => new(packages + "Relationships",
            links.Select(l => new XElement(packages + "Relationship", new XAttribute("Id", l.Id), new XAttribute("Type", l.Type), new XAttribute("Target", l.Target), l.External ? new XAttribute("TargetMode", "External") : null)));
        var shown = new XElement(Ns.P + "presentation", new XAttribute(XNamespace.Xmlns + "a", Ns.A.NamespaceName), new XAttribute(XNamespace.Xmlns + "r", Ns.R.NamespaceName), new XAttribute(XNamespace.Xmlns + "p", Ns.P.NamespaceName),
            bare.context.Presentation.Root!.Elements().Where(e => e.Name.LocalName is "sldMasterIdLst" or "sldSz" or "notesSz" or "defaultTextStyle").Select(e => new XElement(e)));
        using var file = new MemoryStream();
        using (var zip = new ZipArchive(file, ZipArchiveMode.Create, leaveOpen: true))
        {
            void Put(string name, byte[] bytes)
            {
                using var stream = zip.CreateEntry(name.TrimStart('/'), CompressionLevel.Optimal).Open();
                stream.Write(bytes);
            }
            void Markup(string name, XElement root) => Put(name, PackageParts.Bytes(new XDocument(root)));
            Markup(OpcPackage.ContentTypesPart, new XElement(types + "Types", new XElement(types + "Default", new XAttribute("Extension", "rels"), new XAttribute("ContentType", "application/vnd.openxmlformats-package.relationships+xml")),
                new XElement(types + "Default", new XAttribute("Extension", "xml"), new XAttribute("ContentType", "application/xml")),
                new[] { (Name: manager, Type: OfficeType + "themeManager+xml"), (Name: main, Type: OfficeType + "presentationml.presentation.main+xml") }.Concat(names.Select(n => (Name: Moved(n), Type: source.ContentType(n))))
                    .Select(p => new XElement(types + "Override", new XAttribute("PartName", p.Name), new XAttribute("ContentType", p.Type)))));
            Markup(OpcPackage.RelationshipsPart("/"), Linked(packages, [("rId1", relation + "officeDocument", manager, false)]));
            Markup(manager, new XElement(Ns.A + "themeManager", new XAttribute(XNamespace.Xmlns + "a", Ns.A.NamespaceName)));
            Markup(OpcPackage.RelationshipsPart(manager), Linked(packages, [("rId1", relation + "theme", Moved(bare.ThemePart(bare.Masters[0].Part)!), false), ("rId2", relation + "officeDocument", main, false)]));
            Markup(main, shown);
            Markup(OpcPackage.RelationshipsPart(main), Linked(packages, source.Relationships(presentation).Where(r => r is { External: false } && r.Is("slideMaster")).Select(r => (r.Id, r.Type, Moved(r.Target), false))));
            foreach (var name in names)
            {
                Put(Moved(name), source.ReadBytes(name));
                if (source.Relationships(name) is { Count: > 0 } links)
                    Markup(OpcPackage.RelationshipsPart(Moved(name)), Linked(packages, links.Select(l => (l.Id, l.Type, l.External ? l.Target : Moved(l.Target), l.External))));
            }
        }
        return file.ToArray();
    }

    /// <summary>The colors, the fonts or the effects of the presentation's theme as a file of their own, such as Office keeps in the folder of its themes; workbooks take it too (<see cref="Workbook.ApplyThemeScheme"/>).</summary>
    /// <param name="scheme">What of the theme.</param>
    /// <param name="name">What the lists of Office call it.</param>
    public byte[] SaveThemeScheme(ThemeScheme scheme, string name)
    {
        ArgumentException.ThrowIfNullOrEmpty(name);
        var theme = (Masters is [var first, ..] ? ThemePart(first.Part) : null) ?? throw new InvalidOperationException("The presentation has no theme.");
        return ThemeMarkup.Scheme(context.Load(theme).Root!, scheme, name);
    }

    /// <summary>Gives all masters the colors, the fonts or the effects of such a file.</summary>
    /// <exception cref="InvalidDataException">The file holds none.</exception>
    public void ApplyThemeScheme(ThemeScheme scheme, byte[] file)
    {
        ArgumentNullException.ThrowIfNull(file);
        var given = ThemeMarkup.ReadScheme(scheme, file);
        Edited(edit =>
        {
            foreach (var master in Masters)
                ThemeMarkup.Take(edit.Root(ThemePart(edit, master.Part)), given);
            if (scheme == ThemeScheme.Fonts)
                FitAll(edit, slides);
        });
    }
}
