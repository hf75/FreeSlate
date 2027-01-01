using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Odf;
using FreeSlate.Opc;
using FreeSlate.Pptx;
using FreeSlate.Rendering;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate;

/// <summary>
/// A slide master: what the slides of all its layouts have in common, their background, the places of titles and texts and how these look, and the objects under everything else. Where a member of
/// <see cref="PresentationDocument"/> takes a slide it takes a master too: deck.AddPicture(deck.Masters[0], logo, 850, 20) puts a picture on all slides.
/// </summary>
/// <param name="Id">The number it has in the presentation, which no slide and no layout has.</param>
/// <param name="Part">The part of the file it stands in.</param>
/// <param name="Name">The name of its theme, by which PowerPoint calls it.</param>
/// <param name="Layouts">Its layouts in their order.</param>
public sealed record DeckMaster(uint Id, string Part, string Name, IReadOnlyList<DeckLayout> Layouts)
{
    public static implicit operator uint(DeckMaster master) => master.Id;
}

/// <summary>A layout: the places slides made from it have, and what differs from its master. Where a member of <see cref="PresentationDocument"/> takes a slide it takes a layout too.</summary>
/// <param name="Id">The number it has in the presentation, which no slide and no master has.</param>
/// <param name="Part">The part of the file it stands in.</param>
/// <param name="Name">What PowerPoint's gallery calls it.</param>
/// <param name="Master">The number of its master.</param>
public sealed record DeckLayout(uint Id, string Part, string Name, uint Master)
{
    public static implicit operator uint(DeckLayout layout) => layout.Id;

    /// <summary>The part, as <see cref="PresentationDocument.AddSlide"/> and <see cref="PresentationDocument.SetLayout"/> take a layout.</summary>
    public static implicit operator string(DeckLayout layout) => layout.Part;
}

// Masters and layouts changed as slides are, as the view of masters does it (catalog: presentation.masters, presentation.layouts, presentation.placeholders). What PowerPoint writes was measured with its object model.
public sealed partial class PresentationDocument
{
    /// <summary>The masters and layouts that were asked for, by their parts: their shapes and texts as they read now.</summary>
    readonly Dictionary<string, Slide> pages = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>The numbers of masters and layouts the file gives none, or one that another has.</summary>
    readonly Dictionary<string, uint> lent = new(StringComparer.OrdinalIgnoreCase);

    List<DeckMaster>? masters;

    /// <summary>Whether a place of a layout is being marked as one with words of its own, in the change that gives it these.</summary>
    bool marking;

    /// <summary>The masters of the presentation, which PowerPoint calls designs, with their layouts.</summary>
    public IReadOnlyList<DeckMaster> Masters
    {
        get
        {
            if (masters != null)
                return masters;
            var used = slides.Select(s => s.Id).ToHashSet();
            var found = new List<(string Part, uint? Id, List<(string Part, uint? Id)> Layouts)>();
            uint? Given(XElement entry) => uint.TryParse(entry.Str("id"), NumberStyles.None, CultureInfo.InvariantCulture, out var id) && used.Add(id) ? id : null;
            IEnumerable<(string Part, XElement Entry)> Listed(string part, string list, string entry) => (context.Load(part).Root?.Element(Ns.P + list)?.Elements(Ns.P + entry) ?? [])
                .Select(e => (Link: package.Relationship(part, (string?)e.Attribute(Ns.R + "id") ?? ""), Entry: e)).Where(e => e.Link is { External: false } && package.Exists(e.Link.Target)).Select(e => (e.Link!.Target, e.Entry))
                .DistinctBy(e => e.Target, StringComparer.OrdinalIgnoreCase);
            foreach (var (part, entry) in Listed(context.PresentationPart, "sldMasterIdLst", "sldMasterId"))
                found.Add((part, Given(entry), [.. Listed(part, "sldLayoutIdLst", "sldLayoutId").Select(l => (l.Part, Given(l.Entry)))]));
            uint Lent(string part)
            {
                if (lent.TryGetValue(part, out var given) && used.Add(given))
                    return given;
                for (given = uint.MaxValue; used.Contains(given) || lent.ContainsValue(given);)
                    given--;
                used.Add(given);
                return lent[part] = given;
            }
            masters = [];
            foreach (var (part, id, layouts) in found)
            {
                var number = id ?? Lent(part);
                var theme = package.FirstRelationship(part, "theme") is { External: false } link && package.Exists(link.Target) ? context.Load(link.Target).Root.Str("name") : null;
                masters.Add(new DeckMaster(number, part, theme ?? "", [.. layouts.Select(l => new DeckLayout(l.Id ?? Lent(l.Part), l.Part, context.Load(l.Part).Root?.Element(Ns.P + "cSld").Str("name") ?? "", number))]));
            }
            return masters;
        }
    }

    /// <summary>The layouts slides can be made from, master by master.</summary>
    public IReadOnlyList<DeckLayout> Layouts => [.. Masters.SelectMany(m => m.Layouts)];

    /// <summary>A slide, a layout or a master.</summary>
    /// <exception cref="ArgumentException">Nothing of that number is there.</exception>
    Slide AnyOf(uint id) => slides.FirstOrDefault(s => s.Id == id) ?? PageAt(id) ?? throw new ArgumentException($"No slide, layout or master has the id {id}.", nameof(id));

    Slide? PageAt(uint id)
    {
        foreach (var master in id < 256 ? [] : Masters)
        {
            if (master.Id == id)
                return Known(master.Part, master.Part);
            if (master.Layouts.FirstOrDefault(l => l.Id == id) is { } layout)
                return Known(layout.Part, master.Part);
        }
        return null;

        Slide Known(string part, string master)
        {
            if (!pages.TryGetValue(part, out var page))
            {
                pages[part] = page = new Slide(part) { Bytes = package.ReadBytes(part), Master = master };
                Read(page, versions[version].Ids.GetValueOrDefault(part));
                page.Opened = Lists(page);
            }
            (page.Id, page.Master) = (id, master);
            return page;
        }
    }

    /// <summary>Has the masters and layouts read anew that a change touched.</summary>
    void Reread(HashSet<string> changed, Version now)
    {
        if (changed.All(known.ContainsKey))
            return;
        masters = null;
        foreach (var page in pages.Values.ToList())
        {
            page.Scene = null;
            if (!package.Exists(page.Part))
            {
                Forget(page);
                pages.Remove(page.Part);
            }
            else if (changed.Contains(page.Part))
            {
                page.Bytes = package.ReadBytes(page.Part);
                Read(page, now.Ids.GetValueOrDefault(page.Part) ?? page.Opened);
            }
        }
    }

    /// <summary>A slide with its layout and master, a layout with its master, or a master by itself.</summary>
    SlideContext Seen(Slide slide) => slide.Master is { } master ? new SlideContext(context, slide.Part, master) : new SlideContext(context, slide.Part, slides.IndexOf(slide) + 1);

    /// <summary>A layout or a master drawn by itself, as the view of masters shows it: with the texts its places ask for. A slide as <see cref="Scene"/> draws it.</summary>
    public PageScene SceneOf(uint slide)
    {
        var page = AnyOf(slide);
        return page.Master == null ? Scene(slides.IndexOf(page)) : page.Scene ??= Drawn(page, new SlideRenderer(Seen(page), paint).Scene());
    }

    PageScene Drawn(Slide slide, (double Width, double Height, IEnumerable<SceneItem> Items) drawn)
    {
        var page = Seen(slide);
        var scene = new PageScene { Number = slides.IndexOf(slide) + 1, Paper = "", Width = drawn.Width * 72 / 96, Height = drawn.Height * 72 / 96, Glyphs = context.Glyphs, Fonts = context.FontLocator };
        scene.Items.AddRange(drawn.Items);
        scene.Outline.Add(SlideTitle.Entry(page));
        scene.Keeps = Rendering.Pictures.Taken(context);
        return scene;
    }

    // ---- What the placeholders of layouts and masters look like

    /// <summary>Whether a shape is a place of a layout or a master, whose text only shows how those of slides look there.</summary>
    internal bool IsPattern(uint slide, XElement shape) => AnyOf(slide).Master != null && shape.Name.LocalName == "sp" && Placeholders.Ph(shape) != null;

    /// <summary>A paragraph of such a place: what is done to it is done to its level.</summary>
    (Slide Page, uint Shape, int Level)? PatternOf(int paragraph)
    {
        var (slide, at, index) = Find(paragraph);
        var body = slide.Bodies[at];
        return slide.Master != null && body.Cell == null && body.Element.Parent is { } shape && Placeholders.Ph(shape) != null
            ? (slide, body.Shape, Math.Clamp(body.Element.Elements(Ns.A + "p").ElementAt(index).Element(Ns.A + "pPr").Int("lvl") ?? 0, 0, 8)) : null;
    }

    static readonly string[] LevelOrder = ["defPPr", .. Enumerable.Range(1, 9).Select(level => $"lvl{level.ToString(CultureInfo.InvariantCulture)}pPr"), "extLst"];

    /// <summary>
    /// Where a place of a layout or a master says how its texts look at a level: the titles and texts of a master in the master's styles, all else in the list of the place itself (measured: whatever letters
    /// of such a text are given a size, a color or a bullet, all of the level get it).
    /// </summary>
    XElement LevelOf(Edit edit, Slide page, XElement shape, int level)
    {
        XElement list;
        if (page.Part == page.Master && Placeholders.TextStyle(Placeholders.Type(Placeholders.Ph(shape)!)) is ("title" or "body") and var kind)
        {
            var root = edit.Root(page.Part);
            var styles = root.Element(Ns.P + "txStyles") ?? Dml.Put(root, new XElement(Ns.P + "txStyles"), SlideList.PageOrder);
            list = styles.Element(Ns.P + kind + "Style") ?? Dml.Put(styles, new XElement(Ns.P + kind + "Style", PresentationContext.BuiltInMasterStyle(kind).Elements()), ["titleStyle", "bodyStyle", "otherStyle", "extLst"]);
        }
        else
        {
            var body = shape.Element(Ns.P + "txBody") ?? throw new InvalidOperationException("The object holds no text.");
            list = body.Element(Ns.A + "lstStyle") ?? Dml.Put(body, new XElement(Ns.A + "lstStyle"), ["bodyPr", "lstStyle", "p"]);
        }
        var name = LevelOrder[level + 1];
        return list.Element(Ns.A + name) ?? Dml.Put(list, new XElement(Ns.A + name), LevelOrder);
    }

    /// <summary>Changes how the texts of a place look at some levels.</summary>
    internal void Leveled(uint slide, uint shape, IEnumerable<int> levels, Action<Edit, XElement, int> change) => Edited(edit =>
    {
        var page = AnyOf(slide);
        _ = edit.Root(page.Part);
        foreach (var level in levels.Distinct().Order())
            change(edit, LevelOf(edit, page, Find(slide, shape)!, level), level);
        FitAll(edit, slides.Where(s => StandsOn(s, page.Part)), places: true);
    });

    /// <summary>The levels the paragraphs of a shape have.</summary>
    internal static IEnumerable<int> LevelsOf(XElement shape) => shape.Element(Ns.P + "txBody")?.Elements(Ns.A + "p").Select(p => Math.Clamp(p.Element(Ns.A + "pPr").Int("lvl") ?? 0, 0, 8)).Distinct() ?? [];

    static void Lettered(XElement level, TextFormatting format) => SlideEdits.Look(level.Element(Ns.A + "defRPr") ?? Dml.Put(level, new XElement(Ns.A + "defRPr"), SlideEdits.ParagraphOrder), format);

    /// <summary>Gives the texts of a place of a layout or a master a look at some levels.</summary>
    internal void Level(uint slide, uint shape, IEnumerable<int> levels, TextFormatting format) => Leveled(slide, shape, levels, (_, level, _) => Lettered(level, format));

    internal void Level(uint slide, uint shape, IEnumerable<int> levels, ParagraphFormatting format) => Leveled(slide, shape, levels, (_, level, _) => SlideEdits.Form(level, format));

    internal void Level(uint slide, uint shape, IEnumerable<int> levels, SlideBullet? bullet) => Leveled(slide, shape, levels, (edit, at, level) =>
        Bulleted(edit, PartOf(slide), at, LooksOf(slide, Find(slide, shape)!)!.Level(level), null, bullet));

    /// <summary>Marks a place of a layout as one that asks for its text in words of its own, which PowerPoint shows on slides only then.</summary>
    internal void Asks(uint slide, XElement shape)
    {
        if (AnyOf(slide) is { Master: { } master } page && page.Part != master && Placeholders.Ph(shape) is { } ph && !IsFooter(Placeholders.Type(ph)))
            ph.SetAttributeValue("hasCustomPrompt", "1");
    }

    // ---- Places and layouts

    static readonly (PlaceholderKind Kind, string Name, string Prompt)[] PlaceNames =
    [
        (PlaceholderKind.Title, "Title", "Title"), (PlaceholderKind.CenteredTitle, "Title", "Title"), (PlaceholderKind.Subtitle, "Subtitle", "Subtitle"), (PlaceholderKind.Body, "Text Placeholder", ""),
        (PlaceholderKind.Content, "Content Placeholder", ""), (PlaceholderKind.Picture, "Picture Placeholder", "Picture"), (PlaceholderKind.Chart, "Chart Placeholder", "Chart"), (PlaceholderKind.Table, "Table Placeholder", "Table"),
        (PlaceholderKind.SmartArt, "SmartArt Placeholder", "SmartArt"), (PlaceholderKind.Media, "Media Placeholder", "Media"), (PlaceholderKind.ClipArt, "Online Image Placeholder", "Picture"),
        (PlaceholderKind.Date, "Date Placeholder", ""), (PlaceholderKind.Footer, "Footer Placeholder", ""), (PlaceholderKind.SlideNumber, "Slide Number Placeholder", ""),
    ];

    /// <summary>
    /// Adds a place to a layout, which slides made from it then have: for a text, for any content, a picture, a chart, a table, a diagram or a film as many as wanted, one title, one date, one footer and one
    /// slide number each. On a master it brings back one of its five that was taken away: title, text, date, footer and slide number.
    /// </summary>
    /// <param name="layout">The layout, or the master.</param>
    /// <param name="kind">What the place holds.</param>
    /// <param name="prompt">What an empty place asks for, such as "Name of the speaker"; null for the usual words.</param>
    /// <exception cref="InvalidOperationException">A page has one of the kind already, of which there is never more than one, or a place of the kind is none of the page.</exception>
    public SlideShape AddPlaceholder(uint layout, PlaceholderKind kind, double left, double top, double width, double height, string? prompt = null)
    {
        var (x, y, w, h) = Box(left, top, width, height);
        var page = AnyOf(layout);
        if (page.Master == null)
            throw new InvalidOperationException("Places are added to layouts and masters; a slide has those of its layout.");
        var ofMaster = page.Part == page.Master;
        var at = Array.FindIndex(PlaceNames, p => p.Kind == kind);
        if (at < 0 || ofMaster && kind is not (PlaceholderKind.Title or PlaceholderKind.Body or PlaceholderKind.Date or PlaceholderKind.Footer or PlaceholderKind.SlideNumber))
            throw new InvalidOperationException("Such a page has no place of this kind.");
        return Edited(edit =>
        {
            var root = edit.Root(page.Part);
            var there = PlacesOf(root).Select(p => p.Ph).ToList();
            var type = PlaceholderTypes[(int)kind];
            if ((ofMaster || IsTitle(type) || IsFooter(type)) && there.Any(p => Placeholders.Type(p) == type || IsTitle(type) && IsTitle(Placeholders.Type(p))))
                throw new InvalidOperationException("The page has its place of this kind already.");
            var number = ofMaster ? kind switch { PlaceholderKind.Title => 0, PlaceholderKind.Body => 1, PlaceholderKind.Date => 2, PlaceholderKind.Footer => 3, _ => 4 }
                : IsTitle(type) ? 0 : type switch { "dt" => 10, "ftr" => 11, "sldNum" => 12, _ => Math.Max(12, there.Select(p => p.Long("idx") ?? 0).Where(i => i < uint.MaxValue).DefaultIfEmpty(0).Max()) + 1 };
            if (number != 0 && there.Any(p => p.Long("idx") == number))
                number = there.Max(p => p.Long("idx") is { } had and < uint.MaxValue ? had : 0) + 1;
            var id = NextId(root);
            var language = Language ?? "en-US";
            XElement Text(string text, int level = 0) => new(Ns.A + "p", level > 0 ? new XElement(Ns.A + "pPr", new XAttribute("lvl", level)) : null, new XElement(Ns.A + "r", new XElement(Ns.A + "rPr", new XAttribute("lang", language)), new XElement(Ns.A + "t", text)));
            XElement Field(string fieldType, string text) => new(Ns.A + "p", new XElement(Ns.A + "fld", new XAttribute("id", NewId()), new XAttribute("type", fieldType), new XElement(Ns.A + "rPr", new XAttribute("lang", language)), new XElement(Ns.A + "t", text)),
                new XElement(Ns.A + "endParaRPr", new XAttribute("lang", language)));
            var words = prompt != null ? [.. prompt.Split('\n').Select(line => Text(line))] : kind switch
            {
                PlaceholderKind.Body or PlaceholderKind.Content => [.. DeckDesign.Levels.Select(Text)],
                PlaceholderKind.Date => [Field("datetimeFigureOut", DateTime.Today.ToString("d", CultureInfo.InvariantCulture))],
                PlaceholderKind.SlideNumber => [Field("slidenum", "‹#›")],
                PlaceholderKind.Footer => [new XElement(Ns.A + "p", new XElement(Ns.A + "endParaRPr", new XAttribute("lang", language)))],
                _ => (XElement[])[Text(PlaceNames[at].Prompt)],
            };
            var made = new XElement(Ns.P + "sp",
                new XElement(Ns.P + "nvSpPr", new XElement(Ns.P + "cNvPr", new XAttribute("id", id), new XAttribute("name", $"{PlaceNames[at].Name} {(id - 1).ToString(CultureInfo.InvariantCulture)}")),
                    new XElement(Ns.P + "cNvSpPr", new XElement(Ns.A + "spLocks", new XAttribute("noGrp", 1), kind == PlaceholderKind.Picture ? new XAttribute("noChangeAspect", 1) : null)),
                    new XElement(Ns.P + "nvPr", new XElement(Ns.P + "ph", type == "obj" ? null : new XAttribute("type", type), type is "title" or "ctrTitle" or "body" ? null : new XAttribute("sz", type == "dt" ? "half" : "quarter"),
                        number == 0 ? null : new XAttribute("idx", number), prompt != null && !ofMaster ? new XAttribute("hasCustomPrompt", 1) : null))),
                new XElement(Ns.P + "spPr", new XElement(Ns.A + "xfrm", new XElement(Ns.A + "off", new XAttribute("x", x), new XAttribute("y", y)), new XElement(Ns.A + "ext", new XAttribute("cx", w), new XAttribute("cy", h))),
                    ofMaster || type is "obj" or "pic" or "chart" or "tbl" or "dgm" or "media" or "clipArt" or "subTitle" ? new XElement(Ns.A + "prstGeom", new XAttribute("prst", "rect"), new XElement(Ns.A + "avLst")) : null),
                new XElement(Ns.P + "txBody", new XElement(Ns.A + "bodyPr"), new XElement(Ns.A + "lstStyle"), words));
            Lay(root, made);
            return new SlideShape(this, layout, id);
        });
    }

    /// <summary>A number no master and no layout has; those of slides end before them.</summary>
    static long FreeDesignId(Edit edit, string presentation)
    {
        var ids = edit.Root(presentation).Elements(Ns.P + "sldMasterIdLst").Elements()
            .Concat(edit.Relationships(presentation).Where(r => r is { External: false } && r.Is("slideMaster") && edit.Exists(r.Target)).SelectMany(r => edit.Root(r.Target).Elements(Ns.P + "sldLayoutIdLst").Elements()))
            .Select(e => e.Long("id") ?? 0).ToHashSet();
        var id = Math.Max(0x80000000, ids.Count == 0 ? 0 : ids.Max() + 1);
        for (id = id <= uint.MaxValue ? id : 0x80000000; ids.Contains(id);)
            id++;
        return id;
    }

    /// <summary>Lists a layout among those of a master, before one of them or as the last; gives its number.</summary>
    static uint Listed(Edit edit, string presentation, string master, string layout, int? at = null)
    {
        var root = edit.Root(master);
        var list = root.Element(Ns.P + "sldLayoutIdLst") ?? Dml.Put(root, new XElement(Ns.P + "sldLayoutIdLst"), SlideList.PageOrder);
        var id = FreeDesignId(edit, presentation);
        var entry = new XElement(Ns.P + "sldLayoutId", new XAttribute("id", id), new XAttribute(Ns.R + "id", edit.Relate(master, "slideLayout", layout)));
        if (at is { } index && list.Elements(Ns.P + "sldLayoutId").ElementAtOrDefault(index) is { } next)
            next.AddBeforeSelf(entry);
        else
            list.Add(entry);
        return (uint)id;
    }

    DeckMaster MasterOf(uint id) => Masters.FirstOrDefault(m => m.Id == id) ?? throw new ArgumentException($"No master has the id {id}.", nameof(id));

    (DeckMaster Master, DeckLayout Layout, int Index) LayoutAt(uint id)
    {
        foreach (var master in Masters)
        {
            for (var i = 0; i < master.Layouts.Count; i++)
            {
                if (master.Layouts[i].Id == id)
                    return (master, master.Layouts[i], i);
            }
        }
        throw new ArgumentException($"No layout has the id {id}.", nameof(id));
    }

    static void CheckLayoutName(string name)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        if (name.Any(char.IsControl))
            throw new ArgumentException("A layout's name is a line of text.", nameof(name));
    }

    /// <summary>Adds a layout to a master: as in PowerPoint one with the places for a title, a date, a footer and a slide number where the master has them, to which <see cref="AddPlaceholder"/> adds others. Gives its number.</summary>
    /// <param name="master">The master, one of <see cref="Masters"/>.</param>
    /// <param name="index">Its place among the master's layouts; null for the last.</param>
    public uint AddLayout(uint master, string name, int? index = null)
    {
        CheckLayoutName(name);
        var on = MasterOf(master);
        if (index < 0 || index > on.Layouts.Count)
            throw new ArgumentOutOfRangeException(nameof(index), "The place lies outside the master's layouts.");
        return Edited(edit =>
        {
            var tree = SlideList.Tree([]);
            var id = 2u;
            foreach (var (shape, ph) in PlacesOf(edit.Root(on.Part)))
            {
                var type = Placeholders.Type(ph);
                if (type is not ("title" or "dt" or "ftr" or "sldNum"))
                    continue;
                XAttribute[] says = type switch
                {
                    "title" => [new("type", type)],
                    "dt" => [new("type", type), new("sz", "half"), new("idx", 10)],
                    _ => [new("type", type), new("sz", "quarter"), new("idx", type == "ftr" ? 11 : 12)],
                };
                tree.Add(new XElement(Ns.P + "sp",
                    new XElement(Ns.P + "nvSpPr", new XElement(Ns.P + "cNvPr", new XAttribute("id", id), new XAttribute("name", $"{PlaceNames[Array.FindIndex(PlaceNames, p => p.Kind == PlaceholderOf(ph))].Name} {(id - 1).ToString(CultureInfo.InvariantCulture)}")),
                        new XElement(Ns.P + "cNvSpPr", new XElement(Ns.A + "spLocks", new XAttribute("noGrp", 1))), new XElement(Ns.P + "nvPr", new XElement(Ns.P + "ph", says))),
                    new XElement(Ns.P + "spPr"),
                    new XElement(Ns.P + "txBody", new XElement(Ns.A + "bodyPr"), new XElement(Ns.A + "lstStyle"), shape.Element(Ns.P + "txBody")?.Elements(Ns.A + "p").Select(p => new XElement(p)) ?? [new XElement(Ns.A + "p")])));
                id++;
            }
            var root = new XElement(Ns.P + "sldLayout", new XAttribute(XNamespace.Xmlns + "a", Ns.A.NamespaceName), new XAttribute(XNamespace.Xmlns + "r", Ns.R.NamespaceName), new XAttribute(XNamespace.Xmlns + "p", Ns.P.NamespaceName),
                new XAttribute("preserve", 1), new XAttribute("userDrawn", 1), new XElement(Ns.P + "cSld", new XAttribute("name", name), tree), new XElement(Ns.P + "clrMapOvr", new XElement(Ns.A + "masterClrMapping")));
            var part = edit.Add(Folder + "slideLayouts/slideLayout1.xml", LayoutType, root);
            edit.Relate(part, "slideMaster", on.Part);
            return Listed(edit, context.PresentationPart, on.Part, part, index);
        });
    }

    /// <summary>Copies a layout, which comes after it under a name of its own, as PowerPoint names it: "1_" and the name. Gives the number of the copy.</summary>
    public uint DuplicateLayout(uint layout)
    {
        var (master, had, index) = LayoutAt(layout);
        return Edited(edit =>
        {
            var root = Parsed(edit.Bytes(had.Part));
            var carrier = new Carrier(edit, this);
            var part = edit.Add(Folder + "slideLayouts/slideLayout1.xml", LayoutType, root);
            foreach (var link in package.Relationships(had.Part))
            {
                if (link is { External: false } && link.Is("slideMaster"))
                    edit.RelateAs(part, link.Id, link.Type, master.Part);
                else
                    carrier.Relate(part, link);
            }
            // The numbers PowerPoint counts on from: 1_Name, 2_Name.
            var names = master.Layouts.Select(l => l.Name).ToHashSet(StringComparer.CurrentCultureIgnoreCase);
            var digits = had.Name.TakeWhile(char.IsAsciiDigit).Count();
            var bare = digits > 0 && digits < had.Name.Length && had.Name[digits] == '_' ? had.Name[(digits + 1)..] : had.Name;
            var number = 1;
            while (names.Contains($"{number.ToString(CultureInfo.InvariantCulture)}_{bare}"))
                number++;
            root.Element(Ns.P + "cSld")?.SetAttributeValue("name", $"{number.ToString(CultureInfo.InvariantCulture)}_{bare}");
            return Listed(edit, context.PresentationPart, master.Part, part, index + 1);
        });
    }

    /// <summary>Gives a layout another name.</summary>
    public void RenameLayout(uint layout, string name)
    {
        CheckLayoutName(name);
        var (_, had, _) = LayoutAt(layout);
        Edited(edit => edit.Root(had.Part).Element(Ns.P + "cSld")?.SetAttributeValue("name", name));
    }

    /// <summary>Moves a layout to another place among those of its master.</summary>
    public void MoveLayout(uint layout, int index)
    {
        var (master, had, from) = LayoutAt(layout);
        if (index < 0 || index >= master.Layouts.Count)
            throw new ArgumentOutOfRangeException(nameof(index), "The place lies outside the master's layouts.");
        if (index == from)
            return;
        Edited(edit =>
        {
            var entries = edit.Root(master.Part).Element(Ns.P + "sldLayoutIdLst")!.Elements(Ns.P + "sldLayoutId").ToList();
            XElement Of(DeckLayout one) => entries.First(e => edit.Relationship(master.Part, (string?)e.Attribute(Ns.R + "id")) is { } link && string.Equals(link.Target, one.Part, StringComparison.OrdinalIgnoreCase));
            var (entry, other) = (Of(had), Of(master.Layouts[index]));
            entry.Remove();
            if (index > from)
                other.AddAfterSelf(entry);
            else
                other.AddBeforeSelf(entry);
        });
    }

    /// <summary>Takes a layout away.</summary>
    /// <exception cref="InvalidOperationException">A slide is made after it.</exception>
    public void DeleteLayout(uint layout)
    {
        var (master, had, _) = LayoutAt(layout);
        if (slides.Any(s => package.FirstRelationship(s.Part, "slideLayout") is { External: false } link && string.Equals(link.Target, had.Part, StringComparison.OrdinalIgnoreCase)))
            throw new InvalidOperationException("Slides are made after the layout; give them another before (SetLayout).");
        Edited(edit =>
        {
            foreach (var entry in edit.Root(master.Part).Element(Ns.P + "sldLayoutIdLst")!.Elements(Ns.P + "sldLayoutId").ToList())
            {
                if (edit.Relationship(master.Part, (string?)entry.Attribute(Ns.R + "id")) is { } link && string.Equals(link.Target, had.Part, StringComparison.OrdinalIgnoreCase))
                {
                    entry.Remove();
                    edit.Unrelate(master.Part, link.Id);
                }
            }
            edit.Remove(had.Part);
        });
    }

    /// <summary>Takes a master away with its layouts and its theme.</summary>
    /// <exception cref="InvalidOperationException">Slides are made after one of its layouts, or it is the only one.</exception>
    public void DeleteMaster(uint master)
    {
        var gone = MasterOf(master);
        if (Masters.Count == 1)
            throw new InvalidOperationException("A presentation has a master.");
        if (slides.Any(s => string.Equals(Seen(s).MasterPart, gone.Part, StringComparison.OrdinalIgnoreCase)))
            throw new InvalidOperationException("Slides are made after layouts of the master; give them others before (SetLayout).");
        Edited(edit => Ungrounded(edit, gone));
    }

    /// <summary>Takes a master no slide stands on any more out of the presentation.</summary>
    void Ungrounded(Edit edit, DeckMaster gone)
    {
        var presentation = context.PresentationPart;
        foreach (var entry in edit.Root(presentation).Element(Ns.P + "sldMasterIdLst")!.Elements(Ns.P + "sldMasterId").ToList())
        {
            if (edit.Relationship(presentation, (string?)entry.Attribute(Ns.R + "id")) is { } link && string.Equals(link.Target, gone.Part, StringComparison.OrdinalIgnoreCase))
            {
                entry.Remove();
                edit.Unrelate(presentation, link.Id);
            }
        }
        foreach (var layout in gone.Layouts)
            edit.Remove(layout.Part);
        edit.Remove(gone.Part);
    }
}
