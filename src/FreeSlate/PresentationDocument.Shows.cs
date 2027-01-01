using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Pptx;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Shapes;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate;

/// <summary>A custom show: some of the slides in an order of their own, under a name (catalog: presentation.customShows).</summary>
/// <param name="Name">What PowerPoint's list of custom shows calls it, at most 31 letters.</param>
/// <param name="Slides">The slides by their ids; one may come more than once.</param>
public sealed record CustomShow(string Name, IReadOnlyList<uint> Slides);

/// <summary>Who the slides are shown by.</summary>
public enum SlideShowKind
{
    /// <summary>A speaker, on the whole screen.</summary>
    Speaker,
    /// <summary>One person looks at them in a window.</summary>
    Window,
    /// <summary>Nobody: they run by themselves on the whole screen.</summary>
    Kiosk,
}

/// <summary>How a presentation is shown, as PowerPoint's dialog Set Up Show says it (catalog: presentation.showSettings): deck.Show = deck.Show with { Loops = true }.</summary>
public sealed record SlideShowSettings
{
    public SlideShowKind Kind { get; init; }

    /// <summary>Whether the show begins again after its last slide.</summary>
    public bool Loops { get; init; }

    /// <summary>Whether the narrations recorded with the slides are heard.</summary>
    public bool Narration { get; init; } = true;

    /// <summary>Whether the objects of the slides move.</summary>
    public bool Animations { get; init; } = true;

    /// <summary>Whether slides with a time of their own go on by themselves (see <see cref="SlideTransition"/>), or all by hand.</summary>
    public bool Timings { get; init; } = true;

    /// <summary>The first slide shown, counted from 1; null where no range is given.</summary>
    public int? First { get; init; }

    /// <summary>The last slide shown, counted from 1; null where no range is given.</summary>
    public int? Last { get; init; }

    /// <summary>The custom show that is shown instead of all slides, by its name.</summary>
    public string? CustomShow { get; init; }

    /// <summary>The color of the pen; null for PowerPoint's own.</summary>
    public StyleColor? PenColor { get; init; }

    /// <summary>The color of the laser pointer; null for PowerPoint's own.</summary>
    public StyleColor? LaserColor { get; init; }

    /// <summary>Whether films and sounds show their controls under the pointer.</summary>
    public bool MediaControls { get; init; } = true;
}

// Custom shows and how a presentation is shown, as PowerPoint 365 writes them.
public sealed partial class PresentationDocument
{
    const string LaserExtension = "{EC167BDD-8182-4AB7-AECC-EB403E3ABB37}", ControlsExtension = "{2FDB2607-1784-4EEB-B798-7EB5836EED8A}", WindowExtension = "{F99C55AA-B7CB-42B0-86F8-08522FDF87E8}";

    /// <summary>The children of the presentation (CT_Presentation), and of its properties (CT_PresentationProperties), in their order.</summary>
    static readonly string[] PresentationOrder = ["sldMasterIdLst", "notesMasterIdLst", "handoutMasterIdLst", "sldIdLst", "sldSz", "notesSz", "smartTags", "embeddedFontLst", "custShowLst", "photoAlbum", "custDataLst", "kinsoku", "defaultTextStyle", "modifyVerifier", "extLst"],
        PropertiesOrder = ["htmlPubPr", "webPr", "prnPr", "showPr", "clrMru", "extLst"], ShowOrder = ["present", "browse", "kiosk", "sldAll", "sldRg", "custShow", "penClr", "extLst"];

    static IEnumerable<XElement> ShowsIn(XElement presentation) => presentation.Element(Ns.P + "custShowLst")?.Elements(Ns.P + "custShow") ?? [];

    /// <summary>A custom show by its name, which PowerPoint tells apart from others without regard to capitals.</summary>
    static XElement? ShowIn(XElement presentation, string name) => ShowsIn(presentation).FirstOrDefault(s => string.Equals(s.Str("name") ?? "", name, StringComparison.OrdinalIgnoreCase));

    static XElement KnownShow(XElement presentation, string name) => ShowIn(presentation, name) ?? throw new ArgumentException($"The presentation has no custom show '{name}'.", nameof(name));

    /// <summary>The custom shows in the order of PowerPoint's list.</summary>
    public IReadOnlyList<CustomShow> CustomShows
    {
        get
        {
            uint? Slide(XElement shown) => TargetOf(context.PresentationPart, (string?)shown.Attribute(Ns.R + "id")) is { External: false } slide ? SlideAt(slide.Target) : null;
            return [.. ShowsIn(RootOf(context.PresentationPart)).Select(s => new CustomShow(s.Str("name") ?? "", [.. (s.Element(Ns.P + "sldLst")?.Elements(Ns.P + "sld") ?? []).Select(Slide).OfType<uint>()]))];
        }
    }

    static string ShowName(string name)
    {
        ArgumentException.ThrowIfNullOrEmpty(name);
        if (name.Length > 31 || name.Any(char.IsControl))
            throw new ArgumentException("The name of a custom show has at most 31 letters.", nameof(name));
        return name;
    }

    /// <summary>Makes a custom show of slides in the order given, where a slide may come more than once; the one that has the name already gets these slides instead of its own.</summary>
    /// <exception cref="ArgumentException">The name is empty or longer than 31 letters, which PowerPoint refuses.</exception>
    public void SetCustomShow(string name, IEnumerable<uint> slides)
    {
        ArgumentNullException.ThrowIfNull(slides);
        ShowName(name);
        var shown = slides.ToList();
        shown.ForEach(s => SlideOf(s));
        Edited(edit =>
        {
            var root = edit.Root(context.PresentationPart);
            var list = root.Element(Ns.P + "custShowLst") ?? Dml.Put(root, new XElement(Ns.P + "custShowLst"), PresentationOrder);
            if (ShowIn(root, name) is not { } show)
                list.Add(show = new XElement(Ns.P + "custShow", new XAttribute("name", name), new XAttribute("id", ShowsIn(root).Max(s => s.Long("id") is >= 0 and < uint.MaxValue and var id ? id : (long?)null) + 1 ?? 0)));
            show.SetAttributeValue("name", name);
            show.Elements(Ns.P + "sldLst").Remove();
            var entries = root.Element(Ns.P + "sldIdLst");
            show.AddFirst(new XElement(Ns.P + "sldLst", shown.Select(s => new XElement(Ns.P + "sld", new XAttribute(Ns.R + "id", Entry(entries!, s).Attribute(Ns.R + "id")!.Value)))));
        });
    }

    /// <summary>Gives a custom show another name. Links to it and the settings of the show follow.</summary>
    /// <exception cref="InvalidOperationException">Another custom show has the name.</exception>
    public void RenameCustomShow(string name, string newName) => Edited(edit =>
    {
        var root = edit.Root(context.PresentationPart);
        var show = KnownShow(root, name);
        if (ShowIn(root, ShowName(newName)) is { } other && other != show)
            throw new InvalidOperationException($"Another custom show is called '{newName}'.");
        show.SetAttributeValue("name", newName);
    });

    /// <summary>Takes a custom show away; its slides stay. Links to it do nothing any longer, and where the presentation was set to show it, it shows all slides again, as in PowerPoint.</summary>
    public void DeleteCustomShow(string name) => Edited(edit =>
    {
        var root = edit.Root(context.PresentationPart);
        var show = KnownShow(root, name);
        var (list, number) = (show.Parent!, show.Str("id"));
        show.Remove();
        if (!list.Elements().Any())
            list.Remove();
        foreach (var part in slides.Select(s => s.Part).Concat(Masters.SelectMany(m => m.Layouts.Select(l => l.Part).Prepend(m.Part))).Distinct(StringComparer.OrdinalIgnoreCase).ToList())
        {
            if (Starts(RootOf(part)).Any(l => SlideLink.ShowNumber(l) == number))
                Starts(edit.Root(part)).Where(l => SlideLink.ShowNumber(l) == number).ToList().ForEach(l => l.Remove());
        }
        if (PropertiesPart is { } properties && RootOf(properties).Element(Ns.P + "showPr")?.Element(Ns.P + "custShow") is { } chosen && chosen.Str("id") == number)
            edit.Root(properties).Element(Ns.P + "showPr")!.Element(Ns.P + "custShow")!.ReplaceWith(new XElement(Ns.P + "sldAll"));
    });

    /// <summary>The links in a part that start custom shows.</summary>
    static IEnumerable<XElement> Starts(XElement root) => root.Descendants().Where(e => e.Name.LocalName is "hlinkClick" or "hlinkMouseOver" or "hlinkHover" && SlideLink.ShowNumber(e) != null);

    /// <summary>The number a custom show has in the file, by its name.</summary>
    internal string NumberOfShow(string name) => KnownShow(RootOf(context.PresentationPart), name).Str("id") ?? "0";

    /// <summary>The name of the custom show that has a number in the file; null where there is none.</summary>
    internal string? ShowOfNumber(string? number) => number == null ? null : ShowsIn(RootOf(context.PresentationPart)).FirstOrDefault(s => s.Str("id") == number).Str("name");

    /// <summary>Has links that came from another presentation start the custom show that has the same name here; without one they go.</summary>
    internal void Restart(PresentationDocument from, XElement copy)
    {
        if (from == this)
            return;
        foreach (var link in Starts(copy).ToList())
        {
            if (from.ShowOfNumber(SlideLink.ShowNumber(link)) is { } name && ShowIn(RootOf(context.PresentationPart), name) is { } here)
                link.SetAttributeValue("action", SlideLink.StartOf(here.Str("id") ?? "0", SlideLink.ComesBack(link)));
            else
                link.Remove();
        }
    }

    string? PropertiesPart => LinksOf(context.PresentationPart).FirstOrDefault(r => r is { External: false } && r.Is("presProps") && (edit?.Exists(r.Target) ?? package.Exists(r.Target)))?.Target;

    /// <summary>How the presentation is shown: by whom, which slides, whether it loops, and what of them moves and is heard.</summary>
    /// <exception cref="ArgumentException">There is no custom show of the name, no such slides, or both a custom show and a range are asked for.</exception>
    public SlideShowSettings Show
    {
        get
        {
            var said = PropertiesPart is { } part ? RootOf(part).Element(Ns.P + "showPr") : null;
            XElement? Extended(string uri) => said?.Element(Ns.P + "extLst")?.Elements(Ns.P + "ext").FirstOrDefault(e => string.Equals(e.Str("uri"), uri, StringComparison.OrdinalIgnoreCase))?.Elements().FirstOrDefault();
            // A color without a theme: it stands outside of any slide.
            static StyleColor? Color(XElement? holder) => holder == null ? null : ShapeColors.Read(holder)
                ?? (new Drawing.ColorContext(Drawing.Theme.Load(null), new Dictionary<string, string>()).ResolveChild(holder) is { } seen && uint.TryParse(seen.ToHex().TrimStart('#'), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var rgb) ? StyleColor.FromRgb(rgb & 0xFFFFFF) : null);
            return new SlideShowSettings
            {
                Kind = said?.Element(Ns.P + "kiosk") != null ? SlideShowKind.Kiosk : said?.Element(Ns.P + "browse") != null ? SlideShowKind.Window : SlideShowKind.Speaker,
                // Without settings narrations are heard, with settings that say nothing of them they are not (measured).
                Loops = said.Bool("loop") == true, Narration = said == null || said.Bool("showNarration") == true, Animations = said.Bool("showAnimation") != false, Timings = said.Bool("useTimings") != false,
                First = said?.Element(Ns.P + "sldRg").Int("st"), Last = said?.Element(Ns.P + "sldRg").Int("end"), CustomShow = ShowOfNumber(said?.Element(Ns.P + "custShow").Str("id")),
                PenColor = Color(said?.Element(Ns.P + "penClr")), LaserColor = Color(Extended(LaserExtension)), MediaControls = Extended(ControlsExtension).Bool("val") != false,
            };
        }
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            var now = Show;
            if (value == now)
                return;
            if (!Enum.IsDefined(value.Kind))
                throw new ArgumentException("A show is a speaker's, one in a window or one at a kiosk.", nameof(value));
            var ranged = value.First != null || value.Last != null;
            var (first, last) = (value.First ?? 1, value.Last ?? slides.Count);
            if (ranged && value.CustomShow != null)
                throw new ArgumentException("A presentation shows a range of its slides or a custom show, not both.", nameof(value));
            if (ranged && (value.First, value.Last) != (now.First, now.Last) && (first < 1 || last > slides.Count || first > last))
                throw new ArgumentException($"The presentation has the slides 1 to {slides.Count}.", nameof(value));
            Edited(edit =>
            {
                if (PropertiesPart is not { } part)
                {
                    part = edit.Add(Folder + "presProps.xml", "application/vnd.openxmlformats-officedocument.presentationml.presProps+xml", new XElement(Ns.P + "presentationPr", new XAttribute(XNamespace.Xmlns + "a", Ns.A.NamespaceName), new XAttribute(XNamespace.Xmlns + "r", Ns.R.NamespaceName), new XAttribute(XNamespace.Xmlns + "p", Ns.P.NamespaceName)));
                    edit.Relate(context.PresentationPart, "presProps", part);
                }
                var root = edit.Root(part);
                var said = root.Element(Ns.P + "showPr") ?? Dml.Put(root, new XElement(Ns.P + "showPr"), PropertiesOrder);
                void Put(string[] instead, XElement? piece)
                {
                    if (piece != null && said.Element(piece.Name) is { } known && XNode.DeepEquals(known, piece))
                        return;
                    said.Elements().Where(e => instead.Contains(e.Name.LocalName)).Remove();
                    if (piece != null)
                        Dml.Put(said, piece, ShowOrder);
                }
                void Extend(string uri, XElement? content)
                {
                    var list = said.Element(Ns.P + "extLst");
                    list?.Elements(Ns.P + "ext").Where(e => string.Equals(e.Str("uri"), uri, StringComparison.OrdinalIgnoreCase)).Remove();
                    if (content != null)
                        (list ?? Dml.Put(said, list = new XElement(Ns.P + "extLst"), ShowOrder)).Add(new XElement(Ns.P + "ext", new XAttribute("uri", uri), content));
                    if (list?.HasElements == false)
                        list.Remove();
                }
                XElement Own(string name, params object?[] content) => new(P14 + name, new XAttribute(XNamespace.Xmlns + "p14", P14.NamespaceName), content);
                said.SetAttributeValue("loop", value.Loops ? 1 : null);
                said.SetAttributeValue("showNarration", value.Narration ? 1 : null);
                said.SetAttributeValue("showAnimation", value.Animations ? null : 0);
                said.SetAttributeValue("useTimings", value.Timings ? null : 0);
                if (value.Kind != now.Kind || !said.Elements().Any(e => e.Name.LocalName is "present" or "browse" or "kiosk"))
                {
                    Put(["present", "browse", "kiosk"], value.Kind switch { SlideShowKind.Window => new XElement(Ns.P + "browse"), SlideShowKind.Kiosk => new XElement(Ns.P + "kiosk", new XAttribute("restart", uint.MaxValue)), _ => new XElement(Ns.P + "present") });
                    Extend(WindowExtension, value.Kind == SlideShowKind.Window ? Own("browseMode", new XAttribute("showStatus", 0)) : null);
                }
                Put(["sldAll", "sldRg", "custShow"], value.CustomShow is { } show ? new XElement(Ns.P + "custShow", new XAttribute("id", NumberOfShow(show)))
                    : ranged ? new XElement(Ns.P + "sldRg", new XAttribute("st", first), new XAttribute("end", last)) : new XElement(Ns.P + "sldAll"));
                if (value.PenColor != now.PenColor)
                    Put(["penClr"], value.PenColor is { } pen ? new XElement(Ns.P + "penClr", ShapeColors.Color(pen)) : null);
                if (value.LaserColor != now.LaserColor)
                    Extend(LaserExtension, value.LaserColor is { } laser ? Own("laserClr", ShapeColors.Color(laser)) : null);
                if (value.MediaControls != now.MediaControls)
                    Extend(ControlsExtension, Own("showMediaCtrls", new XAttribute("val", value.MediaControls ? 1 : 0)));
            });
        }
    }
}
