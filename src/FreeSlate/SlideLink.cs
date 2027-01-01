using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Pptx;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate;

/// <summary>What a click on an object or a text does in the slide show.</summary>
public enum SlideLinkKind
{
    /// <summary>It opens an address: a page of the web, a mail, a file.</summary>
    Address,
    /// <summary>It goes to a slide of the presentation.</summary>
    Slide,
    NextSlide,
    PreviousSlide,
    FirstSlide,
    LastSlide,
    /// <summary>It goes back to the slide seen before.</summary>
    LastSlideViewed,
    EndShow,
    /// <summary>It shows a custom show.</summary>
    CustomShow,
    /// <summary>It starts another presentation.</summary>
    Presentation,
    /// <summary>It starts a program.</summary>
    Program,
    /// <summary>It runs a macro of the presentation.</summary>
    Macro,
    /// <summary>It plays the film or the sound the object is, or something the engine does not know.</summary>
    Other,
}

/// <summary>
/// What a click does, or the pointer moved over it (catalog: text.hyperlinks, drawing.actions): SlideLink.To("https://example.com"), SlideLink.ToSlide(slide), SlideLink.Next. Given to an object by
/// <see cref="SlideShape.Link"/>, to a text by <see cref="PresentationDocument.SetLink"/>.
/// </summary>
/// <param name="Target">The address, the file, the name of the macro or of the custom show; null for the others.</param>
/// <param name="Slide">The id of the slide it goes to; null for the others.</param>
/// <param name="Tip">What shows while the pointer rests on it; null for the address.</param>
/// <param name="Highlights">Whether the object seems to be pressed when it is clicked.</param>
public sealed record SlideLink(SlideLinkKind Kind, string? Target = null, uint? Slide = null, string? Tip = null, bool Highlights = false)
{
    /// <summary>Whether the show goes on with this slide when the custom show a link starts is over; otherwise it ends with it.</summary>
    public bool Returns { get; init; }

    /// <summary>A page of the web, a mail (mailto:…) or a file.</summary>
    public static SlideLink To(string address, string? tip = null) => new(SlideLinkKind.Address, address, null, tip);

    /// <summary>A slide of the presentation by its id.</summary>
    public static SlideLink ToSlide(uint slide, string? tip = null) => new(SlideLinkKind.Slide, null, slide, tip);

    /// <summary>A custom show of the presentation by its name (see <see cref="PresentationDocument.CustomShows"/>).</summary>
    /// <param name="returns">Whether the show goes on with this slide after it.</param>
    public static SlideLink ToShow(string name, bool returns = false, string? tip = null) => new(SlideLinkKind.CustomShow, name, null, tip) { Returns = returns };

    public static SlideLink Next { get; } = new(SlideLinkKind.NextSlide);
    public static SlideLink Previous { get; } = new(SlideLinkKind.PreviousSlide);
    public static SlideLink First { get; } = new(SlideLinkKind.FirstSlide);
    public static SlideLink Last { get; } = new(SlideLinkKind.LastSlide);
    public static SlideLink Back { get; } = new(SlideLinkKind.LastSlideViewed);
    public static SlideLink End { get; } = new(SlideLinkKind.EndShow);

    const string Jump = "ppaction://hlinkshowjump?jump=";
    static readonly (string Word, SlideLinkKind Kind)[] Jumps =
        [("nextslide", SlideLinkKind.NextSlide), ("previousslide", SlideLinkKind.PreviousSlide), ("firstslide", SlideLinkKind.FirstSlide), ("lastslide", SlideLinkKind.LastSlide), ("lastslideviewed", SlideLinkKind.LastSlideViewed), ("endshow", SlideLinkKind.EndShow)];

    /// <summary>What an element says a click does.</summary>
    /// <param name="link">The element (a:hlinkClick, a:hlinkHover or a:hlinkMouseOver).</param>
    internal static SlideLink? Read(XElement? link, PresentationDocument deck, string part)
    {
        if (link == null)
            return null;
        var (action, tip) = (link.Str("action") ?? "", link.Str("tooltip"));
        var highlights = link.Bool("highlightClick") == true;
        string? Query(string name) => Asked(action, name);
        // What PowerPoint leaves of a link whose custom show was deleted.
        if (action.Equals("ppaction://noaction", StringComparison.OrdinalIgnoreCase))
            return null;
        if (action.StartsWith(Jump, StringComparison.OrdinalIgnoreCase))
            return Jumps.FirstOrDefault(j => j.Word == action[Jump.Length..].ToLowerInvariant()) is { Word: not null } jump ? new SlideLink(jump.Kind, null, null, tip, highlights) : new SlideLink(SlideLinkKind.Other, action, null, tip, highlights);
        if (ShowNumber(link) is { } number)
            return new SlideLink(SlideLinkKind.CustomShow, deck.ShowOfNumber(number) ?? number, null, tip, highlights) { Returns = ComesBack(link) };
        if (action.StartsWith("ppaction://macro", StringComparison.OrdinalIgnoreCase))
            return new SlideLink(SlideLinkKind.Macro, Query("name"), null, tip, highlights);
        var target = deck.TargetOf(part, (string?)link.Attribute(Ns.R + "id"));
        if (target is { External: false } && deck.SlideAt(target.Target) is { } slide)
            return new SlideLink(SlideLinkKind.Slide, null, slide, tip, highlights);
        if (target is not { External: true })
            return new SlideLink(SlideLinkKind.Other, action, null, tip, highlights);
        return new SlideLink(action.StartsWith("ppaction://hlinkpres", StringComparison.OrdinalIgnoreCase) ? SlideLinkKind.Presentation : action.StartsWith("ppaction://program", StringComparison.OrdinalIgnoreCase) ? SlideLinkKind.Program : SlideLinkKind.Address,
            target.Target, null, tip, highlights);
    }

    /// <summary>What an action says under a name (ppaction://macro?name=…).</summary>
    static string? Asked(string action, string name) => action.Contains('?') ? action[(action.IndexOf('?') + 1)..].Split('&').Select(p => p.Split('=', 2)).FirstOrDefault(p => p.Length == 2 && p[0] == name)?[1] : null;

    /// <summary>The number of the custom show a link starts; null for other links.</summary>
    internal static string? ShowNumber(XElement link) => link.Str("action") is { } action && action.StartsWith(ShowAction, StringComparison.OrdinalIgnoreCase) ? Asked(action, "id") ?? "" : null;

    /// <summary>Whether a link to a custom show comes back from it.</summary>
    internal static bool ComesBack(XElement link) => Asked(link.Str("action") ?? "", "return") == "true";

    internal static string StartOf(string number, bool returns) => $"{ShowAction}?id={number}{(returns ? "&return=true" : "")}";

    const string ShowAction = "ppaction://customshow";

    /// <summary>The element that says it (measured of PowerPoint, which writes these actions).</summary>
    internal XElement Write(string name, PresentationDocument deck, PresentationDocument.Edit edit, string part)
    {
        string Address() => string.IsNullOrWhiteSpace(Target) || Target.Any(char.IsControl) ? throw new ArgumentException("A link needs an address.") : Target;
        var (id, action) = Kind switch
        {
            SlideLinkKind.Address => (edit.Relate(part, "hyperlink", Address(), external: true), (string?)null),
            SlideLinkKind.Slide => (edit.Relate(part, "slide", deck.PartOf(Slide ?? throw new ArgumentException("A link to a slide needs the slide."))), "ppaction://hlinksldjump"),
            SlideLinkKind.Presentation => (edit.Relate(part, "hyperlink", Address(), external: true), "ppaction://hlinkpres?slideindex=1&slidetitle="),
            SlideLinkKind.Program => (edit.Relate(part, "hyperlink", Address(), external: true), "ppaction://program"),
            SlideLinkKind.Macro => ("", "ppaction://macro?name=" + Address()),
            SlideLinkKind.CustomShow => ("", StartOf(deck.NumberOfShow(Target ?? throw new ArgumentException("A link to a custom show needs its name.")), Returns)),
            SlideLinkKind.Other => throw new ArgumentException("What the engine does not know it does not write."),
            _ => ("", Jump + Jumps.First(j => j.Kind == Kind).Word),
        };
        return new XElement(Ns.A + name, new XAttribute(Ns.R + "id", id), action == null ? null : new XAttribute("action", action), string.IsNullOrEmpty(Tip) ? null : new XAttribute("tooltip", Tip), Highlights ? new XAttribute("highlightClick", 1) : null);
    }
}

// Links of objects.
public sealed partial class SlideShape
{
    SlideLink? LinkOf(string name) => SlideLink.Read(Named(Element).Element(Ns.A + name), deck, deck.PartOf(Slide));

    void SetLinkOf(string name, SlideLink? link) => deck.Edited(edit =>
    {
        if (Kind == SlideShapeKind.Group && link != null)
            throw new InvalidOperationException("A group has no link, the objects in it have.");
        foreach (var twin in Twins)
        {
            var named = Named(twin);
            named.Elements(Ns.A + name).Remove();
            if (link != null)
                Dml.Put(named, link.Write(name, deck, edit, deck.PartOf(Slide)), ["hlinkClick", "hlinkHover", "extLst"]);
        }
    });

    /// <summary>What a click on the object does in the slide show; null for nothing. A film or a sound has one that plays it.</summary>
    /// <exception cref="InvalidOperationException">It is a group, whose objects have links.</exception>
    public SlideLink? Link { get => LinkOf("hlinkClick"); set => SetLinkOf("hlinkClick", value); }

    /// <summary>What the pointer moved over the object does in the slide show; null for nothing.</summary>
    /// <exception cref="InvalidOperationException">It is a group, whose objects have links.</exception>
    public SlideLink? HoverLink { get => LinkOf("hlinkHover"); set => SetLinkOf("hlinkHover", value); }
}

// Links of texts.
public sealed partial class PresentationDocument
{
    /// <summary>What a part names by a relationship, as it reads now or in the change under way.</summary>
    internal Opc.Relationship? TargetOf(string part, string? id) => string.IsNullOrEmpty(id) ? null : LinksOf(part).FirstOrDefault(r => r.Id == id);

    internal uint? SlideAt(string part) => slides.FirstOrDefault(s => string.Equals(s.Part, part, StringComparison.OrdinalIgnoreCase))?.Id;

    /// <summary>The link of the letter after a place in a paragraph; null where it has none.</summary>
    /// <param name="hover">The link of the pointer moved over it instead of that of a click.</param>
    public SlideLink? LinkAt(int paragraph, int offset, bool hover = false)
    {
        var (slide, _, _) = Find(paragraph);
        return SlideLink.Read(SlideEdits.LettersAt(Element(paragraph), offset)?.Element(Ns.A + (hover ? "hlinkMouseOver" : "hlinkClick")), this, slide.Part);
    }

    /// <summary>Gives so many letters of a paragraph from a place a link, or takes theirs away with null. The letters look as the theme has links look.</summary>
    /// <param name="hover">The link of the pointer moved over them instead of that of a click.</param>
    public void SetLink(int paragraph, int offset, int length, SlideLink? link, bool hover = false)
    {
        var (slide, body, index) = Find(paragraph);
        if (length <= 0)
            throw new ArgumentOutOfRangeException(nameof(length), "A link has letters.");
        Edited(edit =>
        {
            var element = Bodies(TreeOf(edit.Root(slide.Part))).ElementAt(body).Body.Elements(Ns.A + "p").ElementAt(index);
            var name = hover ? "hlinkMouseOver" : "hlinkClick";
            SlideEdits.Letters(element, offset, length, letters =>
            {
                letters.Elements(Ns.A + name).Remove();
                if (link != null)
                    Dml.Put(letters, link.Write(name, this, edit, slide.Part), Dml.LetterOrder);
            });
        });
    }
}
