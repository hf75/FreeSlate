using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Pptx;
using FreeSlate.Xlsx.Objects;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate;

/// <summary>What an object on a slide is.</summary>
public enum SlideShapeKind
{
    /// <summary>A shape with an outline: a rectangle, an arrow, a text box, a placeholder with text.</summary>
    Shape,
    /// <summary>A line or a connector.</summary>
    Connector,
    Picture,
    Video,
    Audio,
    Table,
    Chart,
    SmartArt,
    /// <summary>A 3D model.</summary>
    Model,
    /// <summary>Several objects held together.</summary>
    Group,
    /// <summary>An object of another program, shown by its picture.</summary>
    Embedded,
    /// <summary>What was drawn with a pen.</summary>
    Ink,
    /// <summary>Anything else: what a newer PowerPoint knows.</summary>
    Other,
}

/// <summary>
/// An object on a slide of a presentation (catalog: drawing.shapes, drawing.groups): its name, its place and turning, its order among the
/// others, its look, its text. It is known by the id it has on its slide, so the object stays the same when others come and go; once it is
/// deleted, what is asked of it throws <see cref="InvalidOperationException"/>. Every change is a version of the presentation, to be undone
/// and done again; what PowerPoint does was measured with its object model (PowerPoint 365).
/// </summary>
public sealed partial class SlideShape : IEquatable<SlideShape>
{
    readonly PresentationDocument deck;

    internal SlideShape(PresentationDocument deck, uint slide, uint id) => (this.deck, Slide, Id) = (deck, slide, id);

    /// <summary>The slide's id in the presentation (<see cref="DeckSlide.Id"/>).</summary>
    public uint Slide { get; }

    /// <summary>The object's id on its slide.</summary>
    public uint Id { get; }

    public PresentationDocument Document => deck;

    /// <summary>The id, as the members of <see cref="PresentationDocument"/> that take a shape want it.</summary>
    public static implicit operator uint(SlideShape shape) => shape.Id;

    public bool Equals(SlideShape? other) => other is not null && other.deck == deck && other.Slide == Slide && other.Id == Id;

    public override bool Equals(object? other) => Equals(other as SlideShape);

    public override int GetHashCode() => HashCode.Combine(Slide, Id);

    public override string ToString() => IsDeleted ? "deleted" : $"{Kind} {Name}";

    /// <summary>Whether the object is gone from its slide, or the slide from the presentation.</summary>
    public bool IsDeleted => deck.Find(Slide, Id) == null;

    /// <summary>The object's element as the presentation reads now, or in the change under way; of alternatives the one that is drawn.</summary>
    internal XElement Element => deck.Find(Slide, Id) ?? throw new InvalidOperationException("The object was deleted.");

    /// <summary>The object's elements in all alternatives of markup compatibility it stands in, the one that is drawn first.</summary>
    internal List<XElement> Twins => PresentationDocument.Twins(Element);

    internal void Change(Action change) => deck.Edited(edit =>
    {
        _ = Element;
        change();
    });

    static XElement Named(XElement shape) => shape.Elements().FirstOrDefault(e => e.Name.LocalName.StartsWith("nv", StringComparison.Ordinal))?.Elements().FirstOrDefault(e => e.Name.LocalName == "cNvPr")
        ?? throw new InvalidOperationException("The object says nothing of itself.");

    static void Say(XElement element, string attribute, string? value) => element.SetAttributeValue(attribute, string.IsNullOrEmpty(value) ? null : value);

    static bool Flag(XElement? element, string attribute) => (string?)element?.Attribute(attribute) is "1" or "true";

    // ---- What it is

    public SlideShapeKind Kind => PresentationDocument.KindOf(Element);

    /// <summary>The placeholder it is (title, body and so on); null for an object of its own.</summary>
    public PlaceholderKind? Placeholder => Placeholders.Ph(Element) is { } ph ? PresentationDocument.PlaceholderOf(ph) : null;

    /// <summary>The name the selection pane shows.</summary>
    public string Name
    {
        get => (string?)Named(Element).Attribute("name") ?? "";
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            Change(() => Twins.ForEach(e => Named(e).SetAttributeValue("name", value)));
        }
    }

    /// <summary>The alternative text: what a screen reader says in place of the object.</summary>
    public string Description
    {
        get => (string?)Named(Element).Attribute("descr") ?? "";
        set => Change(() => Twins.ForEach(e => Say(Named(e), "descr", value)));
    }

    /// <summary>The title of the alternative text, which older versions of PowerPoint ask for.</summary>
    public string Title
    {
        get => (string?)Named(Element).Attribute("title") ?? "";
        set => Change(() => Twins.ForEach(e => Say(Named(e), "title", value)));
    }

    const string DecorativeExtension = "{C183D7F6-B498-43B3-948B-1728B52AA6E4}";
    static readonly XNamespace Decoration = "http://schemas.microsoft.com/office/drawing/2017/decorative";

    /// <summary>Whether the object only decorates the slide, so that screen readers pass over it; it has no description then.</summary>
    public bool Decorative
    {
        get => (string?)Dml.Extension(Named(Element), DecorativeExtension)?.Attribute("val") is "1" or "true";
        set => Change(() =>
        {
            foreach (var named in Twins.Select(Named))
            {
                if (value)
                    named.SetAttributeValue("descr", null);
                Dml.Extend(named, DecorativeExtension, value ? new XElement(Decoration + "decorative", new XAttribute(XNamespace.Xmlns + "adec", Decoration.NamespaceName), new XAttribute("val", "1")) : null, ["hlinkClick", "hlinkHover", "extLst"]);
            }
        });
    }

    /// <summary>Whether the object is hidden, as the eye of the selection pane hides it.</summary>
    public bool Hidden
    {
        get => Flag(Named(Element), "hidden");
        set => Change(() => Twins.ForEach(e => Named(e).SetAttributeValue("hidden", value ? "1" : null)));
    }

    (XElement? Holder, string Name) Locks(XElement shape)
    {
        var holder = shape.Elements().FirstOrDefault()?.Elements().FirstOrDefault(e => e.Name.LocalName is "cNvSpPr" or "cNvPicPr" or "cNvCxnSpPr" or "cNvGrpSpPr" or "cNvGraphicFramePr");
        return (holder, holder?.Name.LocalName switch { "cNvPicPr" => "picLocks", "cNvCxnSpPr" => "cxnSpLocks", "cNvGrpSpPr" => "grpSpLocks", "cNvGraphicFramePr" => "graphicFrameLocks", _ => "spLocks" });
    }

    /// <summary>Whether the object keeps its proportions: a width given to it changes its height too, and the other way round. Pictures do from the beginning.</summary>
    public bool KeepsRatio
    {
        get => Locks(Element) is ({ } holder, var name) && Flag(holder.Element(Ns.A + name), "noChangeAspect");
        set => Change(() =>
        {
            foreach (var (holder, name) in Twins.Select(Locks))
            {
                if (holder == null || !value && holder.Element(Ns.A + name) == null)
                    continue;
                var locks = holder.Element(Ns.A + name);
                if (locks == null)
                    holder.AddFirst(locks = new XElement(Ns.A + name));
                locks.SetAttributeValue("noChangeAspect", value ? "1" : null);
            }
        });
    }

    // ---- Where it is

    /// <summary>The frame of the object on the slide in EMU, before it is turned about its middle.</summary>
    internal ObjectFrame Frame => deck.FrameOf(Slide, Element);

    /// <summary>How far the object lies from the left edge of the slide, in points, before it is turned about its middle; that of a group's member too.</summary>
    public double Left { get => Frame.X / Units.EmuPerPoint; set => Place(value, Top, Width, Height); }

    public double Top { get => Frame.Y / Units.EmuPerPoint; set => Place(Left, value, Width, Height); }

    /// <summary>The width in points. Given to an object that is turned it grows about the side it had to its left, as in PowerPoint; the height goes along where the object keeps its proportions.</summary>
    public double Width { get => Frame.Width / Units.EmuPerPoint; set => Grow(value, KeepsRatio && Width > 0 ? Height * value / Width : Height); }

    public double Height { get => Frame.Height / Units.EmuPerPoint; set => Grow(KeepsRatio && Height > 0 ? Width * value / Height : Width, value); }

    static void Check(double x, double y, double width, double height)
    {
        // PowerPoint calls a file damaged whose objects are farther off than its numbers reach.
        const double Far = 169000;
        if (!(double.Abs(x) <= Far && double.Abs(y) <= Far))
            throw new ArgumentOutOfRangeException(nameof(x), "An object lies at most 169000 points from the slide's corner.");
        if (!(width is >= 0 and <= Far && height is >= 0 and <= Far))
            throw new ArgumentOutOfRangeException(nameof(width), "An object is 0 to 169000 points wide and high.");
    }

    void Grow(double width, double height)
    {
        Check(0, 0, width, height);
        var had = Frame;
        // The middle moves half as far along the object's own sides (measured: 120 by 60 points at 100, 100 turned by 30 degrees and made 200 wide lies at 94.64, 120).
        var (sin, cos) = Math.SinCos(had.Turn * Math.PI / 180);
        var (wider, higher) = ((width * Units.EmuPerPoint - had.Width) / 2, (height * Units.EmuPerPoint - had.Height) / 2);
        var (x, y) = (had.X + had.Width / 2 + wider * cos - higher * sin, had.Y + had.Height / 2 + wider * sin + higher * cos);
        Place(x / Units.EmuPerPoint - width / 2, y / Units.EmuPerPoint - height / 2, width, height);
    }

    /// <summary>
    /// Gives the object a place and a size, in points on the slide. A group's members move and grow with it, a member of a group makes the group
    /// fit it anew, connectors that hang on the object follow it.
    /// </summary>
    public void Place(double left, double top, double width, double height)
    {
        Check(left, top, width, height);
        var had = Frame;
        var frame = had with { X = left * Units.EmuPerPoint, Y = top * Units.EmuPerPoint, Width = width * Units.EmuPerPoint, Height = height * Units.EmuPerPoint };
        var sized = Math.Round(frame.Width) != Math.Round(had.Width) || Math.Round(frame.Height) != Math.Round(had.Height);
        if (sized && !deck.Changing && Kind == SlideShapeKind.Model && Parent == null)
        {
            deck.PlaceShape(Slide, Id, left, top, width, height);
            return;
        }
        Put(frame, sized);
    }

    internal void Put(ObjectFrame frame, bool sized) => deck.Edited(edit =>
    {
        // A table is as large as its columns and rows, which grow with it.
        if (sized)
            Table?.Resize(frame.Width / Units.EmuPerPoint, frame.Height / Units.EmuPerPoint);
        deck.PutFrame(Slide, Element, frame);
        Table?.Settle();
        if (sized)
            deck.Fit(edit, Slide, Element);
    });

    /// <summary>How far the object is turned clockwise about its middle, in degrees.</summary>
    /// <exception cref="InvalidOperationException">It is a table, a chart or a SmartArt diagram, which PowerPoint does not turn.</exception>
    public double Rotation
    {
        get => Frame.Turn;
        set
        {
            if (!double.IsFinite(value))
                throw new ArgumentOutOfRangeException(nameof(value));
            Turns();
            Put(Frame with { Turn = Turned(value) }, false);
        }
    }

    static double Turned(double degrees) => Math.Round(((degrees % 360) + 360) % 360 * 60000) / 60000 % 360;

    void Turns()
    {
        if (Element.Name == Ns.P + "graphicFrame" && Kind != SlideShapeKind.Model)
            throw new InvalidOperationException("Tables, charts and diagrams are neither turned nor flipped.");
    }

    /// <summary>Whether the object is mirrored, across and down.</summary>
    public (bool Across, bool Down) Flipped => Frame is var frame ? (frame.Across, frame.Down) : default;

    /// <summary>Mirrors the object from left to right, or with <paramref name="down"/> from top to bottom; one that is turned is turned the other way then, as its mirror image is.</summary>
    /// <exception cref="InvalidOperationException">It is a table, a chart or a SmartArt diagram, which PowerPoint does not flip.</exception>
    public void Flip(bool down = false)
    {
        Turns();
        var had = Frame;
        Put(had with { Across = had.Across != !down, Down = had.Down != down, Turn = Turned(-had.Turn) }, false);
    }

    // ---- The order the objects lie in

    /// <summary>Its place among the objects of the slide, or of its group, from 0: the ones after it lie over it.</summary>
    public int Order => PresentationDocument.Unit(Element) is var unit ? unit.ElementsBeforeSelf().Count(PresentationDocument.IsUnit) : 0;

    void Move(Func<XElement, XElement?> beside, bool after) => Change(() =>
    {
        var unit = PresentationDocument.Unit(Element);
        if (beside(unit) is not { } other || other == unit)
            return;
        unit.Remove();
        if (after)
            other.AddAfterSelf(unit);
        else
            other.AddBeforeSelf(unit);
    });

    /// <summary>Lays the object over all others, that of a group over the group's.</summary>
    public void BringToFront() => Move(u => u.ElementsAfterSelf().LastOrDefault(PresentationDocument.IsUnit), true);

    /// <summary>Lays the object beneath all others.</summary>
    public void SendToBack() => Move(u => u.ElementsBeforeSelf().FirstOrDefault(PresentationDocument.IsUnit), false);

    /// <summary>Lays the object over the next one that lies over it.</summary>
    public void BringForward() => Move(u => u.ElementsAfterSelf().FirstOrDefault(PresentationDocument.IsUnit), true);

    /// <summary>Lays the object beneath the next one that lies beneath it.</summary>
    public void SendBackward() => Move(u => u.ElementsBeforeSelf().LastOrDefault(PresentationDocument.IsUnit), false);

    // ---- Groups

    /// <summary>The group the object is held in; null for one that stands by itself.</summary>
    public SlideShape? Parent => PresentationDocument.GroupOf(Element) is { } group ? new SlideShape(deck, Slide, PresentationDocument.ShapeId(group)) : null;

    /// <summary>The objects of a group, from the lowest to the uppermost; none for others.</summary>
    public IReadOnlyList<SlideShape> Members => Element is { } element && element.Name == Ns.P + "grpSp"
        ? [.. MarkupCompatibility.Shown(element).Where(PresentationDocument.IsShape).Select(e => new SlideShape(deck, Slide, PresentationDocument.ShapeId(e)))] : [];

    /// <summary>Lets a group's objects go; each stays where it is. Gives them.</summary>
    /// <exception cref="InvalidOperationException">It is no group.</exception>
    public IReadOnlyList<SlideShape> Ungroup()
    {
        if (Kind != SlideShapeKind.Group)
            throw new InvalidOperationException("Only a group can be ungrouped.");
        return deck.Edited(edit =>
        {
            var members = Members;
            deck.Dissolve(edit, Slide, Element);
            return members;
        });
    }

    // ---- Coming and going

    /// <summary>
    /// Takes the object away with its text, what animates it and the parts of the file that only it uses; connectors that hung on it stay, loose.
    /// A group that has one object left is none any more.
    /// </summary>
    public void Delete() => deck.Edited(edit => deck.Take(edit, Slide, Element));

    /// <summary>Copies the object, as Ctrl+D does: the copy lies over all others, 12 points further to the right and below.</summary>
    public SlideShape Duplicate() => CopyTo(deck, Slide, Left + 12, Top + 12);

    /// <summary>
    /// Copies the object to a slide, the same or another, with its pictures, chart or media; the copy lies over all others. A copy of a placeholder is one, too, where the slide's layout has such a place that
    /// is still free, else a text box that looks as it did.
    /// </summary>
    /// <param name="slide">The slide's id.</param>
    /// <param name="left">Where the copy lies in points; where the object lies if left out.</param>
    public SlideShape CopyTo(uint slide, double? left = null, double? top = null) => CopyTo(deck, slide, left, top);

    /// <summary>Copies the object to a slide of another presentation, as <see cref="CopyTo(uint, double?, double?)"/> does within one. Colors and fonts of the theme are those of the presentation it comes to.</summary>
    public SlideShape CopyTo(PresentationDocument presentation, uint slide, double? left = null, double? top = null)
    {
        ArgumentNullException.ThrowIfNull(presentation);
        return presentation.Copied(deck, Slide, Element, slide, left * Units.EmuPerPoint, top * Units.EmuPerPoint);
    }
}
