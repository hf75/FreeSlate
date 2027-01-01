using System.Xml.Linq;
using FreeSlate.Pptx;
using FreeSlate.Xlsx;

namespace FreeSlate;

/// <summary>SmartArt on slides (catalog: smartart.*). What changes it is what changes the diagrams on sheets (see Pptx.DiagramDesk).</summary>
public sealed partial class PresentationDocument
{
    internal const string DiagramUri = "http://schemas.openxmlformats.org/drawingml/2006/diagram";

    /// <summary>The diagrams read last, with the bytes of their data then.</summary>
    readonly Dictionary<string, (byte[] Data, (double, double) Size, SmartArtDiagram Read)> readDiagrams = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>
    /// Puts a SmartArt diagram on a slide: deck.AddSmartArt(slide, "process1", "Plan\nBuild\nShip"). <see cref="SlideShape.ChangeSmartArt"/> changes its points, layout, colors and style afterwards.
    /// </summary>
    /// <param name="slide">The slide (<see cref="DeckSlide"/> or its id).</param>
    /// <param name="layout">The layout by the short name Office's of the same meaning has: process1, cycle2, orgChart1 and so on (<see cref="Pptx.SmartArt.Library.LayoutNames"/>).</param>
    /// <param name="outline">Its points, a line for each, a tab before it for each level below the first; null for as many empty ones as PowerPoint begins with.</param>
    /// <param name="left">Its place in points; without one it stands in the middle, as PowerPoint puts new diagrams.</param>
    /// <param name="top">Its place from the top.</param>
    /// <param name="width">Its width in points; two thirds of the slide's without one.</param>
    /// <param name="height">Its height in points; two thirds of the width without one.</param>
    /// <exception cref="ArgumentException">There is no such layout.</exception>
    public SlideShape AddSmartArt(uint slide, string layout, string? outline = null, double? left = null, double? top = null, double? width = null, double? height = null)
    {
        Arranged(layout);
        var (across, down) = (context.SlideWidth / Units.EmuPerPoint, context.SlideHeight / Units.EmuPerPoint);
        var wide = width ?? across * 2 / 3;
        var high = height ?? Math.Min(wide * 2 / 3, down);
        var box = Box(left ?? (across - wide) / 2, top ?? (down - high) / 2, wide, high);
        return Added(slide, "Diagram", (edit, id, name) =>
        {
            var frame = Frame(id, name, box, new XElement(Ns.P + "nvPr"), NewDiagram(edit, slide, layout, outline, box.Width / Units.EmuPerPoint, box.Height / Units.EmuPerPoint), DiagramUri);
            frame.Descendants(Ns.A + "graphicFrameLocks").Remove();
            return frame;
        });
    }

    /// <summary>The culture new texts and numbers are written by.</summary>
    internal System.Globalization.CultureInfo Culture => context.Culture;

    internal static void Arranged(string layout)
    {
        ArgumentNullException.ThrowIfNull(layout);
        if (Pptx.SmartArt.Library.Layout(layout) == null)
            throw new ArgumentException($"There is no SmartArt layout '{layout}'.", nameof(layout));
    }

    /// <summary>A new diagram in the presentation; what its frame names it by.</summary>
    internal XElement NewDiagram(Edit edit, uint slide, string layout, string? outline, double width, double height) => NewDiagram(edit, slide, layout, width, height, desk =>
    {
        if (outline != null)
            desk.Diagram.Outline = outline;
    });

    /// <param name="write">Writes the points.</param>
    internal XElement NewDiagram(Edit edit, uint slide, string layout, double width, double height, Action<DiagramDesk> write)
    {
        var desk = DiagramDesk.Make(edit, layout, width, height, ThemePartOf(slide), HostOf(slide));
        write(desk);
        return desk.Store(edit, PartOf(slide), null);
    }

    /// <summary>The part of the theme a slide, a layout or a master has.</summary>
    string? ThemePartOf(uint slide) => Seen(AnyOf(slide)).MasterPart is { } master ? ThemePart(master) : null;

    static bool IsDiagram(XElement shape) => shape.Name == Ns.P + "graphicFrame" && shape.Element(Ns.A + "graphic")?.Element(Ns.A + "graphicData").Str("uri") == DiagramUri;

    /// <summary>Arranges the shapes of a diagram for the size its frame has now, as Office does (measured with sheets and with slides of another size). One that is damaged, or has no room, stays as it is drawn.</summary>
    void Rearrange(uint slide, uint shape)
    {
        if (!slides.Exists(s => s.Id == slide) || Find(slide, shape) is not { } frame || !IsDiagram(frame))
            return;
        var it = new SlideShape(this, slide, shape);
        if (!(it.Width > 0 && it.Height > 0))
            return;
        try
        {
            Diagrammed(slide, frame, it.Width, it.Height, diagram => diagram.Change(_ => { }));
        }
        catch (InvalidDataException)
        {
        }
    }

    /// <summary>Changes a diagram on its desk and takes it back; only looks at it where nothing is given.</summary>
    internal SmartArtDiagram Diagrammed(uint slide, XElement frame, double width, double height, Action<SmartArtDiagram>? change) => Edited(edit =>
    {
        var part = PartOf(slide);
        var said = frame.Descendants(XName.Get("relIds", DiagramUri)).First();
        if (change == null)
        {
            var data = edit.Relationship(part, (string?)said.Attribute(Ns.R + "dm")) is { External: false } link && edit.Exists(link.Target) ? (link.Target, Bytes: package.ReadBytes(link.Target, keep: true)) : default;
            if (data.Target != null && readDiagrams.TryGetValue(data.Target, out var known) && known.Data == data.Bytes && known.Size == (width, height))
                return known.Read;
            var host = HostOf(slide);
            var read = DiagramDesk.Open(edit, part, frame, width, height, ThemePartOf(slide), host).Diagram;
            host.IsRead = true;
            if (data.Target != null)
            {
                if (readDiagrams.Count >= 32)
                    readDiagrams.Clear();
                readDiagrams[data.Target] = (data.Bytes, (width, height), read);
            }
            return read;
        }
        var desk = DiagramDesk.Open(edit, part, frame, width, height, ThemePartOf(slide), HostOf(slide));
        using (desk.Diagram.Hold())
            change(desk.Diagram);
        var names = desk.Store(edit, part, said);
        if (!XNode.DeepEquals(names, said))
            said.ReplaceWith(names);
        return desk.Diagram;
    });
}

// SmartArt among the objects of a slide.
public sealed partial class SlideShape
{
    /// <summary>
    /// The SmartArt diagram the object is, as it is now; null for anything else. It is there to be read: changes are made within <see cref="ChangeSmartArt"/>, and asked of this one they are refused. After a
    /// change ask for it anew.
    /// </summary>
    public SmartArtDiagram? SmartArt => Kind == SlideShapeKind.SmartArt ? deck.Diagrammed(Slide, Element, Width, Height, null) : null;

    /// <summary>
    /// Changes the diagram, as one change of the presentation: shape.ChangeSmartArt(art => { art.Outline = "Plan\nBuild\nShip"; art.Layout = "chevron1"; art.Colors = "colorful1"; }). The diagram is the one of
    /// workbooks, with all its members; its shapes are arranged anew once at the end. The place, the size and the name are the shape's.
    /// </summary>
    /// <exception cref="InvalidOperationException">The object is no SmartArt diagram; or what is asked for is something Office refuses.</exception>
    public void ChangeSmartArt(Action<SmartArtDiagram> change)
    {
        ArgumentNullException.ThrowIfNull(change);
        if (Kind != SlideShapeKind.SmartArt)
            throw new InvalidOperationException("The object is no SmartArt diagram.");
        Change(() => deck.Diagrammed(Slide, Element, Width, Height, change));
    }

    /// <summary>Puts a new SmartArt diagram into an empty placeholder for diagrams or for anything, as large as the place; the object is the diagram from then on.</summary>
    /// <param name="layout">The layout by its short name (see <see cref="PresentationDocument.AddSmartArt"/>).</param>
    /// <param name="outline">Its points, a line for each, a tab before it for each level below the first; null for as many empty ones as PowerPoint begins with.</param>
    /// <exception cref="ArgumentException">There is no such layout.</exception>
    /// <exception cref="InvalidOperationException">It is no empty placeholder that takes a diagram.</exception>
    public void SetSmartArt(string layout, string? outline = null)
    {
        PresentationDocument.Arranged(layout);
        deck.Edited(edit =>
        {
            Vacant(PlaceholderKind.SmartArt, "diagram");
            Become(deck.NewDiagram(edit, Slide, layout, outline, Width, Height), "http://schemas.openxmlformats.org/drawingml/2006/diagram");
        });
    }
}
