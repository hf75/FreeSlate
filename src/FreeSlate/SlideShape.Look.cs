using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Drawing.Geometry;
using FreeSlate.Pptx;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Objects;
using FreeSlate.Xlsx.Shapes;
using FreeSlate.Xlsx.Styles;
using ShapeLook = FreeSlate.Xlsx.ShapeLook;

namespace FreeSlate;

/// <summary>A slide as the home of what is drawn on it: the colors of its theme, the pictures it names.</summary>
sealed class SlideHome(PresentationDocument deck, uint slide) : IDrawingHome
{
    public ColorContext DrawingColors => deck.At(slide).Colors;

    public uint? Seen(StyleColor color)
    {
        var seen = DrawingColors.Resolve(ShapeColors.Color(color));
        static uint Part(double value) => (uint)Math.Round(Math.Clamp(value, 0, 1) * 255);
        return Part(seen.R) << 16 | Part(seen.G) << 8 | Part(seen.B);
    }

    public byte[]? PictureOf(string part, string relationship) => deck.PartNamed(part, relationship);

    public string AddPicture(string part, byte[] picture) => deck.Edited(edit => edit.Picture(part, picture));
}

// The outline and the looks of a shape (catalog: drawing.shapes, fills, lines, effects).
public sealed partial class SlideShape
{
    internal IDrawingHome Home => new SlideHome(deck, Slide);

    XElement? Geometry => Element.Element(Ns.P + "spPr")?.Elements().FirstOrDefault(e => e.Name.LocalName is "prstGeom" or "custGeom");

    /// <summary>
    /// The outline by the name files give it (rect, roundRect, ellipse, rightArrow …); null for an outline of its own and for what has none. Given to a shape it takes this outline in the place and size it has,
    /// with the adjustments a new one has; a picture is cut to it.
    /// </summary>
    /// <exception cref="InvalidOperationException">The object has no outline: it is a table, a chart, a diagram or a group.</exception>
    public string? Preset
    {
        get => Element.Element(Ns.P + "spPr")?.Element(Ns.A + "prstGeom")?.Str("prst");
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            if (PresetGeometries.Get(value) == null)
                throw new ArgumentException($"There is no shape '{value}'.", nameof(value));
            Change(() =>
            {
                if (Element.Element(Ns.P + "spPr") is not { } properties)
                    throw new InvalidOperationException("The object has no outline.");
                if (Element.Name.LocalName == "cxnSp" && !value.Contains("Connector", StringComparison.Ordinal) && value != "line")
                    throw new InvalidOperationException("A connector stays a line: line, straightConnector1, bentConnector2 to 5 or curvedConnector2 to 5.");
                properties.Elements(Ns.A + "custGeom").Remove();
                Dml.Put(properties, new XElement(Ns.A + "prstGeom", new XAttribute("prst", value), new XElement(Ns.A + "avLst")), Dml.ShapeOrder);
                if (Element.Name.LocalName == "cxnSp")
                    deck.Route(Slide, Element);
                else
                    deck.Follow(Slide, Element);
            });
        }
    }

    /// <summary>
    /// The numbers the yellow handles of the shape set, as PowerPoint's object model says them: shares of its sides for most (0.16667 for the corners of a rounded rectangle), angles in degrees; empty for a shape
    /// that has none.
    /// </summary>
    public IReadOnlyList<double> Adjustments => Geometry is { } geometry ? ShapeOutline.Adjustments(geometry) : [];

    /// <summary>Sets one of the <see cref="Adjustments"/>, counted from 0.</summary>
    public void Adjust(int index, double value)
    {
        if (index < 0 || index >= Adjustments.Count || !double.IsFinite(value))
            throw new ArgumentOutOfRangeException(nameof(index), $"The shape has {Adjustments.Count} adjustments, counted from 0.");
        Change(() =>
        {
            ShapeOutline.Adjust(Geometry!, index, value);
            deck.Follow(Slide, Element);
        });
    }

    string Properties => Element.Name.LocalName == "grpSp" ? "grpSpPr" : "spPr";

    /// <summary>Whether the object has a fill, a line and effects of its own: tables, charts and diagrams have those of their pieces.</summary>
    public bool HasLook => Element.Element(Ns.P + Properties) != null;

    /// <summary>The object's fill, line and effects. What it says nothing of, its style, its layout or its group gives; a group's are those of the members that say they take them over.</summary>
    /// <exception cref="InvalidOperationException">It is a table, a chart or a diagram, whose pieces have looks.</exception>
    public ShapeLook Look
    {
        get
        {
            if (!HasLook)
                throw new InvalidOperationException("The looks of a table, a chart and a diagram are those of their pieces.");
            var place = new ShapePlace(Home, null, () => Element, Change);
            var usual = (int)Dml.Number(place.StyledLine, "w", 9525);
            return new ShapeLook(() => Element, Properties, Change, usual, ["nvSpPr", "nvPicPr", "nvCxnSpPr", "nvGrpSpPr", "blipFill", "spPr", "grpSpPr"])
            {
                Home = () => (Home, deck.PartOf(Slide)), Below = Element.Name.LocalName == "grpSp" ? null : () => (Given("fillRef", p => p), Given("lnRef", p => p.Element(Ns.A + "ln"))),
            };
        }
    }

    /// <summary>Whether the object's places in the layout and the master, or its style, give it a fill or a line.</summary>
    bool Given(string reference, Func<XElement, XElement?> holder) =>
        Chain.Select(c => c.Element(Ns.P + "spPr")).Select(p => p == null ? null : Dml.Fill(holder(p))).FirstOrDefault(f => f != null) is { } said ? said.Name.LocalName != "noFill"
            : Chain.Prepend(Element).Select(c => c.Element(Ns.P + "style")?.Element(Ns.A + reference)).FirstOrDefault(r => r != null) is { } style && style.Int("idx") is not (null or 0);

    /// <summary>
    /// The number of the shape's style, as the gallery of shape styles counts them (MsoShapeStyleIndex): 1 to 77 for shapes, seven to a row, in the text's color and the six accents; 10001 to 10021 for lines; 0
    /// for a look of its own. Given a style, the shape loses what it says of its fill, its line and its effects itself.
    /// </summary>
    /// <exception cref="InvalidOperationException">The object has no style: it is a picture, a table, a chart, a diagram or a group.</exception>
    public int Style
    {
        get => HasLook ? ShapeStyles.Number(Element) : 0;
        set
        {
            if (value is not (>= 1 and <= ShapeStyles.ShapeCount or >= ShapeStyles.FirstLine and < ShapeStyles.FirstLine + ShapeStyles.LineCount))
                throw new ArgumentOutOfRangeException(nameof(value), value, "Shapes have the styles 1 to 77, lines 10001 to 10021.");
            if (Element.Name.LocalName is not ("sp" or "cxnSp") || Element.Name.LocalName == "cxnSp" && value < ShapeStyles.FirstLine)
                throw new InvalidOperationException("Only shapes have styles, and lines those of lines.");
            Change(() => ShapeStyles.Apply(Element, value));
        }
    }

    /// <summary>The room the text of a shape has: its margins, where it stands, whether it is fitted, its columns and its direction.</summary>
    /// <exception cref="InvalidOperationException">The object holds no text.</exception>
    public TextRoom Room => Element.Name.LocalName == "sp" ? new TextRoom(this) : throw new InvalidOperationException("The object holds no text.");

    /// <summary>The placeholders of the layout and the master the object takes over what it does not say, the nearest first.</summary>
    internal List<XElement> Chain => deck.ChainOf(Slide, Element);

    /// <summary>Changes the text's room and has the text fitted anew.</summary>
    internal void ChangeRoom(Action<XElement> change) => deck.Edited(edit =>
    {
        var body = Element.Element(Ns.P + "txBody");
        if (body == null)
        {
            SlideWords.Write(Element, "");
            body = Element.Element(Ns.P + "txBody")!;
        }
        var frame = body.Element(Ns.A + "bodyPr");
        if (frame == null)
            body.AddFirst(frame = new XElement(Ns.A + "bodyPr"));
        change(frame);
        deck.Fit(edit, Slide, Element);
    });
}
