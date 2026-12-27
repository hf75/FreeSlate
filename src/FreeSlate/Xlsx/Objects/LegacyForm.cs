using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Docx;
using FreeSlate.Drawing.Geometry;
using FreeSlate.Html;
using FreeSlate.Metafiles;
using FreeSlate.Xlsx.Shapes;
using FreeSlate.Xlsx.Xls;

namespace FreeSlate.Xlsx.Objects;

/// <summary>
/// The outline of a shape of the older markup (VML), and where in it text stands. The box of a note is a text box at first; it can be any of the 137 shapes Excel had before 2007, not one of the
/// later ones (measured). Excel writes three of them as elements of their own (v:rect, v:roundrect, v:oval), the others as v:shape with the type they name, whose o:spt is the number of the form in
/// Office Art. The forms run as these types say; those with darker parts, which this markup cannot tell, are DrawingML's, which have them too.
/// </summary>
sealed class LegacyForm
{
    static readonly XNamespace V = LegacyDrawing.V, O = LegacyDrawing.O, A = Ns.A;

    readonly XElement shape;
    readonly XElement? type;
    readonly List<double> numbers;

    public LegacyForm(XElement shape, XElement? type)
    {
        (this.shape, this.type) = (shape, type);
        Number = shape.Name.LocalName switch
        {
            "rect" => ShapeForms.Rectangle,
            "roundrect" => Rounded,
            "oval" => ShapeForms.Ellipse,
            _ => Whole((string?)shape.Attribute(O + "spt")) ?? Whole((string?)type?.Attribute(O + "spt")) ?? Whole(((string?)shape.Attribute("type"))?.Split("_t")[^1]) ?? ShapeForms.TextBox,
        };
        numbers = Number == Rounded ? [Math.Clamp(Arc((string?)shape.Attribute("arcsize")) ?? 0.2, 0, 0.5) * Full] : Vml.Adjustments(shape, type);
        if (IsNumbered && LegacyKinds.OfForm(Number) is { } kind)
            numbers.AddRange(kind.Proportions.Skip(numbers.Count).Select(p => (double)p.Usual));
    }

    /// <summary>Whether it is Office's own form of its number, whatever else the file says of it: the shape has the number itself, or names a type the file does not define (both measured in Excel).</summary>
    bool IsNumbered => shape.Attribute(O + "spt") != null || type == null;

    const int Rounded = 2, FirstButton = 189, LastButton = 200;

    /// <summary>What the numbers of a form count its width and its height as.</summary>
    const double Full = 21600;

    /// <summary>The number of the form in Office Art (MSOSPT); 0 for a free outline.</summary>
    public int Number { get; }

    /// <summary>Whether it is the text box a new note has, to whose corner the arrow of the note leads. To other shapes it leads from their middle (measured).</summary>
    public bool IsTextBox => Number == ShapeForms.TextBox;

    /// <summary>Whether it is more a line than a field, as a bracket is: it is filled only where the shape says so.</summary>
    public bool IsOpen => ArtForms.IsOpen(Number);

    /// <summary>Whether it is a rectangle the usual way of drawing takes.</summary>
    public bool IsPlain => Number is ShapeForms.TextBox or ShapeForms.Rectangle;

    /// <summary>The numbers that say its proportions, in 21,600ths of its sides or 65,536ths of a degree.</summary>
    public IReadOnlyList<double> Numbers => numbers;

    static int? Whole(string? text) => int.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out var number) ? number : null;

    /// <summary>How much of the shorter side the corners of a rounded rectangle take: "10923f", "25%" or ".25".</summary>
    static double? Arc(string? text) => Vml.Fraction(text);

    /// <summary>The outline in DrawingML for a shape of a size in points.</summary>
    public XElement Geometry(double width, double height)
    {
        var form = ArtForms.Of(Number);
        if (Number is >= FirstButton and <= LastButton && form != null)
            return Button(form.Name, width, height);
        if (!IsNumbered && HasPath && !(form != null && IsShaded(form.Name)) && Vml.Geometry(shape, type, "", width, height) is { Name.LocalName: "custGeom" } drawn)
            return drawn;
        var properties = new ArtProperties();
        for (var i = 0; i < Math.Min(numbers.Count, 8); i++)
            properties.Put(0x147 + i, (int)Math.Clamp(Math.Round(numbers[i]), int.MinValue, int.MaxValue));
        if (form != null)
            return Markup("<a:prstGeom prst=\"" + form.Name + "\">" + ArtForms.Proportions(form, properties, width, height) + "</a:prstGeom>");
        if (ArtPath.Of(Number, properties) is { } path)
            return Markup(path);
        return Vml.Geometry(shape, type, null, width, height);
    }

    static bool IsShaded(string preset) => PresetGeometries.Get(preset)?.Paths.Any(p => p.Fill is not ("norm" or "none")) == true;

    /// <summary>
    /// A button with a sign: the frame of a bevel and in its middle the sign of DrawingML's button, which has no frame, smaller by it (measured: the house is five eighths of the shorter side high
    /// where the frame takes a sixteenth of it, as it does at first).
    /// </summary>
    XElement Button(string preset, double width, double height)
    {
        var edge = Math.Clamp(numbers.Count > 0 ? numbers[0] : 1350, 0, Full / 2) / Full;
        var (wide, high) = (width * 96 / 72, height * 96 / 72);
        const double Fine = 1000;
        var paths = new XElement(A + "pathLst");
        void Add(EvaluatedPath path, double share)
        {
            var figure = new XElement(A + "path", new XAttribute("w", (long)Math.Round(wide * Fine)), new XAttribute("h", (long)Math.Round(high * Fine)), new XAttribute("fill", path.Fill),
                path.Stroke ? null : new XAttribute("stroke", "0"));
            var at = new Matrix(share * Fine, 0, 0, share * Fine, wide * (1 - share) / 2 * Fine, high * (1 - share) / 2 * Fine);
            foreach (var piece in PathData.Read(path.Data, at))
                figure.Add(piece.Kind switch
                {
                    'M' => new XElement(A + "moveTo", Point(piece.First)),
                    'L' => new XElement(A + "lnTo", Point(piece.First)),
                    'C' => new XElement(A + "cubicBezTo", Point(piece.First), Point(piece.Second), Point(piece.End)),
                    _ => new XElement(A + "close"),
                });
            paths.Add(figure);
        }

        foreach (var path in Evaluated("bevel", [new Guide("adj", "val " + ((long)Math.Round(edge * 100000)).ToString(CultureInfo.InvariantCulture))]))
            Add(path, 1);
        // Its first path is the ground around the sign, its last one the button's outline.
        if (Evaluated(preset, null) is { Count: > 2 } sign)
            foreach (var path in sign[1..^1])
                Add(path, Math.Max(0, 1 - 2 * edge / 0.75));
        return new XElement(A + "custGeom", new XElement(A + "avLst"), new XElement(A + "gdLst"), new XElement(A + "ahLst"), new XElement(A + "cxnLst"),
            new XElement(A + "rect", new XAttribute("l", 0), new XAttribute("t", 0), new XAttribute("r", "r"), new XAttribute("b", "b")), paths);

        List<EvaluatedPath> Evaluated(string name, IEnumerable<Guide>? proportions) =>
            PresetGeometries.Get(name) is { } definition ? GeometryEvaluator.Evaluate(definition, width * 12700, height * 12700, proportions).Paths : [];
        static XElement Point((double X, double Y) at) => new(A + "pt", new XAttribute("x", (long)Math.Round(at.X)), new XAttribute("y", (long)Math.Round(at.Y)));
    }

    /// <summary>Whether its type says how it runs, and not only the rectangle other programs may show for it.</summary>
    bool HasPath => ((string?)shape.Attribute("path") ?? (string?)type?.Attribute("path")) is { Length: > 0 } path && path.Replace(" ", "", StringComparison.Ordinal) != "m,l,21600r21600,l21600,xe";

    static XElement Markup(string geometry) => XElement.Parse("<x xmlns:a=\"" + A.NamespaceName + "\">" + geometry + "</x>").Elements().First();

    /// <summary>
    /// Where text stands in it: the parts of its width and height that are left of, above, right of and below the text's rectangle. The type says it (textboxrect), in one rectangle or in one for the
    /// least, the middle and the greatest its first number can be, between which it moves evenly; of six the last three are for turned text. Without a word of the type it is what DrawingML has for the form.
    /// </summary>
    public (double Left, double Top, double Right, double Bottom) Room(double width, double height)
    {
        var none = (0.0, 0.0, 0.0, 0.0);
        if (IsPlain || width <= 0 || height <= 0)
            return none;
        var path = shape.Element(V + "path")?.Attribute("textboxrect") ?? type?.Element(V + "path")?.Attribute("textboxrect");
        if (path != null && Rectangle(path.Value, width, height) is var (left, top, right, bottom))
        {
            var (across, down) = Vml.Stretch(shape, type, width, height) is var (_, _, wider, higher) ? (wider, higher) : Size;
            return Checked(left / across, top / down, 1 - right / across, 1 - bottom / down);
        }
        if (type?.Element(V + "formulas") != null)
            return none;
        var geometry = Geometry(width, height);
        if (((string?)geometry.Attribute("prst") ?? LegacyKinds.OfForm(Number)?.Preset) is not { } preset || PresetGeometries.Get(preset) is not { } definition)
            return none;
        var proportions = geometry.Element(A + "avLst")?.Elements(A + "gd").Select(g => new Guide((string?)g.Attribute("name") ?? "", (string?)g.Attribute("fmla") ?? "")).ToList();
        var drawn = GeometryEvaluator.Evaluate(definition, width * 12700, height * 12700, proportions);
        var (wide, high) = (width * 96 / 72, height * 96 / 72);
        return Checked(drawn.TextLeft / wide, drawn.TextTop / high, 1 - drawn.TextRight / wide, 1 - drawn.TextBottom / high);

        static (double, double, double, double) Checked(double left, double top, double right, double bottom) =>
            left + right < 1 && top + bottom < 1 && double.IsFinite(left + top + right + bottom) ? (left, top, right, bottom) : (0, 0, 0, 0);
    }

    (double Across, double Down) Size
    {
        get
        {
            var parts = (((string?)shape.Attribute("coordsize") ?? (string?)type?.Attribute("coordsize")) ?? "").Split(',');
            double Side(int i) => i < parts.Length && double.TryParse(parts[i], NumberStyles.Float, CultureInfo.InvariantCulture, out var side) && side > 0 ? side : Full;
            return (Side(0), Side(1));
        }
    }

    (double Left, double Top, double Right, double Bottom)? Rectangle(string text, double width, double height)
    {
        var values = Vml.Formulas(shape, type, width, height) ?? [];
        var stretch = Vml.Stretch(shape, type, width, height);
        var (across, down) = Size;
        var sets = text.Split(';').Select(s => s.Split(',').Select((word, i) => Value(word, i % 2 == 0)).ToArray()).Where(s => s.Length == 4).ToList();
        if (sets.Count == 0)
            return null;
        if (sets.Count >= 6)
            sets.RemoveRange(3, sets.Count - 3);
        double[] found = sets[0];
        if (sets.Count == 3)
        {
            var at = Math.Clamp((numbers.Count > 0 ? numbers[0] : 0) / Greatest, 0, 1) * 2;
            var (from, to) = at < 1 ? (sets[0], sets[1]) : (sets[1], sets[2]);
            found = [.. from.Zip(to, (a, b) => a + (b - a) * (at < 1 ? at : at - 1))];
        }
        return (found[0], found[1], found[2], found[3]);

        double Value(string word, bool isAcross)
        {
            if (word.Trim() is ['@', .. var place])
                return int.TryParse(place, out var i) && i < values.Count ? values[i] : 0;
            if (!double.TryParse(word, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) || stretch is not { } at)
                return number;
            return isAcross ? number > at.X ? number + at.Width - across : number : number > at.Y ? number + at.Height - down : number;
        }
    }

    /// <summary>The most the first number of the type can be, as the handle for it says ("xrange="0,10800"").</summary>
    double Greatest
    {
        get
        {
            var handle = type?.Element(V + "handles")?.Elements(V + "h").FirstOrDefault();
            var range = ((string?)handle?.Attribute("xrange") ?? (string?)handle?.Attribute("yrange"))?.Split(',');
            return range is [_, var most] && double.TryParse(most, NumberStyles.Float, CultureInfo.InvariantCulture, out var greatest) && greatest > 0 ? greatest : Full;
        }
    }
}
