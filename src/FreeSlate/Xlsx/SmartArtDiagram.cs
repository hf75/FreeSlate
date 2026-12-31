using System.Xml.Linq;
using FreeSlate.Pptx.SmartArt;
using FreeSlate.Xlsx.Drawings;
using FreeSlate.Xlsx.Objects;
using FreeSlate.Xlsx.Painting;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Xlsx;

/// <summary>
/// A SmartArt diagram on a sheet (<see cref="SheetDrawing.SmartArt"/>): the points it shows, the layout that arranges them,
/// its colors and its QuickStyle. After each change its shapes are arranged anew; many changes at once go quicker within
/// <see cref="Hold"/>. What becomes of points and of what somebody set by hand is as in Excel (measured).
/// </summary>
public sealed class SmartArtDiagram
{
    internal SmartArtDiagram(SheetDrawing drawing) => Drawing = drawing;

    /// <summary>The object on the sheet: its place, its size and its name.</summary>
    public SheetDrawing Drawing { get; }

    internal DiagramParts Parts => Drawing.Diagram ?? throw new InvalidOperationException("The diagram was deleted or is damaged.");

    internal Diagram Held => Parts.Diagram;

    /// <summary>
    /// The layout that arranges the points, by the short name Office's layout of the same meaning has: process1, cycle2,
    /// orgChart1 and so on (<see cref="Library.LayoutNames"/>); of one no list has, the id in the file. Office's ids are
    /// taken, too. A new layout keeps the points with their looks, but not sizes, places and turns given to their shapes by hand.
    /// </summary>
    /// <exception cref="ArgumentException">There is no such layout.</exception>
    public string Layout
    {
        get => Named(Held.Layout, Library.Layout);
        set
        {
            var layout = Library.Layout(value) ?? throw new ArgumentException($"There is no SmartArt layout '{value}'.", nameof(value));
            Change(diagram => diagram.SetLayout(layout));
        }
    }

    /// <summary>The colors by their short name: accent1_2, colorful1 and so on (<see cref="Library.ColorNames"/>).</summary>
    /// <exception cref="ArgumentException">There are no such colors.</exception>
    public string Colors
    {
        get => Named(Held.Colors, Library.Colors);
        set
        {
            var colors = Library.Colors(value) ?? throw new ArgumentException($"There are no SmartArt colors '{value}'.", nameof(value));
            Change(diagram => diagram.SetColors(colors));
        }
    }

    /// <summary>The QuickStyle by its short name: simple1, 3d2 and so on (<see cref="Library.StyleNames"/>).</summary>
    /// <exception cref="ArgumentException">There is no such style.</exception>
    public string Style
    {
        get => Named(Held.Style, Library.Style);
        set
        {
            var style = Library.Style(value) ?? throw new ArgumentException($"There is no SmartArt style '{value}'.", nameof(value));
            Change(diagram => diagram.SetStyle(style));
        }
    }

    static string Named(XElement? definition, Func<string, Library.Definition?> find) => (string?)definition?.Attribute("uniqueId") is { } id ? find(id)?.Name ?? id : "";

    /// <summary>Whether the diagram runs from right to left.</summary>
    /// <exception cref="InvalidOperationException">Set for a layout that has one direction only.</exception>
    public bool IsReversed
    {
        get => Held.IsReversed == true;
        set => Change(diagram => diagram.IsReversed = value);
    }

    /// <summary>The points at the top, in their order.</summary>
    public IReadOnlyList<SmartArtPoint> Points => [.. Held.Points.Document.Children.Select(Of)];

    /// <summary>All points, each before those below it.</summary>
    public IReadOnlyList<SmartArtPoint> AllPoints => [.. Held.Points.All.Select(Of)];

    internal SmartArtPoint Of(TreePoint point) => new(this, point.Id);

    /// <summary>
    /// The words of all points as an outline, as the text pane beside a diagram has them: a line for each, and before it a
    /// tab for each level it stands below the top. Set, it puts new points in the place of all there are.
    /// </summary>
    public string Outline
    {
        get => string.Join("\n", AllPoints.Select(p => new string('\t', p.Level - 1) + p.Text.Replace('\n', ' ')));
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            var lines = value.ReplaceLineEndings("\n").Split('\n').Where(l => l.Trim().Length > 0).Select(l => (l.Length - l.TrimStart('\t').Length + 1, l.TrimStart('\t'))).ToList();
            Change(diagram => diagram.Write(lines));
        }
    }

    /// <summary>Puts a new point behind the others at the top.</summary>
    /// <exception cref="InvalidOperationException">The layout has a single point there.</exception>
    public SmartArtPoint Add(string text = "") => Added(diagram => diagram.Add(diagram.Points.Document), text);

    internal SmartArtPoint Added(Func<Diagram, TreePoint?> add, string text)
    {
        ArgumentNullException.ThrowIfNull(text);
        using (Hold())
        {
            var point = Of(Change(add) ?? throw new InvalidOperationException("The layout takes no point there."));
            if (text.Length > 0)
                point.Text = text;
            return point;
        }
    }

    /// <summary>Takes away what was set by hand (Reset Graphic): colors, QuickStyle, looks, sizes. The layout, the points and their words stay.</summary>
    public void Reset() => Change(diagram => diagram.Reset());

    /// <summary>Lets the arranging wait until what this gives is disposed of, so that many changes need it only once.</summary>
    public IDisposable Hold() => Parts.Hold(Size);

    (double Width, double Height) Size() => (Drawing.Width, Drawing.Height);

    internal void Change(Action<Diagram> change) => Change(diagram =>
    {
        change(diagram);
        return true;
    });

    /// <summary>Changes the diagram and arranges it anew; what gives nothing, or false, has changed nothing.</summary>
    /// <exception cref="InvalidOperationException">The sheet and its objects are protected.</exception>
    /// <param name="change">The change.</param>
    /// <param name="anywhere">Whether it is one that Excel lets macros do on a protected sheet, too (<see cref="DiagramShapePlace"/>).</param>
    internal T Change<T>(Func<Diagram, T> change, bool anywhere = false)
    {
        if (!anywhere)
            Drawing.Home.Drawable();
        var parts = Parts;
        T made;
        try
        {
            made = change(parts.Diagram);
            if (made is not (null or false))
                parts.Arrange(Size);
        }
        catch
        {
            parts.Forget();
            throw;
        }
        return made;
    }

    /// <summary>Where a shape lies on the sheet, in points: its place before it is turned.</summary>
    internal (double Left, double Top, double Width, double Height) Place(XElement shape)
    {
        var place = shape.Elements().FirstOrDefault(e => e.Name.LocalName == "spPr")?.Element(Dml.A + "xfrm");
        var (from, size) = (place?.Element(Dml.A + "off"), place?.Element(Dml.A + "ext"));
        return (Drawing.Left + Dml.Number(from, "x", 0) / 12700, Drawing.Top + Dml.Number(from, "y", 0) / 12700, Dml.Number(size, "cx", 0) / 12700, Dml.Number(size, "cy", 0) / 12700);
    }

    /// <summary>The letters of a shape where they lie on the sheet.</summary>
    internal DrawnLetters Letters(XElement shape)
    {
        var turn = Dml.Number(shape.Elements().FirstOrDefault(e => e.Name.LocalName == "spPr")?.Element(Dml.A + "xfrm"), "rot", 0) / 60000;
        var one = OnSheet(shape);
        // The room of the text is said beside the shape, from the diagram's corner on.
        if (one.Elements().FirstOrDefault(e => e.Name.LocalName == "txXfrm")?.Element(Dml.A + "off") is { } from)
        {
            from.SetAttributeValue("x", Dml.Text(Dml.Number(from, "x", 0) + Drawing.Left * 12700));
            from.SetAttributeValue("y", Dml.Text(Dml.Number(from, "y", 0) + Drawing.Top * 12700));
        }
        return new DrawnLetters(Drawing.Sheet, one, Place(shape), turn);

        static XElement OnSheet(XElement element) => new(element.Name.Namespace == shapes ? sheets + element.Name.LocalName : element.Name, element.Attributes(), element.Nodes().Select(n => n is XElement e ? OnSheet(e) : n));
    }

    static readonly XNamespace shapes = "http://schemas.microsoft.com/office/drawing/2008/diagram", sheets = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";

    public override string ToString() => $"{Layout}: {string.Join(", ", Points.Select(p => p.Text))}";
}

/// <summary>A point of a SmartArt diagram.</summary>
public sealed class SmartArtPoint
{
    internal SmartArtPoint(SmartArtDiagram diagram, string id) => (Diagram, Id) = (diagram, id);

    public SmartArtDiagram Diagram { get; }

    internal string Id { get; }

    /// <summary>The point as the diagram has it now.</summary>
    /// <exception cref="InvalidOperationException">It was deleted.</exception>
    internal TreePoint Now => Diagram.Held.Points.Find(Id) ?? throw new InvalidOperationException("The point was deleted.");

    /// <summary>How deep it lies: 1 at the top.</summary>
    public int Level => Now.Level;

    /// <summary>The point above it; null at the top.</summary>
    public SmartArtPoint? Parent => Now.Parent is { Parent: not null } above ? Diagram.Of(above) : null;

    /// <summary>The points right below it.</summary>
    public IReadOnlyList<SmartArtPoint> Children => [.. Now.Children.Select(Diagram.Of)];

    /// <summary>Whether it is an assistant in the chart of an organization.</summary>
    public bool IsAssistant => Now.IsAssistant;

    /// <summary>Whether no shape shows it, as the layout has room for fewer points or levels.</summary>
    public bool IsHidden => Diagram.Held.Shapes(Now).Count == 0;

    /// <summary>Its words, the paragraphs apart by line breaks.</summary>
    public string Text
    {
        get => Words.Text.Replace('\v', '\n');
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            var words = Words;
            words.Replace(0, words.Length, value.ReplaceLineEndings("\r"));
        }
    }

    /// <summary>Its words with all their looks, to read and to change.</summary>
    internal DrawingText Words => WordsBy(change => change());

    /// <param name="does">Does a change; macros have errors of their own for one that is refused.</param>
    internal DrawingText WordsBy(Action<Action> does) => new(Diagram.Drawing.Home.Workbook, () => Now.Element.Element(DataModel.Dgm + "t"), () => Made(Now.Element),
        change => does(() => Diagram.Change(diagram => diagram.Word(Now, change))), () => Shape?.Elements().FirstOrDefault(e => e.Name.LocalName == "style")?.Element(Dml.A + "fontRef"))
    {
        UsualSize = SizeOf(Now), Arranged = true, Drawn = () => Diagram.Held.Paragraphs(Now) is [{ Parent: { } drawn }, ..] ? drawn.Element(Dml.A + "bodyPr") : null,
    };

    /// <summary>The shape that shows the words; null where none does.</summary>
    XElement? Shape => Diagram.Held.Shapes(Now) is [var shape, ..] ? shape : null;

    /// <summary>Where the letters lie on the sheet, and how many the shape shows before them, the ends of paragraphs among them; null where no shape shows them.</summary>
    internal (DrawnLetters Letters, int Before)? Letters => Shape is not { } shape ? null
        : (Diagram.Letters(shape), Diagram.Held.Shown(shape).TakeWhile(p => p != Now.Element).Sum(p => Diagram.Of(Diagram.Held.Points.Find((string)p.Attribute("modelId")!)!).Words.Length + 1));

    static XElement Made(XElement point)
    {
        if (point.Element(DataModel.Dgm + "t") is { } there)
            return there;
        var made = new XElement(DataModel.Dgm + "t", new XElement(Dml.A + "bodyPr"), new XElement(Dml.A + "lstStyle"), new XElement(Dml.A + "p"));
        if (point.Element(DataModel.Dgm + "extLst") is { } last)
            last.AddBeforeSelf(made);
        else
            point.Add(made);
        return made;
    }

    /// <summary>How large the letters are that say nothing of it: as large as fits, and 18 points where no shape shows them (measured).</summary>
    double SizeOf(TreePoint point) => Diagram.Held.Paragraphs(point).SelectMany(p => p.Elements()).Select(e => e.Name.LocalName is "r" or "fld" ? e.Element(Dml.A + "rPr") : e.Name.LocalName == "endParaRPr" ? e : null)
        .Select(look => Dml.Number(look, "sz")).FirstOrDefault(size => size > 0) / 100 ?? 18;

    /// <summary>Puts a new point below it, behind those there, as Excel's Add Bullet does: also where the layout has no shapes for such points.</summary>
    public SmartArtPoint AddBelow(string text = "") => Diagram.Added(diagram => diagram.AddBelow(Now), text);

    /// <summary>Puts a new shape beside it, above or below it; by default as Excel's Add Shape does.</summary>
    /// <exception cref="InvalidOperationException">The layout takes none there.</exception>
    public SmartArtPoint Add(string text = "", PointPosition position = PointPosition.Default, bool assistant = false) => Diagram.Added(diagram => diagram.Add(Now, position, assistant), text);

    /// <summary>Takes the point away; those below it move up to where it was.</summary>
    public void Delete() => Diagram.Change(diagram => diagram.Delete(Now));

    /// <summary>Raises the point by a level; false where it is at the top.</summary>
    public bool Promote() => Diagram.Change(diagram => diagram.Promote(Now));

    /// <summary>Lowers the point by a level, below the one before it; false where there is none.</summary>
    public bool Demote() => Diagram.Change(diagram => diagram.Demote(Now));

    /// <summary>Changes places with the point before it, or with the one behind it; false where there is none.</summary>
    public bool Move(bool up) => Diagram.Change(diagram => diagram.Move(Now, up));

    /// <summary>Makes the point's shape a tenth larger, or as much smaller; false where no shape shows it.</summary>
    public bool Scale(bool larger) => Diagram.Change(diagram => diagram.Scale(Now, larger, Diagram.Drawing.Width, Diagram.Drawing.Height));

    public override string ToString() => Text;
}

public sealed partial class SheetDrawing
{
    internal DiagramParts? Diagram => Kept == null && IsSmartArt ? DiagramParts.Read(Home.Workbook, part, Shape) : null;

    /// <summary>The SmartArt diagram an object is; null for others.</summary>
    public SmartArtDiagram? SmartArt => Diagram != null ? new SmartArtDiagram(this) : null;
}

public sealed partial class Worksheet
{
    /// <summary>
    /// Puts a SmartArt diagram on the sheet, at a place and in a size given in points. It begins with as many points without
    /// words as in Excel; <see cref="SmartArtDiagram.Outline"/> puts others in their place.
    /// </summary>
    /// <param name="layout">The layout by the short name Office's of the same meaning has (<see cref="Library.LayoutNames"/>), or by an id: process1, cycle2, orgChart1 and so on.</param>
    public SmartArtDiagram AddSmartArt(string layout, double left, double top, double width = 360, double height = 216) =>
        AddSmartArt(Library.Layout(layout) ?? throw new ArgumentException($"There is no SmartArt layout '{layout}'.", nameof(layout)), left, top, width, height);

    /// <summary>The same with a layout that may be one no list has.</summary>
    internal SmartArtDiagram AddSmartArt(Library.Definition layout, double left, double top, double width, double height)
    {
        var box = Points(left, top, width, height);
        if (Canvas != null)
            throw new InvalidOperationException("A chart takes shapes, lines, pictures and groups of them, no other objects.");
        Drawable();
        var diagram = Pptx.SmartArt.Diagram.New(layout, Library.Colors("accent1_2")!, Library.Style("simple1")!, Workbook.Culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase) ? "de-DE" : "en-US");
        return AddObject(box, null, ObjectNames.Diagram(Workbook.Culture), (part, id, name) => DiagramParts.Make(this, part, diagram, id, name, width, height)).SmartArt!;
    }
}
