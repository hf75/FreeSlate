using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Html;
using FreeSlate.Rendering;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Xlsx.Painting;

/// <summary>
/// Where the letters of a shape lie on its sheet, in points, as macros ask for them (TextRange2.BoundLeft and its like, vbaexcel3/31-textplaces): each line from its top with all the room
/// its spacing takes, the space between paragraphs with the one that asks for it, and the end of a paragraph or of a line as wide as a blank.
/// </summary>
sealed class DrawnLetters
{
    /// <summary>A line of the text: the characters it holds, counted in the whole text, with the ends of paragraphs among them, and where each reaches from and to.</summary>
    /// <param name="Place">From the line's own points to the sheet's.</param>
    public sealed record Line(IReadOnlyList<(int Index, double From, double To)> Letters, double Top, double Bottom, Matrix Place)
    {
        public int Start => Letters.Min(l => l.Index);

        /// <summary>Behind the last character.</summary>
        public int End => Letters.Max(l => l.Index) + 1;
    }

    static readonly XNamespace A = Dml.A;

    readonly (double Left, double Top, double Width, double Height) box;
    readonly double turn;

    public IReadOnlyList<Line> Lines { get; }

    public DrawnLetters(SheetDrawing drawing)
        : this(drawing.Sheet, new XElement(drawing.Markup), (drawing.Left, drawing.Top, drawing.Width, drawing.Height), drawing.Rotation + (drawing.Flipped.Down ? 180 : 0))
    {
    }

    /// <param name="sheet">The sheet.</param>
    /// <param name="shape">The shape (xdr:sp), which is changed by it.</param>
    /// <param name="box">Where it lies.</param>
    /// <param name="turn">By how many degrees it is turned about its middle.</param>
    public DrawnLetters(Worksheet sheet, XElement shape, (double Left, double Top, double Width, double Height) box, double turn)
    {
        (this.box, this.turn) = (box, turn);
        Lines = Lay(sheet, shape);
    }

    List<Line> Lay(Worksheet sheet, XElement shape)
    {
        // A shape that is not seen has its text all the same.
        foreach (var said in shape.Descendants().Where(e => e.Name.LocalName == "cNvPr").ToList())
            said.SetAttributeValue("hidden", null);
        if (shape.Descendants(A + "p").FirstOrDefault()?.Parent is not { } body)
            return [];
        var (ids, paragraphs) = (new Dictionary<XElement, int>(ReferenceEqualityComparer.Instance), new List<(XElement Element, int[] Places)>());
        var at = 0;
        foreach (var paragraph in body.Elements(A + "p").ToList())
        {
            // The ends of lines and of the paragraph are drawn as blanks, which hang over where the text ends.
            var places = new List<int>();
            XElement? before = null;
            foreach (var piece in paragraph.Elements().Where(e => e.Name.LocalName is "r" or "br" or "fld").ToList())
            {
                switch (piece.Name.LocalName)
                {
                    case "br":
                        // A break is as high as the letters before it, whatever its own size.
                        piece.AddBeforeSelf(Blank((before ?? piece).Element(A + "rPr")));
                        places.AddRange([at, at++]);
                        break;
                    case "fld":
                        places.Add(at);
                        at += piece.Element(A + "t")?.Value.Length ?? 0;
                        break;
                    default:
                        places.AddRange(Enumerable.Range(at, piece.Element(A + "t")?.Value.Length ?? 0));
                        at += piece.Element(A + "t")?.Value.Length ?? 0;
                        break;
                }
                before = piece;
            }
            var (last, end) = (paragraph.Elements().LastOrDefault(e => e.Name.LocalName is "r" or "br" or "fld"), paragraph.Element(A + "endParaRPr"));
            var blank = Blank(last?.Element(A + "rPr") ?? end);
            if (end != null)
                end.AddBeforeSelf(blank);
            else
                paragraph.Add(blank);
            places.AddRange([at, at++]);
            ids[paragraph] = paragraphs.Count;
            paragraphs.Add((paragraph, [.. places]));
        }
        var drawn = SheetDrawings.Of(sheet, sheet.DrawingPart ?? "").Placed(shape, ids, box.Left, box.Top, box.Width, box.Height).OrderBy(l => l.Line.Block).ToList();
        var made = new List<Line>();
        var top = drawn.Count > 0 ? drawn[0].Line.Top : 0;
        // Lines that stand one before the other, from the left to the right in text that runs down, are as they are.
        var turned = drawn.Count > 1 && drawn[1].Line.Top < drawn[0].Line.Top;
        for (var i = 0; i < drawn.Count; i++)
        {
            var (place, line) = drawn[i];
            var (paragraph, places) = paragraphs[line.Block];
            if (turned)
                top = line.Top;
            var bottom = i == drawn.Count - 1 ? line.SingleBottom : line.Bottom;
            // What a paragraph keeps free behind it is its own, what the next one keeps before it is that one's.
            if (!turned && i < drawn.Count - 1 && drawn[i + 1].Line is var next && next.Block != line.Block && next.Top > line.Bottom + 0.01)
                bottom += Math.Min(next.Top - line.Bottom, Behind(paragraph, line.Bottom - line.Top));
            var letters = line.Offsets.Select((offset, k) => (Index: offset < places.Length ? places[offset] : places[^1], line.Starts[k], line.Ends[k])).GroupBy(l => l.Index)
                .Select(g => (g.Key, From: g.First().Item2, To: g.Select(l => l.Item3).Aggregate((a, b) => Math.Abs(b - g.First().Item2) > Math.Abs(a - g.First().Item2) ? b : a))).ToList();
            if (letters.Count > 0)
                made.Add(new Line(letters, top, bottom, place));
            top = bottom;
        }
        return made;
    }

    static XElement Blank(XElement? look) => new(A + "r", look == null ? null : new XElement(A + "rPr", look.Attributes(), look.Elements()), new XElement(A + "t", " "));

    /// <summary>The room a paragraph asks for behind itself.</summary>
    static double Behind(XElement paragraph, double height)
    {
        var said = paragraph.Element(A + "pPr")?.Element(A + "spcAft");
        return said?.Element(A + "spcPts") is { } points ? Dml.Number(points, "val", 0) / 100 : Dml.Number(said?.Element(A + "spcPct"), "val", 0) / 100000 * height;
    }

    /// <summary>How the shape is turned about its middle, upside down where it is turned over: the way in which <see cref="Turned"/> gives its rectangle.</summary>
    Matrix Turn
    {
        get
        {
            var (x, y) = (box.Left + box.Width / 2, box.Top + box.Height / 2);
            return Matrix.Translate(x, y).Then(Matrix.Rotate(turn)).Then(Matrix.Translate(-x, -y));
        }
    }

    /// <summary>The corners of the pieces some characters have in each line they reach over.</summary>
    IEnumerable<(double X, double Y)[]> Pieces(int start, int end)
    {
        foreach (var line in Lines)
        {
            var held = line.Letters.Where(l => l.Index >= start && l.Index < end).ToList();
            if (held.Count == 0)
                continue;
            var (from, to) = (held.Min(l => Math.Min(l.From, l.To)), held.Max(l => Math.Max(l.From, l.To)));
            yield return [line.Place.Map((from, line.Top)), line.Place.Map((to, line.Top)), line.Place.Map((to, line.Bottom)), line.Place.Map((from, line.Bottom))];
        }
    }

    /// <summary>The upright rectangle some characters lie in; null for none.</summary>
    /// <param name="end">Behind the last of them.</param>
    public (double Left, double Top, double Width, double Height)? Around(int start, int end) => Around(Pieces(start, end));

    static (double Left, double Top, double Width, double Height)? Around(IEnumerable<(double X, double Y)[]> pieces)
    {
        var corners = pieces.SelectMany(p => p).ToList();
        if (corners.Count == 0)
            return null;
        var (left, top) = (corners.Min(c => c.X), corners.Min(c => c.Y));
        return (left, top, corners.Max(c => c.X) - left, corners.Max(c => c.Y) - top);
    }

    /// <summary>The corners of the rectangle, turned as the shape is, that some characters lie in, from its top left clockwise; null for none.</summary>
    public (double X, double Y)[]? Turned(int start, int end)
    {
        var turn = Turn;
        var back = turn.Invert();
        if (Around(Pieces(start, end).Select(p => p.Select(back.Map).ToArray())) is not var (left, top, width, height))
            return null;
        return [turn.Map((left, top)), turn.Map((left + width, top)), turn.Map((left + width, top + height)), turn.Map((left, top + height))];
    }
}
