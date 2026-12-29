using FreeSlate.Html;
using FreeSlate.Pdf;

namespace FreeSlate
{
    public sealed partial class PdfDocument
    {
        /// <summary>Advance cells for a UTF-16 range of Text(page), in displayed page points.
        /// Multiple Unicode scalars from one character code share a cell. An ActualText
        /// replacement selects all its underlying cells. Text without glyphs has no box.
        /// This measures the layout, not the clipped ink or the logical tag order.</summary>
        public IReadOnlyList<PdfViewBox> TextAreas(int page, int start, int length)
        {
            CheckExtraction();
            ArgumentOutOfRangeException.ThrowIfNegative(start);
            ArgumentOutOfRangeException.ThrowIfNegative(length);
            var p = Page(page);
            var cells = new TextRangeMap(p.Width,p.Height);
            var result = RenderPage(p,page,false,textAreas:cells);
            if (start > result.Text.Length) throw new ArgumentOutOfRangeException(nameof(start));
            if (length > result.Text.Length-start) throw new ArgumentOutOfRangeException(nameof(length));
            return cells.Select(start,length);
        }
    }
}

namespace FreeSlate.Pdf
{
    // Allocated only for callers requesting a physical selection. All indices use
    // the same UTF-16 offsets, separators, replacements and reversal as TextFlow.
    sealed class TextRangeMap(double width, double height)
    {
        // Besides the upright box, the letter itself: where the pen stands, the direction of the line, the distance to
        // the next letter, and how far the font reaches above and below the line.
        internal readonly record struct Cell(int Start, int End, PdfViewBox Box, (double X,double Y) At, double X, double Y,
            double Advance, double Above, double Below, double Size)
        {
            /// <summary>What shows it, if the page is traced.</summary>
            internal (ContentTrace.TextMark Text, int Index)? Source { get; init; }
        }
        readonly List<Cell> cells = [];
        /// <summary>Whether letters that lie beyond the page count as well.</summary>
        internal bool Every { get; init; }
        internal (ContentTrace.TextMark Text, int Index)? Source { get; set; }
        /// <summary>Letters that are drawn a second time at the same place, by the number of the first one.</summary>
        internal readonly List<(int Cell, ContentTrace.TextMark Text, int Index)> Twins = [];
        internal IReadOnlyList<Cell> Cells => cells;
        int remaining = 16_000_000;
        public int Count => cells.Count;

        public void Add(int end, PdfFont.Letter glyph, Matrix m, PdfFont font)
        {
            // Use the glyph origin, after text rise and vertical origin corrections.
            // A combining mark may have no advance but still paints at the origin.
            double advance = glyph.Width == 0 ? .25 : glyph.Width;
            double x0 = m.E-.2*m.C, y0 = m.F-.2*m.D;
            double dx = advance*m.A, dy = advance*m.B;
            double x = Math.Max(0,x0+Math.Min(0,dx)+Math.Min(0,m.C));
            double y = Math.Max(0,y0+Math.Min(0,dy)+Math.Min(0,m.D));
            double r = Math.Min(width,x0+Math.Max(0,dx)+Math.Max(0,m.C));
            double b = Math.Min(height,y0+Math.Max(0,dy)+Math.Max(0,m.D));
            if (!(r > x && b > y) && !Every) return;
            // In vertical writing the pen goes down the middle of the letters.
            double tx = font.Vertical ? -m.C : m.A, ty = font.Vertical ? -m.D : m.B, length = Math.Sqrt(tx*tx+ty*ty);
            if (length == 0) (tx,ty,length) = (1,0,1);
            double ux = font.Vertical ? m.A : m.C, uy = font.Vertical ? m.B : m.D;
            double size = (ux*ty-uy*tx)/length;
            var (above,below) = font.Vertical ? (glyph.Width-glyph.OriginX,-glyph.OriginX) : font.Reach;
            if (size < 0) (size,above,below) = (-size,-below,-above);
            cells.Add(new(end-glyph.Text.Length,end,new(x,y,r-x,b-y),font.Vertical ? m.Map((glyph.OriginX,glyph.OriginY)) : (m.E,m.F),
                tx/length,ty/length,(font.Vertical ? -glyph.AdvanceY : glyph.Width)*length,above*size,below*size,size) { Source = Source });
        }

        internal void Again()
        {
            if (Source is var (text, index) && cells.Count != 0) Twins.Add((cells.Count-1, text, index));
        }

        // The cells of each piece of marked content, of a page or a form.
        readonly Dictionary<(Dict? Stream,int Id),(int First,int End)> pieces = [];
        internal void Enclose(Dict? stream,int id,int first) => pieces[(stream,id)] = (first,Count);

        /// <summary>The upright box around the letters of a piece of marked content.</summary>
        internal PdfViewBox? Around(Dict? stream,int id)
        {
            if (!pieces.TryGetValue((stream,id),out var piece) || piece.End <= piece.First) return null;
            var (x,y,r,b) = (double.MaxValue,double.MaxValue,double.MinValue,double.MinValue);
            foreach (var cell in cells[piece.First..piece.End])
                (x,y,r,b) = (Math.Min(x,cell.Box.Left),Math.Min(y,cell.Box.Top),Math.Max(r,cell.Box.Left+cell.Box.Width),Math.Max(b,cell.Box.Top+cell.Box.Height));
            return new(x,y,r-x,b-y);
        }

        // The letters in the order of the text. Those that a replacement text stands for are one place in it.
        internal IEnumerable<Cell> Letters() => cells.OrderBy(c => c.Start);

        public void Replace(int first, int end, int length)
        {
            if ((remaining -= Count-first) < 0) throw new InvalidDataException("PDF text selection limit.");
            for (int i = first; i < Count; i++)
                cells[i] = cells[i] with { Start=end-length, End=end };
        }

        public void Reverse(int end, int length)
        {
            int start = end-length;
            for (int i = Count-1; i >= 0 && cells[i].Start >= start; i--)
            {
                if (--remaining < 0) throw new InvalidDataException("PDF text selection limit.");
                var c = cells[i];
                cells[i] = c with { Start=start+end-c.End, End=start+end-c.Start };
            }
        }

        public IReadOnlyList<PdfViewBox> Select(int start, int length)
        {
            if (length == 0) return [];
            var result = new List<PdfViewBox>();
            foreach (var c in cells)
                if (c.End > start && c.Start < start+length && c.End > c.Start)
                    result.Add(c.Box);
            return result.AsReadOnly();
        }
    }

    sealed partial class Interpreter
    {
        internal TextRangeMap? TextAreas { get; init; }
    }
}
