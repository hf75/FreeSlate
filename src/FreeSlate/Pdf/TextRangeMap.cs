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
        readonly record struct Cell(int Start, int End, PdfViewBox Box);
        readonly List<Cell> cells = [];
        int remaining = 16_000_000;
        public int Count => cells.Count;

        public void Add(int end, PdfFont.Letter glyph, Matrix m)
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
            if (r > x && b > y) cells.Add(new(end-glyph.Text.Length,end,new(x,y,r-x,b-y)));
        }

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
