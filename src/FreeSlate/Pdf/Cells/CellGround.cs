using FreeSlate.Pdf;
using FreeSlate.Xlsx.Painting;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate
{
    public sealed partial class PdfDocument
    {
        /// <summary>8.7.3. What a pattern that shows a picture again and again looks like: one of those that sheets have for their cells, or else the color that it has from afar.</summary>
        internal CellGround? Tiled(FlowMark own,CancellationToken token)
        {
            if (own.Mark is not ContentTrace.PathMark { Fills.Pattern: { Stream:not null } pattern }) return null;
            using var part = file.Part();
            if (file.Dictionary(pattern.Get("Resources")) is not { } resources || file.Dictionary(resources.Get("XObject")) is not { Count:1 } objects ||
                file.Dictionary(objects.Values.First()) is not { } image || file.Resolve(image.Get("Subtype")) as string != "Image") return null;
            try
            {
                var (wide,high,rgba) = Reader(Page(own.Item.Page),token).Colored(image,resources,0xff000000);
                double r = 0, g = 0, b = 0;
                var counts = new Dictionary<uint,int>();
                var dots = new uint[wide*high];
                for (int i = 0; i < dots.Length; i++)
                {
                    // On white paper.
                    double alpha = rgba[4*i+3]/255d;
                    double Dot(int at) => rgba[4*i+at]*alpha+255*(1-alpha);
                    (r,g,b) = (r+Dot(0),g+Dot(1),b+Dot(2));
                    dots[i] = (uint)Math.Round(Dot(0)) << 16 | (uint)Math.Round(Dot(1)) << 8 | (uint)Math.Round(Dot(2));
                    if (counts.Count < 3) counts[dots[i]] = counts.GetValueOrDefault(dots[i])+1;
                }
                if (dots.Length == 0) return null;
                var from = new CellGround((uint)Math.Round(r/dots.Length) << 16 | (uint)Math.Round(g/dots.Length) << 8 | (uint)Math.Round(b/dots.Length));
                if (wide != 8 || high != 8 || counts.Count != 2) return from;
                uint[] colors = [.. counts.Keys];
                foreach (uint ink in colors.OrderBy(c => counts[c]))
                {
                    var rows = new int[8];
                    for (int i = 0; i < 64; i++)
                        if (dots[i] == ink) rows[i/8] |= 0x80 >> i%8;
                    foreach (var kind in Enum.GetValues<FillPattern>())
                        if (kind > FillPattern.Solid && Alike(SheetPainter.Printed(kind),rows)) return new(ink == colors[0] ? colors[1] : colors[0]) { Pattern = kind, Ink = ink };
                }
                return from;
            }
            catch (Exception e) when (e is InvalidDataException or NotSupportedException) { return null; }

            // Wherever the pattern begins.
            static bool Alike(byte[] pattern,int[] rows)
            {
                for (int down = 0; down < 8; down++)
                    for (int across = 0; across < 8; across++)
                    {
                        int row = 0;
                        for (; row < 8 && ((pattern[(row+down)%8] << across | pattern[(row+down)%8] >> (8-across)) & 255) == rows[row]; row++) ;
                        if (row == 8) return true;
                    }
                return false;
            }
        }
    }
}

namespace FreeSlate.Pdf
{
    /// <summary>What fills a cell: a color, a pattern in another color upon it, or colors that go over into each other.</summary>
    sealed record CellGround(uint Color)
    {
        internal FillPattern Pattern { get; init; }
        internal uint Ink { get; init; }
        internal IReadOnlyList<(double At,uint Color)>? Stops { get; init; }
        /// <summary>The direction from the first color to the last one, clockwise from left to right.</summary>
        internal double Degree { get; init; }

        internal CellFill Fill => Pattern != FillPattern.None ? CellFill.Patterned(Pattern,StyleColor.FromRgb(Ink),StyleColor.FromRgb(Color)) :
            Stops != null ? CellFill.Linear(Degree,[.. Stops.Select(s => new GradientStop(s.At,StyleColor.FromRgb(s.Color)))]) : CellFill.Solid(StyleColor.FromRgb(Color));
    }

    sealed partial class FlowDocument
    {
        // Cells can be filled with patterns and gradients as well. What nothing else is drawn upon is no drawing.
        void Hatched(FlowSheet sheet)
        {
            var found = new Dictionary<FlowMark,CellGround>();
            foreach (var mark in sheet.Shapes)
            {
                if (mark.Used || mark.Box.R-mark.Box.X < 3 || mark.Box.T-mark.Box.Y < 3) continue;
                Dict? pattern = null;
                if (mark.Mark is ContentTrace.PathMark { Fill:true, Stroke:false, Figures:1, FillAlpha:>.99, Fills.Pattern: { } own } path && FlowSketch.Pieces(path) is { Count:>3 and <7 } pieces && Straight(pieces)) pattern = own;
                // 8.7.4.2. Or its colors fill all that a clip path leaves.
                else if (mark.Mark is not ContentTrace.ShadingMark { Pattern:null, Look.Exact:true }) continue;
                token.ThrowIfCancellationRequested();
                if (pattern?.Stream != null)
                {
                    if (Document.Tiled(mark,token) is { } tiled) found[mark] = tiled;
                }
                else if (Document.Gradient(mark,token) is { } gradient)
                {
                    var stops = gradient.Stops.ConvertAll(s => (Math.Clamp(s.At,0,1),s.Color));
                    double degree = (Math.Atan2(gradient.To.Y-gradient.From.Y,gradient.To.X-gradient.From.X)*180/Math.PI+360)%360;
                    found[mark] = gradient.Round || stops.Count < 2 ? new(gradient.At(.5)) : new(gradient.At(.5)) { Stops = stops, Degree = Math.Round(degree) };
                }
            }
            foreach (var mark in found.Keys.ToArray())
                if (sheet.Shapes.Exists(m => !m.Used && !found.ContainsKey(m) && Inside(m.Box,mark.Box))) found.Remove(mark);
            if (found.Count == 0) return;
            sheet.Shapes.RemoveAll(found.ContainsKey);
            foreach (var (mark,ground) in found) sheet.Surfaces.Add(new([mark],mark.Box,ground.Color) { Ground = ground });

            static bool Straight(List<Metafiles.PathData.Piece> pieces)
            {
                (double X,double Y)? last = null;
                foreach (var piece in pieces)
                {
                    if (piece.Kind == 'C') return false;
                    if (piece.Kind == 'Z') continue;
                    if (last is var (x,y) && Math.Abs(piece.First.X-x) > .05 && Math.Abs(piece.First.Y-y) > .05) return false;
                    last = piece.First;
                }
                return true;
            }
        }
    }
}
