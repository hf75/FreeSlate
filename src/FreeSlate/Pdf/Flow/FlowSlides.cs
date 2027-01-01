namespace FreeSlate.Pdf;

sealed partial class FlowDocument
{
    /// <summary>Whether everything keeps its place, as on the slides of a presentation: texts stand in boxes, and nothing goes on on the next page.</summary>
    internal readonly bool Fixed;

    // Whether the pages are slides: they have the shape of a screen, or the program that has made them says so.
    static bool Presented(PdfDocument document,List<FlowSheet> sheets)
    {
        if (sheets.Count == 0 || sheets.Exists(s => s.Width <= s.Height)) return false;
        string maker = document.Creator+" "+document.Producer;
        if (new[] { "PowerPoint","Impress","Keynote","Google Slides","Beamer" }.Any(n => maker.Contains(n,StringComparison.OrdinalIgnoreCase))) return true;
        return sheets.TrueForAll(s => s.Width >= 400 && new[] { 4/3d,16/9d,16/10d }.Any(r => Math.Abs(s.Width/s.Height-r) < .003));
    }

    // Each thing gets a place of its own on the page. Texts below each other are one box, so that they can still be edited together.
    void Lay(FlowSheet sheet,List<Thing> things,List<FlowFigure> figures)
    {
        var own = things.Select(t => t.Item).OfType<FlowFigure>().ToList();
        // Several lines can be one drawing, like two sides of a frame.
        foreach (var mark in things.Select(t => t.Item).OfType<FlowLine>().Select(l => l.Rule.Mark).Distinct()) own.Add(Figure(sheet,[mark,.. mark.Rest],FlowPlace.Front));
        own.Sort(static (a,b) => First(a).CompareTo(First(b)));
        figures.AddRange(Left(sheet,Marks(sheet)));
        var texts = things.FindAll(t => t.Item is not (FlowFigure or FlowLine));
        foreach (var block in Blocks(texts,own))
        {
            var (x,y,r,t) = block.Select(b => b.Text is { } text ? text.Box : b.Box).Aggregate(ContentTrace.Union);
            // Letters of another font can be a little wider.
            if (block[0].Item is not FlowTable)
            {
                double spare = Math.Min(.6*block.Max(b => b.Size)+.01*(r-x),Math.Min(x,sheet.Width-r));
                foreach (var other in texts)
                    if (!block.Contains(other) && other.Box.Y < t && other.Box.T > y) spare = Math.Min(spare,Math.Max(other.Box.X >= r ? other.Box.X-r : double.MaxValue,other.Box.R <= x ? x-other.Box.R : double.MaxValue)-1);
                if (spare > 0) (x,r) = (x-spare,r+spare);
            }
            var table = new FlowTable(sheet,[x,r],[y,t]) { Ruled = true, Box = (x,y,r,t), LastSheet = sheet };
            table.Cells.Add(new(0,0,0,0) { Room = new(x,y,r,t) });
            table.Cells[0].Things.AddRange(block);
            Settle(table);
            // Its lines end where they did, also if the letters of another program are not exactly as wide.
            double more = .5+.004*(r-x);
            if (!block.TrueForAll(b => b.Text?.Source.Alignment == PdfTextAlignment.Right)) table.PadRight = Math.Max(0,table.PadRight-more);
            if (block.Exists(b => b.Text?.Source.Alignment is PdfTextAlignment.Right or PdfTextAlignment.Center)) table.PadLeft = Math.Max(0,table.PadLeft-more);
            own.Add(new(sheet) { LastSheet = sheet, Box = table.Box, Body = table });
        }
        Raise(figures,own);
        foreach (var figure in own) (figure.Place,figure.Fixed) = (FlowPlace.Front,true);
        figures.AddRange(own);
        things.Clear();
    }

    static int First(FlowFigure figure) => figure.Marks.Count == 0 ? int.MaxValue : figure.Marks.Min(m => m.Mark.Look?.Order ?? 0);

    // The texts stand in front of the drawings. What was painted on the colors of a table, like the lines of a chart above its data, stands in front of it, and so does what was painted on that.
    static void Raise(List<FlowFigure> behind,List<FlowFigure> figures)
    {
        var tables = figures.Where(f => f.Body != null).SelectMany(f => f.Body!.Cells[0].Items).OfType<FlowTable>().Where(t => t.Order >= 0).ToArray();
        if (tables.Length == 0) return;
        var texts = figures.Where(f => f.Body != null).SelectMany(f => Texts(f.Body!)).Select(p => p.First.Box).ToArray();
        var raised = new List<FlowFigure>();
        foreach (var figure in behind.Concat(figures).OrderBy(First))
            if (figure.Body == null && figure.Marks.Count != 0 && (Array.Exists(tables,t => First(figure) > t.Order && PathFigure.Meet(figure.Box,t.Box)) || raised.Exists(r => PathFigure.Meet(r.Box,figure.Box))) &&
                (figure.Marks.TrueForAll(m => m.Mark is ContentTrace.PathMark { Fill:false }) || !Array.Exists(texts,t => PathFigure.Meet(t,figure.Box)))) raised.Add(figure);
        behind.RemoveAll(raised.Contains);
        figures.RemoveAll(raised.Contains);
        figures.AddRange(raised);

        static IEnumerable<FlowPassage> Texts(FlowTable table) => table.Cells.SelectMany(c => c.Items).SelectMany(i => i is FlowPassage passage ? [passage] : i is FlowTable inner ? Texts(inner) : []);
    }

    // The texts that share a box: below each other without much room between them, and nothing else beside them.
    static List<List<Thing>> Blocks(List<Thing> texts,List<FlowFigure> figures)
    {
        var blocks = new List<List<Thing>>();
        foreach (var thing in texts.OrderBy(t => t.Box.X))
        {
            // A number or a bullet and what stands behind it.
            var beside = thing.Text is not { Flat:true } text ? null :
                blocks.Find(b => b is [{ Text: { Rows:1, Text.Length:<5 } label }] && Level(label,text) && thing.Box.X-label.Box.R is > 0 and var gap && gap < 4*thing.Size);
            if (beside != null) beside.Add(thing);
            else blocks.Add([thing]);
        }
        blocks.Sort(static (a,b) => a.Min(t => t.Box.Y).CompareTo(b.Min(t => t.Box.Y)));
        for (int i = 0; i < blocks.Count; i++)
            for (int k = i+1; k < blocks.Count; k++)
            {
                if (blocks[i].Concat(blocks[k]).Any(t => t.Text is not { Flat:true })) continue;
                var ((x,y,r,t),(left,top,right,bottom)) = (Box(blocks[i]),Box(blocks[k]));
                double size = Math.Max(blocks[i].Max(b => b.Size),blocks[k].Max(b => b.Size)), gap = top-t;
                if (gap > 1.4*size) break;
                if (gap < -.3*size || Math.Min(r,right) <= Math.Max(x,left) || blocks[i][0].Text!.Backwards != blocks[k][0].Text!.Backwards) continue;
                if (Math.Abs(x-left) > 4*size && Math.Abs(x+r-left-right) > 4 && Math.Abs(r-right) > 2) continue;
                var both = (X:Math.Min(x,left),Y:Math.Min(y,top),R:Math.Max(r,right),T:Math.Max(t,bottom));
                if (blocks.Where((b,n) => n != i && n != k).Any(b => PathFigure.Meet(Box(b),both)) || figures.Exists(f => PathFigure.Meet(f.Box,(x,t+1,r,top-1)))) continue;
                blocks[i].AddRange(blocks[k]);
                blocks.RemoveAt(k);
                k = i;
            }
        return blocks;

        static (double X,double Y,double R,double T) Box(List<Thing> block) => block.Select(b => b.Box).Aggregate(ContentTrace.Union);
    }
}
