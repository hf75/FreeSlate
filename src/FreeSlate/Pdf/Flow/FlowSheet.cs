using FreeSlate.Html;
using FreeSlate.Metafiles;
using FreeSlate.Pdf;
using Letter = FreeSlate.Pdf.PageReading.Letter;
using Line = FreeSlate.Pdf.PageReading.Line;

namespace FreeSlate
{
    public sealed partial class PdfDocument
    {
        /// <summary>What a page shows, for writing it again by other means.</summary>
        /// <param name="comments">Whether comments come along, and marks on its text.</param>
        /// <param name="cells">Whether it is read for the cells of a sheet.</param>
        /// <param name="controls">Whether fields that somebody can fill out stand in the text as such.</param>
        internal FlowSheet ReadForFlow(int number,FlowFonts letters,bool comments,CancellationToken token,bool cells = false,bool controls = false)
        {
            using var part = file.Part();
            var page = Page(number);
            string label = PageLabel(number);
            var (fields,drawn) = OwnLooks(number,page,comments,token);
            var reader = ContentReader(page,token,paths:true);
            reader.TracePage();
            IReadOnlyList<FlowControl> boxes = [];
            if (controls) boxes = TraceControls(reader,page,number,fields,token);
            else reader.TraceLooks([.. fields.Select(f => (f.Place,f.Look))]);
            var sheet = Sheet(reader,Links(number),comments ? ReadComments(number) : [],boxes);
            // What a comment draws and says belongs together, and not to the lines of the page.
            foreach (var look in drawn)
            {
                var own = ContentReader(page,token,paths:true);
                own.TraceLooks((look.Place,look.Look));
                sheet.Laid.Add(Sheet(own,[],[],[]));
            }
            return sheet;

            FlowSheet Sheet(Interpreter reader,IReadOnlyList<PdfLink> links,IReadOnlyList<PdfComment> remarks,IReadOnlyList<FlowControl> boxes)
            {
                var reading = ReadLines(reader,page,token,cells:cells);
                var formulas = FlowFormulas.Find(reading,reader.Trace!.Runs.Where(r => !PageSight.Apart(r)).SelectMany(r => r.Marks).OfType<ContentTrace.PathMark>().Where(m => !m.Hidden && !m.Unpainted && m.Look?.Blank != true),page.Width,page.Height,token);
                if (boxes.Count != 0) formulas = FlowField.Insets(reading,reader.Trace!,boxes,formulas);
                if (formulas.Count != 0) reading = ReadLines(reader,page,token,insets:formulas,cells:cells);
                var result = new FlowSheet(this,number,page.Width,page.Height,label,reading) { Trace = reader.Trace!,Tiles = reader.Trace!.Repeated };
                result.Read(ReadItems(number,page,reader,reading,token).Entries,links,remarks,letters,Paginated,token);
                return result;
            }
        }
    }
}

namespace FreeSlate.Pdf
{
    /// <summary>How a part of a text looks, in the terms of programs that set text themselves.</summary>
    /// <param name="Size">In points. Small raised and lowered letters have the size of the others around them.</param>
    sealed record FlowLook(string Font,double Size,uint Color,bool Bold,bool Italic)
    {
        internal bool Below { get; init; }
        internal bool Through { get; init; }
        /// <summary>1 for small raised letters, -1 for lowered ones.</summary>
        internal int Script { get; init; }
        internal uint? Ground { get; init; }
        /// <summary>How much further apart its letters are than the font wants it, in points, and how wide they are, in percent.</summary>
        internal double Spacing { get; init; }
        internal int Wide { get; init; } = 100;
        internal PdfTarget? Target { get; init; }
    }

    /// <summary>A part of a paragraph with the same look. A tab stands for itself.</summary>
    readonly record struct FlowRun(int Start,int End,FlowLook Look);

    /// <summary>Something on a page that is no text, together with the program that draws it.</summary>
    /// <param name="tiles">The patterns of its page that repeat themselves.</param>
    sealed class FlowMark(ContentTrace.Run run,ContentTrace.Mark mark,PdfPageItem item,(double X,double Y,double R,double T) box,IReadOnlySet<Dict> tiles)
    {
        internal readonly ContentTrace.Run Run = run;
        internal readonly ContentTrace.Mark Mark = mark;
        internal readonly PdfPageItem Item = item;
        internal readonly (double X,double Y,double R,double T) Box = box;
        internal readonly IReadOnlySet<Dict> Tiles = tiles;
        /// <summary>Whether it has become a part of something else, for example the border of a table.</summary>
        internal bool Used
        {
            get => used;
            set
            {
                used = value;
                foreach (var mark in Rest) mark.used = value;
            }
        }

        bool used;
        /// <summary>The other pieces of a line that is drawn in several ones.</summary>
        internal FlowMark[] Rest = [];
        /// <summary>The text that it shows, if the page gives one for it.</summary>
        internal string? Says;
        internal List<PageReading.Paragraph>? Words;
    }

    /// <summary>A line straight across the page or down it.</summary>
    /// <param name="At">Where its middle lies.</param>
    sealed record FlowRule(FlowMark Mark,bool Across,double At,double From,double To,double Width,uint Color,FlowStroke Stroke)
    {
        internal (double X,double Y,double R,double T) Box => Across ? (From,At-Width/2,To,At+Width/2) : (At-Width/2,From,At+Width/2,To);
        /// <summary>Whether it has become the side of a cell.</summary>
        internal bool Used { get; set; }
    }

    enum FlowStroke { Solid, Dashed, Dotted }

    /// <summary>A box in one color. Programs often draw one in several strips.</summary>
    sealed record FlowSurface(IReadOnlyList<FlowMark> Marks,(double X,double Y,double R,double T) Box,uint Color)
    {
        internal bool Used
        {
            get => Marks.All(m => m.Used);
            set
            {
                foreach (var mark in Marks) mark.Used = value;
            }
        }
        /// <summary>What it is filled with, if that is not only the color.</summary>
        internal CellGround? Ground { get; init; }
        /// <summary>When it is drawn. What comes later lies above it.</summary>
        internal int Order => Marks[0].Mark.Look!.Order;
    }

    /// <summary>A page of which another document is to be made: its texts, lines, surfaces, pictures and drawings, still where they stand.</summary>
    sealed class FlowSheet(PdfDocument document,int number,double width,double height,string label,PageReading reading)
    {
        internal readonly PdfDocument Document = document;
        internal readonly int Number = number;
        internal readonly double Width = width, Height = height;
        internal readonly PageReading Reading = reading;
        internal readonly List<FlowText> Texts = [];
        internal readonly List<FlowRule> Rules = [];
        internal readonly List<FlowSurface> Surfaces = [];
        internal readonly List<FlowMark> Pictures = [], Shapes = [];
        /// <summary>The programs of the page and what they draw, followed by the looks of its fields.</summary>
        internal ContentTrace Trace { get; init; } = null!;
        /// <summary>The patterns that repeat themselves. What others show is there as a mark of its own.</summary>
        internal IReadOnlySet<Dict> Tiles { get; init; } = new HashSet<Dict>();
        /// <summary>The same page for finding headers and footers.</summary>
        internal readonly ComparedSheet Known = new(document,number,width,height,label);

        readonly List<((double X,double Y,double R,double T) Box,PdfTarget Target)> links = [];

        /// <summary>The comments on it, without those that answer others.</summary>
        internal readonly List<FlowRemark> Remarks = [];

        /// <summary>What comments draw and say by themselves, each of them as if it were alone on the page.</summary>
        internal readonly List<FlowSheet> Laid = [];

        internal void Read(IReadOnlyList<PageItems.Entry> entries,IReadOnlyList<PdfLink> links,IReadOnlyList<PdfComment> comments,FlowFonts letters,Func<PageReading.Paragraph,bool> paginated,CancellationToken token)
        {
            var roots = new Dictionary<int,FlowRemark>();
            foreach (var comment in comments)
            {
                // Programs hide answers, as they show them beside the comment.
                if (comment.Hidden && comment.ReplyTo == null || comment is PdfRedactionMark) continue;
                // 12.5.6.2. An answer to an answer belongs to the same comment.
                var root = comment;
                for (int i = 0; i < 100 && root?.ReplyTo is int asked; i++) root = comments.FirstOrDefault(c => c.Index == asked);
                if (root == null || root == comment) roots[comment.Index] = new(comment);
                else if (roots.TryGetValue(root.Index,out var there)) there.Answers.Add(comment);
            }
            Remarks.AddRange(roots.Values);
            foreach (var link in links)
                if (link.Target != null)
                    foreach (var area in link.Areas) this.links.Add((Box(area.Bounds),link.Target));
            var marks = new Dictionary<ContentTrace.Mark,FlowMark>(ReferenceEqualityComparer.Instance);
            var underlines = Reading.Underlining();
            var formulas = Reading.Letters.Where(l => l.Inset != null).SelectMany(l => l.Inset!.Marks).ToHashSet();
            var thin = new List<FlowMark>();
            foreach (var (item,_,run,mark) in entries)
            {
                if (mark == null || item.Hidden != PdfHiddenData.None) continue;
                // The area of an item has room for the points of sharp corners, which few have.
                var seen = Box(item.Visible);
                if (mark is ContentTrace.PathMark { Stroke:true } && ContentTrace.Covered(mark).Aggregate(ContentTrace.Nothing,(b,p) => ContentTrace.Around(b,p.X,p.Y)) is var near && near.R >= near.X) seen = ContentTrace.Common(seen,near);
                var own = new FlowMark(run!,mark,item,seen,Tiles);
                if (own.Box.R <= own.Box.X && own.Box.T <= own.Box.Y) continue;
                marks[mark] = own;
                switch (mark)
                {
                    case ContentTrace.ImageMark: Pictures.Add(own); break;
                    case ContentTrace.PathMark path when underlines.Contains(path) || formulas.Contains(path): own.Used = true; break;
                    case ContentTrace.PathMark path when Boxes(path) is { } boxes:
                        foreach (var box in boxes) Surfaces.Add(new([own],box,Mixed(path.Fills?.Color ?? 0,path.FillAlpha)));
                        if (path.Stroke) Shapes.Add(own);
                        else if (boxes.Count == 0) thin.Add(own);
                        break;
                    default: Shapes.Add(own); break;
                }
            }
            var spoken = Unseen([.. entries.Where(e => e.Paragraph != null && e.Item.Hidden == PdfHiddenData.RecognizedText).Select(e => e.Paragraph!)],token);
            Unite();
            foreach (var rule in Reading.Drawings)
                if (marks.TryGetValue(rule.Mark,out var own) && !own.Used && Ruled(rule,own) is { } line)
                {
                    Rules.Add(line);
                    if (rule.Pieces is { } pieces) own.Rest = [.. own.Rest.Concat(pieces.Select(p => marks.GetValueOrDefault(p.Mark)).OfType<FlowMark>()).Where(m => m != own && !m.Used && m.Rest.Length == 0).Distinct()];
                }
            // A path of nothing but such lines is no drawing.
            var lines = Rules.SelectMany(r => r.Mark.Rest.Prepend(r.Mark)).ToHashSet();
            Shapes.AddRange(thin.Where(m => !m.Used && !lines.Contains(m)));
            Shapes.RemoveAll(s => lines.Contains(s) && s.Mark is ContentTrace.PathMark path && Straight(path));
            // Where lines meet there often is a little box of its own.
            if (Rules.Count != 0)
            {
                var places = new PlaceIndex<FlowRule>(Width,Height);
                foreach (var rule in Rules) places.Add(rule.Box,rule);
                Shapes.RemoveAll(s => s.Mark is ContentTrace.PathMark { Fill:true, Stroke:false } && s.Box is var (x,y,r,t) && r-x < 3 && t-y < 3 && places.Near((x-.6,y-.6,r+.6,t+.6)).Any(p => PathFigure.Meet((x-.6,y-.6,r+.6,t+.6),p.Box)));
            }
            foreach (var (item,paragraph,_,_) in entries)
                if (paragraph != null && (item.Hidden == PdfHiddenData.None || item.Hidden == PdfHiddenData.RecognizedText && !spoken.Contains(paragraph)))
                {
                    var known = new ComparedBlock(Known,(PdfTextItem)item,paginated(paragraph),true);
                    Known.Blocks.Add(known);
                    Texts.Add(new(this,paragraph,known,letters));
                }
        }

        readonly List<((double X,double Y,double R,double T) Box,uint Color)> tints = [];

        /// <summary>The color that a letter has in the picture which shows it.</summary>
        internal uint Tint(Letter letter)
        {
            if (tints.Count != 0 && (letter.Mark.Look?.Blank == true || (letter.Mark.Mode & 3) == 3))
            {
                var (x,y) = letter.Line.At((letter.From+letter.To)/2,letter.Line.Level+.25*letter.Size);
                for (int i = tints.Count-1; i >= 0; i--)
                    if (tints[i].Box is var (left,top,right,bottom) && x >= left && x <= right && y >= top && y <= bottom) return tints[i].Color;
            }
            return letter.Style.Color;
        }

        // 9.3.6. Text that nobody sees stands over a picture of it: that of a whole scanned page, or that of letters with effects which a program could not
        // write as text. It takes the place of the picture if it is a text that somebody would want to change. The others are what the picture says.
        HashSet<PageReading.Paragraph> Unseen(PageReading.Paragraph[] unseen,CancellationToken token)
        {
            var spoken = new HashSet<PageReading.Paragraph>(ReferenceEqualityComparer.Instance);
            if (unseen.Length == 0) return spoken;
            var marks = new PlaceIndex<FlowMark>(Width,Height);
            foreach (var mark in Pictures.Concat(Shapes)) marks.Add(mark.Box,mark);
            var covered = new Dictionary<FlowMark,double>(ReferenceEqualityComparer.Instance);
            foreach (var line in unseen.SelectMany(p => p.Lines))
            {
                token.ThrowIfCancellationRequested();
                var area = line.Box;
                area = (area.X-.5*line.Size,area.Y-.2*line.Size,area.R+.5*line.Size,area.T+.2*line.Size);
                foreach (var mark in marks.Near(area))
                {
                    // Letters are no larger than their line, while the picture of a light around them can be.
                    if (mark.Mark is not ContentTrace.ImageMark && ContentTrace.Common(area,mark.Box) != mark.Box) continue;
                    var (x,y,r,t) = ContentTrace.Common(area,mark.Box);
                    double own = (mark.Box.R-mark.Box.X)*(mark.Box.T-mark.Box.Y);
                    if (r > x && t > y && own > 0) covered[mark] = covered.GetValueOrDefault(mark)+(r-x)*(t-y)/own;
                }
            }
            bool Turned(PageReading.Paragraph paragraph) => paragraph.Lines[0].X < .9998;
            var turned = unseen.Where(Turned).ToArray();
            var rest = new List<PageReading.Paragraph>();
            (FlowMark Mark,Letter Last)? told = null;
            foreach (var paragraph in unseen)
            {
                var box = paragraph.Lines.Select(l => l.Box).Aggregate(ContentTrace.Union);
                double size = paragraph.Lines[0].Size;
                box = (box.X-size,box.Y-size,box.R+size,box.T+size);
                var own = marks.Near(box).Where(m => covered.GetValueOrDefault(m) > .5).ToArray();
                // Letters along a curve are drawn one by one.
                if (own.Length == 0) rest.Add(paragraph);
                else if (Turned(paragraph) || paragraph.Lines.Sum(l => l.Letters.Count) < 4 && Array.Exists(turned,p => ContentTrace.Common(p.Lines[0].Box,box) is var (x,y,r,t) && r > x && t > y))
                {
                    spoken.Add(paragraph);
                    Tell(own,paragraph);
                }
                else
                    foreach (var mark in own.Where(m => !m.Used && Array.Exists(unseen,p => p == paragraph || p.Lines.Exists(l => ContentTrace.Common(l.Box,m.Box) is var (x,y,r,t) && r > x && t > y))))
                    {
                        if (Document.Shade(mark,token) is { } color) tints.Add((mark.Box,color));
                        mark.Used = true;
                    }
            }
            // A scan is larger than the text on it. It can consist of several pictures.
            var scans = new HashSet<FlowMark>(ReferenceEqualityComparer.Instance);
            foreach (var line in rest.SelectMany(p => p.Lines)) scans.UnionWith(marks.Near(line.Box).Where(m => m.Mark is ContentTrace.ImageMark && !m.Used && Inside(line,m.Box)));
            if (scans.Sum(m => Share(m.Box)) > .3)
                foreach (var mark in scans) mark.Used = true;
            else
                foreach (var paragraph in rest)
                {
                    spoken.Add(paragraph);
                    Tell(scans.Where(m => Inside(paragraph.Lines[0],m.Box)),paragraph);
                }
            Pictures.RemoveAll(p => p.Used);
            Shapes.RemoveAll(p => p.Used);
            return spoken;

            static bool Inside(Line line,(double X,double Y,double R,double T) box)
            {
                var (x,y) = line.At((line.From+line.To)/2,line.Level+.25*line.Size);
                return x > box.X && x < box.R && y > box.Y && y < box.T;
            }

            void Tell(IEnumerable<FlowMark> marks,PageReading.Paragraph paragraph)
            {
                var mark = marks.LastOrDefault();
                if (mark == null) return;
                string own = string.Join(' ',paragraph.Lines.Select(l => string.Concat(l.Letters.Select(c => c.Text)).Trim()));
                if (paragraph.Lines[0].Letters.Find(l => !l.Blank) is not { } first || paragraph.Lines[^1].Letters.FindLast(l => !l.Blank) is not { } last) return;
                // The letters of a word along a curve follow each other.
                if (told is { } before && before.Last is var from && Math.Sqrt(Math.Pow(from.X+from.DirX*from.Advance-first.X,2)+Math.Pow(from.Y+from.DirY*from.Advance-first.Y,2)) < .22*first.Size) (mark,own) = (before.Mark,before.Mark.Says+own);
                else if (mark.Says != null) own = mark.Says+" "+own;
                mark.Says = own;
                (mark.Words ??= []).Add(paragraph);
                told = (mark,last);
            }
        }

        // The strips of a surface: one below the other, for example line by line, or beside each other.
        void Unite()
        {
            Surfaces.Sort(static (a,b) => a.Box.Y != b.Box.Y ? a.Box.Y.CompareTo(b.Box.Y) : a.Box.X.CompareTo(b.Box.X));
            foreach (bool down in new[] { false,true })
                for (int i = 0; i < Surfaces.Count; i++)
                    for (int k = i+1; k < Surfaces.Count; k++)
                    {
                        var ((x,y,r,t),(left,top,right,bottom)) = (Surfaces[i].Box,Surfaces[k].Box);
                        if (top > t+.8) break;
                        if (Surfaces[i].Color != Surfaces[k].Color || !(down ? Math.Abs(x-left) < .3 && Math.Abs(r-right) < .3 && top > t-.8 && top > y : Math.Abs(y-top) < .3 && Math.Abs(t-bottom) < .3 && Math.Abs(left-r) < .8)) continue;
                        Surfaces[i] = new([.. Surfaces[i].Marks,.. Surfaces[k].Marks],(x,y,Math.Max(r,right),Math.Max(t,bottom)),Surfaces[i].Color);
                        Surfaces.RemoveAt(k);
                        k = i;
                    }
        }

        static (double X,double Y,double R,double T) Box(PdfViewBox box) => (box.Left,box.Top,box.Left+box.Width,box.Top+box.Height);

        double Share((double X,double Y,double R,double T) box) => (box.R-box.X)*(box.T-box.Y)/(Width*Height);

        /// <summary>The color that something half transparent has on white paper.</summary>
        static uint Mixed(uint color,double alpha)
        {
            uint result = 0;
            for (int shift = 16; shift >= 0; shift -= 8) result = result << 8 | (uint)Math.Round((color >> shift & 255)*alpha+255*(1-alpha));
            return Plain(result);
        }

        /// <summary>Black that is meant for a printing press is a dark gray on the screen.</summary>
        internal static uint Plain(uint color)
        {
            uint r = color >> 16 & 255, g = color >> 8 & 255, b = color & 255, most = Math.Max(r,Math.Max(g,b)), least = Math.Min(r,Math.Min(g,b));
            return most <= 44 && most-least <= 10 ? 0 : most >= 254 && least >= 253 ? 0xffffff : color & 0xffffff;
        }

        /// <summary>The figures of a path: their corners, and whether anything of them is round.</summary>
        static List<(List<(double X,double Y)> Points,bool Curved)> Figures(ContentTrace.PathMark mark)
        {
            var result = new List<(List<(double X,double Y)>,bool)>();
            List<(double X,double Y)> points = [];
            bool curved = false;
            if (mark.Path is not { Length:<200_000 } path) return result;
            foreach (var piece in PathData.Read(path,mark.Ctm))
            {
                if (piece.Kind == 'M') Finish();
                if (piece.Kind != 'Z') points.Add(piece.Kind == 'C' ? piece.End : piece.First);
                curved |= piece.Kind == 'C';
            }
            Finish();
            return result;

            void Finish()
            {
                if (points.Count > 1) result.Add((points,curved));
                (points,curved) = ([],false);
            }
        }

        // The boxes of a path that has nothing else. Those as thin as a line are lines.
        List<(double X,double Y,double R,double T)>? Boxes(ContentTrace.PathMark mark)
        {
            if (!mark.Fill || mark.Fills?.Pattern != null || mark.FillAlpha == 0) return null;
            var result = new List<(double X,double Y,double R,double T)>();
            foreach (var (points,curved) in Figures(mark))
            {
                if (curved || points.Count is < 4 or > 6) return null;
                var box = ContentTrace.Nothing;
                foreach (var (x,y) in points) box = ContentTrace.Around(box,x,y);
                for (int i = 0; i < points.Count; i++)
                {
                    var (a,b) = (points[i],points[(i+1)%points.Count]);
                    if (Math.Abs(a.X-b.X) > .05 && Math.Abs(a.Y-b.Y) > .05) return null;
                    if (Math.Min(Math.Abs(a.X-box.X),Math.Abs(a.X-box.R)) > .1 || Math.Min(Math.Abs(a.Y-box.Y),Math.Abs(a.Y-box.T)) > .1) return null;
                }
                var seen = ContentTrace.Common(ContentTrace.Common(box,mark.Look!.Clip),(0,0,Width,Height));
                if (seen.R-seen.X >= 3 && seen.T-seen.Y >= 3) result.Add(seen);
                else if (box.R-box.X >= 3 && box.T-box.Y >= 3) continue;
                else if (Math.Max(box.R-box.X,box.T-box.Y) < 3) return null;
            }
            return result;
        }

        // Whether a path has only lines that go across or upright and are open, or boxes as thin as a line.
        static bool Straight(ContentTrace.PathMark mark) => Figures(mark) is { Count:not 0 } figures && figures.TrueForAll(f => !f.Curved && f.Points.Zip(f.Points.Skip(1)).All(p =>
            Math.Abs(p.First.X-p.Second.X) < .05 || Math.Abs(p.First.Y-p.Second.Y) < .05));

        static FlowRule? Ruled(PageReading.Rule rule,FlowMark own)
        {
            var mark = rule.Mark;
            // The side of a surface is no line.
            if (rule.Side && !mark.Stroke) return null;
            var (x,y,r,t) = ContentTrace.Common(rule.Box,mark.Look!.Clip);
            if (r < x || t < y) return null;
            bool across = r-x >= t-y;
            double thick = across ? t-y : r-x, length = across ? r-x : t-y;
            if (mark.Stroke) thick += mark.Width*Math.Sqrt(Math.Abs(mark.Ctm.A*mark.Ctm.D-mark.Ctm.B*mark.Ctm.C));
            if (length < 2 || thick > 6 || length < 1.5*thick) return null;
            var paint = mark.Stroke ? mark.Strokes : mark.Fills;
            if (paint?.Pattern != null) return null;
            var stroke = FlowStroke.Solid;
            // Pieces that touch each other are a line without gaps.
            if (rule.Pieces is { } pieces && pieces.Zip(pieces.Skip(1),(a,b) => across ? b.Box.X-a.Box.R : b.Box.Y-a.Box.T).Average() > .2) stroke = pieces.Average(p => across ? p.Box.R-p.Box.X : p.Box.T-p.Box.Y) < 1.8*Math.Max(thick,.5) ? FlowStroke.Dotted : FlowStroke.Dashed;
            else if (mark.Stroke && mark.Dash is { Length:>0 } dash && dash.Any(d => d > 0)) stroke = dash[0] <= 1.8*mark.Width ? FlowStroke.Dotted : FlowStroke.Dashed;
            return new(own,across,across ? (y+t)/2 : (x+r)/2,across ? x : y,across ? r : t,Math.Max(thick,.1),Mixed(paint?.Color ?? 0,mark.Stroke ? mark.StrokeAlpha : mark.FillAlpha),stroke);
        }

        /// <summary>Where a click on a picture or a drawing as a whole leads.</summary>
        internal PdfTarget? Target((double X,double Y,double R,double T) box)
        {
            for (int i = links.Count-1; i >= 0; i--)
                if (ContentTrace.Common(links[i].Box,box) is var (x,y,r,t) && r > x && t > y && (r-x)*(t-y) > .6*(box.R-box.X)*(box.T-box.Y)) return links[i].Target;
            return null;
        }

        /// <summary>Where a letter leads if somebody clicks on it.</summary>
        internal PdfTarget? Target(Letter letter)
        {
            if (links.Count == 0) return null;
            var line = letter.Line;
            var (x,y) = line.At((letter.From+letter.To)/2,line.Level+.3*line.Size);
            for (int i = links.Count-1; i >= 0; i--)
                if (links[i].Box is var b && x >= b.X && x <= b.R && y >= b.Y && y <= b.T) return links[i].Target;
            return null;
        }

        /// <summary>The surface that has been laid under some letters of a line as with a marker.</summary>
        internal FlowSurface? Marker(Line line,Letter letter)
        {
            foreach (var surface in Surfaces)
            {
                var (x,y,r,t) = surface.Box;
                double middle = (letter.From+letter.To)/2, high = t-y;
                if (middle < x || middle > r || -line.Level < y-.1*line.Size || -line.Level > t+.1*line.Size || high < .7*line.Size || high > 1.7*line.Size) continue;
                var inside = line.Letters.Where(l => !l.Blank && (l.From+l.To)/2 is var m && m > x && m < r).ToArray();
                // It is as wide as its letters, but one that is as wide as the line can be there for the whole paragraph.
                if (inside.Length == 0 || Math.Abs(inside.Min(l => l.From)-x) > 1.5 || Math.Abs(inside.Max(l => l.To)-r) > .4*line.Size) continue;
                return surface;
            }
            return null;
        }
    }
}
