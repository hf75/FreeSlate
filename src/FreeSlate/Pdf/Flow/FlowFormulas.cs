using System.Text;
using FreeSlate.Html;
using Inset = FreeSlate.Pdf.PageReading.Inset;
using Letter = FreeSlate.Pdf.PageReading.Letter;

namespace FreeSlate.Pdf;

/// <summary>Finds the formulas of a page that are more than letters beside each other: with fractions, roots and tall brackets, and with signs that have
/// something above and below them. A file only says where each of their letters and lines stands.</summary>
sealed partial class FlowFormulas
{
    sealed class Part((double X,double Y,double R,double T) box)
    {
        internal readonly HashSet<Letter> Letters = new(ReferenceEqualityComparer.Instance);
        internal readonly HashSet<ContentTrace.PathMark> Marks = new(ReferenceEqualityComparer.Instance);
        internal (double X,double Y,double R,double T) Box = box;
        /// <summary>The lines of its fractions, its tall brackets and signs as high as these. A formula stands on both sides of one of them.</summary>
        internal readonly List<(double X,double R,double At,double High)> Axes = [];
        /// <summary>Its roots, with their signs if these are letters.</summary>
        internal readonly List<Root> Roots = [];
        /// <summary>The height of the letters it belongs to.</summary>
        internal double Level;
        /// <summary>The size of its largest letters, brackets left aside.</summary>
        internal double Size => size > 0 ? size : other;
        double size, other;
        internal bool Gone;

        internal void Grow(double own,bool bracket) => (size,other) = bracket ? (size,Math.Max(other,own)) : (Math.Max(size,own),other);
        internal void Grow(Part part) => (size,other) = (Math.Max(size,part.size),Math.Max(other,part.other));
    }

    readonly record struct Root(Letter? Sign,(double X,double Y,double R,double T) Box);

    readonly PageReading reading;
    readonly CancellationToken token;
    readonly Dictionary<Letter,(double X,double Y,double R,double T)> inks = new(ReferenceEqualityComparer.Instance);
    readonly PlaceIndex<Letter> places;
    readonly List<PageReading.Rule> bars, uprights;
    readonly List<Part> parts = [];

    /// <param name="paths">The paths of the page that show.</param>
    internal static List<Inset> Find(PageReading reading,IEnumerable<ContentTrace.PathMark> paths,double width,double height,CancellationToken token)
    {
        var finder = new FlowFormulas(reading,width,height,token);
        finder.Fractions();
        finder.Brackets();
        finder.Signs();
        finder.Roots(paths);
        finder.Scripts();
        if (finder.parts.Count is 0 or > 2000) return [];
        finder.Unite();
        finder.Rows();
        return finder.Insets(width,height);
    }

    FlowFormulas(PageReading reading,double width,double height,CancellationToken token)
    {
        (this.reading,this.token,places) = (reading,token,new(width,height));
        foreach (var line in reading.Lines)
            if (line.X > .9998)
                foreach (var letter in line.Letters)
                    if (!letter.Blank && letter.Traced.Ink is { } ink) places.Add(inks[letter] = ContentTrace.Mapped(letter.Traced.Place,ink),letter);
        bars = [.. reading.Drawings.Where(r => !r.Side && r.Pieces == null && r.Box is var (x,y,to,t) && to-x is > 2.5 and < 500 && t-y < 2)];
        uprights = [.. reading.Drawings.Where(r => r.Box is var (x,y,to,t) && t-y > 3 && to-x < 3)];
    }

    // What a letter stands for. The font Symbol only has numbers.
    static char Sign(Letter letter) => letter.Text.Length == 1 ? FlowFonts.Meant(letter.Text[0]) : letter.Text is ['\ud835',_] ? 'x' : '\0';

    static (double X,double Y,double R,double T) Wider((double X,double Y,double R,double T) box,double by) => (box.X-by,box.Y-by,box.R+by,box.T+by);

    static bool Holds((double X,double Y,double R,double T) box,(double X,double Y,double R,double T) own) => (own.X+own.R)/2 is var x && (own.Y+own.T)/2 is var y && x > box.X && x < box.R && y > box.Y && y < box.T;

    Part Make((double X,double Y,double R,double T) box,IEnumerable<Letter> letters,params IEnumerable<ContentTrace.PathMark> marks)
    {
        var part = new Part(box);
        foreach (var letter in letters) Add(part,letter);
        part.Marks.UnionWith(marks);
        parts.Add(part);
        return part;
    }

    void Add(Part part,Letter letter)
    {
        if (!part.Letters.Add(letter)) return;
        part.Box = ContentTrace.Union(part.Box,inks[letter]);
        part.Grow(letter.Size,PageReading.Large(letter));
    }

    void Fractions()
    {
        foreach (var rule in bars)
        {
            token.ThrowIfCancellationRequested();
            var (x,y,r,t) = rule.Box;
            Letter[] above = [.. places.Near((x,y-16,r,y+.5)).Where(l => inks[l] is var i && i.T < y+.8 && y-i.T < .6*l.Size && Inside(i))];
            if (above.Length == 0) continue;
            Letter[] below = [.. places.Near((x,t-.5,r,t+16)).Where(l => inks[l] is var i && i.Y > t-.8 && i.Y-t < .65*l.Size && Inside(i))];
            if (below.Length == 0 || Cell(rule)) continue;
            (above,below) = (Whole(above,l => l.T < y+.8),Whole(below,l => l.Y > t-.8));
            double size = above.Concat(below).Max(l => l.Size), own = above.Max(l => l.Size);
            // An underline is nearer to its letters, and belongs to them alone.
            double away = above.Where(l => l.Size > .85*own && Sign(l) is not ('g' or 'j' or 'p' or 'q' or 'y' or ',' or ';' or '(' or ')')).Select(l => y-l.Y).DefaultIfEmpty(own).Max();
            if (away < .15*own || away < .24*own && Words(above) > 0 || !Fits(above) || !Fits(below) || Math.Max(Wide(above),Wide(below)) < .55*(r-x)-1) continue;
            // Words and numbers with a line between them can also be a signature or a sum. Then nothing stands beside it.
            if (Plain(above) && Plain(below) && above.Length+below.Length > 4 && !Beside()) continue;
            Make(rule.Box,above.Concat(below),rule.Mark).Axes.Add((x,r,(y+t)/2,0));

            bool Inside((double X,double Y,double R,double T) ink) => (ink.X+ink.R)/2 is var middle && middle > x-.5 && middle < r+.5;

            // With what touches these letters, such as their powers.
            Letter[] Whole(Letter[] letters,Func<(double X,double Y,double R,double T),bool> fits)
            {
                var all = letters.ToHashSet();
                for (bool more = true; more && all.Count < 300;)
                {
                    more = false;
                    foreach (var letter in all.ToArray())
                        foreach (var next in places.Near(Wider(inks[letter],.3*letter.Size)))
                            if (Inside(inks[next]) && fits(inks[next]) && Math.Max(inks[next].Y-inks[letter].T,inks[letter].Y-inks[next].T) < (next.Size < .85*letter.Size ? .15*letter.Size : 0)) more |= all.Add(next);
                }
                return [.. all];
            }

            double Wide(Letter[] letters) => letters.Max(l => inks[l].R)-letters.Min(l => inks[l].X);

            bool Beside()
            {
                double middle = (y+t)/2;
                foreach (var letter in places.Near((x-1.2*size,middle-size,r+1.2*size,middle+size)))
                    if (inks[letter] is var ink && (ink.R < x+.5 || ink.X > r-.5) && (PageReading.Large(letter) ? ink.Y < middle-.5*size && ink.T > middle+.5*size : Math.Abs(letter.Y-middle-.26*letter.Size) < .2*letter.Size)) return true;
                return false;
            }

            // It stands in the middle of its line and goes nowhere beyond it.
            bool Fits(Letter[] letters)
            {
                double most = letters.Max(l => l.Size);
                Letter[] own = [.. letters.OrderBy(l => inks[l].X)], main = [.. own.Where(l => l.Size > .85*most)];
                double from = inks[own[0]].X, to = own.Max(l => inks[l].R);
                if (Math.Abs(from+to-x-r)/2 > .02*(r-x)+.25*size+.5 || from < x-.35*size || to > r+.35*size || Words(letters) > 3) return false;
                double end = from;
                foreach (var letter in own)
                {
                    if (inks[letter].X-end > 1.5*size) return false;
                    end = Math.Max(end,inks[letter].R);
                }
                foreach (var letter in new[] { main[0],main[^1] })
                    foreach (var next in places.Near(Wider(inks[letter],.5*size)))
                        if (next.Size > .85*most && !PageReading.Large(next) && Math.Abs(next.Y-letter.Y) < .1*size && !Inside(inks[next]) &&
                            !bars.Exists(b => b != rule && b.Box is var (left,top,right,_) && Math.Abs(top-y) < 1.5 && (inks[next].X+inks[next].R)/2 is var middle && middle > left-.5 && middle < right+.5)) return false;
                return true;
            }
        }
    }

    // How many words are among these letters, one after the other.
    int Words(IEnumerable<Letter> letters)
    {
        int words = 0, run = 0;
        double end = double.MinValue;
        foreach (var letter in letters.OrderBy(l => inks[l].X))
        {
            if ((run = letter.Text is [var c] && char.IsLower(c) && inks[letter].X-end < .15*letter.Size ? run+1 : 0) == 3) words++;
            end = inks[letter].R;
        }
        return words;
    }

    // Whether letters could be those of any other text.
    static bool Plain(Letter[] letters) => letters.Max(l => l.Size) is var most && Array.TrueForAll(letters,l => l.Size > .85*most && !l.Style.Italic && l.Text is [var c] && (char.IsLetterOrDigit(c) && c < 0x370 || c is '.' or ',' or '-' or '\'' or ':' or '%' or '$' or '€' or '£' or '/' or '&'));

    // Whether a line is a part of a table: others go on where it ends, or meet it there.
    bool Cell(PageReading.Rule rule)
    {
        var (x,y,r,t) = rule.Box;
        return uprights.Exists(u => u.Box is var (left,top,right,bottom) && top < y+1 && bottom > y-1 && (Math.Abs((left+right)/2-x) < 1.5 || Math.Abs((left+right)/2-r) < 1.5)) ||
            bars.Exists(b => b != rule && b.Box is var (left,top,right,bottom) && Math.Abs(top+bottom-y-t) < 1.2 && (Math.Abs(left-r) < 1.5 || Math.Abs(right-x) < 1.5));
    }

    // Annex D.5, and the signs that Unicode has for it. Parts of which tall brackets are made.
    static bool Piece(char sign) => sign is >= '\u239b' and <= '\u23b3' or >= '\uf8e6' and <= '\uf8fe' and not '\uf8e8' or '\u2320' or '\u2321' or >= '\uf0e6' and <= '\uf0fe' and not '\uf0f0' and not '\uf0f1' and not '\uf0f2';

    // Which side of its content a bracket stands on: -1 before it, 1 behind it. 0 for others.
    static int Side(char sign) => sign switch
    {
        '(' or '[' or '{' or '\u2308' or '\u230a' or '\u27e8' or '\u2329' or (>= '\u239b' and <= '\u239d') or (>= '\u23a1' and <= '\u23a3') or (>= '\u23a7' and <= '\u23a9') or (>= '\uf8eb' and <= '\uf8f3') or (>= '\uf0e6' and <= '\uf0ee') => -1,
        ')' or ']' or '}' or '\u2309' or '\u230b' or '\u27e9' or '\u232a' or (>= '\u239e' and <= '\u23a0') or (>= '\u23a4' and <= '\u23a6') or (>= '\u23ab' and <= '\u23ad') or (>= '\uf8f6' and <= '\uf8fe') or (>= '\uf0f6' and <= '\uf0fe') => 1, _ => 0
    };

    void Brackets()
    {
        var tall = new List<(Letter[] Letters,(double X,double Y,double R,double T) Box,int Side)>();
        foreach (var letter in inks.Keys.Where(l => Piece(Sign(l))).OrderBy(l => inks[l].Y))
        {
            var ink = inks[letter];
            int side = Side(Sign(letter)), at = tall.FindIndex(b => Math.Abs(b.Letters[0].X-letter.X) < .1*letter.Size && b.Side*side >= 0 && ink.Y-b.Box.T < .45*letter.Size);
            if (at < 0) tall.Add(([letter],ink,side));
            else tall[at] = ([.. tall[at].Letters,letter],ContentTrace.Union(tall[at].Box,ink),side != 0 ? side : tall[at].Side);
        }
        tall.RemoveAll(b => b.Letters.Length < 2);
        foreach (var (letter,ink) in inks)
        {
            char sign = Sign(letter);
            int side = Side(sign);
            if ((side == 0 && sign is not ('|' or '\u2016' or '\u2223' or '\u2225')) || Piece(sign)) continue;
            // It is much higher than the letters beside it are large.
            double high = ink.T-ink.Y, beside = 0;
            if (high < 10) continue;
            foreach (var other in places.Near((ink.X-letter.Size,ink.Y,ink.R+letter.Size,ink.T)))
                if (other != letter && !PageReading.Large(other)) beside = Math.Max(beside,other.Size);
            if (high > 1.35*(beside > 0 ? beside : letter.Size)) tall.Add(([letter],ink,side));
        }
        tall.Sort(static (a,b) => a.Box.X.CompareTo(b.Box.X));
        var used = new HashSet<int>();
        for (int i = 0; i < tall.Count; i++)
        {
            token.ThrowIfCancellationRequested();
            var (letters,box,side) = tall[i];
            if (used.Contains(i)) continue;
            double size = letters[0].Size;
            // The next one on the other side that is as high.
            int mate = side > 0 ? -1 : tall.FindIndex(i+1,b => b.Side >= 0 && Math.Abs(b.Box.Y-box.Y) < .35*size && Math.Abs(b.Box.T-box.T) < .35*size && b.Box.X > box.R);
            var whole = box;
            if (mate > 0) (whole,_) = (ContentTrace.Union(box,tall[mate].Box),used.Add(mate));
            else if (side != 0)
                // Cases: what stands beside it goes as far as there is no wide gap.
                foreach (var other in places.Near(side < 0 ? (box.R,box.Y,box.R+400,box.T) : (box.X-400,box.Y,box.X,box.T)).Where(l => Holds((-1e6,box.Y,1e6,box.T),inks[l])).OrderBy(l => side < 0 ? inks[l].X : -inks[l].R))
                    if (inks[other] is var ink && (side < 0 ? ink.X-whole.R : whole.X-ink.R) < 4*other.Size) whole = ContentTrace.Union(whole,(ink.X,whole.Y,ink.R,whole.T));
                    else break;
            Make(whole,places.Near(whole).Where(l => Holds(Wider(whole,.1),inks[l])).Concat(letters).Concat(mate > 0 ? tall[mate].Letters : [])).Axes.Add((whole.X,whole.R,(box.Y+box.T)/2,box.T-box.Y));
        }
    }

    // The size of the letters on the same line as a sign that is larger.
    double Usual(Letter sign)
    {
        var ink = inks[sign];
        double middle = (ink.Y+ink.T)/2, high = ink.T-ink.Y, most = 0;
        foreach (var letter in places.Near((ink.X-2.5*high,middle-.6*high,ink.R+2.5*high,middle+.6*high)))
            if (letter != sign && !PageReading.Large(letter) && Math.Abs(letter.Y-middle-.26*letter.Size) < .3*letter.Size) most = Math.Max(most,letter.Size);
        return most > 0 ? most : .8*high;
    }

    // Sums and the like with something above or below them.
    void Signs()
    {
        foreach (var (letter,ink) in inks.ToArray())
        {
            if (!PageReading.Operator(Sign(letter))) continue;
            double high = ink.T-ink.Y, middle = (ink.X+ink.R)/2, usual = Usual(letter);
            // They are smaller than the other letters of the line.
            Letter[] around = [.. places.Near((ink.X-1.2*high,ink.Y-.5*high,ink.R+1.2*high,ink.T+.5*high)).Where(l => l != letter && inks[l].T-inks[l].Y < .75*high && l.Size < .9*usual && (inks[l].T < ink.Y+.1*high && ink.Y-Math.Max(inks[l].T,l.Y) < .4*l.Size || inks[l].Y > ink.T-.1*high && inks[l].Y-ink.T < .4*l.Size))];
            foreach (bool above in new[] { true,false })
            {
                Letter[] own = [.. around.Where(l => inks[l].Y < ink.Y == above).OrderBy(l => inks[l].X)];
                if (own.Length == 0) continue;
                // They stand in the middle above it, or below.
                if (Math.Abs(own[0].Line.Letters.Where(l => !l.Blank && inks.ContainsKey(l) && Math.Abs(l.Y-own[0].Y) < .2*l.Size && own.Contains(l)).Select(l => (inks[l].X+inks[l].R)/2).Average()-middle) > .5*high) continue;
                Make(ink,own.Append(letter)).Axes.Add((ink.X,ink.R,(ink.Y+ink.T)/2,high));
            }
        }
    }

    // A root with the line above its content. Some programs draw both as one path.
    void Roots(IEnumerable<ContentTrace.PathMark> paths)
    {
        foreach (var (letter,ink) in inks.ToArray())
            if (Sign(letter) == '\u221a')
                foreach (var bar in bars)
                    if (bar.Box is var (x,y,r,t) && Math.Abs(x-ink.R) < 2 && Math.Abs((y+t)/2-ink.Y) < .12*letter.Size+.6)
                    {
                        var box = ContentTrace.Union(ink,bar.Box);
                        Make(box,places.Near(box).Where(l => Holds(Wider(box,.3),inks[l])).Append(letter),bar.Mark).Roots.Add(new(letter,box));
                        break;
                    }
        foreach (var path in paths)
        {
            if (path.Path is not { Length: >5 and <2000 } said || !path.Stroke && !path.Fill) continue;
            var box = ContentTrace.Mapped(path.Ctm,path.Box);
            if (box.T-box.Y is < 5 or > 120 || box.R-box.X is < 6 or > 500) continue;
            var pieces = Metafiles.PathData.Read(said,path.Ctm);
            if (pieces.Count is < 4 or > 30 || pieces.Exists(p => p.Kind == 'C')) continue;
            // It goes along its upper edge to its end, and is slanted before that. A balloon with a word in it also has a lower edge.
            double top = 0, lower = 0;
            int slanted = 0;
            for (int i = 1; i < pieces.Count; i++)
            {
                if (pieces[i].Kind != 'L') continue;
                var (a,b) = (pieces[i-1].First,pieces[i].First);
                if (Math.Abs(a.Y-b.Y) < .05 && Math.Abs(a.Y-box.Y) < 1.5 && Math.Abs(Math.Max(a.X,b.X)-box.R) < 1) top = Math.Max(top,Math.Abs(a.X-b.X));
                else if (Math.Abs(a.Y-b.Y) > .3*(box.T-box.Y) && Math.Abs(a.X-b.X) > .3) slanted++;
                else if (Math.Abs(a.Y-b.Y) < .05 && a.Y-box.Y > .3*(box.T-box.Y)) lower += Math.Abs(a.X-b.X);
            }
            if (top < .4*(box.R-box.X) || slanted == 0 || lower > .3*(box.R-box.X)) continue;
            Letter[] inside = [.. places.Near(box).Where(l => Holds(box,inks[l]))];
            if (inside.Length != 0 && inside.Max(l => inks[l].R) > box.R-1.2*inside[0].Size) Make(box,inside,path).Roots.Add(new(null,box));
        }
    }

    // Letters above and below each other behind the same one, as a power of something that has an index.
    void Scripts()
    {
        foreach (var line in reading.Lines)
        {
            if (line.X < .9998 || line.Backwards || line.Letters.Exists(l => l.Text.Length > 0 && l.Text[0] is >= '\u0590' and < '\u0900' or >= '\ufb1d' and < '\uff00')) continue;
            // The brackets of a power can be as large as the letters below it.
            bool Small(Letter l) => l.Size < .85*line.Size || PageReading.Bracket(l) && Math.Abs(l.Y+line.Level) > .1*line.Size;
            Letter[] small = [.. line.Letters.Where(l => Small(l) && inks.ContainsKey(l))];
            if (small.Length is < 2 or > 60) continue;
            foreach (var up in small.Where(l => -l.Y > line.Level+.12*line.Size))
            {
                if (small.FirstOrDefault(l => -l.Y < line.Level-.04*line.Size && Math.Min(inks[l].R,inks[up].R)-Math.Max(inks[l].X,inks[up].X) > .3*Math.Min(inks[l].R-inks[l].X,inks[up].R-inks[up].X)) is not { } down) continue;
                double from = Math.Min(inks[up].X,inks[down].X);
                var all = new List<Letter> { up,down };
                if (line.Letters.LastOrDefault(l => inks.TryGetValue(l,out var i) && l.Size > .9*line.Size && Math.Abs(l.Y+line.Level) < .05*line.Size && i.X < from && from-i.R < .4*line.Size) is { } own) all.Add(own);
                Make(ContentTrace.Union(inks[up],inks[down]),all);
            }
            // A power or an index that has one itself.
            Letter[] sorted = [.. line.Letters.Where(inks.ContainsKey).OrderBy(l => inks[l].X)];
            for (int first = 0,last; first < sorted.Length; first = last)
            {
                last = first+1;
                if (!Small(sorted[first])) continue;
                while (last < sorted.Length && Small(sorted[last]) && inks[sorted[last]].X-inks[sorted[last-1]].R < .6*line.Size) last++;
                var run = sorted[first..last];
                double most = run.Max(l => PageReading.Bracket(l) ? 0 : l.Size);
                if (first == 0 || !run.Any(l => l.Size < .85*most && run.Any(o => o.Size >= .85*most && Math.Abs(o.Y-l.Y) > .04*most)) || Math.Abs(sorted[first-1].Y+line.Level) > .05*line.Size) continue;
                Make(inks[run[0]],run.Append(sorted[first-1]));
            }
        }
    }

    // What touches each other is one formula, and so is what lies within it.
    void Unite()
    {
        for (bool more = true; more;)
        {
            token.ThrowIfCancellationRequested();
            more = false;
            parts.RemoveAll(p => p.Gone);
            parts.Sort(static (a,b) => a.Box.X.CompareTo(b.Box.X));
            for (int i = 0; i < parts.Count; i++)
                for (int k = i+1; k < parts.Count && !parts[i].Gone; k++)
                {
                    var (one,other) = (parts[i],parts[k]);
                    double near = .12*Math.Max(one.Size,other.Size);
                    if (other.Box.X > one.Box.R+near) break;
                    if (other.Gone || Math.Min(one.Box.T,other.Box.T)-Math.Max(one.Box.Y,other.Box.Y) < .05*Math.Min(one.Size,other.Size)) continue;
                    Join(one,other);
                    more = true;
                }
            foreach (var part in parts)
            {
                if (part.Gone) continue;
                double size = part.Size;
                foreach (var letter in places.Near(Wider(part.Box,.3*size)).ToArray())
                {
                    if (part.Letters.Contains(letter)) continue;
                    var ink = inks[letter];
                    bool small = letter.Size < .85*size && Math.Min(ink.T,part.Box.T)-Math.Max(ink.Y,part.Box.Y) > .3*(ink.T-ink.Y) && Math.Max(ink.X-part.Box.R,part.Box.X-ink.R) < .15*size;
                    if (!small && !Holds(Wider(part.Box,.05*size),ink)) continue;
                    Add(part,letter);
                    more = true;
                }
                // Also a line above a letter, which stands for a mean or a vector.
                foreach (var bar in bars)
                    if (bar.Box.X > part.Box.X-1 && bar.Box.R < part.Box.R+1 && (Holds(Wider(part.Box,.1),bar.Box) || bar.Box.R-bar.Box.X < 4*size && part.Letters.Any(l => inks[l] is var i && i.Y-bar.Box.T is > 0 and var away && away < .35*size && i.X < bar.Box.R && i.R > bar.Box.X)) &&
                        part.Marks.Add(bar.Mark)) part.Box = ContentTrace.Union(part.Box,bar.Box);
            }
        }
    }

    static void Join(Part one,Part other)
    {
        one.Axes.AddRange(other.Axes);
        one.Roots.AddRange(other.Roots);
        one.Letters.UnionWith(other.Letters);
        one.Marks.UnionWith(other.Marks);
        one.Grow(other);
        (one.Box,other.Gone) = (ContentTrace.Union(one.Box,other.Box),true);
    }

    // The rest of a formula beside such a part: variables, numbers and signs, but no words.
    void Rows()
    {
        foreach (var part in parts) Settle(part);
        parts.Sort(static (a,b) => a.Box.X.CompareTo(b.Box.X));
        foreach (var part in parts)
        {
            if (part.Gone) continue;
            double level = part.Level;
            foreach (int way in new[] { 1,-1 })
                for (int i = 0; i < 400; i++)
                {
                    token.ThrowIfCancellationRequested();
                    double size = part.Size, edge = way > 0 ? part.Box.R : part.Box.X, near = 1.7*size;
                    double Away((double X,double Y,double R,double T) box) => way > 0 ? box.X-edge : edge-box.R;
                    Letter? next = null;
                    double least = near;
                    foreach (var letter in places.Near(way > 0 ? (edge-.2*size,level-size,edge+near,level+.3*size) : (edge-near,level-size,edge+.2*size,level+.3*size)))
                        if (!part.Letters.Contains(letter) && Away(inks[letter]) is var away && away > -.2*size && away < least && Math.Abs(letter.Y-level) < .6*size) (next,least) = (letter,away);
                    if (next == null) break;
                    if (parts.Find(p => p != part && !p.Gone && p.Letters.Contains(next)) is { } beside)
                    {
                        if (Math.Abs(beside.Level-level) > .15*size) break;
                        Join(part,beside);
                        continue;
                    }
                    if (Word(next) is not { } word) break;
                    foreach (var letter in word) Add(part,letter);
                }
            // The end of a sentence does not belong to it, and neither does a bracket that has more in it.
            while (part.Letters.Count > 2)
            {
                var (first,last) = (part.Letters.MinBy(l => inks[l].X)!,part.Letters.MaxBy(l => inks[l].R)!);
                int open = part.Letters.Count(l => Sign(l) == '(')-part.Letters.Count(l => Sign(l) == ')');
                if (Math.Abs(last.Y-level) < .1*part.Size && (last.Text is "." or "," or ";" or ":" || Sign(last) == ')' && open < 0)) part.Letters.Remove(last);
                else if (Math.Abs(first.Y-level) < .1*part.Size && Sign(first) == '(' && open > 0) part.Letters.Remove(first);
                else break;
                var box = ContentTrace.Nothing;
                foreach (var letter in part.Letters) box = ContentTrace.Union(box,inks[letter]);
                foreach (var bar in bars.Where(b => part.Marks.Contains(b.Mark))) box = ContentTrace.Union(box,bar.Box);
                part.Box = box;
            }
        }
        Unite();
        parts.RemoveAll(p => p.Gone);
    }

    static readonly HashSet<string> functions = ["sin","cos","tan","cot","sec","csc","sinh","cosh","tanh","arcsin","arccos","arctan","log","ln","lg","ld","exp","lim","max","min","sup","inf","mod","div","det","dim","gcd","lcm","ggT","kgV","sgn","sign","abs","arg","rank"];

    // The letters without a gap around one of them, unless they are a word of the text around the formula.
    List<Letter>? Word(Letter letter)
    {
        var line = letter.Line.Letters;
        int at = line.IndexOf(letter), from = at, to = at;
        while (from > 0 && !line[from-1].Blank && !reading.Apart(line[from-1],line[from])) from--;
        while (to+1 < line.Count && !line[to+1].Blank && !reading.Apart(line[to],line[to+1])) to++;
        var word = line.GetRange(from,to-from+1);
        word.RemoveAll(l => !inks.ContainsKey(l));
        var said = new StringBuilder();
        for (int i = 0; i <= word.Count; i++)
        {
            if (i < word.Count && word[i] is { Text: [var c] } one && char.IsLetter(c) && c < 0x370 && !one.Style.Italic && one.Size > .85*letter.Line.Size)
            {
                said.Append(c);
                continue;
            }
            if (said.Length > 0 && said.ToString() is var own && (own.Length > 1 || char.IsLower(own[0]) && word.Count == 1) && !functions.Contains(own)) return null;
            said.Clear();
        }
        // A number at the edge that tells which formula it is.
        string all = string.Concat(word.Select(l => l.Text));
        return all.Length > 2 && all[0] == '(' && all[^1] == ')' && all.Any(char.IsDigit) && all.All(c => char.IsAsciiLetterOrDigit(c) || c is '(' or ')' or '.' or '-' or '\u2013') && !word.Exists(l => l.Style.Italic) ? null : word;
    }

    // On which line it stands. The middle of a fraction, a tall bracket or a sum is as far above it as that of a minus sign.
    void Settle(Part part)
    {
        double size = part.Size > 0 ? part.Size : 10, high = part.Box.T-part.Box.Y;
        foreach (var letter in part.Letters)
            if (PageReading.Operator(Sign(letter)) && Usual(letter) is var usual && usual > size && usual < 2*size) size = usual;
        if (part.Axes.Count == 0)
        {
            part.Level = part.Letters.Where(l => l.Size > .85*size && !PageReading.Large(l)).GroupBy(l => Math.Round(l.Y*4)).MaxBy(g => g.Count())?.First().Y ?? part.Letters.Max(l => l.Y);
            return;
        }
        // What is as high as the whole formula says it best, then the longest line of a fraction.
        var axes = part.Axes.OrderByDescending(a => a.High > .75*high ? a.High*1000 : a.High == 0 ? a.R-a.X : 0).ToArray();
        part.Level = axes[0].At+.26*size;
        foreach (var (from,to,middle,_) in axes)
        {
            // The letters beside it know the height, and those in it that have nothing above or below them.
            double least = .35;
            foreach (var letter in places.Near((part.Box.X-2.5*size,middle-1.5*size,part.Box.R+2.5*size,middle+1.5*size)))
            {
                if (letter.Size < .8*size || PageReading.Large(letter)) continue;
                var ink = inks[letter];
                bool within = part.Letters.Contains(letter) && ink.R > from && ink.X < to;
                if (within && part.Letters.Any(l => l != letter && l.Size > .8*size && !PageReading.Large(l) && Math.Abs(l.Y-letter.Y) > .8*size && Math.Abs(l.X-letter.X) < size)) continue;
                double off = Math.Abs(letter.Y-middle-.26*letter.Size)/letter.Size+(within ? .1 : 0);
                if (off < least) (part.Level,least) = (letter.Y,off);
            }
            if (least < .35) return;
        }
        // The number that stands beside it at the edge of the text.
        foreach (var letter in places.Near((part.Box.R,axes[0].At-size,part.Box.R+600,axes[0].At+size)))
            if (letter.Text == "(" && Math.Abs(letter.Y-axes[0].At-.26*letter.Size) < .5*letter.Size && Word(letter) == null) part.Level = letter.Y;
    }

    List<Inset> Insets(double width,double height)
    {
        var result = new List<Inset>();
        var paths = bars.Select(b => (b.Mark,b.Box)).ToLookup(b => b.Mark,b => b.Box);
        foreach (var part in parts.OrderBy(p => p.Letters.Min(l => l.Start)))
        {
            if (part.Letters.Count < 2 || part.Letters.Count > 1000 || part.Box.T-part.Box.Y > .5*height || part.Box.R-part.Box.X > width) continue;
            // Letters that are pictures or little programs cannot be drawn again as a path.
            if (part.Letters.Any(l => l.Traced.Shape == null)) continue;
            result.Add(new([.. part.Letters.OrderBy(l => l.Start)],[.. part.Marks],part.Box,part.Level,part.Size) { Text = Say(part.Letters,[.. part.Marks.SelectMany(m => paths[m])],part.Roots), Tree = Tree(part,[.. part.Marks.SelectMany(m => paths[m])]) });
        }
        return result;
    }

    // What somebody would read aloud.
    string Say(IReadOnlyCollection<Letter> letters,List<(double X,double Y,double R,double T)> lines,List<Root> roots)
    {
        if (letters.Count == 0) return "";
        double most = letters.Max(l => PageReading.Large(l) ? 0 : l.Size);
        if (most == 0) most = letters.Max(l => l.Size);
        // The line of a root is none of a fraction.
        var bar = lines.Where(b => !roots.Exists(o => Math.Abs(b.Y-o.Box.Y) < 1 && b.X > o.Box.X-1 && b.R < o.Box.R+1) && letters.Any(l => Holds((b.X-1,-1e6,b.R+1,b.Y),inks[l])) && letters.Any(l => Holds((b.X-1,b.T,b.R+1,1e6),inks[l]))).OrderByDescending(b => b.R-b.X).Cast<(double X,double Y,double R,double T)?>().FirstOrDefault();
        // The highest bracket, unless it belongs to the upper or the lower part of the fraction.
        var tall = letters.Where(l => PageReading.Bracket(l) && Side(Sign(l)) != 0).GroupBy(l => (Math.Round(l.X/most*4),Side(Sign(l)),Piece(Sign(l)) ? 0 : l.Start))
            .Select(g => (g.Key.Item2,Letters:g.ToHashSet(),Box:g.Select(l => inks[l]).Aggregate(ContentTrace.Union))).Where(b => b.Box.T-b.Box.Y > 1.6*most && !(bar is { } own && b.Box.X > own.X-1 && b.Box.R < own.R+1)).OrderBy(b => b.Box.X).ToList();
        if (tall.FindIndex(b => b.Item1 < 0) is >= 0 and var at)
        {
            var open = tall[at];
            int depth = 0, end = at;
            do depth -= tall[end].Item1;
            while (depth > 0 && ++end < tall.Count);
            bool closed = end < tall.Count;
            double from = open.Box.X, to = closed ? tall[end].Box.R : double.MaxValue;
            double Middle(Letter l) => (inks[l].X+inks[l].R)/2;
            var left = Say([.. letters.Where(l => Middle(l) < from)],lines.FindAll(b => b.R < from+1),roots.FindAll(o => o.Box.R < from+1));
            var inside = Say([.. letters.Where(l => Middle(l) >= from && Middle(l) <= to && !open.Letters.Contains(l) && !(closed && tall[end].Letters.Contains(l)))],lines.FindAll(b => b.X > from-1 && b.R < to+1),
                roots.FindAll(o => o.Box.X > from-1 && o.Box.R < to+1));
            var right = Say([.. letters.Where(l => Middle(l) > to)],lines.FindAll(b => b.X > to-1),roots.FindAll(o => o.Box.X > to-1));
            return Joined(left,Shape(open.Letters)+inside+(closed ? Shape(tall[end].Letters) : ""),right);
        }
        // The widest root, unless it is a part of a fraction.
        if (roots.OrderByDescending(o => o.Box.R-o.Box.X).Cast<Root?>().FirstOrDefault() is { Box: var area } root && (bar is not { } wide || wide.Y > area.Y+1 && wide.T < area.T+1 && wide.X > area.X-1 && wide.R < area.R+1))
        {
            var rest = roots.FindAll(o => o != root);
            Letter[] inside = [.. letters.Where(l => l != root.Sign && Holds(Wider(area,.3),inks[l])).OrderBy(l => inks[l].X)], others = [.. letters.Except(inside).Where(l => l != root.Sign)];
            // Small letters at its beginning tell which root it is.
            Letter[] degree = [.. inside.TakeWhile(l => l.Size < .8*inside.Max(o => PageReading.Large(o) ? 0 : o.Size))];
            return Joined(Say([.. others.Where(l => inks[l].X < area.X+1)],lines.FindAll(b => b.R < area.X+1),rest.FindAll(o => o.Box.R < area.X+1)),
                (degree.Length != 0 ? "^"+Say(degree,[],[]) : "")+"\u221a("+Say(inside[degree.Length..],lines.FindAll(b => b.X > area.X-1 && b.R < area.R+1),rest.FindAll(o => o.Box.X > area.X-1 && o.Box.R < area.R+1))+")",
                Say([.. others.Where(l => inks[l].X >= area.X+1)],lines.FindAll(b => b.X > area.R-1),rest.FindAll(o => o.Box.X > area.R-1)));
        }
        if (bar is var (x,y,r,_))
        {
            var rest = lines.FindAll(b => b != bar);
            Letter[] Part(Func<(double X,double Y),bool> chosen) => [.. letters.Where(l => inks[l] is var i && chosen(((i.X+i.R)/2,(i.Y+i.T)/2)))];
            return Joined(Say(Part(p => p.X < x-1),rest,roots.FindAll(o => o.Box.R < x+1)),
                "("+Say(Part(p => p.X >= x-1 && p.X <= r+1 && p.Y < y),rest,Within(true))+")/("+Say(Part(p => p.X >= x-1 && p.X <= r+1 && p.Y >= y),rest,Within(false))+")",Say(Part(p => p.X > r+1),rest,roots.FindAll(o => o.Box.X > r-1)));
            List<Root> Within(bool above) => roots.FindAll(o => o.Box.X >= x-1 && o.Box.R <= r+1 && (o.Box.Y+o.Box.T)/2 < y == above);
        }
        // What stands above a sum and below it.
        if (letters.Where(l => PageReading.Operator(Sign(l))).MinBy(l => inks[l].X) is { } sum)
        {
            var own = inks[sum];
            double high = own.T-own.Y;
            Letter[] Beside(bool above) => [.. letters.Where(l => l != sum && inks[l] is var i && (above ? i.T < own.Y+.1*high : i.Y > own.T-.1*high) && i.R > own.X-1.2*high && i.X < own.R+1.2*high)];
            Letter[] over = Beside(true), under = Beside(false), left = [.. letters.Except(over).Except(under).Where(l => l != sum && inks[l].X < own.X)];
            return Joined(Say(left,[],[]),Sign(sum)+(under.Length != 0 ? "_("+Say(under,[],[])+")" : "")+(over.Length != 0 ? "^("+Say(over,[],[])+")" : ""),Say([.. letters.Except(over).Except(under).Except(left).Where(l => l != sum)],[],[]));
        }
        // What stands below a word, as with a limit.
        if (letters.Where(l => l.Size < .85*most && letters.Any(o => o.Size > .85*most && !PageReading.Large(o) && inks[o].T < inks[l].Y+.1*most && inks[l] is var i && (i.X+i.R)/2 > inks[o].X-.2*most && (i.X+i.R)/2 < inks[o].R+.2*most)).ToHashSet() is { Count:>0 } lower)
        {
            double edge = lower.Max(l => inks[l].R);
            Letter[] main = [.. letters.Where(l => !lower.Contains(l))], before = [.. main.Where(l => (inks[l].X+inks[l].R)/2 < edge)];
            if (before.Length != 0) return Joined(Say(before,[],[])+"_("+Say(lower,[],[])+")",Say([.. main.Except(before)],[],[]));
        }
        // Rows below each other.
        double[] levels = [.. letters.Where(l => l.Size > .85*most && !PageReading.Large(l)).Select(l => l.Y).Order()];
        var rows = new List<double>();
        foreach (double level in levels)
            if (rows.Count == 0 || level-rows[^1] > .8*most) rows.Add(level);
        if (rows.Count > 1) return string.Join("; ",letters.GroupBy(l => rows.MinBy(r => Math.Abs(r-l.Y))).OrderBy(g => g.Key).Select(g => Say([.. g],[],[])));
        double on = rows.Count != 0 ? rows[0] : letters.Max(l => l.Y), behind = double.MaxValue;
        var said = new StringBuilder();
        Letter[] row = [.. letters.OrderBy(l => inks[l].X)];
        for (int i = 0; i < row.Length; i++)
        {
            char sign = Sign(row[i]);
            if (inks[row[i]].X-behind > .2*most) said.Append(' ');
            behind = inks[row[i]].R;
            if (Way(row[i]) != 0)
            {
                // An index and a power, which can have some themselves.
                int first = i;
                while (i+1 < row.Length && Way(row[i+1]) != 0) behind = Math.Max(behind,inks[row[++i]].R);
                foreach (int way in new[] { -1,1 })
                    if (Say([.. row[first..(i+1)].Where(l => Way(l) == way)],[],[]) is { Length:>0 } small) said.Append(way > 0 ? '^' : '_').Append(small.EnumerateRunes().Count() > 1 ? "("+small+")" : small);
                continue;
            }
            said.Append(Piece(sign) || sign is '\0' or 'x' ? Piece(sign) ? Shape([row[i]]) : row[i].Text : sign.ToString());
        }
        return said.ToString();

        int Way(Letter letter) => letter.Size > .85*most || PageReading.Large(letter) && Math.Abs(letter.Y-on) < .1*most ? 0 : letter.Y < on-.12*most ? 1 : letter.Y > on+.04*most ? -1 : 0;

        static string Joined(params ReadOnlySpan<string> parts)
        {
            var all = new List<string>();
            foreach (string part in parts)
                if (part.Length != 0) all.Add(part);
            return string.Join(' ',all);
        }
    }

    // The bracket that consists of these parts.
    static string Shape(HashSet<Letter> parts)
    {
        foreach (var part in parts)
            switch (Sign(part))
            {
                case '\u239b' or '\u239d' or '\uf8eb' or '\uf8ed' or '\uf0e6' or '\uf0e8' or '(': return "(";
                case '\u239e' or '\u23a0' or '\uf8f6' or '\uf8f8' or '\uf0f6' or '\uf0f8' or ')': return ")";
                case '\u23a8' or '\uf8f2' or '\uf0ed' or '{': return "{";
                case '\u23ac' or '\uf8fd' or '\uf0fd' or '}': return "}";
            }
        // One end of it alone means that it is rounded up or down.
        bool upper = parts.Any(p => Sign(p) is '\u23a1' or '\u23a4' or '\uf8ee' or '\uf8f9' or '\uf0e9' or '\uf0f9' or '[' or ']' or '\u2308' or '\u2309'),
            lower = parts.Any(p => Sign(p) is '\u23a3' or '\u23a6' or '\uf8f0' or '\uf8fb' or '\uf0eb' or '\uf0fb' or '[' or ']' or '\u230a' or '\u230b');
        return parts.Any(p => Side(Sign(p)) < 0) ? upper && !lower ? "\u2308" : lower && !upper ? "\u230a" : "[" : upper && !lower ? "\u2309" : lower && !upper ? "\u230b" : "]";
    }
}
