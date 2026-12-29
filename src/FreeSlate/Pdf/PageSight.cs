using FreeSlate.Html;

namespace FreeSlate.Pdf;

/// <summary>Finds what lies near a place on a page.</summary>
sealed class PlaceIndex<T>(double width,double height)
{
    const int Side = 40;
    readonly List<int>?[] cells = new List<int>?[Side*Side];
    readonly List<((double X,double Y,double R,double T) Box,T Item)> items = [];
    // What lies in most of the cells, or in none.
    readonly List<int> wide = [];
    readonly List<int> seen = [];
    int turn;

    internal int Count => items.Count;

    (int Left,int Top,int Right,int Bottom) Cells((double X,double Y,double R,double T) box)
    {
        static int At(double place,double size) => (int)Math.Clamp(Math.Floor(place/Math.Max(size,1)*Side),0,Side-1);
        return (At(box.X,width),At(box.Y,height),At(box.R,width),At(box.T,height));
    }

    internal void Add((double X,double Y,double R,double T) box,T item)
    {
        int id = items.Count;
        items.Add((box,item));
        seen.Add(0);
        var (left,top,right,bottom) = Cells(box);
        if ((right-left+1)*(bottom-top+1) > 200) wide.Add(id);
        else
            for (int y = top; y <= bottom; y++)
                for (int x = left; x <= right; x++) (cells[y*Side+x] ??= []).Add(id);
    }

    /// <summary>What has more than an edge in common with a box.</summary>
    internal IEnumerable<T> Near((double X,double Y,double R,double T) box)
    {
        turn++;
        foreach (int id in wide)
            if (PathFigure.Meet(items[id].Box,box)) yield return items[id].Item;
        var (left,top,right,bottom) = Cells(box);
        for (int y = top; y <= bottom; y++)
            for (int x = left; x <= right; x++)
                if (cells[y*Side+x] is { } cell)
                    foreach (int id in cell)
                    {
                        if (seen[id] == turn) continue;
                        seen[id] = turn;
                        if (PathFigure.Meet(items[id].Box,box)) yield return items[id].Item;
                    }
    }
}

/// <summary>Tells which of the things a page draws nobody can see, neither on the screen nor on paper: they lie beyond its edges
/// or those of a clip path, under something that lets nothing through, have the color of what is below them, or no color at all.</summary>
sealed class PageSight
{
    // What sticks out no further than this does not show.
    const double Slight = .05;

    sealed record Cover(ConvexArea Area,ContentTrace.Mark Mark);

    /// <summary>A picture on the page.</summary>
    sealed class Shot((double X,double Y,double R,double T) box)
    {
        internal readonly (double X,double Y,double R,double T) Box = box;
        /// <summary>How much of it lies under letters without a color, and whether it shows a text that these letters repeat.</summary>
        internal double Lettered;
        internal bool Text;
    }

    readonly (double X,double Y,double R,double T) frame;
    readonly PlaceIndex<Cover> covers;
    readonly PlaceIndex<ContentTrace.Mark> grounds;
    readonly List<uint> colors = [0xffffffff];
    readonly PlaceIndex<Shot> pictures;
    readonly Func<Dict,bool> drawn;
    readonly HashSet<ContentTrace.Mark> unseen = new(ReferenceEqualityComparer.Instance);
    readonly CancellationToken token;

    /// <param name="seen">Whether the layers of something can be on.</param>
    /// <param name="drawn">Whether a picture can be read. One that is damaged covers nothing.</param>
    internal PageSight(ContentTrace trace,double width,double height,Func<ContentTrace.Scope?,bool> seen,Func<Dict,bool> drawn,CancellationToken token)
    {
        var later = new List<ContentTrace.Mark>();
        (frame,this.drawn,this.token) = ((0,0,width,height),drawn,token);
        covers = new(width,height);
        grounds = new(width,height);
        pictures = new(width,height);
        double covered = 0;
        var shots = new List<Shot>();
        foreach (var run in trace.Runs)
        {
            bool apart = Apart(run);
            foreach (var mark in run.Marks)
            {
                if (mark.Look is not { } look) continue;
                if (!seen(look.Layer))
                {
                    if (!apart && !look.Blank) later.Add(mark);
                    continue;
                }
                if (!apart) Marks.Add((run,mark));
                // The cell of a pattern lies where the shape does that shows it.
                if (apart || look.Blank) continue;
                var box = ContentTrace.Common(ContentTrace.Common(Box(mark),look.Clip),frame);
                if (box.R <= box.X || box.T <= box.Y) continue;
                grounds.Add(box,mark);
                foreach (var area in look.Covers)
                    if (area.Common(ConvexArea.Around(ContentTrace.Corners(frame))!) is { } part) covers.Add(part.Box,new(part,mark));
                if (look.Covers.Count != 0 && look.Color is uint color && !colors.Contains(color) && colors.Count < 256) colors.Add(color);
                if (mark is not ContentTrace.ImageMark) continue;
                shots.Add(new(box));
                pictures.Add(box,shots[^1]);
                covered += (box.R-box.X)*(box.T-box.Y);
            }
        }
        // What lies on a layer that nobody sees now is there once somebody switches it on, and so is white text on it.
        foreach (var mark in later)
            if (ContentTrace.Common(ContentTrace.Common(Box(mark),mark.Look!.Clip),frame) is var box && box.R > box.X && box.T > box.Y) grounds.Add(box,mark);
        Marks.Sort((a,b) => a.Mark.Look!.Order.CompareTo(b.Mark.Look!.Order));
        // Not only programs that recognize text write it over its picture. Office programs do it as well where they cannot embed a font.
        if (shots.Count != 0)
            foreach (var (_,mark) in Marks)
                if (mark is ContentTrace.TextMark { Look.Blank:true } text)
                    foreach (var letter in text.Letters)
                        if (!string.IsNullOrWhiteSpace(letter.Text))
                            foreach (var shot in Below(letter)) shot.Lettered += letter.Width*Math.Abs(letter.Place.A*letter.Place.D-letter.Place.B*letter.Place.C);
        // A page that has been scanned is a picture, often one of several parts.
        bool scan = covered >= .5*width*height;
        foreach (var shot in shots) shot.Text = scan || shot.Lettered >= .2*(shot.Box.R-shot.Box.X)*(shot.Box.T-shot.Box.Y);
    }

    IEnumerable<Shot> Below(ContentTrace.Letter letter)
    {
        var (x,y) = letter.Place.Map((letter.Width/2,.3));
        return pictures.Near((x-.01,y-.01,x+.01,y+.01));
    }

    /// <summary>What the page draws, in this order, without masks and patterns.</summary>
    internal List<(ContentTrace.Run Run,ContentTrace.Mark Mark)> Marks { get; } = [];

    /// <summary>Whether a program draws somewhere else than on the page: in a mask, or in the cell of a pattern.</summary>
    internal static bool Apart(ContentTrace.Run run)
    {
        for (var at = run; at != null; at = at.Caller)
            if (at.Kind is not ("Page" or "Form") || at.Repeated) return true;
        return false;
    }

    /// <summary>The box around a mark.</summary>
    internal static (double X,double Y,double R,double T) Place(ContentTrace.Mark mark)
    {
        if (mark is ContentTrace.ShadingMark) return mark.Look!.Clip;
        var box = ContentTrace.Nothing;
        foreach (var (x,y) in ContentTrace.Covered(mark)) box = ContentTrace.Around(box,x,y);
        return box;
    }

    /// <summary>The box that a mark cannot reach beyond.</summary>
    internal static (double X,double Y,double R,double T) Box(ContentTrace.Mark mark)
    {
        var box = Place(mark);
        // 8.4.3.5. The corners of a line can reach further than its width.
        if (mark is ContentTrace.PathMark { Stroke:true,Join:0,Corners:true } path && path.Width > 0)
        {
            double more = path.Width/2*(Math.Clamp(path.Miter,1,10)-1)*Math.Sqrt(Math.Abs(path.Ctm.A*path.Ctm.D-path.Ctm.B*path.Ctm.C));
            box = (box.X-more,box.Y-more,box.R+more,box.T+more);
        }
        return box;
    }

    static ConvexArea? Shape((double X,double Y,double R,double T) box) => box.R > box.X && box.T > box.Y ? ConvexArea.Around(ContentTrace.Corners(box)) : null;

    /// <summary>Why nobody sees a shape: <see cref="PdfHiddenData.CroppedContent"/>, <see cref="PdfHiddenData.CoveredContent"/>, or none.</summary>
    /// <param name="margin">How far something that covers it has to reach beyond it.</param>
    PdfHiddenData Reason(ConvexArea shape,ContentTrace.Look look,double margin = 0)
    {
        var box = shape.Box;
        var window = ContentTrace.Common(look.Clip,frame);
        if (window.R <= window.X || window.T <= window.Y || box.R <= window.X+Slight || box.X >= window.R-Slight || box.T <= window.Y+Slight || box.Y >= window.T-Slight) return PdfHiddenData.CroppedContent;
        // Only what the clip path leaves has to be covered.
        if (box.X < window.X || box.Y < window.Y || box.R > window.R || box.T > window.T)
        {
            if (Shape(window)?.Common(shape) is not { } rest) return PdfHiddenData.CroppedContent;
            shape = rest;
        }
        return Covered(margin == 0 ? shape : shape.With(margin),look.Order) ? PdfHiddenData.CoveredContent : PdfHiddenData.None;
    }

    bool Covered(ConvexArea shape,int order)
    {
        if (covers.Count == 0) return false;
        // Nothing covers what lies beyond the edge of the page, and nobody misses it there.
        if (shape.Box is var box && (box.X < frame.X || box.Y < frame.Y || box.R > frame.R || box.T > frame.T))
            if (Shape(frame)!.Common(shape) is { } inside) shape = inside;
        List<Cover>? parts = null;
        foreach (var cover in covers.Near(shape.Box))
        {
            if (cover.Mark.Look!.Order <= order) continue;
            if (shape.Corners.All(c => cover.Area.Outside(c) <= Slight))
            {
                if (Draws(cover)) return true;
                continue;
            }
            if ((parts ??= []).Count < 64) parts.Add(cover);
        }
        if (parts == null || parts.Count < 2) return false;
        List<ConvexArea> left = [shape];
        foreach (var cover in parts)
        {
            if (!Draws(cover)) continue;
            left = left.SelectMany(a => a.Beside(cover.Area)).Where(a => a.Without(Slight) != null).ToList();
            if (left.Count == 0) return true;
            if (left.Count > 64) return false;
        }
        return false;
    }

    bool Draws(Cover cover) => cover.Mark is not ContentTrace.ImageMark picture || drawn(picture.Image);

    static bool Near(uint a,uint b) => Math.Abs((int)(a >> 16 & 255)-(int)(b >> 16 & 255)) <= 5 && Math.Abs((int)(a >> 8 & 255)-(int)(b >> 8 & 255)) <= 5 && Math.Abs((int)(a & 255)-(int)(b & 255)) <= 5;

    // Whether a color does not stand out from what is below it: the paper, or a surface of a single color.
    bool Fades(uint color,ConvexArea shape,int order)
    {
        if (!colors.Exists(c => Near(c,color))) return false;
        ContentTrace.Mark? last = null;
        foreach (var mark in grounds.Near(shape.Box))
            if (mark.Look!.Order is var at && at < order && (last == null || at > last.Look!.Order) && !unseen.Contains(mark)) last = mark;
        if (last == null) return Near(color,0xffffffff);
        return last.Look!.Color is uint ground && Near(color,ground) && last.Look.Covers.Any(a => shape.Corners.All(c => a.Outside(c) <= Slight));
    }

    /// <summary>Why nobody sees the letters of a string. A space between them counts like its neighbors.</summary>
    internal PdfHiddenData[] Letters(ContentTrace.TextMark text)
    {
        var why = new PdfHiddenData[text.Letters.Count];
        var look = text.Look!;
        // 9.3.6. Letters can show something else as a clip path.
        if (text.Font == null || text.Mode >= 4 && text.Font.Type3 == null) return why;
        bool some = false, all = true;
        var spaces = new List<int>();
        for (int i = 0; i < why.Length; i++)
        {
            if ((i & 255) == 0) token.ThrowIfCancellationRequested();
            var letter = text.Letters[i];
            bool space = string.IsNullOrWhiteSpace(letter.Text) && letter.Ink == null;
            if (space) spaces.Add(i);
            var box = letter.Ink ?? (0,text.Font.Vertical ? -1 : -.2,text.Font.Vertical ? 1 : Math.Max(letter.Width,.05),text.Font.Vertical ? 0 : .8);
            if (ConvexArea.Around(ContentTrace.Corners(box).Select(letter.Place.Map)) is { } shape)
            {
                why[i] = Reason(shape,look);
                if (why[i] == PdfHiddenData.CoveredContent) why[i] = PdfHiddenData.HiddenText;
                if (why[i] == PdfHiddenData.None && !space && letter.Ink != null && look.Color is uint color && Fades(color,shape,look.Order)) why[i] = PdfHiddenData.HiddenText;
            }
            if (space) continue;
            if (why[i] == PdfHiddenData.None && look.Blank) why[i] = PdfHiddenData.HiddenText;
            // Some programs that recognize text write it with a font whose letters are empty.
            if ((why[i] == PdfHiddenData.HiddenText || why[i] == PdfHiddenData.None && letter.Ink == null) && Below(letter).Any(s => s.Text)) why[i] = PdfHiddenData.RecognizedText;
            some |= why[i] != PdfHiddenData.None;
            all &= why[i] != PdfHiddenData.None;
        }
        // A space alone tells nothing.
        if (!some) Array.Clear(why);
        else
            foreach (int i in spaces)
            {
                int before = i, after = i;
                while (before >= 0 && spaces.BinarySearch(before) >= 0) before--;
                while (after < why.Length && spaces.BinarySearch(after) >= 0) after++;
                PdfHiddenData? left = before >= 0 ? why[before] : null, right = after < why.Length ? why[after] : null;
                why[i] = left == PdfHiddenData.None || right == PdfHiddenData.None ? PdfHiddenData.None : left ?? right!.Value;
            }
        if (some && all) unseen.Add(text);
        return why;
    }

    /// <summary>Whether nobody might see some of the figures of a path, although it is not hidden as a whole.</summary>
    internal bool Partly(ContentTrace.PathMark path)
    {
        // One that is a clip path as well stays as it is.
        if (path.Figures is < 2 or > 100_000 || path.Clip != null) return false;
        var box = Box(path);
        var window = ContentTrace.Common(path.Look!.Clip,frame);
        return box.X < window.X || box.Y < window.Y || box.R > window.R || box.T > window.T || covers.Near(box).Any(c => c.Mark.Look!.Order > path.Look.Order);
    }

    /// <summary>Why nobody sees a figure of a path, or the path as a whole.</summary>
    internal PdfHiddenData Path(ContentTrace.PathMark path,(double X,double Y,double R,double T) box)
    {
        // One that is only a line can still be seen.
        double thin = .1;
        if (box.R < box.X || box.T < box.Y) return PdfHiddenData.None;
        if (Shape((box.X-thin,box.Y-thin,box.R+thin,box.T+thin)) is not { } shape) return PdfHiddenData.None;
        var why = Reason(shape,path.Look!,.25);
        if (why != PdfHiddenData.None && box == Box(path)) unseen.Add(path);
        return why;
    }

    internal PdfHiddenData Shading(ContentTrace.ShadingMark shading) => Shape(ContentTrace.Common(shading.Look!.Clip,frame)) is { } shape ? Reason(shape,shading.Look) : PdfHiddenData.CroppedContent;

    /// <summary>Why nobody sees a picture, or which parts of it: the areas of the unit square.</summary>
    /// <param name="kinds">What counts.</param>
    internal (PdfHiddenData Why,List<(ConvexArea Area,PdfHiddenData Why)> Parts) Picture(ContentTrace.ImageMark picture,PdfHiddenData kinds)
    {
        var m = picture.Ctm;
        var look = picture.Look!;
        if (Math.Abs(m.A*m.D-m.B*m.C) < 1e-6 || ConvexArea.Around(ContentTrace.Corners((0,0,1,1)).Select(m.Map)) is not { } shape) return (PdfHiddenData.None,[]);
        var why = look.Blank ? PdfHiddenData.CoveredContent : Reason(shape,look);
        if (why != PdfHiddenData.None)
        {
            if ((why & kinds) != 0) unseen.Add(picture);
            return ((why & kinds) != 0 ? why : PdfHiddenData.None,[]);
        }
        var parts = new List<(ConvexArea,PdfHiddenData)>();
        var (x,y,r,t) = shape.Box;
        var window = ContentTrace.Common(look.Clip,frame);
        // What is shown smaller than it is mixes the pixels at the edge with those beside it.
        double width = picture.Width > 0 ? Math.Sqrt(m.A*m.A+m.B*m.B)/picture.Width : 0, height = picture.Height > 0 ? Math.Sqrt(m.C*m.C+m.D*m.D)/picture.Height : 0;
        double margin = Math.Max(1,Math.Max(width,height)), least = 2*margin;
        if ((kinds & PdfHiddenData.CroppedContent) != 0)
        {
            if (x < window.X-least) Add(Shape((x-1,y-1,window.X-margin,t+1)),PdfHiddenData.CroppedContent);
            if (y < window.Y-least) Add(Shape((x-1,y-1,r+1,window.Y-margin)),PdfHiddenData.CroppedContent);
            if (r > window.R+least) Add(Shape((window.R+margin,y-1,r+1,t+1)),PdfHiddenData.CroppedContent);
            if (t > window.T+least) Add(Shape((x-1,window.T+margin,r+1,t+1)),PdfHiddenData.CroppedContent);
        }
        if ((kinds & PdfHiddenData.CoveredContent) != 0)
        {
            int count = 0;
            foreach (var cover in covers.Near(ContentTrace.Common(shape.Box,window)))
                if (cover.Mark.Look!.Order > look.Order && cover.Area.Without(margin) is { } inner && inner.Common(shape) is { } hidden && hidden.Size > 4 && hidden.Without(margin) != null && ++count <= 200 && Draws(cover))
                    Add(inner,PdfHiddenData.CoveredContent);
        }
        return (PdfHiddenData.None,parts);

        void Add(ConvexArea? area,PdfHiddenData kind)
        {
            if (area?.Mapped(m.Invert()) is { } own) parts.Add((own,kind));
        }
    }
}
