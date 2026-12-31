using FreeSlate.Html;
using FreeSlate.Pdf;

namespace FreeSlate;

// Pages that are only pictures, for something that reads the text in them.
public sealed partial class PdfDocument
{
    // Pictures have at least this resolution as a scan and at most that one, and this many pixels.
    const double CoarseScan = 72, FineScan = 600, ScanPixels = 40e6;

    /// <summary>The pages that are pictures of a text: a picture takes at least half of the page, and there is neither text of the page
    /// itself, apart from a few words such as a stamp or a page number, nor text that something has read in the picture before.
    /// Whether there is anything to be read in the picture nobody knows yet.</summary>
    public IReadOnlyList<int> ScannedPages()
    {
        CheckExtraction();
        var result = new List<int>();
        for (int number = 1; number <= PageCount; number++)
        {
            using var part = file.Part();
            if (IsScan(Page(number),false,default)) result.Add(number);
        }
        return result.AsReadOnly();
    }

    /// <param name="again">Whether text that has been recognized before does not count.</param>
    bool IsScan(PdfPage page,bool again,CancellationToken token)
    {
        const int few = 30;
        const double edge = .08;
        var trace = Traced(page,token);
        double covered = trace.Pictures().Sum(p => ContentTrace.Common(PageSight.Box(p.Mark),ContentTrace.Common(p.Mark.Look!.Clip,(0,0,page.Width,page.Height))) is var box && box.R > box.X && box.T > box.Y ? (box.R-box.X)*(box.T-box.Y) : 0);
        if (covered < .5*page.Width*page.Height) return false;
        var sight = Sight(trace,page,token);
        int own = 0;
        foreach (var (_,mark) in sight.Marks)
        {
            if (mark is not ContentTrace.TextMark { Font:not null } text || text.Letters.TrueForAll(l => string.IsNullOrWhiteSpace(l.Text))) continue;
            var why = sight.Letters(text);
            for (int i = 0; i < why.Length; i++)
            {
                if (string.IsNullOrWhiteSpace(text.Letters[i].Text) || why[i] == PdfHiddenData.CroppedContent) continue;
                // Somebody can already search for this text.
                if (why[i] != PdfHiddenData.None)
                    if (again) continue;
                    else return false;
                double y = text.Letters[i].Place.F;
                if (y > edge*page.Height && y < (1-edge)*page.Height && !Ornament(text) && ++own > few) return false;
            }
        }
        return true;

        static bool Ornament(ContentTrace.Mark mark)
        {
            for (var part = mark.Within; part != null; part = part.Outer)
                if (part.Tag == "Artifact") return true;
            return false;
        }
    }

    /// <summary>The pages whose text is to be recognized.</summary>
    /// <param name="wanted">Null for those that are scans.</param>
    internal IEnumerable<int> PagesToRead(IReadOnlyList<int>? wanted,bool again,CancellationToken token)
    {
        foreach (int number in wanted ?? Enumerable.Range(1,PageCount))
        {
            token.ThrowIfCancellationRequested();
            using var part = file.Part();
            if (wanted == null ? IsScan(Page(number),again,token) : again || !RecognizedText(number).Any()) yield return number;
        }
    }

    /// <summary>What programs have recognized on a page so far.</summary>
    internal IEnumerable<PdfPageItem> RecognizedText(int number) => PageItems(number).Where(i => i is PdfTextItem text &&
        (i.Hidden == PdfHiddenData.RecognizedText || i.Hidden != PdfHiddenData.None && text.Runs.Any(r => r.Format.Font == SilentFont.Name)));

    /// <summary>Bring what has been read in a picture of a page to the page itself, without what the page already says in letters.</summary>
    internal PdfRecognizedPage Placed(int number,PdfScan scan,IReadOnlyList<PdfRecognizedLine> lines,CancellationToken token)
    {
        using var part = file.Part();
        var page = Page(number);
        var sight = Sight(Traced(page,token),page,token);
        var seen = new PlaceIndex<ConvexArea>(page.Width,page.Height);
        foreach (var (_,mark) in sight.Marks)
        {
            if (mark is not ContentTrace.TextMark { Font:not null } text) continue;
            var why = sight.Letters(text);
            for (int i = 0; i < why.Length; i++)
                if (why[i] == PdfHiddenData.None && !string.IsNullOrWhiteSpace(text.Letters[i].Text) && text.Letters[i] is var letter &&
                    ConvexArea.Around(ContentTrace.Corners((0,-.2,Math.Max(.1,letter.Width),.8)).Select(letter.Place.Map)) is { } area) seen.Add(area.Box,area);
        }
        double scale = 72/scan.Resolution;
        var way = Matrix.Scale(scale,scale);
        return new(number,[.. lines.Select(l => new PdfRecognizedLine([.. l.Words.Where(w => !string.IsNullOrWhiteSpace(w.Text)).Select(w => w with { Text = w.Text.Trim(),Area = Mapped(way,w.Area) }).Where(w => !Written(w.Area))])).Where(l => l.Words.Count != 0)]);

        bool Written(PdfQuad area) => seen.Count != 0 && new[] { .2,.4,.6,.8 }.Count(at =>
        {
            double x = area.TopLeft.X*(1-at)/2+area.TopRight.X*at/2+area.BottomLeft.X*(1-at)/2+area.BottomRight.X*at/2, y = area.TopLeft.Y*(1-at)/2+area.TopRight.Y*at/2+area.BottomLeft.Y*(1-at)/2+area.BottomRight.Y*at/2;
            return seen.Near((x-.01,y-.01,x+.01,y+.01)).Any(a => a.Outside((x,y)) <= 0);
        }) >= 2;
    }

    // What a page draws, layers that are off included.
    ContentTrace Traced(PdfPage page,CancellationToken token)
    {
        var reader = ContentReader(page,token);
        reader.TracePage();
        return reader.Trace!;
    }

    PageSight Sight(ContentTrace trace,PdfPage page,CancellationToken token)
    {
        var readable = new Dictionary<Dict,bool>(ReferenceEqualityComparer.Instance);
        return new(trace,page.Width,page.Height,scope =>
        {
            for (; scope != null; scope = scope.Outer)
                if (trace.Shown?.Invoke(scope.Layer) == false) return false;
            return true;
        },image => readable.TryGetValue(image,out bool known) ? known : readable[image] = Reader(page,token).Readable(image,page.Resources),token);
    }

    /// <summary>The pictures of a page as a single one, each at its place: what a scanner has seen. Letters and drawings of the page itself
    /// are not in it, nor are comments and fields.</summary>
    /// <param name="page">From 1 on.</param>
    /// <param name="resolution">How many pixels an inch has. 0 stands for the resolution of the pictures themselves, between 72 and 600.
    /// A page that would get more than 40 million pixels has fewer of them.</param>
    public PdfScan Scan(int page,double resolution = 0) => Scan(page,resolution,default);

    internal PdfScan Scan(int number,double resolution,CancellationToken token)
    {
        if (!(resolution == 0 || resolution is >= 1 and <= 2400)) throw new ArgumentOutOfRangeException(nameof(resolution));
        CheckExtraction();
        using var part = file.Part();
        var page = Page(number);
        var shots = Traced(page,token).Pictures().OrderBy(p => p.Mark.Look!.Order).ToArray();
        var reader = Reader(page,token);
        double inches = page.Width*page.Height/72/72;
        if (resolution == 0)
        {
            // Many scans are made of a coarse picture of the paper and a fine one of the letters, which can also be the mask of a color.
            var seen = shots.Select(s => (Size:Math.Abs(s.Mark.Ctm.A*s.Mark.Ctm.D-s.Mark.Ctm.B*s.Mark.Ctm.C)/72/72,
                Pixels:Math.Max(s.Mark.Width*(double)s.Mark.Height,reader.Masks(s.Mark.Image).Mask is { } mask ? file.Num(mask.Get("Width"))*file.Num(mask.Get("Height")) : 0))).Where(s => s.Size > 0).ToArray();
            double large = seen.Select(s => s.Size).DefaultIfEmpty(0).Max()/4;
            resolution = Math.Clamp(seen.Where(s => s.Size >= large).Select(s => Math.Sqrt(s.Pixels/s.Size)).DefaultIfEmpty(FineScan/2).Max(),CoarseScan,FineScan);
        }
        resolution = Math.Min(resolution,Math.Sqrt(ScanPixels/inches));
        int width = Math.Max(1,(int)Math.Round(page.Width*resolution/72)), height = Math.Max(1,(int)Math.Round(page.Height*resolution/72));
        var pixels = new byte[3*width*height];
        pixels.AsSpan().Fill(255);
        foreach (var (run,mark) in shots)
        {
            token.ThrowIfCancellationRequested();
            // What cannot be read does not show on the page either.
            if (!reader.Readable(mark.Image,run.Resources)) continue;
            var (w,h,rgba) = reader.Colored(mark.Image,run.Resources,mark.Fills is { Pattern:null } paint ? paint.Color : 0xff000000);
            var clip = mark.Look!.Clip;
            Lay(rgba,w,h,Matrix.Scale(resolution/72,resolution/72).Then(mark.Ctm),(clip.X*resolution/72,clip.Y*resolution/72,clip.R*resolution/72,clip.T*resolution/72),pixels,width,height,token);
        }
        return new(width,height,pixels) { Resolution = resolution,Languages = CatalogLanguage is { Length:>0 } known ? [known] : [] };
    }

    // Draw a picture over others. Its own space is the unit square with the origin at the lower left corner.
    static void Lay(byte[] rgba,int w,int h,Matrix place,(double X,double Y,double R,double T) clip,byte[] pixels,int width,int height,CancellationToken token)
    {
        double across = double.Hypot(place.A,place.B), down = double.Hypot(place.C,place.D);
        if (across < 1e-6 || down < 1e-6 || Math.Abs(place.A*place.D-place.B*place.C) < 1e-9*across*down) return;
        // Several pixels that become one are first put together.
        int less = Math.Max(1,(int)(w/across+.25)), fewer = Math.Max(1,(int)(h/down+.25));
        if (less*fewer > 1) (rgba,w,h) = Smaller(rgba,w,h,less,fewer);
        var back = place.Invert();
        var box = ContentTrace.Common(ContentTrace.Common(ContentTrace.Mapped(place,(0,0,1,1)),clip),(0,0,width,height));
        int left = (int)Math.Floor(box.X+.5), right = (int)Math.Ceiling(box.R-.5), top = (int)Math.Floor(box.Y+.5), bottom = (int)Math.Ceiling(box.T-.5);
        Parallel.For(top,Math.Max(top,bottom),new ParallelOptions { CancellationToken = token },y =>
        {
            Span<float> color = stackalloc float[4];
            for (int x = left; x < right; x++)
            {
                var (u,v) = back.Map((x+.5,y+.5));
                if (u < 0 || v < 0 || u > 1 || v > 1) continue;
                double px = Math.Clamp(u*w-.5,0,w-1), py = Math.Clamp((1-v)*h-.5,0,h-1);
                int x0 = (int)px, y0 = (int)py, x1 = Math.Min(x0+1,w-1), y1 = Math.Min(y0+1,h-1);
                float dx = (float)(px-x0), dy = (float)(py-y0);
                color.Clear();
                Add(color,(y0*w+x0)*4,(1-dx)*(1-dy));
                Add(color,(y0*w+x1)*4,dx*(1-dy));
                Add(color,(y1*w+x0)*4,(1-dx)*dy);
                Add(color,(y1*w+x1)*4,dx*dy);
                float seen = color[3]/255;
                if (seen <= 0) continue;
                int to = (y*width+x)*3;
                for (int i = 0; i < 3; i++) pixels[to+i] = (byte)(color[i]/color[3]*255*seen+pixels[to+i]*(1-seen)+.5f);
            }
        });

        // What can be seen through counts less for the color.
        void Add(Span<float> color,int at,float share)
        {
            float seen = rgba[at+3]*share/255;
            for (int i = 0; i < 3; i++) color[i] += rgba[at+i]*seen;
            color[3] += rgba[at+3]*share;
        }
    }

    static (byte[] Rgba,int Width,int Height) Smaller(byte[] rgba,int w,int h,int less,int fewer)
    {
        int width = (w+less-1)/less, height = (h+fewer-1)/fewer;
        var result = new byte[4*width*height];
        Parallel.For(0,height,y =>
        {
            for (int x = 0; x < width; x++)
            {
                int right = Math.Min(w,(x+1)*less), bottom = Math.Min(h,(y+1)*fewer), count = (right-x*less)*(bottom-y*fewer);
                long r = 0, g = 0, b = 0, a = 0;
                for (int j = y*fewer; j < bottom; j++)
                    for (int i = x*less, at = (j*w+i)*4; i < right; i++, at += 4)
                    {
                        int seen = rgba[at+3];
                        (r,g,b,a) = (r+rgba[at]*seen,g+rgba[at+1]*seen,b+rgba[at+2]*seen,a+seen);
                    }
                if (a == 0) continue;
                int to = (y*width+x)*4;
                (result[to],result[to+1],result[to+2],result[to+3]) = ((byte)((r+a/2)/a),(byte)((g+a/2)/a),(byte)((b+a/2)/a),(byte)((a+count/2)/count));
            }
        });
        return (result,width,height);
    }
}
