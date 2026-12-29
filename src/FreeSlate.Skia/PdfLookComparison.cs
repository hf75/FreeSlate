using FreeSlate.Pdf;

namespace FreeSlate.Skia;

/// <summary>What two pages look like compared with each other.</summary>
/// <param name="Areas">Where they differ, in points from the upper left of the pages, from the top down.</param>
/// <param name="Share">How much of the page that is, from 0 to 1.</param>
/// <param name="Picture">Both pages over each other as a PNG picture. What both have is gray, what only the old one has is red, and what
/// only the new one has is green.</param>
public sealed record PdfLookComparison(IReadOnlyList<PdfViewBox> Areas,double Share,byte[] Picture)
{
    /// <summary>Whether both look the same.</summary>
    public bool Same => Areas.Count == 0;
}

public static partial class SkiaScene
{
    /// <summary>Compare two pages by what they look like, for plans, drawings and all else that has no text to compare. Text and other
    /// content is better compared with <see cref="PdfComparison.Of"/>. The pages have to lie over each other: if everything on one of them
    /// stands somewhere else, all of it differs.</summary>
    /// <param name="page">The page of the old version, from 1 on.</param>
    /// <param name="after">The new version. It can be the same document.</param>
    /// <param name="other">The page of the new version, from 1 on.</param>
    /// <param name="resolution">How many pixels of an inch are compared.</param>
    public static PdfLookComparison CompareLooks(this PdfDocument before,int page,PdfDocument after,int other,double resolution = 100)
    {
        ArgumentNullException.ThrowIfNull(after);
        var (a,b) = (before.DrawScan(page,resolution),after.DrawScan(other,resolution));
        // Large pages have fewer pixels than somebody wants.
        if (a.Resolution > b.Resolution) a = before.DrawScan(page,b.Resolution);
        else if (b.Resolution > a.Resolution) b = after.DrawScan(other,a.Resolution);
        int width = Math.Max(a.Width,b.Width), height = Math.Max(a.Height,b.Height), cell = Math.Max(2,(int)Math.Round(a.Resolution/12)), count = 0;
        var picture = new byte[4*width*height];
        var (wide,high) = ((width+cell-1)/cell,(height+cell-1)/cell);
        var cells = new (int Count,int X,int Y,int R,int T)[wide*high];
        for (int y = 0; y < height; y++)
            for (int x = 0; x < width; x++)
            {
                var (old,now) = (At(a,x,y),At(b,x,y));
                bool differs = Apart(old,now) && (Lone(old,b,x,y) || Lone(now,a,x,y));
                var (was,isnow) = (Light(old),Light(now));
                int light = Math.Min(was,isnow);
                var color = !differs ? Paler(light,light,light) : was < isnow ? Tinted(was,0xe0,0x20,0x20) : isnow < was ? Tinted(isnow,0x20,0x98,0x48) : (R:0xe0,G:0x90,B:0x10);
                int to = 4*(y*width+x);
                (picture[to],picture[to+1],picture[to+2],picture[to+3]) = ((byte)color.R,(byte)color.G,(byte)color.B,255);
                if (!differs) continue;
                count++;
                ref var known = ref cells[y/cell*wide+x/cell];
                known = known.Count == 0 ? (1,x,y,x+1,y+1) : (known.Count+1,Math.Min(known.X,x),Math.Min(known.Y,y),Math.Max(known.R,x+1),Math.Max(known.T,y+1));
            }
        double points = 72/a.Resolution;
        var areas = Joined(cells,wide,high).Select(box => new PdfViewBox(box.X*points,box.Y*points,(box.R-box.X)*points,(box.T-box.Y)*points)).OrderBy(box => box.Top).ThenBy(box => box.Left).ToArray();
        return new(areas,areas.Length == 0 ? 0 : (double)count/width/height,Metafiles.Png.Encode(width,height,picture));

        // Beyond the edge of the smaller page there is nothing.
        static (int R,int G,int B) At(PdfScan scan,int x,int y)
        {
            if (x < 0 || y < 0 || x >= scan.Width || y >= scan.Height) return (255,255,255);
            int at = 3*(y*scan.Width+x);
            return (scan.Pixels[at],scan.Pixels[at+1],scan.Pixels[at+2]);
        }

        static bool Apart((int R,int G,int B) x,(int R,int G,int B) y) => Math.Abs(x.R-y.R) > 48 || Math.Abs(x.G-y.G) > 48 || Math.Abs(x.B-y.B) > 48;

        // Edges that have moved by less than a pixel are no difference: they have a color between those that lie around them. A thin line
        // can be darker where it fills a pixel than where it lies on two.
        static bool Lone((int R,int G,int B) color,PdfScan scan,int x,int y)
        {
            var (low,high) = ((R:255,G:255,B:255),(R:0,G:0,B:0));
            for (int i = 0; i < 9; i++)
            {
                var c = At(scan,x+i%3-1,y+i/3-1);
                low = (Math.Min(low.R,c.R),Math.Min(low.G,c.G),Math.Min(low.B,c.B));
                high = (Math.Max(high.R,c.R),Math.Max(high.G,c.G),Math.Max(high.B,c.B));
            }
            return Beyond(color.R,low.R,high.R) || Beyond(color.G,low.G,high.G) || Beyond(color.B,low.B,high.B);

            static bool Beyond(int value,int low,int high) => Math.Max(low-value,value-high) > 48+(high-low)/4;
        }

        static int Light((int R,int G,int B) c) => (299*c.R+587*c.G+114*c.B)/1000;
        static (int R,int G,int B) Paler(int r,int g,int b) => (255-(255-r)*2/5,255-(255-g)*2/5,255-(255-b)*2/5);
        // Light things are shown as well, but not as strong as dark ones.
        static (int R,int G,int B) Tinted(int light,int r,int g,int b)
        {
            double part = Math.Max(.35,1-light/255d);
            return ((int)(255-(255-r)*part),(int)(255-(255-g)*part),(int)(255-(255-b)*part));
        }
    }

    // The boxes around cells that lie beside each other. A single pixel says nothing.
    static List<(int X,int Y,int R,int T)> Joined((int Count,int X,int Y,int R,int T)[] cells,int wide,int high)
    {
        var result = new List<(int X,int Y,int R,int T)>();
        var open = new Stack<int>();
        for (int i = 0; i < cells.Length; i++)
        {
            if (cells[i].Count == 0) continue;
            int sum = 0;
            var box = (X:int.MaxValue,Y:int.MaxValue,R:0,T:0);
            open.Push(i);
            while (open.TryPop(out int at))
            {
                var cell = cells[at];
                if (cell.Count == 0) continue;
                cells[at].Count = 0;
                sum += cell.Count;
                box = (Math.Min(box.X,cell.X),Math.Min(box.Y,cell.Y),Math.Max(box.R,cell.R),Math.Max(box.T,cell.T));
                var (x,y) = (at%wide,at/wide);
                for (int k = 0; k < 9; k++)
                    if (x+k%3-1 is >= 0 and var nx && nx < wide && y+k/3-1 is >= 0 and var ny && ny < high && cells[ny*wide+nx].Count != 0) open.Push(ny*wide+nx);
            }
            if (sum > 1) result.Add(box);
        }
        return result;
    }
}
