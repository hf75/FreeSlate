using FreeSlate.Html;
using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    /// <summary>Turn the pictures of scanned pages, with everything that has been recognized in them.</summary>
    /// <param name="turns">The pages, and how far each of them is turned around its middle, in degrees and clockwise.</param>
    internal void BuildStraightScans(ObjectPlan plan,IReadOnlyDictionary<int,double> turns,CancellationToken token)
    {
        var pictures = turns.Keys.Order().SelectMany(n => PageItems(n).OfType<PdfPictureItem>()).ToArray();
        BuildItemChange(plan,pictures,number => Turn(Page(number),turns[number]),token);

        static Matrix Turn(PdfPage page,double angle)
        {
            var (sin,cos) = Math.SinCos(angle*Math.PI/180);
            return Matrix.Translate(page.Width/2,page.Height/2).Then(new(cos,sin,-sin,cos,0,0)).Then(Matrix.Translate(-page.Width/2,-page.Height/2));
        }
    }
}

/// <summary>Finds out how far the text in a picture lies askew. Lines of text that run exactly in one direction leave clear gaps between each
/// other when everything dark is counted along this direction, and the more they are askew to it the less there are. (Decided without a
/// model: tried with a hundred pages of documents, standards and sheets that were turned by known angles, and right within a twentieth of a
/// degree.)</summary>
static class TextDirection
{
    /// <summary>How fine the picture has to be for a twentieth of a degree.</summary>
    internal const double Resolution = 200;
    const double Coarse = .5, Fine = .05;
    // For a first look some of the edges are enough.
    const int Few = 40_000;
    // Smaller steps between two gray values are paper.
    const int Step = 24;

    // A place where the picture gets brighter below (or on the right), and how much.
    readonly record struct Edge(int Along,int Across,double Weight);

    /// <summary>The angle in degrees by which the lines go down to the right, or up if it is negative.</summary>
    /// <param name="most">Angles beyond this one are not looked for.</param>
    /// <returns>Null if there are no lines that show it clearly.</returns>
    internal static double? Of(PdfScan scan,double most,CancellationToken token)
    {
        var (along,down) = Edges(scan,token);
        double? best = null;
        double clear = 0;
        // Pages that have been scanned on their side have lines that go down. Askew they are by the same angle.
        foreach (var edges in new[] { along,down })
        {
            if (edges.Count < 200) continue;
            int apart = (edges.Count+Few-1)/Few;
            var some = edges.Where((_,i) => i%apart == 0).ToArray();
            int count = (int)Math.Ceiling(most/Coarse);
            var found = new double[2*count+1];
            for (int i = 0; i < found.Length; i++)
            {
                token.ThrowIfCancellationRequested();
                found[i] = Sharpness(Counted(some,(i-count)*Coarse));
            }
            int top = Array.IndexOf(found,found.Max());
            double usual = found.Order().ElementAt(found.Length/2), above = usual > 0 ? found[top]/usual : 0;
            // At the end of what has been looked at the lines can be askew even more.
            if (top == 0 || top == found.Length-1 || above < 1.3 || above <= clear) continue;
            const int steps = (int)(2*Coarse/Fine+.5);
            var all = edges.ToArray();
            var finer = Enumerable.Range(0,steps+1).Select(i => (Angle:(top-count-1)*Coarse+i*Fine,Value:0d)).ToArray();
            for (int i = 0; i < finer.Length; i++)
            {
                token.ThrowIfCancellationRequested();
                finer[i].Value = Sharpness(Counted(all,finer[i].Angle));
            }
            var highest = finer.MaxBy(f => f.Value);
            // Where many angles are nearly as good none of them is known, unless it is only because the lines are short.
            if (above < 2 && finer.Count(f => f.Value > .8*highest.Value) > 15 || Lines(Counted(all,highest.Angle)) < 3) continue;
            // The middle of what is nearly as sharp is closer to the truth than a single step.
            double weight = 0, sum = 0;
            foreach (var (angle,value) in finer)
                if (value > .8*highest.Value) (weight,sum) = (weight+value-.8*highest.Value,sum+(value-.8*highest.Value)*angle);
            (best,clear) = (Math.Round(sum/weight,2),above);
        }
        return best;
    }

    // How many edges lie on each line with such an angle. Every edge counts for three lines next to each other, so that it does not matter
    // where between two lines it lies: otherwise the rows of the picture itself would stand out.
    static double[] Counted(Edge[] edges,double angle)
    {
        var (sin,cos) = Math.SinCos(angle*Math.PI/180);
        int reach = 0;
        foreach (var edge in edges) reach = Math.Max(reach,Math.Abs(edge.Along)+Math.Abs(edge.Across));
        reach += 3;
        var lines = new double[2*reach+1];
        foreach (var (along,across,weight) in edges)
        {
            double at = across*cos-along*sin+reach;
            int line = (int)(at+.5);
            double off = at-line;
            lines[line-1] += weight*(.5-off)*(.5-off)/2;
            lines[line] += weight*(.75-off*off);
            lines[line+1] += weight*(.5+off)*(.5+off)/2;
        }
        return lines;
    }

    static double Sharpness(double[] lines)
    {
        double sum = 0;
        foreach (double line in lines) sum += line*line;
        return sum;
    }

    // A single edge, as of a photo or of a table, does not make a text.
    static int Lines(double[] lines)
    {
        const int apart = 10;
        double most = lines.Max();
        int found = 0;
        for (int i = 0, last = -apart; i < lines.Length; i++)
        {
            if (lines[i] < .15*most || i-last < apart) continue;
            found++;
            last = i;
        }
        return found;
    }

    // Where something dark ends below, and where it ends on the right: the lower edges of letters mostly lie on their line. Gray pixels say
    // where between two rows an edge is, which black ones could not.
    static (List<Edge> Along,List<Edge> Down) Edges(PdfScan scan,CancellationToken token)
    {
        var (w,h,rgb) = (scan.Width,scan.Height,scan.Pixels);
        var gray = new byte[w*h];
        for (int i = 0; i < gray.Length; i++) gray[i] = (byte)((rgb[3*i]*77+rgb[3*i+1]*151+rgb[3*i+2]*28) >> 8);
        gray = Middle(Middle(gray,w,1),w,w);
        List<Edge> along = [], down = [];
        for (int y = 0; y < h; y++)
        {
            if ((y & 63) == 0) token.ThrowIfCancellationRequested();
            for (int x = 0; x < w; x++)
            {
                int here = gray[y*w+x];
                if (y+1 < h && gray[(y+1)*w+x]-here is var lower && lower >= Step) along.Add(new(x,y,lower/255d));
                // Across from left to right, and along upwards, so that the same angle means the same turn.
                if (x+1 < w && gray[y*w+x+1]-here is var right && right >= Step) down.Add(new(-y,x,right/255d));
            }
        }
        return (along,down);
    }

    // Of every pixel and the two next to it (across or down) the one in the middle: dust and the dots that stand for gray go, letters stay.
    static byte[] Middle(byte[] gray,int w,int next)
    {
        var result = new byte[gray.Length];
        for (int i = 0; i < gray.Length; i++)
        {
            bool edge = next == 1 ? i%w == 0 || i%w == w-1 : i < w || i >= gray.Length-w;
            byte one = edge ? gray[i] : gray[i-next], two = gray[i], three = edge ? gray[i] : gray[i+next];
            result[i] = Math.Max(Math.Min(one,two),Math.Min(Math.Max(one,two),three));
        }
        return result;
    }
}
