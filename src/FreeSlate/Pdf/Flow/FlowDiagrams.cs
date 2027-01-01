using FreeSlate.Html;

namespace FreeSlate.Pdf;

sealed partial class FlowDocument
{
    // Boxes with lines from one to the other. They stay together with what is written in them and beside the lines. Otherwise each box would be a paragraph
    // with a border, and the lines would lead to nowhere as soon as one of them grows.
    static void Diagrams(FlowSheet sheet,List<Thing> things,CancellationToken token)
    {
        var marks = Marks(sheet).Where(m => !m.Used && m.Mark is ContentTrace.PathMark && (m.Box.R-m.Box.X)*(m.Box.T-m.Box.Y) < .6*sheet.Width*sheet.Height).ToList();
        if (marks.Count is < 3 or > 4000) return;
        foreach (var group in Groups(sheet,marks,2.5))
        {
            token.ThrowIfCancellationRequested();
            if (group.Count is < 3 or > 1000) continue;
            var whole = group.Select(m => m.Box).Aggregate(ContentTrace.Union);
            if (whole.R-whole.X < 50 || whole.T-whole.Y < 20) continue;
            var words = things.FindAll(o => PathFigure.Meet(o.Box,whole));
            // Text that runs is none of it, and neither is a table.
            if (words.Count < 2 || words.Exists(o => o.Text is not { Flat:true, Rows:<7, Text.Length:<240 } || o.Box.X < whole.X-3 || o.Box.R > whole.R+3 || o.Box.Y < whole.Y-3 || o.Box.T > whole.T+3)) continue;
            if (Nodes(group,words) is not { Count:>1 and <300 } boxes || !Connected(sheet,group,boxes)) continue;
            var known = Marks(sheet).Where(m => !m.Used && m.Box.X > whole.X-.5 && m.Box.Y > whole.Y-.5 && m.Box.R < whole.R+.5 && m.Box.T < whole.T+.5).ToHashSet();
            known.UnionWith(group);
            var figure = Figure(sheet,[.. known],FlowPlace.Inline);
            foreach (var surface in sheet.Surfaces)
                if (surface.Marks.All(known.Contains)) surface.Used = true;
            foreach (var thing in words)
            {
                figure.Texts.Add(thing.Text!);
                things.Remove(thing);
            }
            things.Add(Thing.Of(figure));
        }
    }

    // What has an inside with words, but no other box in it. Nothing if two of them touch each other, like the cells of a table.
    static List<(double X,double Y,double R,double T)>? Nodes(List<FlowMark> marks,List<Thing> words)
    {
        var result = new List<(double X,double Y,double R,double T)>();
        foreach (var mark in marks.OrderBy(m => (m.Box.R-m.Box.X)*(m.Box.T-m.Box.Y)))
        {
            var (x,y,r,t) = mark.Box;
            if (r-x < 14 || t-y < 8 || !words.Exists(o => Inside(o.Box,mark.Box)) || !Closed((ContentTrace.PathMark)mark.Mark)) continue;
            // Many programs draw the ground first and its border on its own.
            if (result.Exists(b => Alike(b,mark.Box) || b.X > x-1 && b.Y > y-1 && b.R < r+1 && b.T < t+1)) continue;
            if (result.Exists(b => Apart(b,mark.Box) < 3)) return null;
            result.Add(mark.Box);
        }
        return result;

        static bool Alike((double X,double Y,double R,double T) a,(double X,double Y,double R,double T) b) => Math.Abs(a.X-b.X) < 1.5 && Math.Abs(a.Y-b.Y) < 1.5 && Math.Abs(a.R-b.R) < 1.5 && Math.Abs(a.T-b.T) < 1.5;
    }

    static bool Closed(ContentTrace.PathMark path)
    {
        if (path.Path is not { Length:<4000 } said) return false;
        if (path.Fill) return true;
        var pieces = Metafiles.PathData.Read(said,path.Ctm);
        if (pieces.Count < 4) return false;
        if (pieces.Exists(p => p.Kind == 'Z')) return true;
        var (from,to) = (pieces[0].First,pieces[^1].Kind == 'C' ? pieces[^1].End : pieces[^1].First);
        return Math.Abs(from.X-to.X) < .6 && Math.Abs(from.Y-to.Y) < .6;
    }

    // Whether something that is no box goes from one of them to another.
    static bool Connected(FlowSheet sheet,List<FlowMark> marks,List<(double X,double Y,double R,double T)> boxes)
    {
        var rest = marks.FindAll(m => !boxes.Exists(b => m.Box.X > b.X-1.5 && m.Box.Y > b.Y-1.5 && m.Box.R < b.R+1.5 && m.Box.T < b.T+1.5));
        foreach (var chain in Groups(sheet,rest,1.5))
        {
            // The ends of a slanted line say more than the box around it.
            var ends = chain.SelectMany(m => Metafiles.PathData.Read(((ContentTrace.PathMark)m.Mark).Path is { Length:<4000 } said ? said : "",((ContentTrace.PathMark)m.Mark).Ctm)).Select(p => p.Kind == 'C' ? p.End : p.First).ToArray();
            if (ends.Length is > 1 and < 20000 && boxes.Count(b => Array.Exists(ends,e => e.X > b.X-4 && e.X < b.R+4 && e.Y > b.Y-4 && e.Y < b.T+4)) > 1) return true;
        }
        return false;
    }
}
