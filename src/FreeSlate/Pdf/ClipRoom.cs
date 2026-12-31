namespace FreeSlate.Pdf;

/// <summary>8.5.4. Makes clip paths larger for what stands at another place now, so that nothing of it is cut off that could be
/// seen before. That only happens where nothing else comes to light.</summary>
sealed class ClipRoom(ContentEditor editor)
{
    readonly Dictionary<ContentTrace.Mark,((double X,double Y,double R,double T) Box,ContentTrace.Cut Cut)> moved = new(ReferenceEqualityComparer.Instance);

    /// <summary>What an operator draws, or a part of it, stands at another place of the page now.</summary>
    internal void Need(ContentTrace.Mark mark,(double X,double Y,double R,double T) box) => Need(mark,box,mark.Cut);

    /// <param name="cut">The innermost clip path that stays where it is.</param>
    internal void Need(ContentTrace.Mark mark,(double X,double Y,double R,double T) box,ContentTrace.Cut? cut)
    {
        if (cut != null) moved[mark] = moved.TryGetValue(mark,out var known) ? (ContentTrace.Union(known.Box,box),known.Cut) : (box,cut);
    }

    internal void Write()
    {
        var wanted = new Dictionary<ContentTrace.Cut,(double X,double Y,double R,double T)>(ReferenceEqualityComparer.Instance);
        foreach (var (mark,(now,first)) in moved)
        {
            // What goes with it cuts off what it did before.
            var before = Extent(mark);
            for (var cut = mark.Cut; cut != null && !ReferenceEquals(cut,first); cut = cut.Outer) before = ContentTrace.Common(before,cut.Box);
            double near = .12*Math.Min(now.R-now.X,now.T-now.Y);
            for (var cut = first; cut != null; cut = cut.Outer)
            {
                var (own,box) = (cut.Box,wanted.TryGetValue(cut,out var known) ? known : cut.Box);
                // What has been cut off before still is.
                if (now.X < own.X-near && before.X > own.X-3*near) box.X = Math.Min(box.X,now.X);
                if (now.Y < own.Y-near && before.Y > own.Y-3*near) box.Y = Math.Min(box.Y,now.Y);
                if (now.R > own.R+near && before.R < own.R+3*near) box.R = Math.Max(box.R,now.R);
                if (now.T > own.T+near && before.T < own.T+3*near) box.T = Math.Max(box.T,now.T);
                if (box != own) wanted[cut] = box;
            }
        }
        if (wanted.Count == 0) return;
        foreach (var run in editor.Trace.Runs)
            foreach (var mark in run.Marks)
            {
                if (mark is ContentTrace.PathMark { Unpainted:true } || !Concerned(mark.Cut)) continue;
                var shown = Extent(mark);
                double slack = mark is ContentTrace.TextMark && moved.ContainsKey(mark) ? .36*Math.Min(shown.R-shown.X,shown.T-shown.Y) : .05;
                for (var cut = mark.Cut; cut != null; cut = cut.Outer)
                {
                    if (wanted.TryGetValue(cut,out var box) && ContentTrace.Common(shown,box) is var part && part.R > part.X && part.T > part.Y)
                    {
                        // Each side stays where it is if something else reaches beyond it.
                        var own = cut.Box;
                        if (part.X < own.X-slack) box.X = own.X;
                        if (part.Y < own.Y-slack) box.Y = own.Y;
                        if (part.R > own.R+slack) box.R = own.R;
                        if (part.T > own.T+slack) box.T = own.T;
                        if (box == own) wanted.Remove(cut);
                        else wanted[cut] = box;
                    }
                    shown = ContentTrace.Common(shown,cut.Box);
                }
            }
        foreach (var (cut,box) in wanted) Widen(cut,box);

        bool Concerned(ContentTrace.Cut? cut)
        {
            for (; cut != null; cut = cut.Outer)
                if (wanted.ContainsKey(cut)) return true;
            return false;
        }
    }

    // Where a mark would be seen without any clip path.
    static (double X,double Y,double R,double T) Extent(ContentTrace.Mark mark)
    {
        switch (mark)
        {
            case ContentTrace.PathMark path:
                double half = path.Stroke ? path.Width/2*(path.Corners ? 1.5 : 1) : 0;
                return ContentTrace.Mapped(path.Ctm,(path.Box.X-half,path.Box.Y-half,path.Box.R+half,path.Box.T+half));
            case ContentTrace.ImageMark: return ContentTrace.Mapped(mark.Ctm,(0,0,1,1));
            case ContentTrace.TextMark { Font:not null } text:
                var box = ContentTrace.Nothing;
                foreach (var letter in text.Letters)
                    if (letter.Ink is { } ink) box = ContentTrace.Union(box,ContentTrace.Mapped(letter.Place,ink));
                return box;
            // A shading fills everything that it is allowed to.
            default: return (double.MinValue,double.MinValue,double.MaxValue,double.MaxValue);
        }
    }

    void Widen(ContentTrace.Cut cut,(double X,double Y,double R,double T) box)
    {
        // The box of a form belongs to everything that draws it.
        if (cut.At < 0 || !cut.Exact) return;
        var edit = editor.Of(cut.Run);
        int index = edit.IndexOf(cut.At);
        if (edit.Operations[index].Name != "n" || edit.IsReplaced(index) || cut.Run.Marks.Find(m => m.At == cut.At && m is ContentTrace.PathMark) is not { } mark) return;
        foreach (int place in AreaRemoval.Made(edit.Operations,index).Places) edit.Remove(place);
        var (x,y,r,t) = ContentTrace.Mapped(mark.Ctm.Invert(),box);
        edit.Replace(index,PageOverlay.Numbers(x,y,r-x,t-y)+" re W n");
    }
}
