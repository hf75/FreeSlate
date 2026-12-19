using Avalonia;
using FreeSlate.Skia;

namespace FreeSlate.Viewer;

sealed partial class ScenesView
{
    // Extra scroll range is needed for an explicit XYZ near the end of a
    // document, and for centring a FitR close to a crop boundary.
    double extraLeft, extraRight, extraBottom, extraTop;
    long navigationSerial;
    internal double DisplayZoom => factor;

    internal Rect DisplayedPage(int page)
    {
        if (page < 1 || page > rows.Count) return default;
        var box = PageBounds(rows[page-1]);
        return new Rect(box.X-Viewport.X,box.Y-Viewport.Y,box.Width,box.Height);
    }

    void ClearNavigation()
    {
        navigationSerial++;
        if (extraTop != 0)
            rows = rows.Select(r => r with { Top = r.Top-extraTop }).ToList();
        extraLeft = extraRight = extraBottom = extraTop = 0;
    }

    internal void Navigate(PdfViewTarget target,Action<double>? zoomed = null,IReadOnlyList<PdfViewTarget>? prefix = null)
    {
        if (scroller == null || target.Page <= 0 || target.Page > Math.Min(scenes.Count,rows.Count)) return;
        // Resolve the opening action and fragment in sequence against one
        // viewport. Do not start a competing scroll for each intermediate step.
        var sequence = new List<(PdfViewTarget Target,PdfViewBox Page,PdfViewBox? Ink)>();
        var measured = new Dictionary<int,PdfViewBox?>();
        void Visit(PdfViewTarget item)
        {
            if (item.Page <= 0 || item.Page > Math.Min(scenes.Count,rows.Count)) return;
            var page = scenes[item.Page-1];
            PdfViewBox? ink = null;
            if (item.Mode is "FitB" or "FitBH" or "FitBV" && !measured.TryGetValue(item.Page,out ink))
                measured[item.Page] = ink = PdfContentBounds.Measure(page);
            sequence.Add((item,new(0,0,page.Width,page.Height),ink));
        }
        if (prefix != null) foreach (var item in prefix) Visit(item);
        Visit(target);
        var box = DisplayedPage(Math.Max(1,Current()));
        var previous = new PdfViewport(factor,-box.X/(factor*PxPerPt),-box.Y/(factor*PxPerPt));
        ClearNavigation();
        long serial = navigationSerial;

        void Prepare(int pass)
        {
            if (serial != navigationSerial || scroller == null) return;
            var size = scroller.Viewport;
            if (size.Width <= 0 || size.Height <= 0)
            {
                if (pass < 3) Later(() => Prepare(pass+1));
                return;
            }
            var view = previous;
            foreach (var step in sequence)
                view = step.Target.Resolve(size.Width,size.Height,step.Page,step.Ink,view);
            zoom = view.Zoom;
            var row = rows[target.Page-1];
            double rowWidth = Math.Max(row.SpreadWidth,row.Ours.Right);
            double width = Math.Max(scroller.Bounds.Width,NaturalWidth*view.Zoom+2*Edge);
            double x = Math.Max(Edge,(width-rowWidth*view.Zoom)/2)+row.Ours.X*view.Zoom+
                Math.Clamp(view.X*PxPerPt*view.Zoom,-size.Width,row.Ours.Width*view.Zoom);
            double y = (row.Top-extraTop+row.Ours.Y)*view.Zoom+
                Math.Clamp(view.Y*PxPerPt*view.Zoom,-size.Height,row.Ours.Height*view.Zoom);
            extraLeft = Math.Max(0,-x);
            extraRight = Math.Max(0,x+size.Width-width);
            extraBottom = Math.Max(0,y+size.Height-(TotalHeight-extraTop)*view.Zoom);
            double top = Math.Max(0,-y)/view.Zoom;
            if (top != extraTop)
                rows = rows.Select(r => r with { Top = r.Top-extraTop+top }).ToList();
            extraTop = top;
            InvalidateMeasure();
            Later(() =>
            {
                if (serial != navigationSerial || scroller == null) return;
                // Showing a scrollbar may have changed the usable size.
                if (pass < 3 && scroller.Viewport != size) { Prepare(pass+1); return; }
                preferredPage = target.Page;
                scroller.Offset = new Vector(Math.Max(0,x),Math.Max(0,y));
                InvalidateVisual();
                Track();
                zoomed?.Invoke(view.Zoom);
            });
        }
        Prepare(0);
    }
}
